"""Read a spreadsheet of any common format into a table of text.

The format is taken from the file's content, never its name: many systems export
HTML, XML or tab-separated text and call it ".xls".
"""
import io
import logging
import zipfile

import pandas as pd

from text_tables import parse_delimited, parse_html, parse_spreadsheet_xml

logger = logging.getLogger(__name__)

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGIC = b"PK\x03\x04"
# Excel 2, 3, 4 and 5 files that are not wrapped in an OLE container
BARE_XLS_MAGICS = (b"\x09\x00\x04\x00", b"\x09\x02\x06\x00", b"\x09\x04\x06\x00", b"\x09\x08")
# Present in the container of any password-protected .xlsx, .xlsm or .xlsb file
ENCRYPTED_PACKAGE = "EncryptedPackage".encode("utf-16-le")
PASSWORD_MESSAGE = (
    "The file is password protected. Remove the password in Excel and upload it again."
)
UTF16_BOMS = (b"\xff\xfe", b"\xfe\xff")
# calamine raises this on some damaged files; it is not a subclass of Exception
RUST_PANIC = "PanicException"
XML_SPREADSHEET_NAMESPACE = "urn:schemas-microsoft-com:office:spreadsheet"
MARKUP_SNIFF_CHARS = 4096

# Readers to try, in order. The second one rescues files the first is too strict for.
ENGINES = {
    "xls": ("xlrd", "calamine"),
    "xlsx": ("openpyxl", "calamine"),
    "xlsb": ("calamine",),
    "ods": ("calamine",),
}
TEXT_PARSERS = {
    "html": parse_html,
    "xml": parse_spreadsheet_xml,
    "text": parse_delimited,
}


class UnreadableFileError(ValueError):
    """The file cannot be read. The message is written for the person uploading it."""


def read_workbook(content: bytes) -> pd.DataFrame:
    """Return the first sheet as text, with no header row assumed and blanks as ''."""
    if not content.strip():
        raise UnreadableFileError("The file is empty.")

    file_format = detect_format(content)
    if file_format in ENGINES:
        frame = _read_binary(content, ENGINES[file_format])
    else:
        frame = _read_text(content, file_format)

    if frame.empty:
        raise UnreadableFileError("The first sheet has no data.")
    return frame.fillna("")


def detect_format(content: bytes) -> str:
    """Return a key of ENGINES or TEXT_PARSERS."""
    if content.startswith(OLE_MAGIC) and ENCRYPTED_PACKAGE in content:
        raise UnreadableFileError(PASSWORD_MESSAGE)
    if content.startswith(OLE_MAGIC) or content.startswith(BARE_XLS_MAGICS):
        return "xls"
    if content.startswith(ZIP_MAGIC):
        return _detect_zip_format(content)

    start = decode_text(content)[:MARKUP_SNIFF_CHARS].lstrip().lower()
    if XML_SPREADSHEET_NAMESPACE in start and "<html" not in start:
        return "xml"
    if start.startswith("<"):
        return "html"
    return "text"


def decode_text(content: bytes) -> str:
    is_utf16 = content.startswith(UTF16_BOMS)
    if b"\0" in content and not is_utf16:
        raise UnreadableFileError("This is not a spreadsheet, or the file is damaged.")
    for encoding in ("utf-16",) if is_utf16 else ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return content.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise UnreadableFileError("The text in this file is damaged and cannot be read.")


def _detect_zip_format(content: bytes) -> str:
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as archive:
            parts = {name.lower(): name for name in archive.namelist()}
            office_types = _read_part(archive, parts, "[content_types].xml")
            ods_manifest = _read_part(archive, parts, "meta-inf/manifest.xml")
    except Exception as error:  # a damaged zip can fail in several ways
        raise UnreadableFileError("The file is damaged. Open it in Excel and save it again.") from error

    if b"encryption-data" in ods_manifest:
        raise UnreadableFileError(PASSWORD_MESSAGE)
    # Some exporters use unusual part names, others omit content types, so accept either sign
    if b"ms-excel.sheet.binary" in office_types or "xl/workbook.bin" in parts:
        return "xlsb"
    if b"spreadsheetml" in office_types or any(name.startswith("xl/") for name in parts):
        return "xlsx"
    if "content.xml" in parts:
        return "ods"
    raise UnreadableFileError("This is not a spreadsheet.")


def _read_part(archive: zipfile.ZipFile, parts: dict[str, str], name: str) -> bytes:
    return archive.read(parts[name]).lower() if name in parts else b""


def _read_binary(content: bytes, engines: tuple[str, ...]) -> pd.DataFrame:
    failures = []
    for engine in engines:
        try:
            return pd.read_excel(io.BytesIO(content), dtype=str, header=None, engine=engine)
        except BaseException as error:  # damaged files make these libraries raise almost any type
            if not isinstance(error, Exception) and type(error).__name__ != RUST_PANIC:
                raise
            logger.warning("%s could not read the file: %r", engine, error)
            failures.append(error)

    if any(_is_password_error(error) for error in failures):
        raise UnreadableFileError(PASSWORD_MESSAGE) from failures[-1]
    raise UnreadableFileError(
        "The file is damaged or not a spreadsheet. Open it in Excel and save it again."
    ) from failures[-1]


def _is_password_error(error: BaseException) -> bool:
    message = str(error).lower()
    return "password" in message or "encrypted" in message


def _read_text(content: bytes, file_format: str) -> pd.DataFrame:
    try:
        return TEXT_PARSERS[file_format](decode_text(content))
    except UnreadableFileError:
        raise
    except Exception as error:
        logger.warning("Could not parse the file as %s: %r", file_format, error)
        raise UnreadableFileError("The file has no table that can be read.") from error
