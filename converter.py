"""
Document to PDF Conversion Module
Uses win32com COM automation to convert Word, PowerPoint, HWP files to PDF
"""

import os
import subprocess
import re
import unicodedata

import pythoncom
import pywintypes
import win32com.client


class ConversionError(Exception):
    """Raised when a document conversion fails"""

    def __init__(self, message, original_error=None):
        self.message = message
        self.original_error = original_error
        super().__init__(self.message)


def safe_filename(filename):
    """Sanitize filename while preserving Korean characters"""
    filename = unicodedata.normalize("NFC", filename)
    filename = filename.replace("/", "_").replace("\\", "_").replace("\0", "")
    filename = re.sub(r"[^\w가-힣\s.\-]", "", filename)
    filename = re.sub(r"\s+", "_", filename)
    return filename.strip("._") or "unnamed"


def _kill_process(process_name):
    """Force kill COM app process if Quit() fails"""
    try:
        subprocess.run(
            ["taskkill", "/F", "/IM", process_name],
            capture_output=True,
            timeout=5,
        )
    except Exception:
        pass


def convert_word(input_path, output_path):
    """Word (.doc/.docx) to PDF conversion"""
    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False

        doc = word.Documents.Open(
            FileName=input_path,
            ConfirmConversions=False,
            ReadOnly=True,
        )
        doc.ExportAsFixedFormat(
            OutputFileName=output_path,
            ExportFormat=17,  # wdExportFormatPDF
            OptimizeFor=0,  # wdExportOptimizeForPrint
            CreateBookmarks=0,  # wdExportCreateNoBookmarks
        )
    except pywintypes.com_error as e:
        hr = e.args[0]
        raise ConversionError(
            f"Word COM error (0x{hr & 0xFFFFFFFF:08X}): {e.args[1]}",
            original_error=e,
        )
    finally:
        try:
            if doc:
                doc.Close(SaveChanges=0)
        except Exception:
            pass
        try:
            if word:
                word.Quit()
        except Exception:
            _kill_process("WINWORD.EXE")
        pythoncom.CoUninitialize()


def convert_ppt(input_path, output_path):
    """PowerPoint (.ppt/.pptx) to PDF conversion"""
    pythoncom.CoInitialize()
    ppt_app = None
    presentation = None
    try:
        ppt_app = win32com.client.Dispatch("PowerPoint.Application")

        presentation = ppt_app.Presentations.Open(
            FileName=input_path,
            ReadOnly=True,
            WithWindow=False,
        )
        presentation.ExportAsFixedFormat(
            Path=output_path,
            FixedFormatType=2,  # ppFixedFormatTypePDF
            Intent=2,  # ppFixedFormatIntentPrint
            FrameSlides=False,
            PrintRange=None,
        )
    except pywintypes.com_error as e:
        hr = e.args[0]
        raise ConversionError(
            f"PowerPoint COM error (0x{hr & 0xFFFFFFFF:08X}): {e.args[1]}",
            original_error=e,
        )
    finally:
        try:
            if presentation:
                presentation.Close()
        except Exception:
            pass
        try:
            if ppt_app:
                ppt_app.Quit()
        except Exception:
            _kill_process("POWERPNT.EXE")
        pythoncom.CoUninitialize()


def convert_excel(input_path, output_path):
    """Excel (.xls/.xlsx) to PDF conversion"""
    pythoncom.CoInitialize()
    excel = None
    workbook = None
    try:
        # Use isolated Excel instance for automation stability.
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        workbook = excel.Workbooks.Open(
            Filename=input_path,
            ReadOnly=True,
        )
        if workbook is None:
            raise ConversionError("Excel failed to open workbook (COM returned None).")
        workbook.ExportAsFixedFormat(
            Type=0,  # xlTypePDF
            Filename=output_path,
            Quality=0,  # xlQualityStandard
        )
    except pywintypes.com_error as e:
        hr = e.args[0]
        raise ConversionError(
            f"Excel COM error (0x{hr & 0xFFFFFFFF:08X}): {e.args[1]}",
            original_error=e,
        )
    finally:
        try:
            if workbook:
                workbook.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel:
                excel.Quit()
        except Exception:
            _kill_process("EXCEL.EXE")
        pythoncom.CoUninitialize()


def convert_hwp(input_path, output_path):
    """HWP (.hwp) to PDF conversion"""
    pythoncom.CoInitialize()
    hwp = None
    register_ok = False
    try:
        hwp = win32com.client.Dispatch("HWPFrame.HwpObject")

        try:
            hwp.XHwpWindows.Item(0).Visible = False
        except Exception:
            pass

        # Suppress security dialog (requires registry setup, skip if unavailable)
        try:
            register_ok = bool(hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule"))
        except Exception:
            pass

        # HWP Open expects three args: path, format, option.
        # Use auto format detection and force open option for better compatibility.
        hwp.Open(input_path, "", "forceopen:true")

        # SaveAs requires 3 parameters: path, format, arg
        hwp.SaveAs(output_path, "PDF", "")
    except pywintypes.com_error as e:
        hr = e.args[0]
        details = []
        if not register_ok:
            details.append("RegisterModule(FilePathCheckerModule)=False")
        detail_suffix = f" ({', '.join(details)})" if details else ""
        raise ConversionError(
            f"HWP COM error (0x{hr & 0xFFFFFFFF:08X}): {e.args[1]}{detail_suffix}",
            original_error=e,
        )
    finally:
        try:
            if hwp:
                hwp.Clear(option=1)
                hwp.Quit()
        except Exception:
            _kill_process("Hwp.exe")
        pythoncom.CoUninitialize()


EXTENSION_MAP = {
    ".doc": convert_word,
    ".docx": convert_word,
    ".ppt": convert_ppt,
    ".pptx": convert_ppt,
    ".hwp": convert_hwp,
}

ALLOWED_EXTENSIONS = set(EXTENSION_MAP.keys())


def convert_to_pdf(input_path, output_path):
    """Route to the appropriate converter based on file extension"""
    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)

    ext = os.path.splitext(input_path)[1].lower()
    converter_func = EXTENSION_MAP.get(ext)

    if not converter_func:
        raise ConversionError(f"Unsupported file format: {ext}")

    converter_func(input_path, output_path)

    if not os.path.exists(output_path):
        raise ConversionError("PDF conversion failed. Output file was not created.")


def encrypt_pdf(pdf_path, password):
    """Encrypt a PDF file with a password"""
    from pypdf import PdfReader, PdfWriter
    from pypdf.errors import DependencyError

    reader = PdfReader(pdf_path)
    pages = list(reader.pages)

    def build_writer():
        writer = PdfWriter()
        for page in pages:
            writer.add_page(page)
        return writer

    writer = build_writer()

    try:
        writer.encrypt(user_password=password, algorithm="AES-256")
    except DependencyError:
        # Fallback when cryptography is unavailable.
        writer = build_writer()
        writer.encrypt(user_password=password, algorithm="RC4-128")

    with open(pdf_path, "wb") as f:
        writer.write(f)
