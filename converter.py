
import os
import sys
import json
import base64
import logging
import shutil
import subprocess
import tempfile
from docx import Document
from pptx import Presentation
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from io import BytesIO

def setup_logger():
    logger = logging.getLogger("converter")
    handler = logging.StreamHandler()
    formatter = logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s')
    handler.setFormatter(formatter)
    logger.addHandler(handler)
    logger.setLevel(logging.INFO)
    return logger

logger = setup_logger()

def _create_success_response(pdf_bytes, output_path, method):
    logger.info(f"Method used: {method}")
    if output_path:
        with open(output_path, "wb") as f:
            f.write(pdf_bytes)
    return {
        "status": "success",
        "pdf_bytes": base64.b64encode(pdf_bytes).decode('utf-8'),
        "message": f"File converted successfully using {method}."
    }

def convert_to_pdf(input_path, output_path=None):
    _, ext = os.path.splitext(input_path)
    ext = ext.lower()

    input_abspath = os.path.abspath(input_path)

    libreoffice = shutil.which('libreoffice')
    unoconv = shutil.which('unoconv')

    with tempfile.TemporaryDirectory() as temp_dir:
        output_filename = os.path.splitext(os.path.basename(input_path))[0] + '.pdf'
        converted_pdf_path = os.path.join(temp_dir, output_filename)

        if libreoffice:
            try:
                result = subprocess.run(
                    ['libreoffice', '--headless', '--convert-to', 'pdf', '--outdir', temp_dir, input_abspath],
                    check=True, capture_output=True, text=True
                )

                if os.path.exists(converted_pdf_path):
                    with open(converted_pdf_path, 'rb') as f:
                        pdf_bytes = f.read()
                    return _create_success_response(pdf_bytes, output_path, "LibreOffice")
                else:
                     raise FileNotFoundError("Converted PDF not found.")

            except subprocess.CalledProcessError as e:
                logger.error(f"LibreOffice conversion failed: {e.stderr}")
            except FileNotFoundError as e:
                logger.error(f"LibreOffice conversion failed: {e}")


        if unoconv:
            try:
                result = subprocess.run(
                    ['unoconv', '-f', 'pdf', '-o', converted_pdf_path, input_abspath],
                     check=True, capture_output=True, text=True
                )
                if os.path.exists(converted_pdf_path):
                    with open(converted_pdf_path, 'rb') as f:
                        pdf_bytes = f.read()
                    return _create_success_response(pdf_bytes, output_path, "unoconv")
                else:
                    raise FileNotFoundError("Converted PDF not found.")

            except subprocess.CalledProcessError as e:
                logger.error(f"unoconv conversion failed: {e.stderr}")
            except FileNotFoundError as e:
                logger.error(f"unoconv conversion failed: {e}")

    if ext in ['.doc', '.ppt']:
        return {
            "status": "error",
            "pdf_bytes": None,
            "message": f"Unsupported file type for fallback: {ext}. Conversion requires LibreOffice or unoconv, which are not available."
        }

    try:
        pdf_bytes = None
        if ext == '.docx':
            # This is a lossy conversion that only extracts unformatted text.
            document = Document(input_path)
            pdf_buffer = BytesIO()
            c = canvas.Canvas(pdf_buffer, pagesizes=letter)
            width, height = letter
            y = height - 72
            for para in document.paragraphs:
                if y < 72:
                    c.showPage()
                    y = height - 72
                c.drawString(72, y, para.text)
                y -= 14
            c.save()
            pdf_bytes = pdf_buffer.getvalue()
            return _create_success_response(pdf_bytes, output_path, "python-docx + reportlab")

        elif ext == '.pptx':
            # This is a lossy conversion that only extracts unformatted text.
            prs = Presentation(input_path)
            pdf_buffer = BytesIO()
            c = canvas.Canvas(pdf_buffer, pagesizes=letter)
            width, height = letter
            for slide in prs.slides:
                y = height - 72
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        if y < 72:
                            c.showPage()
                            y = height - 72
                        c.drawString(72, y, shape.text)
                        y -= 14
                c.showPage()
            c.save()
            pdf_bytes = pdf_buffer.getvalue()
            return _create_success_response(pdf_bytes, output_path, "python-pptx + reportlab")

        else:
            return {
                "status": "error",
                "pdf_bytes": None,
                "message": f"Unsupported file type: {ext}"
            }

    except Exception as e:
        return {
            "status": "error",
            "pdf_bytes": None,
            "message": str(e)
        }

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(json.dumps({
            "status": "error",
            "pdf_bytes": None,
            "message": "Input file path is required."
        }))
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None


    if not os.path.exists(input_file):
        print(json.dumps({
            "status": "error",
            "pdf_bytes": None,
            "message": "Input file not found."
        }))
        sys.exit(1)

    result = convert_to_pdf(input_file, output_file)
    print(json.dumps(result, indent=4))
