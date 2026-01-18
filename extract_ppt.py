"""
PPT to JSON Extractor
=====================
Extracts all content from PowerPoint files and saves as structured JSON.
Includes OCR support for extracting text from images.

Usage:
    python extract_ppt.py "path/to/your/file.pptx"

Output:
    - your_file.json (structured JSON)
    - your_file_readable.txt (human-readable text)
    - extracted_images/ folder (if images exist)
"""

import sys
import os
import json
from io import BytesIO

# Check dependencies
try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
except ImportError:
    print("ERROR: python-pptx not installed")
    print("Run: pip install python-pptx")
    sys.exit(1)

try:
    from PIL import Image
    PILLOW_OK = True
except ImportError:
    PILLOW_OK = False

try:
    import pytesseract
    PYTESSERACT_OK = True
except ImportError:
    PYTESSERACT_OK = False


# Tesseract paths for Windows
TESSERACT_PATHS = [
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    r"C:\Users\Admin\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"
]


def setup_tesseract():
    """Find and configure Tesseract."""
    if not PYTESSERACT_OK or not PILLOW_OK:
        return False

    for path in TESSERACT_PATHS:
        if os.path.exists(path):
            pytesseract.pytesseract.tesseract_cmd = path
            return True

    try:
        pytesseract.get_tesseract_version()
        return True
    except:
        return False


def ocr_image(image_blob):
    """Extract text from image using OCR."""
    try:
        image = Image.open(BytesIO(image_blob))
        if image.mode in ('RGBA', 'P'):
            image = image.convert('RGB')
        text = pytesseract.image_to_string(image, lang='eng').strip()
        return text if text else None
    except Exception as e:
        return None


def extract_ppt(ppt_path, output_dir=None):
    """
    Main extraction function.

    Args:
        ppt_path: Path to .pptx file
        output_dir: Output directory (default: same as input file)
    """
    if not os.path.exists(ppt_path):
        print(f"ERROR: File not found: {ppt_path}")
        return None

    # Setup output directory
    if output_dir is None:
        output_dir = os.path.dirname(ppt_path)
    if not output_dir:
        output_dir = "."

    base_name = os.path.splitext(os.path.basename(ppt_path))[0]

    # Check OCR availability
    ocr_enabled = setup_tesseract()
    print(f"File: {ppt_path}")
    print(f"OCR: {'Enabled' if ocr_enabled else 'Disabled (install Tesseract for image text extraction)'}")
    print("-" * 50)

    # Load presentation
    prs = Presentation(ppt_path)

    # Create images folder
    images_folder = os.path.join(output_dir, f"{base_name}_images")

    # Build document structure
    document = {
        "file_name": os.path.basename(ppt_path),
        "total_slides": len(prs.slides),
        "ocr_enabled": ocr_enabled,
        "slides": []
    }

    images_extracted = False

    for slide_num, slide in enumerate(prs.slides, 1):
        print(f"Processing slide {slide_num}/{len(prs.slides)}...")

        slide_data = {
            "slide_number": slide_num,
            "title": None,
            "content": [],
            "tables": [],
            "images": []
        }

        # Speaker notes
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                slide_data["speaker_notes"] = notes

        for shape in slide.shapes:
            # Title
            if shape.is_placeholder:
                try:
                    if shape.placeholder_format.type == 1:
                        if shape.has_text_frame:
                            slide_data["title"] = shape.text_frame.text.strip()
                            continue
                except:
                    pass

            # Text content
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = para.text.strip()
                    if text:
                        slide_data["content"].append(text)

            # Tables
            if shape.has_table:
                table = shape.table
                table_data = {
                    "headers": [],
                    "rows": []
                }
                for row_idx, row in enumerate(table.rows):
                    row_data = [cell.text.strip() for cell in row.cells]
                    if row_idx == 0:
                        table_data["headers"] = row_data
                    else:
                        table_data["rows"].append(row_data)
                slide_data["tables"].append(table_data)

            # Images
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                image_info = {"name": shape.name}

                try:
                    image = shape.image
                    image_blob = image.blob

                    # Save image
                    if not os.path.exists(images_folder):
                        os.makedirs(images_folder)

                    ext_map = {'image/png': '.png', 'image/jpeg': '.jpg',
                               'image/gif': '.gif', 'image/bmp': '.bmp'}
                    ext = ext_map.get(image.content_type, '.png')

                    # Clean filename
                    safe_name = "".join(c for c in shape.name if c.isalnum() or c in (' ', '-', '_')).strip()
                    image_filename = f"slide{slide_num}_{safe_name}{ext}"
                    image_path = os.path.join(images_folder, image_filename)

                    with open(image_path, 'wb') as f:
                        f.write(image_blob)

                    image_info["saved_as"] = image_filename
                    images_extracted = True

                    # OCR
                    if ocr_enabled:
                        ocr_text = ocr_image(image_blob)
                        if ocr_text:
                            image_info["ocr_text"] = ocr_text
                            print(f"  -> OCR: {len(ocr_text)} chars from {shape.name}")

                except Exception as e:
                    image_info["error"] = str(e)

                slide_data["images"].append(image_info)

        # Clean empty fields
        if not slide_data["content"]:
            del slide_data["content"]
        if not slide_data["tables"]:
            del slide_data["tables"]
        if not slide_data["images"]:
            del slide_data["images"]

        document["slides"].append(slide_data)

    # Save JSON
    json_path = os.path.join(output_dir, f"{base_name}.json")
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(document, f, indent=2, ensure_ascii=False)
    print(f"\n[SAVED] JSON: {json_path}")

    # Save readable text
    txt_path = os.path.join(output_dir, f"{base_name}_readable.txt")
    with open(txt_path, 'w', encoding='utf-8') as f:
        f.write(f"# {document['file_name']}\n")
        f.write(f"Total Slides: {document['total_slides']}\n")
        f.write("=" * 60 + "\n")

        for slide in document["slides"]:
            f.write(f"\n## Slide {slide['slide_number']}: {slide.get('title', 'No Title')}\n")
            f.write("-" * 40 + "\n")

            if "content" in slide:
                for text in slide["content"]:
                    f.write(f"  {text}\n")

            if "images" in slide:
                for img in slide["images"]:
                    if "ocr_text" in img:
                        f.write(f"\n  [Image: {img['name']}]\n")
                        for line in img["ocr_text"].split('\n'):
                            if line.strip():
                                f.write(f"    {line}\n")

            if "tables" in slide:
                for table in slide["tables"]:
                    f.write(f"\n  [Table]\n")
                    if table["headers"]:
                        f.write(f"    | {' | '.join(table['headers'])} |\n")
                    for row in table["rows"]:
                        f.write(f"    | {' | '.join(row)} |\n")

    print(f"[SAVED] Text: {txt_path}")

    if images_extracted:
        print(f"[SAVED] Images: {images_folder}/")

    return document


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        print("\nExample:")
        print('  python extract_ppt.py "C:\\path\\to\\presentation.pptx"')
        print("\nTo enable OCR for images, install Tesseract:")
        print("  https://github.com/UB-Mannheim/tesseract/wiki")
        sys.exit(0)

    ppt_path = sys.argv[1]

    # Optional output directory as second argument
    output_dir = sys.argv[2] if len(sys.argv) > 2 else None

    extract_ppt(ppt_path, output_dir)


if __name__ == "__main__":
    main()
