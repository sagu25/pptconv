================================================================================
                        PPT TO JSON EXTRACTOR - USER GUIDE
================================================================================

WHAT IT DOES:
- Extracts all text, tables, and images from PowerPoint files
- Saves as structured JSON and readable text file
- Optionally extracts text from images using OCR

--------------------------------------------------------------------------------
                              HOW TO USE
--------------------------------------------------------------------------------

STEP 1: Copy your .pptx file into this folder (PPT_Extractor)

STEP 2: Open Command Prompt in this folder
        - Open this folder in File Explorer
        - Click on address bar, type "cmd" and press Enter
        OR
        - Hold Shift + Right-click in folder -> "Open command window here"

STEP 3: Run the command:

        python extract_ppt.py "your_file.pptx"

        Example:
        python extract_ppt.py "Company_Policy.pptx"

STEP 4: Find your output files in this same folder:
        - your_file.json          (structured data)
        - your_file_readable.txt  (easy to read)
        - your_file_images/       (extracted images)

--------------------------------------------------------------------------------
                              EXAMPLES
--------------------------------------------------------------------------------

Example 1: Basic extraction
    python extract_ppt.py "presentation.pptx"

Example 2: File with spaces in name
    python extract_ppt.py "My Company Report.pptx"

Example 3: Save output to different folder
    python extract_ppt.py "presentation.pptx" "C:\Users\Admin\Documents"

--------------------------------------------------------------------------------
                         ENABLE OCR (OPTIONAL)
--------------------------------------------------------------------------------

To extract text from IMAGES in the PPT:

1. Download Tesseract OCR:
   https://github.com/UB-Mannheim/tesseract/wiki

2. Run the installer
   - Choose "Add to PATH" during installation

3. Restart Command Prompt

4. Run the script again - OCR will work automatically

--------------------------------------------------------------------------------
                           REQUIREMENTS
--------------------------------------------------------------------------------

Python packages (install once):
    pip install python-pptx pillow pytesseract

--------------------------------------------------------------------------------
                            QUICK START
--------------------------------------------------------------------------------

1. Copy your PPT file here
2. Open cmd in this folder
3. Run: python extract_ppt.py "your_file.pptx"
4. Done! Check the output files

================================================================================
