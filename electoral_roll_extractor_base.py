# With dynamic config loading
import re
import pandas as pd
import numpy as np
import pytesseract
import shutil
from PIL import Image
import pdf2image
import cv2
import fitz  # PyMuPDF
import warnings
from pdf2image import convert_from_path
from openpyxl import load_workbook

from voterid_utilities import extract_serial_number_from_roi
from voterid_utilities import normalize_relationship
from voterid_utilities import extract_field_easyocr

warnings.filterwarnings('ignore')
import pandas as pd
import os
#from electoral_roll_extractor import ElectoralRollProcessor as BaseProcessor
from xlsxwriter.utility import xl_rowcol_to_cell

class ElectoralRollProcessorBase:

    def __init__(self, pdf_path, dpi=300):
        self.pdf_path = pdf_path
        self.voter_data = []
        self.dpi = dpi
        self.doc_images = self.load_pdf_images()

    def load_pdf_images(self):
        from pdf2image import convert_from_path
        #return convert_from_path(self.pdf_path, dpi=325)
        return convert_from_path(self.pdf_path, dpi=self.dpi)

    def process(self, output_path='electoral_roll_data.xlsx'):
        """
        Run the full OCR extraction and save to Excel.
        """
        self.backup_extraction_using_ocr()
        return self.save_to_excel(output_path)
    
    def save_to_excel(self, output_path):
        """
        Save the extracted data to an Excel file with highlighted unverified Voter IDs.
        """
        writer = pd.ExcelWriter(output_path, engine='xlsxwriter')
        voter_columns = [
            'constituency','AC Name','Part Number','Polling Station'
            'Serial Number',
            'Voter ID', 'Name', 'Relationship', 'Relative Name',
            'House Number', 'Age', 'Gender',
            'File Name', 'Source DPI'
        ]

        df = pd.DataFrame(self.voter_data)
        for col in voter_columns:
            if col not in df.columns:
                df[col] = None
        df = df[voter_columns]
        df.to_excel(writer, sheet_name='Voter Details', index=False)

        # Apply highlighting for unverified Voter IDs
        workbook = writer.book
        worksheet = writer.sheets['Voter Details']
        red_format = workbook.add_format({'bg_color': '#FFC7CE'})

        for row_idx, value in enumerate(df['Voter ID']):
            if value and value.startswith("UNVERIFIED"):
                cell_range = f"A{row_idx+2}:G{row_idx+2}"
                worksheet.set_row(row_idx+1, None, red_format)

        writer.close()
        return output_path
    # testing purpose add start page 27 , it processes from 28 onwards
    def backup_extraction_using_ocr(self, start_page=2):
        from pytesseract import image_to_string
        import pytesseract, cv2, numpy as np
        from PIL import Image

        tesseract_path = shutil.which("tesseract")
        if tesseract_path:
            pytesseract.pytesseract.tesseract_cmd = tesseract_path

        for page_num in range(start_page, len(self.doc_images) - 1):
            page_img = self.doc_images[page_num]
            page_cv = cv2.cvtColor(np.array(page_img), cv2.COLOR_RGB2BGR)
            gray = cv2.cvtColor(page_cv, cv2.COLOR_BGR2GRAY)
            _, thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
            contours, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

            voter_boxes = []
            for cnt in contours:
                x, y, w, h = cv2.boundingRect(cnt)
                #if w > 150 and h > 150:
                if 150 < w < 600 and 150 < h < 500:
                    voter_boxes.append((x, y, w, h))

            voter_boxes = sorted(voter_boxes, key=lambda b: (b[1], b[0]))
            print(f"Detected {len(voter_boxes)} boxes on Page {page_num + 1}")

            for i, (x, y, w, h) in enumerate(voter_boxes):
                roi = page_cv[y:y+h, x:x+w]
                roi = cv2.resize(roi, None, fx=2, fy=2)
                gray_roi = cv2.cvtColor(roi, cv2.COLOR_BGR2GRAY)
                _, thresh_roi = cv2.threshold(gray_roi, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
                ocr_text = image_to_string(Image.fromarray(thresh_roi), lang='eng', config='--psm 6').strip()

                # Global cleanup extra cleanup
                #ocr_text = re.sub(r'\b(?:Photo|Available|Phot|Availa)\b', '', ocr_text, flags=re.IGNORECASE).strip()
                ocr_text = re.sub(r'\b(?:Photo|Available|Phot|Availa|Photograph)\b', '', ocr_text, flags=re.IGNORECASE).strip()
                ocr_text = re.sub(r'[^A-Za-z0-9\s:\-.,/#]', '', ocr_text)  # remove noise chars
                ocr_text = re.sub(r'\s+', ' ', ocr_text)  # normalize spaces
                # BEGINING Extract Serial Number from top-left mini-box
                # Adjusted serial ROI inside the voter box (slightly deeper cut)
                # Calculate bounding box for serial number using relative proportions
                # Corrected Serial ROI box - tighter Y and X bounds, closer to serial box
                # Serial ROI bounding
                serial_roi_x1 = x + 10
                serial_roi_x2 = x + 275
                serial_roi_y1 = y + 10
                serial_roi_y2 = y + 80

                serial_roi = page_cv[serial_roi_y1:serial_roi_y2, serial_roi_x1:serial_roi_x2]
                serial_gray = cv2.cvtColor(serial_roi, cv2.COLOR_BGR2GRAY)

                # Run multi-approach serial number extraction
                serial_number = extract_serial_number_from_roi(serial_gray)
                if not serial_number:
                    serial_number = f"SN_P{page_num+1}_{i+1}"

                # Save for debug
                #cv2.imwrite(f"debug_serial_p{page_num+1}_b{i+1}.png", serial_gray)
                print(f"Extracted Serial Number: {serial_number}")

                # Log for review
                print(f"Serial OCR Text for Box {i + 1} on Page {page_num + 1}:\n---\n{serial_number}\n---")
                print(f"Extracted Serial Number: {serial_number}")
                # END Extract Serial Number from top-left mini-box
                # Addition Serial Number and File Name
                voter = {
                    'Serial Number': serial_number,
                    'Voter ID': None, 'Name': None, 'Relationship': None, 'Relative Name': None,
                    'House Number': None, 'Age': None, 'Gender': None,
                    'File Name': os.path.basename(self.pdf_path),
                    'Source DPI': str(self.dpi)
                }
                # Adding correctly?
                #voter['serial_number'] = serial_number
                
                
                # Voter ID
                # match = re.search(r'\b([A-Z]{3}\d{7})\b', ocr_text)
                # if match:
                #     voter['Voter ID'] = match.group(1)
                # else:
                #     voter['Voter ID'] = f"UNVERIFIED_P{page_num+1}_{i+1}"

                # Try main OCR block first
                match = re.search(r'\b([A-Z]{3}\d{7})\b', ocr_text)
                if match:
                    voter['Voter ID'] = match.group(1)
                else:
                    #  Try extracting voter ID separately from top-right region
                    voter_id_roi = page_cv[y:y+50, x+w-180:x+w]  # Adjust if needed
                    voter_id_roi = cv2.resize(voter_id_roi, None, fx=2, fy=2)
                    voter_id_text = image_to_string(
                        Image.fromarray(voter_id_roi),
                        lang='eng',
                        config=f'--psm {self.ocr_config.get("psm", 6)}'
                    )
                    match_fallback = re.search(r'\b([A-Z]{3}\d{7})\b', voter_id_text)
                    if match_fallback:
                        voter['Voter ID'] = match_fallback.group(1)
                    else:
                        voter['Voter ID'] = f"UNVERIFIED_P{page_num+1}_{i+1}"

                # Name
                name_match = re.search(r'Name\s*:\s*(.*)', ocr_text)
                if name_match:
                    voter['Name'] = name_match.group(1).strip()

                # Father/Husband/Mother
                relation_match = re.search(r'(Father|Husband|Mother).*?:\s*(.*)', ocr_text, re.IGNORECASE)
                if relation_match:
                    voter['Relationship'] = relation_match.group(1).capitalize()
                    voter['Relative Name'] = relation_match.group(2).strip()

                # House Number
                house_match = re.search(r'(House\s*(No\.?|Number)?[:\-]?\s*)(.*)', ocr_text, re.IGNORECASE)
                if house_match:
                    house = house_match.group(3).strip()
                    house = re.split(r'\b(?:Age|Gender)\b', house)[0].strip()
                    house = re.sub(r'[^\w\s\-#/,]', '', house)
                    voter['House Number'] = house
                

                # Age
                age_match = re.search(r'Age\s*[:\-]?\s*(\d{2})', ocr_text)
                if age_match:
                    voter['Age'] = age_match.group(1)

                # Gender
                gender_match = re.search(r'Gender\s*:\s*(\w+)', ocr_text)
                if gender_match:
                    gender = gender_match.group(1).lower()
                    if 'male' in gender or gender.startswith('m'):
                        voter['Gender'] = 'Male'
                    elif 'female' in gender or gender.startswith('f'):
                        voter['Gender'] = 'Female'
                else:
                    # fallback
                    if re.search(r'\bMale\b', ocr_text, re.IGNORECASE):
                        voter['Gender'] = 'Male'
                    elif re.search(r'\bFemale\b', ocr_text, re.IGNORECASE):
                        voter['Gender'] = 'Female'

            self.voter_data.append(voter)

            print(f"Page {page_num+1}: {len(voter_boxes)} records added.")
