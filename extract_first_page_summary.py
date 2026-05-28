# Extracts the first page of the voter details file
# Saves single records for each PDF file in overview worksheet
import cv2
import easyocr
import pandas as pd
from openpyxl import load_workbook
from PyPDF2 import PdfReader
from pdf2image import convert_from_path
import re
import os
import glob
import numpy as np

from dotenv import load_dotenv

# Load environment variables
load_dotenv()
template_excel = os.getenv("TEMPLATE_EXCEL", "voter_details_and_first_page_summary.xlsx")
  
reader = easyocr.Reader(['en'], gpu=False)

def extract_text_from_image(image):
    results = reader.readtext(image, detail=0)
    return results

def extract_fields_from_easyocr_text(text_lines, pdf_path,file_name="",constituency="", full_image=None):
    full_text = " ".join(text_lines)  # Convert list to string
    #print("text extracted...",full_text)
    print("filename in extract_fields_from_easyocr_text..",file_name)
    fields = {}

    def extract(pattern, fallback=""):
        match = re.search(pattern, full_text, re.IGNORECASE)
        return match.group(1).strip() if match else fallback
    print("File Name before assigning..")
    fields["File Name"] = file_name
    print("File Name assigned..")
    fields["Assembly Constituency"] = extract(r'Assembly Constituency\s*\d+\s+(.*?)\s+\(GEN\)', fallback="")
    fields["Parliamentary Constituency"] = extract(r'Constituency\(ies\).*?:\s*\d+\s+(.*?)\s+\(GEN\)', fallback="")
    fields["Part Number"] = extract(r'Part Number\s+(\d+)', fallback="")
    fields["Year of Revision"] = extract(r'Year of Revision\s*:?\s*(\d{4})')
    fields["Qualifying Date"] = extract(r'Qualifying Date\s*:?\s*(\d{2}-\d{2}-\d{4})')
    fields["Type of Revision"] = extract(r'Type of revision\s*:?\s*(.*?)\s+Date of')
    fields["Date of Publication"] = extract(r'Date of Publication\s*:?\s*(\d{2}-\d{2}-\d{4})')
    print("most of the field population is done..")
    # ----------- Extract Section Names from Cropped Region ----------- #
    # Read full image from pdf path
    #full_image = cv2.imread("image")
    #full_image = full_image
    if full_image is None:
        raise ValueError(f"Failed to read image from {pdf_path}")

    # Get dimensions
    h, w = full_image.shape[:2]

    # Define crop for Section Names box
    x1, y1 = int(0.02 * w), int(0.30 * h)
    x2, y2 = int(0.42 * w), int(0.45 * h)
    cropped_section_box = full_image[y1:y2, x1:x2]

    # Save for debug
    #cv2.imwrite("cropped_section_box_debug.png", cropped_section_box)

    # OCR on cropped section area
    reader = easyocr.Reader(['en'], gpu=False)
    section_text_lines = reader.readtext(cropped_section_box, detail=0)
    print("section_text_lines...",section_text_lines)

    # Clean and extract section names
    section_names = []
    combined_lines = []

    # Merge broken lines intelligently
    i = 0
    while i < len(section_text_lines):
        line = section_text_lines[i].strip()

        # Skip header lines
        if any(kw in line.lower() for kw in ["details of part", "no. and name of sections"]):
            i += 1
            continue

        # Merge next line if current line ends with a comma or looks incomplete
        if i + 1 < len(section_text_lines):
            next_line = section_text_lines[i + 1].strip()
            if re.match(r'^\d{1,2}$', next_line) or re.match(r'[-–]\s*\d{1,2}$', next_line):
                line = line + " " + next_line
                i += 1  # Skip next line
        combined_lines.append(line)
        i += 1

    # Now extract proper section names
    for line in combined_lines:
        match = re.match(r'\d+\s*[-–]?\s*(.+)', line)
        if match:
            cleaned = match.group(1).strip(" :-")
            section_names.append(cleaned)

    fields["Section Names"] = ', '.join(section_names)
    print("Extracted Section Names:", fields["Section Names"])

    fields["Main Town or Village"] = extract(r'Main Town or Village\s*[:\-]?\s*(.*?)(Post Office|$)')
    fields["Post Office"] = extract(r'Post Office\s*[:\-]?\s*(.*?)(Police Station|$)')
    fields["Police Station"] = extract(r'Police Station\s*[:\-]?\s*(.*?)(Tehsil|$)')
    fields["Tehsil"] = extract(r'Tehsil\s*[:\-]?\s*(.*?)(Subdivision|$)')
    fields["Subdivision"] = extract(r'Subdivision\s*[:\-]?\s*(.*?)(District|$)')
    fields["District"] = extract(r'District\s*[:\-]?\s*(.*?)(Pin code|$)')
    fields["Pincode"] = extract(r'Pin code\s*[:\-]?\s*(\d{6})')

    # Match the whole address line first Polling Station Address
    # -------------------------------
    # Polling Station  and Address
    # -------------------------------
    # Extract polling station address cleanly, skipping unwanted text
    # Custom Polling Station Crop Area Extraction (only left square)
    # -------------------------------

    print("\n Cropping left square for Polling Station Details...")

    # Load full image
    
    #full_image = cv2.imread("image")
    if full_image is None:
        raise ValueError("Failed to read image from image")

    h, w, _ = full_image.shape

    # Crop box
    x1, y1, x2, y2 = int(0.01 * w), int(0.50 * h), int(0.45 * w), int(0.74 * h)
    cropped_polling_box = full_image[y1:y2, x1:x2]

    # Debug image filename
    pdf_filename = os.path.splitext(os.path.basename(pdf_path))[0]
    debug_path = f"debug_polling_box_{pdf_filename}.png"
    #cv2.imwrite(debug_path, cropped_polling_box)

    # OCR the cropped box
    polling_text_lines = extract_text_from_image(cropped_polling_box)
    print("Cropped Polling Box Text:", polling_text_lines)

    polling_name = ""
    polling_address = ""

    try:
        # Extract polling station name (e.g., 116 - MOCHAMPETA)
        for i in range(len(polling_text_lines)):
            line = polling_text_lines[i].strip()
            if re.fullmatch(r'\d{1,4}', line):  # e.g., '116'
                if i + 1 < len(polling_text_lines):
                    name_line = polling_text_lines[i + 1].strip()
                    polling_name = f"{line} - {name_line}"
                break

        # Extract polling address robustly
        if "Address of Polling Station :" in polling_text_lines:
            addr_idx = polling_text_lines.index("Address of Polling Station :") + 1
            while addr_idx < len(polling_text_lines):
                line = polling_text_lines[addr_idx].strip()

                # End if new section header starts
                if re.match(r'\s*\d+\.\s*NUMBER OF ELECTORS', line, re.IGNORECASE):
                    break
                if any(x in line for x in ["Type of Polling Station", "Number of Auxiliary"]):
                    break

                # Accept all non-empty lines, even short ones like "Kadapa"
                if line:
                    polling_address += line + " "
                addr_idx += 1

    except Exception as e:
        print("Polling station parsing error:", e)

    # Strip and save
    fields["Polling Station No and Name"] = polling_name.strip()
    fields["Polling Station Address"] = polling_address.strip()

    print("Polling Station:", fields["Polling Station No and Name"])
    print("Address:", fields["Polling Station Address"])

    # End of polling station and Address fix
    
    # Electors count
    # Pattern to match: Starting, Ending, Male, Female, Third Gender, Total
    # First, find the line that contains all the relevant elector counts
    elector_line = re.search(r'(?i)Serial No.*?Total\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)', full_text)
    print("elector_line...",elector_line)
    if elector_line:
        # Values appear after "Total"
        fields["Number of Electors - Serial Range - End"] = elector_line.group(1)
        fields["Number of Electors - Net Electors - Male"] = elector_line.group(2)
        fields["Number of Electors - Net Electors - Female"] = elector_line.group(3)
        fields["Total Electors"] = elector_line.group(4)

        # Assumptions based on the dump and table layout
        fields["Number of Electors - Serial Range - Start"] = "1"  # always starts at 1
        # Estimate third gender count by subtracting M+F from total
        male = int(fields["Number of Electors - Net Electors - Male"])
        print("male...",male)
        female = int(fields["Number of Electors - Net Electors - Female"])
        print("female...",female)
        total = int(fields["Total Electors"])
        print("total...",total)
        fields["Number of Electors - Net Electors - Third Gender"] = str(total - male - female)
    else:
        # fallback values
        fields["Number of Electors - Serial Range - Start"] = ""
        fields["Number of Electors - Serial Range - End"] = ""
        fields["Number of Electors - Net Electors - Male"] = ""
        fields["Number of Electors - Net Electors - Female"] = ""
        fields["Number of Electors - Net Electors - Third Gender"] = ""
        fields["Total Electors"] = ""

    # Total Pages remains unchanged – it works well
    fields["Total Pages"] = extract(r'Total Pages\s+(\d+)', fallback="")
    fields["constituency"] = constituency


    print("\n Extracted Fields:")
    for k, v in fields.items():
        print(f"    {k}: {v}")
    #print("fields dump...",fields)
    return fields

def export_to_excel(template_excel_path, output_excel_path, data):
    from openpyxl import load_workbook
    print("output_excel_path...",output_excel_path)
    wb = load_workbook(template_excel_path)
    ws = wb["overview"]

    cell_map = {
        "File Name": "A2",
        "Part Number": "B2",
        "Assembly Constituency": "C2",
        "Parliamentary Constituency": "D2",
        "Year of Revision": "E2",
        "Qualifying Date": "F2",
        "Type of Revision": "G2",
        "Date of Publication": "H2",
        "Section Names": "I2",
        "Main Town or Village": "J2",
        "Post Office": "K2",
        "Police Station": "L2",
        "Tehsil": "M2",
        "Subdivision": "N2",
        "District": "O2",
        "Pincode": "P2",
        "Polling Station No and Name": "Q2",
        "Polling Station Address": "R2",
        "Number of Electors - Serial Range - Start": "U2",
        "Number of Electors - Serial Range - End": "V2",
        "Number of Electors - Net Electors - Male": "W2",
        "Number of Electors - Net Electors - Female": "X2",
        "Number of Electors - Net Electors - Third Gender": "Y2",
        "Total Electors": "Z2",
        "Total Pages": "AA2",
        "constituency": "AB2"
        
    }

    print("\n Writing to Excel...")
    for field, cell in cell_map.items():
        value = data.get(field, "")
        #print(f"   → {cell}: {value}")
        ws[cell] = value

    wb.save(output_excel_path)
    print(f"\n Saved to: {output_excel_path}")
    #def process_first_page(pdf_path, template_excel, output_excel, filename=None):
def process_first_page(pdf_path, template_excel, output_excel,filename=None,constituency=None, save_debug_image=False,return_metadata=True):

    save_debug_image = os.getenv("SAVE_DEBUG_IMAGE", "False").lower() == "true"
    print("Converting first page of PDF to image...")

    images = convert_from_path(pdf_path, first_page=1, last_page=1, dpi=300)
    # Convert PDF page to image (in-memory)
    image = np.array(images[0])
    #image_path = "temp_first_page.png"
    #images[0].save(image_path, "PNG")
    if save_debug_image:
        debug_image_path = f"debug_first_page_{os.path.splitext(os.path.basename(pdf_path))[0]}.png"
        cv2.imwrite(debug_image_path, cv2.cvtColor(image, cv2.COLOR_RGB2BGR))
        print(f"Debug first page image saved to: {debug_image_path}")

    print("Running OCR... and saving the first page image..")
    print("filename passed...",filename)
    #cv2.imwrite("firstpage_output_debug_page.png", image_path)  # 'image' is a NumPy array (e.g. from cv2 or pdf2image)
    #image = cv2.imread(image_path)
    text_lines = extract_text_from_image(image)
    print("pdf_path.....",pdf_path)
    #data = extract_fields_from_easyocr_text(text_lines,pdf_path)
    data = extract_fields_from_easyocr_text(text_lines,pdf_path,filename,constituency,full_image=image)
    print("Writing to Excel Before export_to_excel...")
    export_to_excel(template_excel, output_excel, data)
    print("export_to_excel success...")
    if return_metadata:
        part_number = data.get("Part Number")
        ac_name = data.get("Assembly Constituency")
        polling_station_name = data.get("Polling Station No and Name")
        print("Returning acname, part number and polling station name")
        return part_number, ac_name, polling_station_name
    if save_debug_image:
        os.remove(debug_image_path)

# === RUN LOCALLY ===
if __name__ == "__main__":
    input_folder = os.getenv("INPUT_FOLDER", "input_folder")  # fallback to 'input_folder' if env var not set
    template_excel = "voter_details_and_first_page_summary_excel_LATEST.xlsx"

    if not os.path.exists(input_folder):
        print(f"Input folder '{input_folder}' not found.")
    else:
        pdf_files = glob.glob(os.path.join(input_folder, "*.pdf"))
        if not pdf_files:
            print(f"No PDF files found in '{input_folder}'.")
        else:
            print(f"Found {len(pdf_files)} PDF files. Processing...")

        for pdf_path in pdf_files:
            try:
                filename = os.path.basename(pdf_path)
                #output_excel = os.path.splitext(filename)[0] + ".xlsx"
                output_excel = os.path.splitext(filename)[0]
                print(f"Processing: {filename} → {output_excel}")
                process_first_page(pdf_path, template_excel, output_excel)
            except Exception as e:
                print(f" Error processing {pdf_path}: {e}")