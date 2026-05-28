# batch_processor.py 
# It picks the files from the input folder and process single or multiple jobs based on configuration
import os
from dotenv import load_dotenv

load_dotenv()

# Force thread limits early
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")
os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("NUMEXPR_NUM_THREADS", "1")

#import os
import sys
import glob
import time
import shutil
import logging
from pathlib import Path
from dotenv import load_dotenv
from concurrent.futures import ProcessPoolExecutor, as_completed
from openpyxl import load_workbook
from roll_processor import extract_electoral_roll
from extract_first_page_summary import process_first_page
from pandas import ExcelWriter
# Added to fix the flow
from roll_processor import ElectoralRollProcessor
import traceback
#from extract_first_page_summary import extract_summary_from_first_page

# Load environment variables
#load_dotenv()

# Get environment variables
input_folder = os.getenv("INPUT_FOLDER")
output_folder = os.getenv("OUTPUT_FOLDER")
logging_folder = os.getenv("LOGGING_FOLDER")
input_processed_folder = os.getenv("INPUT_PROCESSED_FOLDER")
output_processed_folder = os.getenv("OUTPUT_PROCESSED_FOLDER")
template_excel = os.getenv("TEMPLATE_EXCEL", "voter_details_and_first_page_summary_excel_LATEST.xlsx")
constituency = os.getenv("CONSTITUENCY")
# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler("electoral_roll_processing.log"),
        logging.StreamHandler(sys.stdout)
    ]
)
logger = logging.getLogger(__name__)

def process_single_file(pdf_path, output_folder):
    """
    Process a single PDF file across multiple DPI settings from JSON and save the final Excel.
    """
    filename = os.path.splitext(os.path.basename(pdf_path))[0]  # Always defined
    filename = filename + ".xlsx"
    print("filename..",filename)
    try:
        import json
        import pandas as pd
        from roll_processor import ElectoralRollProcessor
        from io import StringIO

        start_time = time.time()

        #output_excel_path = os.path.join(output_folder, f"{filename}.xlsx")
        # unix fix#2
        # output_excel_path = os.path.join(output_folder, filename)
        # print("output_excel_path",output_excel_path)
        output_excel_path = os.path.join(output_folder, filename)
        logger.info(f"Output path: {output_excel_path}")
        
        # Ensure output folder exists
        os.makedirs(output_folder, exist_ok=True)

        # Stpe 1. Extract First Page Summary 
        logger.info(f"[1/2] Extracting first page summary for {filename}")
        #process_first_page(pdf_path, template_excel, output_excel_path,filename )
        # Adding common values into voter details constituency from env file
        part_number, ac_name, ps_no_and_name = process_first_page(
            pdf_path, template_excel, output_excel_path, filename,constituency, return_metadata=True
        )

        # Stpe 2. Extract Voter Details using DPI logic
        logger.info(f"[2/2] Extracting voter details for {filename}")
        dpi_config_path = os.path.join(os.getcwd(), "dpi_config.json")
        with open(dpi_config_path, 'r') as f:
            dpi_config = json.load(f)

        dpi_list = dpi_config.get("dpi", [300])
        sanitize_voterid = dpi_config.get("sanitize_voter_id", False)
        final_voters = []
        # Strip extension
        # unix fix#3
        # base_filename = os.path.splitext(filename)[0]  # removes ".xlsx"
        # log_path = os.path.join(logging_folder, f"PageLog_{base_filename}.txt")
        base_filename = os.path.splitext(filename)[0]  # removes ".xlsx"
        
        # Ensure logging folder exists
        os.makedirs(logging_folder, exist_ok=True)
        log_path = os.path.join(logging_folder, f"PageLog_{base_filename}.txt")

        all_logs = ""
        print("log_path before stdout....",log_path)
        original_stdout = sys.stdout
        print("log_path....",log_path)
        for dpi in dpi_list:
            log_buffer = StringIO()
            sys.stdout = log_buffer
            # add constituency in voter details also
            #processor = ElectoralRollProcessor(pdf_path, dpi=dpi, ocr_config=dpi_config)
            print("output_excel_path before calling processor",output_excel_path)
            processor = ElectoralRollProcessor(
            pdf_path, dpi=dpi, ocr_config=dpi_config,
            part_number=part_number,
            assembly_constituency=ac_name,
            polling_station_info=ps_no_and_name,
            constituency=constituency
        )
            print("output_excel_path after calling processor",output_excel_path)
            # Set output path correctly — critical for Excel saving
            processor.process(output_excel_path)
            # This will now append correctly since output_path is set inside `process()`
            #processor.backup_extraction_using_ocr()
            

            # for voter in processor.voter_data:
            #     voter["Source DPI"] = dpi
            #     print("From batch_process .. before appending final voters",final_voters)
            #     final_voters.append(voter)
            #     print("From batch_process .. after appending final voters",final_voters)

            sys.stdout = original_stdout
            logs = log_buffer.getvalue()
            all_logs += f"\n--- Logs for DPI {dpi} ---\n" + logs

        # # Append voter details to existing summary Excel
        # if final_voters:
        #     df = pd.DataFrame(final_voters)
        #     print("Writing the voter details into existing summary",df)
        #     with pd.ExcelWriter(output_excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        #         df.to_excel(writer, sheet_name="voter_details", index=False)

        # with open(log_path, "w", encoding="utf-8") as f:
        #     f.write(all_logs)
        # Modify start
        # Append voter details to existing summary Excel
        # Append voter details to existing summary Excel
        # if final_voters:
        #     df = pd.DataFrame(final_voters)
        #     print("Writing the voter details into existing summary", df)

        #     if os.path.exists(output_excel_path):
        #         book = load_workbook(output_excel_path)
        #         writer = pd.ExcelWriter(output_excel_path, engine='openpyxl', mode='a', engine_kwargs={"book": book})
        #         writer.sheets = {ws.title: ws for ws in book.worksheets}
        #         startrow = writer.sheets['voter_details'].max_row
        #     else:
        #         writer = pd.ExcelWriter(output_excel_path, engine='openpyxl')
        #         startrow = 0

        #     df.to_excel(writer, sheet_name='voter_details', index=False, header=startrow == 0, startrow=startrow)
        #     writer.close()

        # Save logs
        # unix fix#4
        # with open(log_path, "w", encoding="utf-8") as f:
        #     f.write(all_logs)
        # Save logs with proper error handling
        try:
            with open(log_path, "w", encoding="utf-8") as f:
                f.write(all_logs)
            logger.info(f"Logs saved to: {log_path}")
        except Exception as log_error:
            logger.error(f"Failed to save logs: {str(log_error)}")
        ## modified END

        # Move processed file
        #unix fix#5
        # os.makedirs(input_processed_folder, exist_ok=True)
        # shutil.move(pdf_path, os.path.join(input_processed_folder, os.path.basename(pdf_path)))
        try:
            os.makedirs(input_processed_folder, exist_ok=True)
            dest_path = os.path.join(input_processed_folder, os.path.basename(pdf_path))
            shutil.move(pdf_path, dest_path)
            logger.info(f"Moved input file to: {dest_path}")
        except Exception as move_error:
            logger.error(f"Failed to move input file: {str(move_error)}")

        end_time = time.time()
        processing_time = round(end_time - start_time, 2)

        logger.info(f"Completed: {filename} in {processing_time}s")
        return (True, filename, None, processing_time)
    #unix fix#6
    # except Exception as e:
    #     logger.error(f"[ERROR] Error processing {pdf_path}: {str(e)}")
    #     return (False, os.path.basename(pdf_path), str(e), None)
    except Exception as e:
        logger.error(f"[ERROR] Error processing {pdf_path}: {str(e)}")
        logger.error(traceback.format_exc())
        return (False, os.path.basename(pdf_path), str(e), None)

def main():
    max_workers = int(os.getenv("MAX_WORKERS", "4"))
    if not input_folder or not output_folder or not logging_folder:
        logger.error("Missing environment variables. Please check .env")
        sys.exit(1)
    #unix fix#7
    # os.makedirs(output_folder, exist_ok=True)
    # pdf_files = glob.glob(os.path.join(input_folder, "*.pdf"))
    # Create necessary directories
    os.makedirs(output_folder, exist_ok=True)
    os.makedirs(logging_folder, exist_ok=True)
    
    # Use glob with proper path joining
    pdf_pattern = os.path.join(input_folder, "*.pdf")
    pdf_files = glob.glob(pdf_pattern)

    if not pdf_files:
        logger.warning(f"No PDF files found in {input_folder}")
        sys.exit(0)

    logger.info(f"Found {len(pdf_files)} PDF files to process")
    start_time = time.time()
    results = []

    with ProcessPoolExecutor(max_workers=max_workers) as executor:
        future_to_pdf = {
            executor.submit(process_single_file, pdf_path, output_folder): pdf_path 
            for pdf_path in pdf_files
        }

        for future in as_completed(future_to_pdf):
            pdf_path = future_to_pdf[future]
            try:
                success, filename, error, elapsed_time = future.result()
                results.append((pdf_path, success, error, elapsed_time))
            #unix fix#8
            # except Exception as e:
            #     logger.error(f"Exception processing {pdf_path}: {str(e)}")
            #     results.append((pdf_path, False, str(e), None))
            except Exception as e:
                logger.error(f"Exception processing {pdf_path}: {str(e)}")
                logger.error(traceback.format_exc())
                results.append((pdf_path, False, str(e), None))

    end_time = time.time()
    logger.info(f"Completed all in {end_time - start_time:.2f} seconds")

    # Summary Excel will provide jobs details like how much time it took
    # Need to change the logic to append the records if file already exists.
    try:
        import pandas as pd
        #unix fix#9
        # summary_data = [ {
        #     "Filename": os.path.basename(p),
        #     "Status": "Success" if s else "Failed",
        #     "Error": e,
        #     "Processed Time (s)": t if t is not None else "",
        #     "Output Excel": os.path.join(output_folder, f"{os.path.splitext(os.path.basename(p))[0]}.xlsx") if s else ""
        # } for p, s, e, t in results ]
        summary_data = [{
            "Filename": os.path.basename(p),
            "Status": "Success" if s else "Failed",
            "Error": e if e else "",
            "Processed Time (s)": t if t is not None else "",
            "Output Excel": os.path.join(output_folder, f"{os.path.splitext(os.path.basename(p))[0]}.xlsx") if s else ""
        } for p, s, e, t in results]

        summary_df = pd.DataFrame(summary_data)
        summary_path = os.path.join(output_folder, "processing_summary.xlsx")
        #unix fix#10
        # summary_df.to_excel(summary_path, index=False)
        summary_df.to_excel(summary_path, index=False, engine='openpyxl')
        logger.info(f"Summary saved: {summary_path}")
    #unix fix#11
    # except Exception as e:
    #     logger.error(f"Summary report error: {str(e)}")
    except Exception as e:
        logger.error(f"Summary report error: {str(e)}")
        logger.error(traceback.format_exc())

if __name__ == "__main__":
    main()

