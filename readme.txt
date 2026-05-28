Steps to setup voterid project
install tesseract and set the path in .env file.
TESSERACT_PATH=C:\Program Files\Tesseract-OCR\tesseract.exe

1. create project folder sample: C:\project\voterid
2.create virtual env by python -m venv venv
activate your virtual env by the following command
cd <venv>\scripts\activate
3. copy the code in to this new folder: C:\project\voterid
4. pip install -r requirements.txt
5. create input, output etc as per .env configuration
6. copy the voter id PDFs in to input folder
7. keep 1 file in this input folder
8. go to project folder and run the command
python.exe .\batch_processor.py
9. Rename the processing_summary in output folder
10. rerun the process for 2, 3 and 4 files by copying into input folder.

share all the processing_summary files.

Note: If any package is missing, install and set the path if required.

