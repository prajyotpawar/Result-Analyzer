NEET Analyzer

NEET Analyzer is a Python-based desktop application developed using Tkinter that helps analyze NEET examination results. It extracts student information from HTML result files or Excel spreadsheets, organizes students according to their categories, ranks students based on marks, and generates structured Excel reports.

The application also provides a certificate generation feature that allows users to automatically add student information to certificate images by selecting text positions.

🚀 Features

* HTML Result Extraction: Extracts student details from NEET result HTML files.
* Excel File Analysis: Supports direct analysis of existing Excel result files.
* Automatic Excel Generation: Converts extracted HTML data into structured Excel spreadsheets.
* Category-wise Classification: Separates students based on their reservation categories.
* Ranking System: Sorts students according to their total marks.
* Performance Statistics: Displays:
    * Total number of students.
    * Number of categories.
    * Highest marks.
    * Lowest marks.
* Certificate Generation: Automatically generates certificates by placing student details on a selected certificate template.
* Interactive GUI: Provides a simple graphical interface for selecting input files and output directories.

🛠️ Technologies Used

Technology	Purpose
Python	Core programming language
Tkinter	Graphical User Interface
OpenPyXL	Excel file creation and manipulation
OpenCV	Image processing and text placement
Pillow (PIL)	Image loading and display
OS Module	File and directory management

📂 Project Structure

NEET-Analyzer/
│
├── App.py
├── img/
│   └── rsmlogo.png
│
├── NEET.xlsx
├── README.md
│
└── Generated Files/
    ├── Category_students.xlsx
    ├── NEET.xlsx
    └── Certificates/

Note: The generated Excel files and certificates are created when the application is executed.

⚙️ Installation and Setup

1. Clone the Repository

git clone https://github.com/your-username/NEET-Analyzer.git

2. Navigate to the Project Directory

cd NEET-Analyzer

3. Install Required Libraries

pip install pillow openpyxl opencv-python

Note: Tkinter is generally included with standard Python installations. On some Linux distributions, it may need to be installed separately.

4. Run the Application

python App.py

📖 How to Use

1. HTML Result Extraction

1. Open the NEET Analyzer application.
2. Navigate to the HTML Loader section.
3. Select the folder containing NEET result HTML files.
4. Select an output directory (optional).
5. Click the Load button.
6. The application extracts student information and generates an Excel file.

2. Excel File Analysis

1. Navigate to the Excel File Loader section.
2. Select an existing NEET result Excel file.
3. Select an output directory (optional).
4. Click the Analyze button.
5. View student information, category-wise classification, and performance statistics.

3. Certificate Generation

1. Click the Open Certificate button.
2. Select a certificate template image.
3. Double-click on the positions where student information should appear.
4. Select the corresponding student field.
5. Choose an output directory.
6. Click Create Certificate.
7. The application generates individual certificate images for the available student records.

📊 Generated Outputs

The application generates the following files:

File	Description
NEET.xlsx	Consolidated student result data
*_students.xlsx	Category-wise student records
0.png, 1.png, etc.	Generated student certificate images

🎯 Project Objective

The main objective of NEET Analyzer is to simplify the process of managing and analyzing NEET examination results. Instead of manually organizing student records, calculating rankings, and preparing certificates, the application automates these tasks through a user-friendly desktop interface.

🔮 Future Improvements

* Add interactive graphs and data visualizations.
* Support multiple examination result formats.
* Improve HTML data extraction using modern parsing techniques.
* Add PDF certificate generation.
* Implement advanced student performance analytics.
* Improve the user interface and application responsiveness.
* Add search and filtering functionality for student records.

👨‍💻 Author

Prajyot Pawar

Computer Science Engineering Student

GitHub: Add Your GitHub Profile

LinkedIn: https://linkedin.com/in/prajyot-pawar-401599353

📄 License

This project is open-source and available for educational and personal use.
