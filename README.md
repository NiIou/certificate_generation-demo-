# Certificate Generator

A Python script for the automated mass generation of personalized PDF certificates based on a participant list from an Excel spreadsheet. The script overlays text using custom fonts, generates a unique registration cipher, and saves the output in high-quality PDF format.

## 🚀 Features
* Reads participant names (Full Name) directly from an `.xlsx` file.
* Automatically centers the text and positions the cipher.
* Generates a unique cipher (e.g., `78052026IT001`) for each participant.
* **Automatic database update:** Writes the generated cipher and the creation date back into the Excel spreadsheet next to each name.
* Exports the finished certificates to `.pdf` format (print-ready).
* Ignores empty rows and accidental whitespace in the source table.

## 🛠 Tech Stack
* **Python 3**
* **Pillow** — for image processing, font rendering, and PDF exporting.
* **openpyxl** — for reading and writing data in Excel spreadsheets.

## 📦 Installation

1. Clone the repository:
   ```bash
   git clone [https://github.com/NiIou/certificate_generation-demo-.git](https://github.com/NiIou/certificate_generation-demo-.git)
Navigate to the project directory:

Bash
cd certificate_generation-demo-

3. Install the required dependencies:
   ```bash
   pip install -r requirements.txt
   
⚙️ Usage
Prepare your certificate template and name it Сертифікат IV Всеукраїнська.jpg (or update the filename in the code).

Ensure the required fonts (cmunti.ttf and Montserrat-Regular.ttf) are located in the script's root directory.

Open the Учасники.xlsx file and populate the list of names in the second column (starting from row 2).

Important: Close the Excel file before running the script!

Run the script:

Bash
python main.py

6. The generated PDF files will appear in the automatically created `Готові_Сертифікати` folder, and the Excel file will be updated with the new data.

## 📂 Project Structure
* `main.py` — The main generator script.
* `Учасники.xlsx` — The database spreadsheet (input and output data).
* `requirements.txt` — List of Python dependencies.
* `.gitignore` — Git exclusion rules (e.g., for virtual environments).