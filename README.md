# PDF Report Converter

A Python toolkit for extracting comments and converting structured, numbered-paragraph PDFs into Word or Excel outputs. Designed for evaluation reports and similar documents, this project makes it easy to transform PDFs into editable formats for analysis and reporting.

---

## 🚀 Features
- **Extract PDF comments to Word**  
  Convert annotations and comments into a clean `.docx` file.

- **Convert numbered-paragraph PDFs to Word**  
  Preserve paragraph numbering and structure when exporting to Word.

- **Convert numbered-paragraph PDFs to Excel**  
  Each paragraph is placed in its own row for easy tabular analysis.

- **Interactive menu**  
  Run the tool from the command line and choose your workflow.

---

## 📂 Project Structure
```text
├── code/
│   ├── import_comments.py        # Extract comments from PDFs
│   ├── pdf_to_word.py            # Convert numbered-paragraph PDFs to Word
│   ├── pdf_to_excel.py           # Convert numbered-paragraph PDFs to Excel
├── main.py                       # Interactive menu entry point
├── requirements.txt              # Python dependencies
└── README.md                     # Project documentation
````

## ⚙️ Installation
Clone the repo and install dependencies:

````bash
git clone https://github.com/your-username/pdf-report-converter.git
cd pdf-report-converter
pip install -r requirements.txt
````

## 🖥️ Usage
Run the interactive menu:

````bash
python main.py
````

You’ll be prompted to choose:

1. Extract comments from PDF to Word
2. Convert numbered-paragraph PDFs to Word
3. Convert numbered-paragraph PDFs to Excel
4. Exit

## 📦 Dependencies
- pandas
- pdfplumber
- PyMuPDF
- python-docx
- openpyxl
- tqdm
- diskcache
- ollama

## 📝 Example
````bash
python main.py
# Select option 1
# Enter: pdfs/sample.pdf
# Output: extracted_comments.docx
````
## 🤝 Contributing
Pull requests are welcome. For major changes, please open an issue first to discuss what you’d like to change.

## 📄 License
MIT License

