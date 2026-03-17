from code import import_comments
from code import pdf_to_word
from code.pdf_to_excel import PDFToExcelConverter
from code.pdf_to_word import PDFToWordConverter
from code.import_comments import PDFCommentExtractor

def main_menu():
    while True:
        print("Select an option:")
        print("1: Extract comments from PDF to Word")
        print("2: Convert numbered-paragraph PDFs to Word")
        print("3: Convert numbered-paragraph PDFs to Excel")
        print("4: Exit")

        # Extract comments from PDF and write to Word document
        a = input("Enter your choice (1, 2, 3, or 4): ")

        if a == "1":
            pdf_path = input("Enter the path to the PDF file: (Press enter to use default 'pdfs/sample.pdf') ")
            if not pdf_path:
                pdf_path = "pdfs"   
            word_output_path = input("Enter the desired path for the Word document (including .docx extension): (Press enter to use default 'extracted_comments.docx') ")
            if not word_output_path:
                word_output_path = "extracted_comments.docx"
            PDFToWordConverter.convert_numbered_paragraph_pdfs_to_word(pdf_path, word_output_path)
            
        elif a == "2":
            pdf_folder = input("Enter the path to the folder containing PDF files: (Press enter to use default 'pdfs') ")
            if not pdf_folder:
                pdf_folder = "test_pdf/SAMM Evaluation Draft Evaluation Report 01.07 CLEAN#.pdf"
            output_folder = input("Enter the desired path for the output Word documents: (Press enter to use default 'word_output') ")
            if not output_folder:
                output_folder = "comments/comments_output_v3.docx"
            PDFCommentExtractor.extract_comments_to_word(pdf_folder, output_folder)
            
        elif a == "3":
            pdf_folder = input("Enter the path to the folder containing PDF files: (Press enter to use default 'pdfs') ")
            if not pdf_folder:
                pdf_folder = "pdfs"
            output_folder = input("Enter the desired path for the output Excel files: (Press enter to use default 'numbered_paragraphs.xlsx') ")
            if not output_folder:
                output_folder = "numbered_paragraphs.xlsx"
            PDFToExcelConverter.convert_pdfs_to_excel_paragraphs(pdf_folder=pdf_folder, output_excel=output_folder)
        
        elif a == "4":
            print("Exiting the program.")
            break
        else:
            print("Invalid choice. Please enter 1, 2, 3, or 4.")
            
if __name__ == "__main__":
    main_menu()