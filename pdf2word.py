import PyPDF2
from docx import Document

def pdf_to_word(pdf_file, word_file):
    # Open the PDF file
    with open(pdf_file, 'rb') as pdf:
        reader = PyPDF2.PdfReader(pdf)
        # Create a new Word document
        doc = Document()

        # Iterate through each page in the PDF
        for page_number in range(len(reader.pages)):
            page = reader.pages[page_number]
            text = page.extract_text()

            # Add the page text to the Word document
            doc.add_paragraph(text)

        # Save the Word document
        doc.save(word_file)
        print(f"Word document saved as '{word_file}'.")

if __name__ == '__main__':
    # Specify the input PDF file and output Word file
    pdf_file = 'Test examples.pdf'  # Replace with your PDF file path
    word_file = 'Test examples.docx'  # Desired output Word file path
    pdf_to_word(pdf_file, word_file)