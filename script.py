import os
from docx2pdf import convert
import fitz

def convert_docx_to_pdf(docx_path):
    if not os.path.exists(docx_path):
        raise FileNotFoundError("DOCX file not found.")

    pdf_path = docx_path.replace(".docx", ".pdf")

    print("Converting DOCX to PDF...")
    convert(docx_path, pdf_path)

    if not os.path.exists(pdf_path):
        raise Exception("PDF conversion failed.")

    print("Conversion successful.")
    return pdf_path

def delete_generated_pdf(pdf_path):
    if os.path.exists(pdf_path):
        try:
            os.remove(pdf_path)
            print(f"Deleted generated PDF: {pdf_path}")
        except Exception as e:
            print(f"Failed to delete PDF: {e}")
    else:
        print("No PDF found to delete.")

def analyze_and_remove_blank_pages(input_pdf_path):
    doc = fitz.open(input_pdf_path)
    blank_pages = []

    for page_number in range(len(doc)):
        page = doc[page_number]

        text = page.get_text().strip()
        images = page.get_images(full=True)
        drawings = page.get_drawings()

        if not text and not images and not drawings:
            blank_pages.append(page_number + 1)

    print(f"Total Blank Pages Found: {len(blank_pages)}")
    print("Blank Page Numbers:", blank_pages)

    # Delete in reverse order to avoid index shifting
    for blank_page_number in reversed(blank_pages):
        doc.delete_page(blank_page_number - 1)

    # Save to a temp file first, then replace the original
    # PyMuPDF cannot reliably overwrite the file that is currently open
    temp_path = input_pdf_path + ".tmp"
    doc.save(temp_path)
    doc.close()

    os.replace(temp_path, input_pdf_path)  # Atomically replace original with cleaned file
    return blank_pages

if __name__ == "__main__":
    #file_path = input("Paste full path of DOCX file: ").strip()
    file_path = "/Users/mahadian/Desktop/Ashish PoC/Test_blank_pages.docx"

    try:
        pdf_file = convert_docx_to_pdf(file_path)
        blanks = analyze_and_remove_blank_pages(pdf_file)

        print("=================================")
        print("RESULT")
        print("=================================")


        #delete_generated_pdf(pdf_file)

    except Exception as e:
        print("Error:", e)


#/Users/mahadian/Desktop/Ashish PoC/Test_blank_pages.docx