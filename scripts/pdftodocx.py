import aspose.words as aw

def pdf_to_docx(pdf_path, docx_path):
    # Load PDF file with Aspose.Words
    doc = aw.Document(pdf_path)
    # Save as DOCX format
    doc.save(docx_path)
    print(f"Converted PDF '{pdf_path}' to DOCX '{docx_path}'")
