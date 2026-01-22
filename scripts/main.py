import aspose.pdf as apdf
import aspose.words as aw

# Step 1: Convert PDF to DOCX using Aspose.PDF
def pdf_to_docx(pdf_path, docx_path):
    document = apdf.Document(pdf_path)
    save_options = apdf.DocSaveOptions()
    save_options.format = apdf.DocSaveOptions.DocFormat.DOC_X
    document.save(docx_path, save_options)
    print(f"Converted PDF '{pdf_path}' to DOCX '{docx_path}'")

# Step 2: Format DOC
# def format_docx(docx_path):
#     doc = aw.Document(docx_path)
    # For example, set the first paragraph font and alignment
    # if doc.first_section.body.first_paragraph is not None:
    #     para = doc.first_section.body.first_paragraph
    #     para.paragraph_format.alignment = aw.ParagraphAlignment.LEFT
    #     run = para.runs[0] if para.runs.count > 0 else None
    #     if run:
    #         run.font.size = 12
    #         run.font.bold = True
    #         run.font.name = "Arial"
    # doc.save(docx_path)
    # print(f"Applied formatting to DOCX '{docx_path}'")

# Step 3: Convert DOCX to PDF 
def docx_to_pdf(docx_path, pdf_path):
    doc = aw.Document(docx_path)
    doc.save(pdf_path, aw.SaveFormat.PDF)
    print(f"Converted DOCX '{docx_path}' to PDF '{pdf_path}'")

def main():
    pdf_file = r"C:\LibreAkn\input\24. Fair Administrative Action Act (Cap. 7L).pdf"
    docx_file = r"C:\LibreAkn\output\24. Fair Administrative Action Act (Cap. 7L).docx"
    pdf_output = r"C:\LibreAkn\output\24. Fair Administrative Action Act (Cap. 7L).pdf"
    
    pdf_to_docx(pdf_file, docx_file)
    # format_docx(docx_file)
    docx_to_pdf(docx_file, pdf_output)

if __name__ == "__main__":
    main()
