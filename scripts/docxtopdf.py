import aspose.words as aw
import os

def docx_to_pdf(input_path, output_dir):
    os.makedirs(output_dir, exist_ok=True)
    output_filename = os.path.splitext(os.path.basename(input_path))[0] + '.pdf'
    output_path = os.path.join(output_dir, output_filename)

    # Load DOCX document
    doc = aw.Document(input_path)

    # Save as PDF
    doc.save(output_path)

    print(f"Converted '{input_path}' to '{output_path}' successfully.")
    return output_path

if __name__ == "__main__":
    import sys
    if len(sys.argv) < 3:
        print("Usage: python docxtopdf.py <input_docx> <output_directory>")
        sys.exit(1)
    input_docx = sys.argv[1]
    output_dir = sys.argv[2]
    docx_to_pdf(input_docx, output_dir)
