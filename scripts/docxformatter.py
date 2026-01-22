import aspose.words as aw
from aspose.words import ParagraphAlignment, Run, Font

def apply_rules(input_docx, output_docx, logger=None):
    if logger is None:
        import logging
        logger = logging.getLogger("pdf_workflow")

    try:
        logger.info(f"Starting enhanced formatting: {input_docx} -> {output_docx}")
        doc = aw.Document(input_docx)

        # Example: Clean unwanted styling
        clean_unwanted_styling_advanced(doc, logger)

        # Example: Add em dash after section number in listings
        section_pattern = r'^(\d+)\.\s*(.+)$'
        for para in doc.get_child_nodes(aw.NodeType.PARAGRAPH, True):
            text = para.get_text().strip()
            import re
            if re.match(section_pattern, text):
                number = re.match(section_pattern, text).group(1)
                rest = re.match(section_pattern, text).group(2)
                new_text = f"{number}.—{rest}"
                # Clear paragraph runs
                para.clear()
                para.append_child(Run(doc, new_text))

        # Save document
        doc.save(output_docx)
        logger.info("Formatting applied successfully.")
        return True
    except Exception as e:
        logger.error(f"Formatting failed: {e}", exc_info=True)
        return False

def clean_unwanted_styling_advanced(doc, logger):
    from aspose.words import Paragraph, ParagraphFormat

    logger.debug("Cleaning unwanted styling...")
    for para in doc.get_child_nodes(aw.NodeType.PARAGRAPH, True):
        pf = para.paragraph_format
        if pf.left_indent > aw.ConvertUtil.millimeter_to_point(50):
            pf.left_indent = aw.ConvertUtil.millimeter_to_point(0)

        if pf.first_line_indent < aw.ConvertUtil.millimeter_to_point(-30):
            pf.first_line_indent = aw.ConvertUtil.millimeter_to_point(0)

        if not para.get_text().strip():
            continue

        if pf.alignment not in [ParagraphAlignment.CENTER, ParagraphAlignment.RIGHT]:
            pf.alignment = ParagraphAlignment.LEFT
