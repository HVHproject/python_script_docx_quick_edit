from docx import Document
import re
import os
from datetime import datetime

TEMPLATE_PATH = "Docx Template.docx"

def extract_placeholders(doc):
    placeholders = set()

    def find_matches(text):
        return re.findall(r'\[([^\[\]]+)\]', text)

    for paragraph in doc.paragraphs:
        placeholders.update(find_matches(paragraph.text))
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                placeholders.update(find_matches(cell.text))

    for section in doc.sections:
        for paragraph in section.header.paragraphs + section.footer.paragraphs:
            placeholders.update(find_matches(paragraph.text))
        for table in section.header.tables + section.footer.tables:
            for row in table.rows:
                for cell in row.cells:
                    placeholders.update(find_matches(cell.text))

    return sorted(placeholders)


def replace_in_paragraph(paragraph, replacements):
    full_text = "".join(run.text for run in paragraph.runs)

    if not any(f"[{key}]" in full_text for key in replacements):
        return

    for key, val in replacements.items():
        full_text = full_text.replace(f"[{key}]", val)

    for run in paragraph.runs:
        run.text = ""
    if paragraph.runs:
        paragraph.runs[0].text = full_text


def replace_placeholders(doc, replacements):
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph, replacements)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph, replacements)

    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            replace_in_paragraph(paragraph, replacements)
        for table in section.header.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        replace_in_paragraph(paragraph, replacements)

        for paragraph in section.footer.paragraphs:
            replace_in_paragraph(paragraph, replacements)
        for table in section.footer.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        replace_in_paragraph(paragraph, replacements)


def main():
    doc = Document(TEMPLATE_PATH)

    placeholders = extract_placeholders(doc)

    print("Enter values for the following fields:")
    replacements = {}

    if "Date" in placeholders:
        replacements["Date"] = datetime.now().strftime("%B %d, %Y")
        print(f"Date: {replacements['Date']} (auto-filled)")

    for field in placeholders:
        if field not in replacements:
            replacements[field] = input(f"{field}: ").strip()

    replace_placeholders(doc, replacements)

    name = replacements.get("Recipient Name", datetime.now().strftime("%B %d, %Y")).strip()
    output_dir = r"Docx Gen"
    os.makedirs(output_dir, exist_ok=True)
    output_filename = os.path.join(output_dir, f"Fax {name}.docx")
    doc.save(output_filename)
    print(f"Saved as '{output_filename}'")


if __name__ == "__main__":
    main()
