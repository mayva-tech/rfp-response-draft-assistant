import json
from docx import Document
from pathlib import Path


def load_answers(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def load_rfp_text(path):
    return Path(path).read_text(encoding="utf-8").lower()


def match_answers(rfp_text, answers):
    matched = []

    for keyword, response in answers.items():
        if keyword.lower() in rfp_text:
            matched.append((keyword, response))

    return matched


def create_docx(matches, output_path):
    doc = Document()
    doc.add_heading("RFP Draft Response", level=1)

    if not matches:
        doc.add_paragraph("No matching sections were found.")

    for keyword, response in matches:
        doc.add_heading(keyword.capitalize(), level=2)
        doc.add_paragraph(response)

    doc.save(output_path)


def main():
    answers = load_answers("answers.json")
    rfp_text = load_rfp_text("sample_rfp.txt")

    matches = match_answers(rfp_text, answers)

    output_path = Path("output/draft_response.docx")
    output_path.parent.mkdir(exist_ok=True)

    create_docx(matches, output_path)

    print("Draft RFP response created:", output_path)


if __name__ == "__main__":
    main()
