import os
import re
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH


def sanitize_filename(text: str) -> str:
    text = str(text or "").strip()
    text = re.sub(r'[\\/:*?"<>|]', '_', text)
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def replace_product_title(doc, new_title: str):
    if not new_title:
        return

    target_text = "AFIAS CK-MB Neo"

    for p in doc.paragraphs:
        if target_text in p.text.strip():
            p.text = new_title
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            return

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if target_text in p.text.strip():
                        p.text = new_title
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        return


def fill_sign(table, row_name, row_sign, row_date, col, name, sign_path, date):
    name_cell = table.cell(row_name, col)
    name_cell.text = ""
    p = name_cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(name or "")

    sign_cell = table.cell(row_sign, col)
    sign_cell.text = ""
    p = sign_cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if sign_path and os.path.exists(sign_path):
        run = p.add_run()
        run.add_picture(sign_path, width=Inches(1.2))

    date_cell = table.cell(row_date, col)
    date_cell.text = ""
    p = date_cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(date or "")


def fill_title_checkbox(doc, title_checked: bool, title_text: str = ""):
    if not doc.paragraphs:
        doc.add_paragraph()

    p = doc.paragraphs[0]
    checkbox = "☑" if title_checked else "☐"
    text = f"{checkbox} {title_text}" if title_text else f"{checkbox} 제목 선택"
    p.text = text


def append_pms_content(doc, pms_content: str):
    if not pms_content:
        return

    doc.add_paragraph("")
    head = doc.add_paragraph("PMS")
    head.runs[0].bold = True

    body = doc.add_paragraph(pms_content)
    body.alignment = WD_ALIGN_PARAGRAPH.LEFT


def generate_cover_from_json(document_data: dict, template_path: str, output_path: str):
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"템플릿 파일 없음: {template_path}")

    doc = Document(template_path)

    if not doc.tables:
        raise ValueError("템플릿에 표가 없습니다. 첫 번째 표를 기준으로 서명을 넣도록 되어 있습니다.")

    table = doc.tables[0]

    replace_product_title(doc, document_data.get("title_text", ""))
    fill_title_checkbox(
        doc,
        document_data.get("title_checked", True),
        document_data.get("title_text", "")
    )

    signs = document_data.get("signatures", {})

    mapping = {
        "writer":   {"col": 1, "row_name": 2, "row_sign": 3, "row_date": 4},
        "reviewer": {"col": 2, "row_name": 2, "row_sign": 3, "row_date": 4},
        "approver": {"col": 3, "row_name": 2, "row_sign": 3, "row_date": 4},
    }

    for role, pos in mapping.items():
        sign_info = signs.get(role)
        if sign_info:
            fill_sign(
                table=table,
                row_name=pos["row_name"],
                row_sign=pos["row_sign"],
                row_date=pos["row_date"],
                col=pos["col"],
                name=sign_info.get("name", ""),
                sign_path=sign_info.get("sign_path", ""),
                date=sign_info.get("date", "")
            )

    append_pms_content(doc, document_data.get("pms_content", ""))

    output_dir = os.path.dirname(output_path)
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)

    doc.save(output_path)
    return output_path