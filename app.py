import io
import os
import re
import shutil
import tempfile
import openpyxl
import pandas as pd
import qrcode
import requests
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from flask import Flask, render_template, request, send_file, redirect, url_for, flash

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-me-in-production")

SUPABASE_URL = os.environ.get("SUPABASE_URL", "").rstrip("/")
SUPABASE_SERVICE_KEY = os.environ.get("SUPABASE_SERVICE_KEY", "")
SUPABASE_BUCKET = os.environ.get("SUPABASE_BUCKET", "images")

VALID_EXTENSIONS = [".png", ".jpg", ".jpeg", ".webp"]


def storage_configured():
    return bool(SUPABASE_URL and SUPABASE_SERVICE_KEY)


def storage_headers(content_type=None):
    headers = {
        "Authorization": f"Bearer {SUPABASE_SERVICE_KEY}",
        "apikey": SUPABASE_SERVICE_KEY,
    }
    if content_type:
        headers["Content-Type"] = content_type
    return headers


def list_storage_images():
    if not storage_configured():
        return []
    url = f"{SUPABASE_URL}/storage/v1/object/list/{SUPABASE_BUCKET}"
    resp = requests.post(
        url,
        headers=storage_headers("application/json"),
        json={"prefix": "", "limit": 1000, "offset": 0, "sortBy": {"column": "name", "order": "asc"}},
        timeout=20,
    )
    resp.raise_for_status()
    items = resp.json()
    names = []
    for item in items:
        name = item.get("name", "")
        if name and os.path.splitext(name)[1].lower() in VALID_EXTENSIONS:
            names.append(name)
    return sorted(names, key=str.lower)


def upload_storage_image(filename, file_bytes, content_type):
    safe_name = os.path.basename(filename)
    url = f"{SUPABASE_URL}/storage/v1/object/{SUPABASE_BUCKET}/{safe_name}"
    headers = storage_headers(content_type or "application/octet-stream")
    headers["x-upsert"] = "true"
    resp = requests.post(url, headers=headers, data=file_bytes, timeout=30)
    resp.raise_for_status()


def delete_storage_image(filename):
    safe_name = os.path.basename(filename)
    url = f"{SUPABASE_URL}/storage/v1/object/{SUPABASE_BUCKET}/{safe_name}"
    resp = requests.delete(url, headers=storage_headers(), timeout=20)
    resp.raise_for_status()


def download_all_storage_images(target_dir):
    for name in list_storage_images():
        url = f"{SUPABASE_URL}/storage/v1/object/{SUPABASE_BUCKET}/{name}"
        resp = requests.get(url, headers=storage_headers(), timeout=30)
        resp.raise_for_status()
        with open(os.path.join(target_dir, name), "wb") as f:
            f.write(resp.content)


def style_run(run, font_size=20, is_bold=True):
    run.font.size = Pt(font_size)
    run.bold = is_bold

    rPr = run._r.get_or_add_rPr()
    half_pts = str(int(font_size * 2))
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), half_pts)

    for tag in ("w:b", "w:bCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), "1" if is_bold else "0")


def add_xml_field(paragraph, field_text, font_size=20, is_bold=True):
    run = paragraph.add_run()
    style_run(run, font_size=font_size, is_bold=is_bold)

    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")

    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = f" {field_text} "

    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")

    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")

    r = run._r
    r.append(fldChar1)
    r.append(instrText)
    r.append(fldChar2)
    r.append(fldChar3)


def add_page_number_footer(doc, section, font_size=20):
    if "Footer" in doc.styles:
        footer_style = doc.styles["Footer"]
        footer_style.font.size = Pt(font_size)
        footer_style.font.bold = True

    footer = section.footer
    paragraph = footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    add_xml_field(paragraph, "PAGE", font_size=font_size, is_bold=True)
    sep_run = paragraph.add_run(" / ")
    style_run(sep_run, font_size=font_size, is_bold=True)
    add_xml_field(paragraph, "NUMPAGES", font_size=font_size, is_bold=True)


def get_row_text(ws, row_idx):
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(row_idx, col_idx).value
        if val is not None and str(val).strip():
            return " ".join(str(val).split()).strip()
    return ""


def get_top_block_from_excel(excel_path, sheet_name=None):
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.active

    main_title = get_row_text(ws, 1)
    sub_title = get_row_text(ws, 2)
    task_url = ""

    for r in range(1, 5):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if val is not None:
                s = str(val).strip()
                if s.startswith(("http://", "https://")):
                    task_url = s
                    break
        if task_url:
            break

    wb.close()
    return main_title, sub_title, task_url


def make_qr_stream(data_text, box_size=10, border=2):
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=box_size,
        border=border,
    )
    qr.add_data(data_text)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def normalize_text(text):
    clean = re.sub(r"\[.*?\]", "", text)
    clean = re.sub(r"[^\w\s]", "", clean, flags=re.UNICODE)
    clean = re.sub(r"\s+", " ", clean)
    return clean.strip().lower()


def find_image_file(material_name, images_dir, valid_extensions):
    if not os.path.exists(images_dir):
        return None

    all_files = os.listdir(images_dir)

    clean_base = re.sub(r"\[.*?\]", "", material_name).strip()
    safe_name = clean_base.replace("/", "-").replace('"', "")
    safe_name = re.sub(r'[/\\?%*:|"<>]+', "", safe_name).strip()

    for ext in valid_extensions:
        filename = f"{safe_name}{ext}"
        if filename in all_files:
            return os.path.join(images_dir, filename)

    target_norm = normalize_text(material_name)

    for file in all_files:
        name_part, ext_part = os.path.splitext(file)
        if ext_part.lower() in valid_extensions:
            if normalize_text(name_part) == target_norm:
                return os.path.join(images_dir, file)

    return None


def build_docx_from_excel(excel_path, images_dir):
    main_title, sub_title, task_url = get_top_block_from_excel(excel_path)
    df = pd.read_excel(excel_path, skiprows=3)

    valid_rows = []
    for _, row in df.iterrows():
        raw_no = row.get("№")
        if pd.notna(raw_no):
            str_no = str(raw_no).strip()
            if str_no and str_no.lower() != "nan":
                valid_rows.append(row)

    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
        section.footer_distance = Inches(0.25)
        add_page_number_footer(doc, section, font_size=20)

    if main_title:
        title_p = doc.add_paragraph()
        title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_p.paragraph_format.space_before = Pt(0)
        title_p.paragraph_format.space_after = Pt(4 if sub_title else 10)
        title_run = title_p.add_run(main_title)
        style_run(title_run, font_size=40, is_bold=True)

    if sub_title:
        sub_p = doc.add_paragraph()
        sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        sub_p.paragraph_format.space_before = Pt(0)
        sub_p.paragraph_format.space_after = Pt(8 if task_url else 12)
        sub_run = sub_p.add_run(sub_title)
        style_run(sub_run, font_size=20, is_bold=False)

    if task_url:
        qr_p = doc.add_paragraph()
        qr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        qr_p.paragraph_format.space_before = Pt(4)
        qr_p.paragraph_format.space_after = Pt(14)
        qr_run = qr_p.add_run()
        qr_run.add_picture(make_qr_stream(task_url), width=Inches(2.0))

    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    col_widths = [Inches(0.6), Inches(3.8), Inches(2.0), Inches(1.1)]
    hdr_cells = table.rows[0].cells
    hdr_titles = ["№", "Наименование", "Изображение", "Кол-во"]
    for i, title in enumerate(hdr_titles):
        hdr_cells[i].text = title
        hdr_cells[i].paragraphs[0].runs[0].font.bold = True
        hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        hdr_cells[i].width = col_widths[i]

    MAX_IMAGE_WIDTH = Inches(1.2)

    for row in valid_rows:
        row_cells = table.add_row().cells

        raw_no = row["№"]
        try:
            item_no = str(int(float(raw_no)))
        except (ValueError, TypeError):
            item_no = str(raw_no).strip()

        material_name = str(row["Материалы"]).strip()

        raw_qty = row["К отгрузке"]
        try:
            val_float = float(raw_qty)
            if val_float.is_integer():
                qty_value = str(int(val_float))
            else:
                qty_value = str(val_float)
        except (ValueError, TypeError):
            qty_value = str(raw_qty).strip()

        unit = str(row["Размерность"]).strip()
        quantity_str = f"{qty_value} {unit}"

        for i, width in enumerate(col_widths):
            row_cells[i].width = width

        row_cells[0].text = item_no
        row_cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        row_cells[1].text = material_name

        row_cells[3].text = quantity_str
        row_cells[3].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        for cell in row_cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        img_path = find_image_file(material_name, images_dir, VALID_EXTENSIONS)
        if img_path and os.path.exists(img_path):
            paragraph = row_cells[2].paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = paragraph.add_run()
            run.add_picture(img_path, width=MAX_IMAGE_WIDTH)
        else:
            row_cells[2].text = "—"
            row_cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    out_stream = io.BytesIO()
    doc.save(out_stream)
    out_stream.seek(0)
    safe_title = re.sub(r'[\\/*?:"<>|]+', "_", main_title or "Спецификация").strip()
    return out_stream, f"{safe_title}.docx"


@app.route("/", methods=["GET", "POST"])
def index():
    images_list = []
    if storage_configured():
        try:
            images_list = list_storage_images()
        except Exception as e:
            flash(f"Ошибка подключения к Supabase Storage: {e}", "error")
    else:
        flash("Не заданы переменные окружения SUPABASE_URL и SUPABASE_SERVICE_KEY.", "error")

    if request.method == "POST":
        excel_file = request.files.get("excel_file")
        if not excel_file or not excel_file.filename.lower().endswith((".xlsx", ".xls")):
            flash("Пожалуйста, загрузите файл Excel (.xlsx).", "error")
            return redirect(url_for("index"))

        tmp_dir = tempfile.mkdtemp()
        try:
            tmp_excel = os.path.join(tmp_dir, "input.xlsx")
            tmp_images = os.path.join(tmp_dir, "images")
            os.makedirs(tmp_images, exist_ok=True)
            excel_file.save(tmp_excel)

            download_all_storage_images(tmp_images)
            docx_stream, download_name = build_docx_from_excel(tmp_excel, tmp_images)
            return send_file(
                docx_stream,
                as_attachment=True,
                download_name=download_name,
                mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        except Exception as e:
            flash(f"Ошибка при формировании документа: {e}", "error")
            return redirect(url_for("index"))
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    return render_template("index.html", images_list=images_list)


@app.route("/upload-images", methods=["POST"])
def upload_images():
    if not storage_configured():
        flash("Сначала настройте переменные окружения Supabase.", "error")
        return redirect(url_for("index"))

    files = request.files.getlist("image_files")
    saved_count = 0
    for f in files:
        if not f or not f.filename:
            continue
        base_name = os.path.basename(f.filename)
        _, ext = os.path.splitext(base_name)
        if ext.lower() in VALID_EXTENSIONS:
            upload_storage_image(base_name, f.read(), f.mimetype)
            saved_count += 1

    flash(f"Загружено картинок в базу: {saved_count}", "success")
    return redirect(url_for("index"))


@app.route("/delete-image/<path:filename>", methods=["POST"])
def delete_image(filename):
    if not storage_configured():
        flash("Сначала настройте переменные окружения Supabase.", "error")
        return redirect(url_for("index"))

    safe_name = os.path.basename(filename)
    delete_storage_image(safe_name)
    flash(f"Удалено: {safe_name}", "success")
    return redirect(url_for("index"))


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)