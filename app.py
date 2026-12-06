import io
import os
import sqlite3
from datetime import date, datetime

from flask import (
    Flask,
    Response,
    flash,
    redirect,
    render_template,
    request,
    url_for,
)
from openpyxl import Workbook
from openpyxl.styles import Font
from werkzeug.utils import secure_filename

from drive_helper import upload_file_to_drive

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "kunci-lokal-sementara")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("SQLITE_DB_PATH", os.path.join(BASE_DIR, "karyawan.db"))

DOC_FIELDS = [
    ("ktp", "KTP"),
    ("kk", "KK"),
    ("bpjs_tk", "BPJS TK"),
    ("bpjs_kesehatan", "BPJS Kesehatan"),
    ("ijazah", "Ijazah"),
    ("transkrip_nilai", "Transkrip Nilai"),
]


def get_db_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    doc_columns_sql = ",\n".join(
        f"{field_key}_url TEXT" for field_key, _ in DOC_FIELDS
    )
    sql = f"""
    CREATE TABLE IF NOT EXISTS karyawan (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nama TEXT NOT NULL,
        nik TEXT,
        posisi TEXT,
        unit TEXT,
        mulai_kontrak TEXT,
        akhir_kontrak TEXT NOT NULL,
        {doc_columns_sql},
        created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
    """
    with get_db_connection() as conn:
        conn.execute(sql)
        conn.commit()


def hitung_status_kontrak(akhir_kontrak_str):
    if not akhir_kontrak_str:
        return None, "Tanggal tidak diisi", "unknown"
    try:
        akhir_dt = datetime.strptime(akhir_kontrak_str, "%Y-%m-%d").date()
    except ValueError:
        return None, "Format tanggal tidak valid", "unknown"

    sisa_hari = (akhir_dt - date.today()).days
    if sisa_hari < 0:
        return sisa_hari, f"Habis ({abs(sisa_hari)} hari lalu)", "habis"
    if sisa_hari <= 30:
        return sisa_hari, f"Segera habis ({sisa_hari} hari lagi)", "segera"
    return sisa_hari, f"Aktif ({sisa_hari} hari lagi)", "aktif"


def bangun_data_karyawan(row):
    item = dict(row)
    sisa_hari, status_teks, status_kode = hitung_status_kontrak(
        item.get("akhir_kontrak")
    )
    item["sisa_hari"] = sisa_hari
    item["status_kontrak"] = status_teks
    item["status_kode"] = status_kode

    uploaded_docs = []
    missing_docs = []
    for field_key, label in DOC_FIELDS:
        if item.get(f"{field_key}_url"):
            uploaded_docs.append(label)
        else:
            missing_docs.append(label)

    item["jumlah_dokumen"] = len(uploaded_docs)
    item["total_dokumen"] = len(DOC_FIELDS)
    item["dokumen_kurang"] = missing_docs
    return item


def ambil_data_terfilter(q="", status_filter="all"):
    q_clean = (q or "").strip().lower()
    status_clean = (status_filter or "all").strip().lower()

    with get_db_connection() as conn:
        rows = conn.execute(
            "SELECT * FROM karyawan ORDER BY date(akhir_kontrak) ASC, id DESC"
        ).fetchall()

    hasil = []
    for row in rows:
        item = bangun_data_karyawan(row)
        if q_clean:
            nama_match = q_clean in (item.get("nama") or "").lower()
            nik_match = q_clean in (item.get("nik") or "").lower()
            if not (nama_match or nik_match):
                continue

        if status_clean in ("habis", "segera", "aktif"):
            if item["status_kode"] != status_clean:
                continue

        hasil.append(item)

    return hasil


def proses_unggah_dokumen(nama_karyawan, form_files, existing_row=None):
    urls = {}
    nama_aman = secure_filename(nama_karyawan or "Karyawan") or "Karyawan"

    for field_key, label in DOC_FIELDS:
        existing_url = existing_row[f"{field_key}_url"] if existing_row else None
        file_obj = form_files.get(field_key)

        if file_obj and file_obj.filename:
            asli_aman = secure_filename(file_obj.filename) or "dokumen"
            label_aman = label.replace(" ", "_")
            filename_drive = f"{nama_aman}_{label_aman}_{asli_aman}"
            url_baru = upload_file_to_drive(file_obj, filename_drive)
            urls[f"{field_key}_url"] = url_baru
        else:
            urls[f"{field_key}_url"] = existing_url

    return urls


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        nama = (request.form.get("nama") or "").strip()
        nik = (request.form.get("nik") or "").strip()
        posisi = (request.form.get("posisi") or "").strip()
        unit = (request.form.get("unit") or "").strip()
        mulai_kontrak = (request.form.get("mulai_kontrak") or "").strip()
        akhir_kontrak = (request.form.get("akhir_kontrak") or "").strip()

        if not nama or not akhir_kontrak:
            flash("Nama Lengkap dan Akhir Kontrak wajib diisi.", "error")
            return redirect(url_for("index"))

        try:
            doc_urls = proses_unggah_dokumen(nama, request.files)
        except Exception as exc:
            flash(f"Gagal mengunggah dokumen ke Google Drive: {exc}", "error")
            return redirect(url_for("index"))

        columns = [
            "nama",
            "nik",
            "posisi",
            "unit",
            "mulai_kontrak",
            "akhir_kontrak",
        ] + [f"{key}_url" for key, _ in DOC_FIELDS]
        values = [nama, nik, posisi, unit, mulai_kontrak, akhir_kontrak] + [
            doc_urls[f"{key}_url"] for key, _ in DOC_FIELDS
        ]
        placeholders = ", ".join(["?"] * len(columns))
        col_sql = ", ".join(columns)

        with get_db_connection() as conn:
            conn.execute(
                f"INSERT INTO karyawan ({col_sql}) VALUES ({placeholders})",
                values,
            )
            conn.commit()

        flash(f"Data karyawan '{nama}' berhasil disimpan.", "success")
        return redirect(url_for("index"))

    q = request.args.get("q", "")
    status_filter = request.args.get("status", "all")
    daftar_karyawan = ambil_data_terfilter(q=q, status_filter=status_filter)

    return render_template(
        "index.html",
        karyawan=daftar_karyawan,
        doc_fields=DOC_FIELDS,
        q=q,
        status_filter=status_filter,
    )


@app.route("/edit/<int:karyawan_id>", methods=["GET", "POST"])
def edit(karyawan_id):
    with get_db_connection() as conn:
        row = conn.execute(
            "SELECT * FROM karyawan WHERE id = ?", (karyawan_id,)
        ).fetchone()

    if not row:
        flash("Data karyawan tidak ditemukan.", "error")
        return redirect(url_for("index"))

    if request.method == "POST":
        nama = (request.form.get("nama") or "").strip()
        nik = (request.form.get("nik") or "").strip()
        posisi = (request.form.get("posisi") or "").strip()
        unit = (request.form.get("unit") or "").strip()
        mulai_kontrak = (request.form.get("mulai_kontrak") or "").strip()
        akhir_kontrak = (request.form.get("akhir_kontrak") or "").strip()

        if not nama or not akhir_kontrak:
            flash("Nama Lengkap dan Akhir Kontrak wajib diisi.", "error")
            return redirect(url_for("edit", karyawan_id=karyawan_id))

        try:
            doc_urls = proses_unggah_dokumen(nama, request.files, existing_row=row)
        except Exception as exc:
            flash(f"Gagal mengunggah dokumen ke Google Drive: {exc}", "error")
            return redirect(url_for("edit", karyawan_id=karyawan_id))

        set_parts = [
            "nama = ?",
            "nik = ?",
            "posisi = ?",
            "unit = ?",
            "mulai_kontrak = ?",
            "akhir_kontrak = ?",
        ] + [f"{key}_url = ?" for key, _ in DOC_FIELDS]

        params = (
            [nama, nik, posisi, unit, mulai_kontrak, akhir_kontrak]
            + [doc_urls[f"{key}_url"] for key, _ in DOC_FIELDS]
            + [karyawan_id]
        )

        with get_db_connection() as conn:
            conn.execute(
                f"UPDATE karyawan SET {', '.join(set_parts)} WHERE id = ?",
                params,
            )
            conn.commit()

        flash(f"Data karyawan '{nama}' berhasil diperbarui.", "success")
        return redirect(url_for("index"))

    return render_template("edit.html", data=row, doc_fields=DOC_FIELDS)


@app.route("/export")
def export_excel():
    q = request.args.get("q", "")
    status_filter = request.args.get("status", "all")
    data = ambil_data_terfilter(q=q, status_filter=status_filter)

    wb = Workbook()
    ws = wb.active
    ws.title = "Rekap Karyawan Kontrak"

    headers = [
        "Nama",
        "NIK",
        "Posisi",
        "Unit",
        "Mulai Kontrak",
        "Akhir Kontrak",
        "Sisa Hari",
        "Status Kontrak",
        "Kelengkapan Dokumen",
        "Dokumen Kurang",
    ] + [f"Link {label}" for _, label in DOC_FIELDS]

    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for item in data:
        row_excel = [
            item.get("nama") or "",
            item.get("nik") or "",
            item.get("posisi") or "",
            item.get("unit") or "",
            item.get("mulai_kontrak") or "",
            item.get("akhir_kontrak") or "",
            item.get("sisa_hari") if item.get("sisa_hari") is not None else "",
            item.get("status_kontrak") or "",
            f"{item['jumlah_dokumen']}/{item['total_dokumen']}",
            ", ".join(item["dokumen_kurang"]),
        ] + [item.get(f"{key}_url") or "" for key, _ in DOC_FIELDS]
        ws.append(row_excel)

        start_link_col = 11
        for idx, (field_key, _) in enumerate(DOC_FIELDS):
            url_val = item.get(f"{field_key}_url")
            if url_val:
                cell = ws.cell(row=ws.max_row, column=start_link_col + idx)
                cell.hyperlink = url_val
                cell.font = Font(color="0563C1", underline="single")

    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    return Response(
        buffer.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": "attachment; filename=rekap_karyawan_kontrak.xlsx"
        },
    )


init_db()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)