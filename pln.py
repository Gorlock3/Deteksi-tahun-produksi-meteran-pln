import os
import certifi
os.environ.setdefault("SSL_CERT_FILE", certifi.where())

from datetime import datetime
from pathlib import Path
import re
import cv2
import easyocr
import numpy as np
import openpyxl
from openpyxl.styles import Font
from PIL import Image, ImageOps


def _baca_gambar(image_path):
    """Baca gambar dengan aman untuk path non-ASCII dan perbaiki rotasi EXIF."""
    try:
        with Image.open(image_path) as pil_img:
            pil_img = ImageOps.exif_transpose(pil_img).convert("RGB")
            return cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
    except Exception:
        data = np.fromfile(str(image_path), dtype=np.uint8)
        if data.size == 0:
            return None
        return cv2.imdecode(data, cv2.IMREAD_COLOR)


def _tahun_valid(tahun_str):
    tahun = int(tahun_str)
    return 1980 <= tahun <= datetime.now().year


def cek_tahun_meteran(image_path, reader, tampilkan_teks=False):
    img = _baca_gambar(image_path)
    if img is None:
        return "Gagal baca gambar"

    # 1. Perbesar gambar kecil biar teks "Produksi" yang kecil kebaca, tanpa membesarkan gambar yang sudah besar
    tinggi, lebar = img.shape[:2]
    sisi_terpanjang = max(tinggi, lebar)
    if sisi_terpanjang <= 1600:
        img = cv2.resize(img, None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)
    elif sisi_terpanjang < 2500:
        skala = 2500 / sisi_terpanjang
        img = cv2.resize(img, None, fx=skala, fy=skala, interpolation=cv2.INTER_CUBIC)

    # 2. Naikin kontras (bantu akalin pantulan penutup plastik meteran)
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    enhanced = clahe.apply(gray)

    # 3. Jalankan OCR
    hasil = reader.readtext(enhanced, detail=0)
    teks_full = " ".join(hasil)
    if tampilkan_teks:
        print("Teks terbaca:\n", teks_full, "\n")

    # 4. Prioritas: ambil tahun yang nempel sama kata 'Produksi' atau nama bulan
    bulan = (
        r'(?:jan(?:uari|uary)?|feb(?:ruari|ruary)?|mar(?:et|ch)?|apr(?:il)?|mei|may|'
        r'jun(?:i|e)?|jul(?:i|y)?|agu(?:stus)?|aug(?:ust)?|sep(?:tember|t)?|'
        r'okt(?:ober)?|oct(?:ober)?|nov(?:ember)?|des(?:ember)?|dec(?:ember)?)'
    )
    pola_produksi = (
        rf'\b(?:tahun\s*prod\w*|thn\.?\s*prod\w*|prod\w*\.?|{bulan})'
        rf'[\s:./-]*(?:(?:tahun|thn?\.?|{bulan}|\d{{1,2}})[\s:./-]*)?((?:19|20)\d{{2}})\b'
    )

    for match in re.finditer(pola_produksi, teks_full, re.IGNORECASE):
        if _tahun_valid(match.group(1)):
            return match.group(1)

    # 5. Fallback: buang kode standar/sertifikasi biar nggak ketukar sama tahun SPLN/ITP/SNI/IEC/LMK
    pola_kode = r'\b(?:SPLN|ITP|SNI|IEC|LMK)\b(?:\s+IEC\b)?(?:\s*[:./-]?\s*[\w.-]+(?:\s*[:./-]\s*[\w.-]+)*)?'
    teks_bersih = re.sub(pola_kode, '', teks_full, flags=re.IGNORECASE)
    kandidat = [
        t for t in re.findall(r'(?<![:/])\b((?:19|20)\d{2})\b', teks_bersih)
        if _tahun_valid(t)
    ]

    return max(kandidat) if kandidat else "-"

def cek_banyak_gambar(folder_gambar):
    ekstensi = {".jpg", ".jpeg", ".png", ".bmp", ".webp"}
    daftar_gambar = sorted(
        f for f in Path(folder_gambar).iterdir()
        if f.is_file() and f.suffix.lower() in ekstensi
    )

    if not daftar_gambar:
        print(f"Tidak ada file gambar di folder: {folder_gambar}")
        return []

    # Muat model EasyOCR sekali saja supaya jauh lebih cepat
    reader = easyocr.Reader(['id', 'en'])

    hasil_semua = []
    total = len(daftar_gambar)
    for i, path_gambar in enumerate(daftar_gambar, start=1):
        id_pelanggan = path_gambar.stem
        tahun = cek_tahun_meteran(path_gambar, reader)
        hasil_semua.append((id_pelanggan, tahun))
        print(f"[{i}/{total}] {path_gambar.name} -> {tahun}")

    return hasil_semua

def simpan_ke_excel(hasil_semua, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hasil Meteran"

    headers = ["No", "ID Pelanggan", "Tahun Produksi"]
    ws.append(headers)
    for col in range(1, 4):
        ws.cell(row=1, column=col).font = Font(bold=True)

    for no, (id_pelanggan, tahun) in enumerate(hasil_semua, start=1):
        ws.cell(row=no + 1, column=1, value=no)
        # Simpan sebagai teks agar nol di depan / ID panjang tidak berubah di Excel
        cell_id = ws.cell(row=no + 1, column=2, value=str(id_pelanggan))
        cell_id.number_format = "@"
        # Simpan sebagai teks agar tahun tidak tampil dengan koma ribuan (mis. 2,020)
        cell_tahun = ws.cell(row=no + 1, column=3, value=str(tahun))
        cell_tahun.number_format = "@"

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = max(
        16, max((len(str(id_pel)) for id_pel, _ in hasil_semua), default=0) + 4
    )
    ws.column_dimensions["C"].width = 18

    wb.save(output_path)

if __name__ == "__main__":
    folder = Path(__file__).resolve().parent
    hasil = cek_banyak_gambar(folder)

    if hasil:
        output_excel = folder / "hasil_meteran.xlsx"
        simpan_ke_excel(hasil, output_excel)
        print(f"\nHasil disimpan ke: {output_excel}")

    print("\n=== Ringkasan ===")
    for no, (id_pelanggan, tahun) in enumerate(hasil, start=1):
        print(f"{no}. {id_pelanggan}: {tahun}")