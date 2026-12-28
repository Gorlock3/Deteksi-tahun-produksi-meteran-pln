import os
import certifi
os.environ.setdefault("SSL_CERT_FILE", certifi.where())

from datetime import datetime
from pathlib import Path
import re
import cv2
import numpy as np
import openpyxl
from openpyxl.styles import Font
import paddle.inference as paddle_inference
from paddleocr import PaddleOCR
from PIL import Image, ImageOps

# Matikan IR optim di PaddlePaddle 3.x agar kompatibel dengan model PaddleOCR 2.x di CPU
_orig_create_predictor = paddle_inference.create_predictor


def _create_predictor_tanpa_ir_optim(config):
    config.switch_ir_optim(False)
    return _orig_create_predictor(config)


paddle_inference.create_predictor = _create_predictor_tanpa_ir_optim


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


def _normalisasi_tahun_2digit(dua_digit):
    yy = int(dua_digit)
    tahun_sekarang = datetime.now().year
    abad_ini = 2000 + yy
    if abad_ini <= tahun_sekarang:
        return str(abad_ini)
    tahun_lalu = 1900 + yy
    if 1980 <= tahun_lalu <= tahun_sekarang:
        return str(tahun_lalu)
    return None


def _saring_teks_overlay(hasil_ocr, tinggi_gambar):
    """Buang teks watermark/overlay kamera (Nama, Idpel, Alamat, Lat/Lon, Tanggal) di bagian bawah foto."""
    pola_label_overlay = re.compile(
        r'(?i:\b(?:nama|idpel|alamat|lat\s*/?\s*lon|tanggal)\b)|\b(?:Nama|Idpel|Alamat|Tanggal)',
    )
    pola_tanggal_overlay = re.compile(
        r'(?:19|20)\d{2}\s*[-.,/]\s*\d{1,2}\s*[-.,/]\s*\d{1,2}'
    )

    batas_y_overlay = None
    for bbox, teks in hasil_ocr:
        y_atas = min(p[1] for p in bbox)
        y_tengah = sum(p[1] for p in bbox) / len(bbox)
        if y_tengah >= tinggi_gambar * 0.6 and pola_label_overlay.search(teks):
            if batas_y_overlay is None or y_atas < batas_y_overlay:
                batas_y_overlay = y_atas

    teks_bersih = []
    for bbox, teks in hasil_ocr:
        y_tengah = sum(p[1] for p in bbox) / len(bbox)
        if batas_y_overlay is not None and y_tengah >= batas_y_overlay - 5:
            continue
        if pola_label_overlay.search(teks) or pola_tanggal_overlay.search(teks):
            continue
        teks_bersih.append(teks)

    return " ".join(teks_bersih)


def cek_tahun_meteran(image_path, reader, tampilkan_teks=False):
    img = _baca_gambar(image_path)
    if img is None:
        return "Gagal baca gambar"

    # 1. Perbesar gambar kecil agar teks pada stiker terbaca tanpa membesarkan gambar yang sudah besar
    tinggi, lebar = img.shape[:2]
    sisi_terpanjang = max(tinggi, lebar)
    if sisi_terpanjang <= 1000:
        img = cv2.resize(img, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
    elif sisi_terpanjang <= 1600:
        img = cv2.resize(img, None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)
    elif sisi_terpanjang < 2500:
        skala = 2500 / sisi_terpanjang
        img = cv2.resize(img, None, fx=skala, fy=skala, interpolation=cv2.INTER_CUBIC)

    # 2. Jalankan PaddleOCR dan saring kotak teks overlay di bawah foto
    hasil_raw = reader.ocr(img, cls=True)
    hasil_ocr = [
        (item[0], item[1][0])
        for item in ((hasil_raw[0] if hasil_raw else None) or [])
    ]
    teks_full = _saring_teks_overlay(hasil_ocr, img.shape[0])

    if tampilkan_teks:
        print("Teks terbaca:\n", teks_full, "\n")

    # 3. Prioritas: ambil tahun yang nempel sama kata 'Produksi' atau nama bulan
    bulan = (
        r'(?:jan(?:uari|uary)?|feb(?:ruari|ruary)?|mar(?:et|ch)?|apr(?:il)?|mei|may|'
        r'jun(?:i|e)?|jul(?:i|y)?|agu(?:stus)?|aug(?:ust)?|sep(?:tember|t)?|'
        r'okt(?:ober)?|oct(?:ober)?|nov(?:ember)?|des(?:ember)?|dec(?:ember)?)'
    )
    kata_prod = r'(?:tahun\s*produksi|thn\.?\s*produksi|produksi|prodi?\.?|pro[ads]\.?)'

    pola_produksi_4 = (
        rf'\b(?:{kata_prod}|{bulan})'
        rf'[\s:./-]*(?:(?:tahun|thn?\.?|{bulan}|\d{{1,2}})[\s:./-]*)?((?:19|20)\d{{2}})\b'
    )
    for match in re.finditer(pola_produksi_4, teks_full, re.IGNORECASE):
        if _tahun_valid(match.group(1)):
            return match.group(1)

    # Format 2 digit tahun setelah kata produksi, misal "Produksi: 08-25" atau "Prodi08-25"
    pola_produksi_2 = (
        rf'\b{kata_prod}[\s:./-]*(?:\d{{1,2}}[\s./-]+)(\d{{2}})\b'
    )
    for match in re.finditer(pola_produksi_2, teks_full, re.IGNORECASE):
        tahun_norm = _normalisasi_tahun_2digit(match.group(1))
        if tahun_norm:
            return tahun_norm

    # 4. Fallback: buang kode standar/sertifikasi & tanggal lengkap biar nggak ketukar tahun SPLN/ITP/PKTN
    pola_kode = (
        r'(?:SPLN|PKTN|KTN|\b(?:SLN|ITP|SNI|IEC|JEC|LMK|TP))'
        r'(?:\s+IEC\b)?(?:\s*[:./-]?\s*[\w.-]+(?:\s*[:./-]\s*[\w.-]+)*)?'
    )
    teks_bersih = re.sub(pola_kode, '', teks_full, flags=re.IGNORECASE)
    teks_bersih = re.sub(r'(?:\b\d+\s*[./-]?\s*)?00[56][\s.,:/-]*(?:19|20)\d{2}\w*', '', teks_bersih)
    teks_bersih = re.sub(r'\b\d{1,2}[./-]\d{1,2}[./-](?:19|20)\d{2}\b', '', teks_bersih)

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

    # Muat model PaddleOCR sekali saja supaya jauh lebih cepat
    reader = PaddleOCR(
        use_angle_cls=True,
        lang="en",
        show_log=False,
        enable_mkldnn=False,
        det_limit_side_len=2500,
        det_db_box_thresh=0.4,
    )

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
    folder_gambar = folder / "data_pln" if (folder / "data_pln").is_dir() else folder
    hasil = cek_banyak_gambar(folder_gambar)

    if hasil:
        output_excel = folder / "hasil_meteran.xlsx"
        simpan_ke_excel(hasil, output_excel)
        print(f"\nHasil disimpan ke: {output_excel}")

    print("\n=== Ringkasan ===")
    for no, (id_pelanggan, tahun) in enumerate(hasil, start=1):
        print(f"{no}. {id_pelanggan}: {tahun}")
