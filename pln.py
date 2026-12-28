import os
import certifi
os.environ.setdefault("SSL_CERT_FILE", certifi.where())

import cv2
import easyocr
import re
from pathlib import Path

def cek_tahun_meteran(image_path, reader, tampilkan_teks=False):
    # 1. Perbesar gambar 2x biar teks "Produksi" yang kecil kebaca
    img = cv2.imread(str(image_path))
    if img is None:
        return "Gagal baca gambar"
    img = cv2.resize(img, None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)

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
    bulan = r'(?:jan\w*|feb\w*|mar\w*|apr\w*|mei|may|jun\w*|jul\w*|agu\w*|aug\w*|sep\w*|okt\w*|oct\w*|nov\w*|des\w*|dec\w*)'
    pola_produksi = rf'(?:produksi|prod|{bulan})[\s:.-]*(?:{bulan})?[\s:.-]*((?:19|20)\d{{2}})'
    
    match = re.search(pola_produksi, teks_full, re.IGNORECASE)
    if match:
        return match.group(1)

    # 5. Fallback: buang kode SPLN & ITP biar nggak ketukar sama tahun 2010/2019
    teks_bersih = re.sub(r'(?:SPLN|ITP)\s*[:.]?\s*[\w./:-]+', '', teks_full, flags=re.IGNORECASE)
    kandidat = re.findall(r'(?<![:/])\b((?:19|20)\d{2})\b', teks_bersih)

    return max(kandidat) if kandidat else "Nggak ketemu"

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
        tahun = cek_tahun_meteran(path_gambar, reader)
        hasil_semua.append((path_gambar.name, tahun))
        print(f"[{i}/{total}] {path_gambar.name} -> {tahun}")

    return hasil_semua

if __name__ == "__main__":
    folder = Path(__file__).resolve().parent
    hasil = cek_banyak_gambar(folder)

    print("\n=== Ringkasan ===")
    for nama_file, tahun in hasil:
        print(f"{nama_file}: {tahun}")