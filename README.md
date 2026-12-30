# Panduan Menjalankan Deteksi Tahun Produksi Meteran PLN

Proyek ini membaca foto meteran PLN menggunakan **PaddleOCR**, menyaring kode standar (`SPLN`, `ITP`, `PKTN`, `SNI`, `IEC`, `LMK`) serta watermark `Tanggal` kamera di bagian bawah foto, lalu menyimpan hasilnya ke file Excel (`.xlsx`). Jika tahun produksi tidak terlihat atau tidak terbaca, hasilnya diisi `-`.

---

## Daftar File Utama

| File | Kegunaan |
| :--- | :--- |
| `pln_lokal.py` | **Rekomendasi untuk laptop/PC lokal** (multi-worker CPU paralel, checkpoint append CSV, auto-resume, gabung kloter) |
| `pln_colab_v2.ipynb` | Untuk **Google Colab** (GPU/CPU otomatis, koneksi Google Drive + ekstrak `.zip.001`–`.004`, viewer interaktif, bagi kloter) |
| `pln_kaggle.ipynb` | Untuk **Kaggle Notebooks** (dukungan **2× T4 GPU paralel**, ekstrak ke `/tmp`, output di `/kaggle/working`, bagi kloter) |
| `pln.py` | Versi lokal sederhana untuk 1 folder kecil |

---

## 1. Cara Menjalankan di Laptop/PC Lokal (`pln_lokal.py`)

### A. Persiapan (sekali saja)
1. Pastikan Python 3.10–3.13 sudah terpasang, lalu install library yang dibutuhkan:
   ```powershell
   pip install paddlepaddle "paddleocr>=2.9,<3.0" openpyxl pillow opencv-python certifi
   ```
2. Jika foto masih di dalam arsip 4 bagian (`202612.zip.001` – `202612.zip.004`):
   - Klik kanan `202612.zip.001` → **7-Zip / WinRAR → Extract Here** (pastikan `.001` sampai `.004` berada di folder yang sama saat mengekstrak).
3. Pastikan nama file foto sesuai dengan ID pelanggan (misal `141000000003.jpg`), karena kolom **ID Pelanggan** diambil dari nama file.

### B. Menjalankan Skrip Lokal
Buka terminal (PowerShell / CMD) di folder proyek, lalu pilih salah satu cara berikut:

1. **Cara paling cepat (folder foto ada di `data_pln` di sebelah `pln_lokal.py`):**
   ```powershell
   python pln_lokal.py
   ```
2. **Jika folder foto ada di lokasi lain (misal `D:\Foto_Meteran_202612`):**
   ```powershell
   python pln_lokal.py --folder "D:\Foto_Meteran_202612"
   ```
3. **Jika ingin membagi kloter / membatasi jumlah foto:**
   ```powershell
   python pln_lokal.py --folder "D:\Foto_Meteran_202612" --kloter kloter_1 --mulai 0 --maks 118500 --worker 4
   ```
   - `--kloter` : nama kloter untuk membedakan file output (`hasil_meteran_<kloter>.xlsx` & `_checkpoint.csv`).
   - `--mulai` : indeks foto awal (mulai dari `0`).
   - `--maks` : jumlah maksimal foto yang diproses pada sesi tersebut.
   - `--worker` : jumlah worker CPU paralel (default `4`; turunkan ke `2` jika laptop terasa berat).
4. **Mode Akurasi Maksimal (`3×` + Pass-2 CLAHE, lebih lambat):**
   ```powershell
   python pln_lokal.py --folder "D:\Foto_Meteran_202612" --maksimal
   ```
5. **Menghapus checkpoint lama dan mulai ulang dari awal untuk kloter tersebut:**
   ```powershell
   python pln_lokal.py --kloter kloter_1 --reset
   ```
6. **Menggabungkan semua hasil kloter (`hasil_meteran_*_checkpoint.csv`) menjadi 1 file Excel:**
   ```powershell
   python pln_lokal.py --gabung
   ```
   Hasil gabungan tersimpan di `hasil_meteran_GABUNGAN.xlsx`.

### C. Berhenti & Lanjut Kapan Saja
- Anda bisa menekan **`Ctrl + C`** kapan saja untuk menghentikan proses; progres terakhir sudah tersimpan otomatis di `hasil_meteran_<kloter>_checkpoint.csv`.
- Saat menjalankan perintah yang sama lagi (tanpa `--reset`), skrip otomatis **melanjutkan dari foto yang belum diproses**.

---

## 2. Cara Menjalankan di Google Colab (`pln_colab_v2.ipynb`)

1. Buka folder `foto meteran` di Google Drive → klik kanan → **Organize → Add shortcut → My Drive** (agar tidak terkena error `403` saat mengunduh lewat Drive API).
2. Buka [Google Colab](https://colab.research.google.com/) → **File → Upload notebook** → pilih `pln_colab_v2.ipynb`.
3. Aktifkan GPU: menu **Runtime → Change runtime type → T4 GPU** (atau L4/G4) → **Save**.
4. Jalankan sel secara berurutan:
   - **Bagian 1**: Install library & `p7zip-full`.
   - **Bagian 2**: Muat fungsi deteksi & ekspor Excel.
   - **Bagian 3**: Mount Google Drive & ekstrak `202612.zip.001`–`.004` ke `/content/data_pln`.
   - **Bagian 4**: Atur kloter lalu jalankan deteksi. Contoh jika dikerjakan **ber-3** (~355.000 foto):
     - Orang 1: `NAMA_KLOTER = "kloter_1"`, `MULAI_DARI = 0`, `MAKS_FOTO = 118500`
     - Orang 2: `NAMA_KLOTER = "kloter_2"`, `MULAI_DARI = 118500`, `MAKS_FOTO = 118500`
     - Orang 3: `NAMA_KLOTER = "kloter_3"`, `MULAI_DARI = 237000`, `MAKS_FOTO = None`
   - **Bagian 5**: Viewer interaktif untuk cek foto, filter hasil `-`, dan koreksi manual ke Excel.
   - **Bagian 6**: Jalankan sekali setelah semua kloter selesai untuk menggabungkan menjadi `hasil_meteran_202612_GABUNGAN.xlsx`.

---

## 3. Cara Menjalankan di Kaggle (`pln_kaggle.ipynb`)

1. Upload `202612.zip.001`–`.004` sekali sebagai **Kaggle Private Dataset** (bisa di-share ke 4 teman lainnya agar tidak upload berulang).
2. Import `pln_kaggle.ipynb` di Kaggle, lalu di panel kanan atur:
   - **Accelerator:** `GPU T4 x2`
   - **Internet:** `ON`
   - **Add Input:** tambahkan Dataset yang sudah di-upload.
3. Atur `NAMA_KLOTER`, `MULAI_DARI`, dan `MAKS_FOTO` di **Bagian 4** (contoh bagi **ber-5** untuk ~355.486 foto):
   - Orang 1: `NAMA_KLOTER = "kloter_1"`, `MULAI_DARI = 0`, `MAKS_FOTO = 71100`
   - Orang 2: `NAMA_KLOTER = "kloter_2"`, `MULAI_DARI = 71100`, `MAKS_FOTO = 71100`
   - Orang 3: `NAMA_KLOTER = "kloter_3"`, `MULAI_DARI = 142200`, `MAKS_FOTO = 71100`
   - Orang 4: `NAMA_KLOTER = "kloter_4"`, `MULAI_DARI = 213300`, `MAKS_FOTO = 71100`
   - Orang 5: `NAMA_KLOTER = "kloter_5"`, `MULAI_DARI = 284400`, `MAKS_FOTO = None`
   Lalu jalankan langsung atau klik **Save & Run All** (berjalan di background hingga 12 jam per sesi, kuota 30 jam/minggu).
4. Hasil tersimpan di `/kaggle/working/hasil_meteran_<kloter>.xlsx` dan dapat digabung lewat **Bagian 6** menjadi `hasil_meteran_202612_GABUNGAN.xlsx`.

---

## Catatan & Pemecahan Masalah
- **Error `PermissionError` saat menyimpan Excel di Windows:** tutup dulu file `hasil_meteran_*.xlsx` yang sedang terbuka di Microsoft Excel lalu jalankan ulang.
- **Ingin mengulang dari awal tanpa checkpoint lama:** hapus file `hasil_meteran_<kloter>_checkpoint.csv` (atau pakai `--reset` / `RESET_CHECKPOINT = True`).
- **Banyak hasil `-`:** biasanya terjadi pada foto beresolusi rendah/terkompresi, mika kusam, atau bagian label tahun tertutup spidol/stiker/watermark.
