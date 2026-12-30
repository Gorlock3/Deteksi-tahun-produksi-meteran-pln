import os
import certifi
os.environ.setdefault("SSL_CERT_FILE", certifi.where())

import argparse
import csv
from datetime import datetime
import json
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import threading
import time
import cv2
import numpy as np
import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font
from PIL import Image, ImageOps

# ======================== PENGATURAN DEFAULT ========================
BASE_DIR = Path(__file__).resolve().parent
FOLDER_GAMBAR = BASE_DIR / "data_pln"  # Ganti sesuai lokasi folder foto di laptop Anda

NAMA_KLOTER = "kloter_1"   # Bedakan jika dibagi beberapa kloter (mis. kloter_1, kloter_2, ...)
MODE_CEPAT = True          # True = cepat (2x, tanpa cls); False = akurasi maksimal (3x + Pass-2)
MULAI_DARI = 0             # Indeks mulai (0 = dari foto pertama)
MAKS_FOTO = None           # Misal 5000 untuk batasi jumlah, atau None untuk semua foto
JUMLAH_WORKER = 4          # Worker paralel CPU (4 cocok untuk CPU 12-thread & RAM 15 GB; ubah ke 1-2 jika laptop terasa berat)
RESET_CHECKPOINT = False   # Ubah ke True jika ingin hapus checkpoint lama kloter ini dan mulai ulang
# ====================================================================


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


def _perjelas_gambar(img):
    """Naikkan kontras lokal (CLAHE) + ketajaman untuk foto buram/mika pudar."""
    lab = cv2.cvtColor(img, cv2.COLOR_BGR2LAB)
    l, a, b = cv2.split(lab)
    l = cv2.createCLAHE(clipLimit=2.5, tileGridSize=(8, 8)).apply(l)
    merged = cv2.cvtColor(cv2.merge([l, a, b]), cv2.COLOR_LAB2BGR)
    blur = cv2.GaussianBlur(merged, (0, 0), 1.2)
    return cv2.addWeighted(merged, 1.5, blur, -0.5, 0)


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

    hasil_tersaring = []
    for bbox, teks in hasil_ocr:
        y_tengah = sum(p[1] for p in bbox) / len(bbox)
        if batas_y_overlay is not None and y_tengah >= batas_y_overlay - 5:
            continue
        if pola_label_overlay.search(teks) or pola_tanggal_overlay.search(teks):
            continue
        hasil_tersaring.append((bbox, teks))

    return hasil_tersaring


def _ekstrak_tahun_dari_ocr(hasil_tersaring):
    teks_full = " ".join(teks for _, teks in hasil_tersaring)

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

    pola_produksi_2 = (
        rf'\b{kata_prod}[\s:./-]*(?:\d{{1,2}}[\s./-]+)(\d{{2}})\b'
    )
    for match in re.finditer(pola_produksi_2, teks_full, re.IGNORECASE):
        tahun_norm = _normalisasi_tahun_2digit(match.group(1))
        if tahun_norm:
            return tahun_norm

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


def _jalankan_ocr(img_resized, reader, use_cls=True):
    hasil_raw = reader.ocr(img_resized, cls=use_cls)
    hasil_ocr = [
        (item[0], item[1][0])
        for item in ((hasil_raw[0] if hasil_raw else None) or [])
    ]
    return _saring_teks_overlay(hasil_ocr, img_resized.shape[0])


def cek_tahun_meteran(image_path, reader, mode_cepat=True):
    img = _baca_gambar(image_path)
    if img is None:
        return "Gagal baca gambar"

    tinggi, lebar = img.shape[:2]
    sisi_terpanjang = max(tinggi, lebar)
    if mode_cepat:
        if sisi_terpanjang <= 1200:
            skala = 2.0
        elif sisi_terpanjang <= 1600:
            skala = 1.5
        else:
            skala = 1.0
    else:
        if sisi_terpanjang <= 1000:
            skala = 3.0
        elif sisi_terpanjang <= 1600:
            skala = 2.0
        elif sisi_terpanjang < 2500:
            skala = 2500.0 / sisi_terpanjang
        else:
            skala = 1.0

    use_cls = not mode_cepat
    img_pass1 = img if skala == 1.0 else cv2.resize(img, None, fx=skala, fy=skala, interpolation=cv2.INTER_CUBIC)
    tersaring_1 = _jalankan_ocr(img_pass1, reader, use_cls=use_cls)
    tahun = _ekstrak_tahun_dari_ocr(tersaring_1)

    if tahun == "-" and not mode_cepat:
        skala_2 = 4.0 if sisi_terpanjang <= 1000 else skala
        img_pass2 = _perjelas_gambar(
            img if skala_2 == 1.0 else cv2.resize(img, None, fx=skala_2, fy=skala_2, interpolation=cv2.INTER_CUBIC)
        )
        tersaring_2 = _jalankan_ocr(img_pass2, reader, use_cls=use_cls)
        tahun_2 = _ekstrak_tahun_dari_ocr(tersaring_2)
        if tahun_2 != "-":
            tahun = tahun_2

    return tahun


def simpan_ke_excel(hasil_semua, output_path):
    """Simpan hasil dalam mode write_only agar cepat dan hemat RAM."""
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Hasil Meteran")

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = max(
        16, max((len(str(item[0])) for item in hasil_semua), default=0) + 4
    )
    ws.column_dimensions["C"].width = 18

    header_cells = []
    for h in ("No", "ID Pelanggan", "Tahun Produksi"):
        c = WriteOnlyCell(ws, value=h)
        c.font = Font(bold=True)
        header_cells.append(c)
    ws.append(header_cells)

    for no, item in enumerate(hasil_semua, start=1):
        id_pelanggan, tahun = str(item[0]), str(item[1])
        c_id = WriteOnlyCell(ws, value=id_pelanggan)
        c_id.number_format = "@"
        c_tahun = WriteOnlyCell(ws, value=tahun)
        c_tahun.number_format = "@"
        ws.append([no, c_id, c_tahun])

    wb.save(output_path)


def _muat_checkpoint_csv(csv_path):
    tersimpan = {}
    if csv_path and Path(csv_path).exists():
        with open(csv_path, "r", encoding="utf-8", newline="") as f:
            for row in csv.DictReader(f):
                tersimpan[row["id_pelanggan"]] = row["tahun"]
    return tersimpan


def _tambah_checkpoint_csv(batch_baru, csv_path):
    if not csv_path or not batch_baru:
        return
    path_obj = Path(csv_path)
    tulis_header = not path_obj.exists() or path_obj.stat().st_size == 0
    with open(path_obj, "a", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["id_pelanggan", "tahun"])
        if tulis_header:
            writer.writeheader()
        for d in batch_baru:
            writer.writerow({"id_pelanggan": d["id_pelanggan"], "tahun": d["tahun"]})


def _inisialisasi_paddleocr(use_gpu, mode_cepat, cpu_threads=4):
    import paddle.inference as paddle_inference
    from paddleocr import PaddleOCR

    if not use_gpu and not getattr(paddle_inference.create_predictor, "_sudah_dipatch", False):
        _orig = paddle_inference.create_predictor

        def _patched(config):
            if hasattr(config, "switch_ir_optim"):
                config.switch_ir_optim(False)
            return _orig(config)

        _patched._sudah_dipatch = True
        paddle_inference.create_predictor = _patched

    return PaddleOCR(
        use_angle_cls=not mode_cepat,
        lang="en",
        use_gpu=use_gpu,
        show_log=False,
        enable_mkldnn=False,
        cpu_threads=cpu_threads,
        det_limit_side_len=1600 if mode_cepat else 2500,
        det_db_box_thresh=0.4,
        rec_batch_num=16,
    )


def _jalankan_worker(worker_id, daftar_json, shard_csv, mode_cepat, cpu_threads):
    import paddle

    with open(daftar_json, "r", encoding="utf-8") as f:
        daftar_paths = json.load(f)

    pakai_gpu = paddle.device.is_compiled_with_cuda() and paddle.device.cuda.device_count() > 0
    reader = _inisialisasi_paddleocr(pakai_gpu, mode_cepat, cpu_threads=cpu_threads)

    total = len(daftar_paths)
    log_tiap = 1 if total <= 50 else (25 if total <= 1000 else 100)
    batch_csv = []
    terdeteksi = 0
    mulai = time.time()

    for i, path_str in enumerate(daftar_paths, start=1):
        path_gambar = Path(path_str)
        id_pelanggan = path_gambar.stem
        try:
            tahun = cek_tahun_meteran(path_gambar, reader, mode_cepat=mode_cepat)
        except Exception:
            tahun = "-"

        if tahun != "-":
            terdeteksi += 1
        batch_csv.append({"id_pelanggan": id_pelanggan, "tahun": tahun})

        if len(batch_csv) >= 50:
            _tambah_checkpoint_csv(batch_csv, shard_csv)
            batch_csv.clear()

        if i % log_tiap == 0 or i == total:
            durasi = max(0.001, time.time() - mulai)
            kec = i / durasi
            sisa_jam = ((total - i) / kec) / 3600 if kec > 0 else 0
            print(
                f"[Worker {worker_id}] {i}/{total} ({i / total * 100:.1f}%) | "
                f"Terdeteksi: {terdeteksi}/{i} | {kec:.2f} foto/dtk | Sisa: {sisa_jam:.1f} jam",
                flush=True,
            )

    if batch_csv:
        _tambah_checkpoint_csv(batch_csv, shard_csv)


def _alirkan_output(proc):
    for line in proc.stdout:
        print(line, end="", flush=True)


def jalankan_lokal(
    folder_gambar,
    output_excel,
    checkpoint_csv,
    mulai_dari=0,
    maks_foto=None,
    mode_cepat=True,
    jumlah_worker=4,
):
    import paddle

    ekstensi = {".jpg", ".jpeg", ".png", ".bmp", ".webp"}
    folder_path = Path(folder_gambar)
    if not folder_path.exists():
        print(f"Folder tidak ditemukan: {folder_path}")
        return []

    daftar_semua = sorted(
        f for f in folder_path.rglob("*")
        if f.is_file() and f.suffix.lower() in ekstensi
    )
    if not daftar_semua:
        print(f"Tidak ada file gambar di folder: {folder_path}")
        return []

    akhir = (mulai_dari + maks_foto) if maks_foto else None
    daftar_gambar = daftar_semua[mulai_dari:akhir]
    print(f"Total ditemukan: {len(daftar_semua)} foto | Sesi ini: {len(daftar_gambar)} (indeks {mulai_dari}..{mulai_dari + len(daftar_gambar) - 1})")

    sudah_ada = _muat_checkpoint_csv(checkpoint_csv)
    if sudah_ada:
        print(f"Melanjutkan dari checkpoint: {len(sudah_ada)} ID sudah tercatat.")

    belum_diproses = [p for p in daftar_gambar if p.stem not in sudah_ada]
    gpu_count = paddle.device.cuda.device_count() if paddle.device.is_compiled_with_cuda() else 0
    total_baru = len(belum_diproses)

    if belum_diproses:
        label_mode = "Mode Cepat (2x, tanpa cls)" if mode_cepat else "Mode Akurasi Maksimal (3x + Pass-2)"
        worker_aktif = max(1, min(jumlah_worker, total_baru))

        if worker_aktif >= 2 and total_baru >= 10 and gpu_count == 0:
            cpu_total = os.cpu_count() or 4
            threads_per_worker = max(1, cpu_total // worker_aktif)
            print(f"Pre-cache model PaddleOCR sebelum menjalankan {worker_aktif} worker CPU paralel ({label_mode})...")
            _inisialisasi_paddleocr(use_gpu=False, mode_cepat=mode_cepat, cpu_threads=threads_per_worker)

            shard_paths = [[] for _ in range(worker_aktif)]
            for idx, p in enumerate(belum_diproses):
                shard_paths[idx % worker_aktif].append(str(p))

            ckpt_path = Path(checkpoint_csv)
            shard_csvs = [ckpt_path.with_name(f"{ckpt_path.stem}_w{w}.csv") for w in range(worker_aktif)]
            shard_jsons = [Path(tempfile.gettempdir()) / f"pln_lokal_{ckpt_path.stem}_w{w}.json" for w in range(worker_aktif)]
            for sc in shard_csvs:
                if sc.exists():
                    sc.unlink()

            procs = []
            threads = []
            for w in range(worker_aktif):
                if not shard_paths[w]:
                    continue
                shard_jsons[w].write_text(json.dumps(shard_paths[w]), encoding="utf-8")
                env = os.environ.copy()
                env["OMP_NUM_THREADS"] = str(threads_per_worker)
                env["MKL_NUM_THREADS"] = str(threads_per_worker)
                pr = subprocess.Popen(
                    [
                        sys.executable,
                        str(Path(__file__).resolve()),
                        "--_worker",
                        str(w),
                        str(shard_jsons[w]),
                        str(shard_csvs[w]),
                        "1" if mode_cepat else "0",
                        str(threads_per_worker),
                    ],
                    env=env,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True,
                    bufsize=1,
                )
                th = threading.Thread(target=_alirkan_output, args=(pr,), daemon=True)
                th.start()
                procs.append(pr)
                threads.append(th)

            try:
                for pr in procs:
                    rc = pr.wait()
                    if rc != 0:
                        raise RuntimeError(f"Worker keluar dengan kode error {rc}")
                for th in threads:
                    th.join(timeout=5)
            finally:
                # Tetap simpan progres shard yang sudah sempat selesai jika user menekan Ctrl+C
                tambahan = []
                for w in range(worker_aktif):
                    if shard_jsons[w].exists():
                        shard_jsons[w].unlink()
                    sc = shard_csvs[w]
                    if sc.exists():
                        for k, v in _muat_checkpoint_csv(sc).items():
                            tambahan.append({"id_pelanggan": k, "tahun": v})
                            sudah_ada[k] = v
                        sc.unlink()
                _tambah_checkpoint_csv(tambahan, checkpoint_csv)
        else:
            pakai_gpu = gpu_count > 0
            device_label = f"GPU ({paddle.device.cuda.get_device_name(0)})" if pakai_gpu else "CPU (1 worker)"
            print(f"Menjalankan PaddleOCR di {device_label} | {label_mode}")
            reader = _inisialisasi_paddleocr(pakai_gpu, mode_cepat)

            log_tiap = 1 if total_baru <= 50 else (25 if total_baru <= 1000 else 100)
            batch_csv = []
            terdeteksi_baru = 0
            mulai = time.time()

            try:
                for i, path_gambar in enumerate(belum_diproses, start=1):
                    id_pelanggan = path_gambar.stem
                    try:
                        tahun = cek_tahun_meteran(path_gambar, reader, mode_cepat=mode_cepat)
                    except Exception:
                        tahun = "-"

                    if tahun != "-":
                        terdeteksi_baru += 1
                    sudah_ada[id_pelanggan] = tahun
                    batch_csv.append({"id_pelanggan": id_pelanggan, "tahun": tahun})

                    if len(batch_csv) >= 50:
                        _tambah_checkpoint_csv(batch_csv, checkpoint_csv)
                        batch_csv.clear()

                    if total_baru <= 50:
                        print(f"[{i}/{total_baru}] {path_gambar.name} -> {tahun}")
                    elif i % log_tiap == 0 or i == total_baru:
                        durasi = max(0.001, time.time() - mulai)
                        kec = i / durasi
                        sisa_jam = ((total_baru - i) / kec) / 3600 if kec > 0 else 0
                        print(
                            f"[{i}/{total_baru}] {i / total_baru * 100:.1f}% | Terdeteksi: {terdeteksi_baru}/{i} "
                            f"| {kec:.2f} foto/dtk | Estimasi sisa: {sisa_jam:.1f} jam"
                        )
            finally:
                if batch_csv:
                    _tambah_checkpoint_csv(batch_csv, checkpoint_csv)

    semua = _muat_checkpoint_csv(checkpoint_csv)
    if semua:
        hasil_tabel = list(semua.items())
        simpan_ke_excel(hasil_tabel, output_excel)
        terdeteksi = sum(1 for _, t in hasil_tabel if t != "-")
        print(f"\nHasil Excel disimpan ke: {Path(output_excel).resolve()} ({terdeteksi}/{len(hasil_tabel)} terdeteksi)")

    return [(p.stem, sudah_ada.get(p.stem, "-")) for p in daftar_gambar]


def gabungkan_kloter(folder_kerja, output_gabungan=None):
    folder_kerja = Path(folder_kerja)
    daftar_csv = sorted(folder_kerja.glob("hasil_meteran_*_checkpoint.csv"))
    if not daftar_csv:
        print(f"Belum ada file checkpoint di {folder_kerja}")
        return

    gabungan = {}
    for csv_file in daftar_csv:
        data_kloter = _muat_checkpoint_csv(csv_file)
        print(f"Membaca {csv_file.name}: {len(data_kloter)} baris")
        for id_pel, tahun in data_kloter.items():
            if id_pel not in gabungan or (gabungan[id_pel] == "-" and tahun != "-"):
                gabungan[id_pel] = tahun

    hasil_gabungan = sorted(gabungan.items(), key=lambda x: x[0])
    out_path = Path(output_gabungan) if output_gabungan else (folder_kerja / "hasil_meteran_GABUNGAN.xlsx")
    simpan_ke_excel(hasil_gabungan, out_path)
    terdeteksi_total = sum(1 for _, t in hasil_gabungan if t != "-")
    print(f"\nSelesai! Total digabung: {len(hasil_gabungan)} ID ({terdeteksi_total} terdeteksi)")
    print(f"File final tersimpan di: {out_path.resolve()}")


def _parse_args():
    parser = argparse.ArgumentParser(description="Deteksi Tahun Produksi Meteran PLN (Lokal)")
    parser.add_argument("--folder", type=str, default=str(FOLDER_GAMBAR), help="Folder berisi foto meteran")
    parser.add_argument("--kloter", type=str, default=NAMA_KLOTER, help="Nama kloter (untuk nama file output/checkpoint)")
    parser.add_argument("--mulai", type=int, default=MULAI_DARI, help="Indeks foto mulai")
    parser.add_argument("--maks", type=int, default=MAKS_FOTO, help="Maksimal jumlah foto yang diproses")
    parser.add_argument("--worker", type=int, default=JUMLAH_WORKER, help="Jumlah worker CPU paralel")
    parser.add_argument("--maksimal", action="store_true", help="Gunakan Mode Akurasi Maksimal (3x + Pass-2)")
    parser.add_argument("--reset", action="store_true", help="Hapus checkpoint lama kloter ini sebelum mulai")
    parser.add_argument("--gabung", action="store_true", help="Gabungkan semua hasil_meteran_*_checkpoint.csv jadi 1 Excel")
    parser.add_argument("--_worker", nargs=5, help=argparse.SUPPRESS)
    return parser.parse_args()


if __name__ == "__main__":
    args = _parse_args()

    if args._worker:
        w_id, j_path, s_csv, m_cepat, c_threads = args._worker
        _jalankan_worker(int(w_id), j_path, s_csv, m_cepat == "1", int(c_threads))
        sys.exit(0)

    if args.gabung:
        gabungkan_kloter(BASE_DIR)
        sys.exit(0)

    kloter_aman = re.sub(r"[^A-Za-z0-9_-]+", "_", args.kloter.strip()) or "kloter_1"
    mode_cepat = False if args.maksimal else MODE_CEPAT
    reset_ckpt = args.reset or RESET_CHECKPOINT

    checkpoint_csv = BASE_DIR / f"hasil_meteran_{kloter_aman}_checkpoint.csv"
    output_excel = BASE_DIR / f"hasil_meteran_{kloter_aman}.xlsx"

    if reset_ckpt and checkpoint_csv.exists():
        checkpoint_csv.unlink()
        print(f"Checkpoint lama dihapus: {checkpoint_csv}")

    print(f"Folder foto: {Path(args.folder).resolve()}")
    print(f"Kloter: {kloter_aman} | Checkpoint: {checkpoint_csv.name}")

    hasil = jalankan_lokal(
        folder_gambar=args.folder,
        output_excel=output_excel,
        checkpoint_csv=checkpoint_csv,
        mulai_dari=args.mulai,
        maks_foto=args.maks,
        mode_cepat=mode_cepat,
        jumlah_worker=args.worker,
    )

    if hasil:
        print("\n=== Ringkasan (10 data pertama) ===")
        for no, (id_pel, tahun) in enumerate(hasil[:10], start=1):
            print(f"{no}. {id_pel}: {tahun}")
        if len(hasil) > 10:
            print(f"... total {len(hasil)} data sesi ini.")
