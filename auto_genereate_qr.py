"""
generate_qr_codes.py

Generate QR code untuk SEMUA asset di Assets.xlsx sekaligus, disimpan
ke folder lokal — siap dipakai untuk desain stiker (Canva, dll).

Setiap QR berisi deep link ke halaman asset viewer:
    https://<username>.github.io/asset-viewer/?id=<Asset Number>

Cara pakai:
    1. pip install qrcode[pil] openpyxl
    2. Taruh script ini satu folder dengan Assets.xlsx
    3. Sesuaikan BASE_URL di bawah (ganti USERNAME sesuai punya kamu)
    4. Jalankan: python generate_qr_codes.py
    5. Semua PNG akan muncul di folder "QR_Codes/"
"""

import re
import sys
from pathlib import Path

try:
    import qrcode
    from qrcode.constants import ERROR_CORRECT_H
    import openpyxl
except ImportError:
    print("Library belum terinstall. Jalankan dulu:")
    print("  pip install qrcode[pil] openpyxl")
    sys.exit(1)

# ==== KONFIGURASI ====
EXCEL_FILE = "Assets.xlsx"
BASE_URL = "https://USERNAME.github.io/asset-viewer/?id="  # ganti USERNAME
OUTPUT_FOLDER = "QR_Codes"
ASSET_NUMBER_COLUMN_CANDIDATES = ["asset number", "assetnumber", "asset no", "id"]


def normalize(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def find_asset_number_column(header_row):
    for idx, cell in enumerate(header_row):
        if cell is None:
            continue
        norm = normalize(cell)
        for cand in ASSET_NUMBER_COLUMN_CANDIDATES:
            if norm == normalize(cand):
                return idx
    return None


def main():
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        print("File Excel kosong.")
        return

    header = rows[0]
    col_idx = find_asset_number_column(header)
    if col_idx is None:
        print("Kolom Asset Number tidak ditemukan. Header yang ada:", header)
        return

    out_dir = Path(OUTPUT_FOLDER)
    out_dir.mkdir(exist_ok=True)

    count = 0
    skipped = 0
    for row in rows[1:]:
        if col_idx >= len(row):
            continue
        asset_number = row[col_idx]
        if not asset_number or str(asset_number).strip() == "":
            skipped += 1
            continue

        asset_number = str(asset_number).strip()
        url = BASE_URL + asset_number

        qr = qrcode.QRCode(
            error_correction=ERROR_CORRECT_H,  # tahan sampai ~30% rusak/kotor
            box_size=10,
            border=4,  # quiet zone biar tetap scannable pas dicetak kecil
        )
        qr.add_data(url)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white")

        safe_name = re.sub(r'[\\/*?:"<>|]', "_", asset_number)
        img.save(out_dir / f"{safe_name}.png")
        count += 1

    print(f"Selesai. {count} QR code berhasil dibuat di folder '{OUTPUT_FOLDER}/'.")
    if skipped:
        print(f"{skipped} baris dilewati karena Asset Number kosong.")


if __name__ == "__main__":
    main()