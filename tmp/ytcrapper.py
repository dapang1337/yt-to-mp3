#!/usr/bin/env python3
"""
YouTube keyword scraper -> Excel (.xlsx)

Kolom output:
    A: Judul Video | B: Akun YouTube | C: Kategori | D: Link YouTube

Cara pakai:
    python yt_keyword_scraper.py -k "belajar python" -n 50 -o hasil.xlsx
    python yt_keyword_scraper.py -k "lagu santai" "podcast bisnis" -n 30     # banyak keyword
    python yt_keyword_scraper.py --keywords-file keywords.txt -n 100         # keyword dari file txt
    python yt_keyword_scraper.py                                             # mode interaktif

Kebutuhan:
    pip install -U yt-dlp openpyxl
"""

import argparse
import re
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

try:
    import yt_dlp
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Library belum lengkap. Jalankan: pip install -U yt-dlp openpyxl")

HEADERS = ["Judul Video", "Akun YouTube", "Kategori", "Link YouTube"]
ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def clean(text) -> str:
    """Hapus karakter kontrol yang tidak boleh ada di sel Excel."""
    return ILLEGAL_XLSX_CHARS.sub("", str(text)) if text else ""


def search_videos(keyword: str, limit: int, by_date: bool) -> list[dict]:
    """Cari video berdasarkan keyword (cepat, tanpa detail kategori)."""
    prefix = "ytsearchdate" if by_date else "ytsearch"
    opts = {"quiet": True, "no_warnings": True, "extract_flat": True, "skip_download": True}
    with yt_dlp.YoutubeDL(opts) as ydl:
        info = ydl.extract_info(f"{prefix}{limit}:{keyword}", download=False)
    return [e for e in (info or {}).get("entries", []) if e and e.get("id")]


def fetch_detail(video_id: str) -> dict:
    """Ambil detail satu video (termasuk kategori)."""
    opts = {"quiet": True, "no_warnings": True, "skip_download": True, "noplaylist": True}
    with yt_dlp.YoutubeDL(opts) as ydl:
        return ydl.extract_info(f"https://www.youtube.com/watch?v={video_id}", download=False)


def build_row(video_id: str, flat: dict, detail: dict | None) -> list[str]:
    src = detail or flat
    title = src.get("title") or flat.get("title") or "-"
    channel = src.get("channel") or src.get("uploader") or flat.get("channel") or flat.get("uploader") or "-"
    categories = (detail or {}).get("categories") or []
    category = ", ".join(categories) if categories else "-"
    link = f"https://www.youtube.com/watch?v={video_id}"
    return [clean(title), clean(channel), clean(category), link]


def collect(keywords: list[str], limit: int, by_date: bool, fast: bool, workers: int) -> list[list[str]]:
    # 1) Cari semua video dari semua keyword, buang duplikat berdasarkan video id
    flat_by_id: dict[str, dict] = {}
    for kw in keywords:
        print(f"Mencari: '{kw}' (maks {limit} video)...")
        try:
            results = search_videos(kw, limit, by_date)
        except Exception as e:
            print(f"  ✘ Gagal mencari '{kw}': {str(e).splitlines()[0]}")
            continue
        new = 0
        for entry in results:
            if entry["id"] not in flat_by_id:
                flat_by_id[entry["id"]] = entry
                new += 1
        print(f"  ✔ {len(results)} hasil ({new} baru)")

    if not flat_by_id:
        return []

    ids = list(flat_by_id)
    details: dict[str, dict | None] = {}

    # 2) Ambil kategori (butuh request per video, dibuat paralel)
    if fast:
        print("\nMode cepat: kategori dilewati.")
    else:
        print(f"\nMengambil detail & kategori untuk {len(ids)} video...")
        done = 0
        with ThreadPoolExecutor(max_workers=workers) as pool:
            futures = {pool.submit(fetch_detail, vid): vid for vid in ids}
            for fut in as_completed(futures):
                vid = futures[fut]
                try:
                    details[vid] = fut.result()
                except Exception:
                    details[vid] = None  # tetap dimasukkan dengan data dasar
                done += 1
                if done % 10 == 0 or done == len(ids):
                    print(f"  {done}/{len(ids)} selesai")

    # 3) Susun baris sesuai urutan hasil pencarian
    return [build_row(vid, flat_by_id[vid], details.get(vid)) for vid in ids]


def save_excel(rows: list[list[str]], output: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Hasil Pencarian"

    ws.append(HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="C00000")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in rows:
        ws.append(row)
        link_cell = ws.cell(row=ws.max_row, column=4)
        link_cell.hyperlink = row[3]
        link_cell.font = Font(color="0563C1", underline="single")

    widths = [60, 30, 22, 48]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def load_keywords(args) -> list[str]:
    keywords = list(args.keywords or [])
    if args.keywords_file:
        path = Path(args.keywords_file).expanduser()
        if not path.is_file():
            sys.exit(f"File keyword tidak ditemukan: {path}")
        with path.open("r", encoding="utf-8-sig") as f:
            keywords += [l.strip() for l in f if l.strip() and not l.startswith("#")]
    if not keywords:
        raw = input("Masukkan keyword (pisahkan dengan koma jika lebih dari satu): ")
        keywords = [k.strip() for k in raw.split(",") if k.strip()]
    return keywords


def main():
    p = argparse.ArgumentParser(description="Scraper link video YouTube berdasarkan keyword -> Excel.")
    p.add_argument("-k", "--keywords", nargs="+", help="Satu atau lebih keyword (pakai tanda kutip jika ada spasi)")
    p.add_argument("--keywords-file", help="File txt berisi keyword, satu per baris")
    p.add_argument("-n", "--limit", type=int, default=None, help="Jumlah video per keyword (default: 25)")
    p.add_argument("-o", "--output", help="Nama/path file Excel output (default: youtube_hasil_<waktu>.xlsx)")
    p.add_argument("--date", action="store_true", help="Urutkan hasil pencarian berdasarkan upload terbaru")
    p.add_argument("--fast", action="store_true", help="Lewati pengambilan kategori (jauh lebih cepat)")
    p.add_argument("--workers", type=int, default=5, help="Jumlah thread paralel untuk ambil detail (default: 5)")
    args = p.parse_args()

    keywords = load_keywords(args)
    if not keywords:
        sys.exit("Keyword tidak boleh kosong.")

    limit = args.limit
    if limit is None:
        raw = input("Jumlah video per keyword (default 25): ").strip()
        limit = int(raw) if raw.isdigit() and int(raw) > 0 else 25

    output = Path(args.output).expanduser() if args.output else Path(
        f"youtube_hasil_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    )
    if output.suffix.lower() != ".xlsx":
        output = output.with_suffix(".xlsx")

    rows = collect(keywords, limit, args.date, args.fast, max(1, args.workers))
    if not rows:
        sys.exit("Tidak ada video yang ditemukan.")

    save_excel(rows, output)
    print(f"\n✔ Selesai! {len(rows)} video disimpan di: {output.resolve()}")


if __name__ == "__main__":
    main()