#!/usr/bin/env python3
"""
YT Tool: satu skrip untuk cari video YouTube dan download MP3 secara massal.

Perintah:
    search    Cari video berdasarkan keyword -> simpan ke Excel
    download  Download MP3 dari file txt atau Excel (.xlsx) berisi link YouTube
    auto      Cari berdasarkan keyword -> simpan Excel -> langsung download semuanya sebagai MP3

Contoh:
    python yt_tool.py search   -k "belajar python" -n 50 -o hasil.xlsx
    python yt_tool.py download -i links.txt -o ./hasil_mp3 -b 320
    python yt_tool.py download -i hasil.xlsx -o ./hasil_mp3        # link diambil dari Excel
    python yt_tool.py auto     -k "lagu santai" "podcast bisnis" -n 20 -o ./musik
    python yt_tool.py                          # tanpa perintah = menu interaktif

Kebutuhan:
    pip install -U yt-dlp openpyxl
    ffmpeg harus terpasang di PATH (hanya untuk download/auto)
"""

from __future__ import annotations

import argparse
import re
import shutil
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

try:
    import yt_dlp
except ImportError:
    sys.exit("yt-dlp belum terpasang. Jalankan: pip install -U yt-dlp openpyxl")

HEADERS = ["Judul Video", "Akun YouTube", "Kategori", "Link YouTube"]
ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
YOUTUBE_URL_RE = re.compile(r"https?://(?:www\.|m\.|music\.)?(?:youtube\.com|youtu\.be)/[^\s\"'<>]+", re.I)
DEFAULT_LIMIT = 25
DEFAULT_OUTPUT_DIR = "downloads"


# ----------------------------------------------------------------------------
# Helper umum
# ----------------------------------------------------------------------------
def ask(prompt: str, default: str | None = None) -> str:
    suffix = f" (default: {default})" if default else ""
    value = input(f"{prompt}{suffix}: ").strip().strip('"')
    return value or (default or "")


def clean(text) -> str:
    """Hapus karakter kontrol yang tidak boleh ada di sel Excel."""
    return ILLEGAL_XLSX_CHARS.sub("", str(text)) if text else ""


def read_lines(path: Path) -> list[str]:
    """Baca file txt: abaikan baris kosong & komentar (#), buang duplikat, urutan dijaga."""
    items, seen = [], set()
    with path.open("r", encoding="utf-8-sig") as f:
        for line in f:
            value = line.strip()
            if value and not value.startswith("#") and value not in seen:
                seen.add(value)
                items.append(value)
    return items


def read_links_from_excel(path: Path) -> list[str]:
    """
    Ambil semua link YouTube dari file Excel (.xlsx/.xlsm).
    Semua sheet dan semua sel dipindai: teks sel, rumus HYPERLINK(), dan hyperlink tertanam
    (teks yang tampil boleh berbeda dari alamat tujuannya). Duplikat dibuang, urutan dijaga.
    """
    try:
        from openpyxl import load_workbook
    except ImportError:
        sys.exit("openpyxl belum terpasang. Jalankan: pip install -U openpyxl")

    try:
        wb = load_workbook(path)
    except Exception as e:
        sys.exit(f"Gagal membuka file Excel: {e}")

    links, seen = [], set()

    def add(text) -> None:
        for url in YOUTUBE_URL_RE.findall(str(text)):
            url = url.rstrip(").,;")
            if url not in seen:
                seen.add(url)
                links.append(url)

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.hyperlink is not None and cell.hyperlink.target:
                    add(cell.hyperlink.target)
                if isinstance(cell.value, str):
                    add(cell.value)
    wb.close()
    return links


def read_links(path: Path) -> list[str]:
    """Baca link dari .txt (satu per baris) atau Excel (.xlsx/.xlsm), sesuai ekstensi file."""
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        print(f"Membaca link dari Excel: {path.name}")
        return read_links_from_excel(path)
    if suffix == ".xls":
        sys.exit("Format .xls (Excel lama) tidak didukung. Simpan ulang sebagai .xlsx lalu coba lagi.")
    print(f"Membaca link dari teks: {path.name}")
    return read_lines(path)


def ensure_ffmpeg():
    if shutil.which("ffmpeg") is None:
        sys.exit("ffmpeg tidak ditemukan di PATH. Install ffmpeg terlebih dahulu (lihat README).")


# ----------------------------------------------------------------------------
# Pencarian (keyword -> daftar video)
# ----------------------------------------------------------------------------
def search_videos(keyword: str, limit: int, by_date: bool) -> list[dict]:
    prefix = "ytsearchdate" if by_date else "ytsearch"
    opts = {"quiet": True, "no_warnings": True, "extract_flat": True, "skip_download": True}
    with yt_dlp.YoutubeDL(opts) as ydl:
        info = ydl.extract_info(f"{prefix}{limit}:{keyword}", download=False)
    return [e for e in (info or {}).get("entries", []) if e and e.get("id")]


def fetch_detail(video_id: str) -> dict:
    opts = {"quiet": True, "no_warnings": True, "skip_download": True, "noplaylist": True}
    with yt_dlp.YoutubeDL(opts) as ydl:
        return ydl.extract_info(f"https://www.youtube.com/watch?v={video_id}", download=False)


def build_row(video_id: str, flat: dict, detail: dict | None) -> list[str]:
    src = detail or flat
    title = src.get("title") or flat.get("title") or "-"
    channel = (src.get("channel") or src.get("uploader")
               or flat.get("channel") or flat.get("uploader") or "-")
    categories = (detail or {}).get("categories") or []
    category = ", ".join(categories) if categories else "-"
    return [clean(title), clean(channel), clean(category), f"https://www.youtube.com/watch?v={video_id}"]


def collect_rows(keywords: list[str], limit: int, by_date: bool, fast: bool, workers: int) -> list[list[str]]:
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
                    details[vid] = None
                done += 1
                if done % 10 == 0 or done == len(ids):
                    print(f"  {done}/{len(ids)} selesai")

    return [build_row(vid, flat_by_id[vid], details.get(vid)) for vid in ids]


def save_excel(rows: list[list[str]], output: Path):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        sys.exit("openpyxl belum terpasang. Jalankan: pip install -U openpyxl")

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

    for i, width in enumerate([60, 30, 22, 48], start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


# ----------------------------------------------------------------------------
# Download MP3
# ----------------------------------------------------------------------------
def download_all(links: list[str], output_dir: Path, bitrate: str, allow_playlist: bool):
    opts = {
        "format": "bestaudio/best",
        "outtmpl": str(output_dir / "%(title)s.%(ext)s"),  # nama file = judul video
        "windowsfilenames": True,
        "noplaylist": not allow_playlist,
        "postprocessors": [{
            "key": "FFmpegExtractAudio",
            "preferredcodec": "mp3",
            "preferredquality": bitrate,
        }],
        "quiet": True,
        "no_warnings": True,
        "noprogress": True,
    }
    success, failed = [], []
    total = len(links)
    with yt_dlp.YoutubeDL(opts) as ydl:
        for idx, url in enumerate(links, start=1):
            print(f"[{idx}/{total}] Memproses: {url}")
            try:
                info = ydl.extract_info(url, download=True)
                title = (info or {}).get("title", "(tanpa judul)")
                print(f"    ✔ Selesai: {title}.mp3")
                success.append(url)
            except Exception as e:
                msg = str(e).splitlines()[0] if str(e) else repr(e)
                print(f"    ✘ Gagal: {msg}")
                failed.append((url, msg))
    return success, failed


def run_download(links: list[str], output_dir: Path, bitrate: str, allow_playlist: bool):
    ensure_ffmpeg()
    output_dir.mkdir(parents=True, exist_ok=True)
    print(f"\nMengunduh {len(links)} link ke: {output_dir.resolve()}\n")
    success, failed = download_all(links, output_dir, bitrate, allow_playlist)

    print("\n===== RINGKASAN DOWNLOAD =====")
    print(f"Berhasil : {len(success)}")
    print(f"Gagal    : {len(failed)}")
    if failed:
        failed_file = output_dir / "failed_links.txt"
        failed_file.write_text("\n".join(url for url, _ in failed) + "\n", encoding="utf-8")
        print(f"Link gagal disimpan di: {failed_file} (bisa dipakai ulang sebagai input)")


# ----------------------------------------------------------------------------
# Perintah (subcommand)
# ----------------------------------------------------------------------------
def get_keywords(args) -> list[str]:
    keywords = list(args.keywords or [])
    if args.keywords_file:
        path = Path(args.keywords_file).expanduser()
        if not path.is_file():
            sys.exit(f"File keyword tidak ditemukan: {path}")
        keywords += read_lines(path)
    if not keywords:
        raw = ask("Masukkan keyword (pisahkan dengan koma jika lebih dari satu)")
        keywords = [k.strip() for k in raw.split(",") if k.strip()]
    if not keywords:
        sys.exit("Keyword tidak boleh kosong.")
    return keywords


def get_limit(args) -> int:
    if args.limit:
        return args.limit
    raw = ask("Jumlah video per keyword", str(DEFAULT_LIMIT))
    return int(raw) if raw.isdigit() and int(raw) > 0 else DEFAULT_LIMIT


def cmd_search(args):
    keywords = get_keywords(args)
    limit = get_limit(args)
    output = Path(args.output).expanduser() if args.output else Path(
        f"youtube_hasil_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    if output.suffix.lower() != ".xlsx":
        output = output.with_suffix(".xlsx")

    rows = collect_rows(keywords, limit, args.date, args.fast, max(1, args.workers))
    if not rows:
        sys.exit("Tidak ada video yang ditemukan.")
    save_excel(rows, output)
    print(f"\n✔ Selesai! {len(rows)} video disimpan di: {output.resolve()}")


def cmd_download(args):
    input_path = args.input or ask("Path file txt atau Excel (.xlsx) berisi link")
    output_path = args.output or ask("Folder output MP3", DEFAULT_OUTPUT_DIR)

    txt_path = Path(input_path).expanduser()
    if not txt_path.is_file():
        sys.exit(f"File input tidak ditemukan: {txt_path}")
    links = read_links(txt_path)
    if not links:
        sys.exit("Tidak ada link YouTube yang ditemukan di file input.")

    run_download(links, Path(output_path).expanduser(), args.bitrate, args.playlist)


def cmd_auto(args):
    ensure_ffmpeg()
    keywords = get_keywords(args)
    limit = get_limit(args)
    output_dir = Path(args.output or ask("Folder output (MP3 + Excel)", DEFAULT_OUTPUT_DIR)).expanduser()

    rows = collect_rows(keywords, limit, args.date, args.fast, max(1, args.workers))
    if not rows:
        sys.exit("Tidak ada video yang ditemukan.")

    excel_path = output_dir / f"hasil_pencarian_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    save_excel(rows, excel_path)
    print(f"\n✔ Daftar video disimpan di: {excel_path.resolve()}")

    run_download([r[3] for r in rows], output_dir, args.bitrate, False)


# ----------------------------------------------------------------------------
# CLI
# ----------------------------------------------------------------------------
def build_parser() -> argparse.ArgumentParser:
    search_opts = argparse.ArgumentParser(add_help=False)
    search_opts.add_argument("-k", "--keywords", nargs="+", help="Satu atau lebih keyword (pakai kutip jika ada spasi)")
    search_opts.add_argument("--keywords-file", help="File txt berisi keyword, satu per baris")
    search_opts.add_argument("-n", "--limit", type=int, help=f"Jumlah video per keyword (default: {DEFAULT_LIMIT})")
    search_opts.add_argument("--date", action="store_true", help="Urutkan hasil berdasarkan upload terbaru")
    search_opts.add_argument("--fast", action="store_true", help="Lewati pengambilan kategori (lebih cepat)")
    search_opts.add_argument("--workers", type=int, default=5, help="Thread paralel untuk ambil detail (default: 5)")

    bitrate_opt = argparse.ArgumentParser(add_help=False)
    bitrate_opt.add_argument("-b", "--bitrate", default="192", help="Bitrate MP3 dalam kbps (default: 192)")

    parser = argparse.ArgumentParser(
        description="Cari video YouTube ke Excel dan download MP3 secara massal.")
    sub = parser.add_subparsers(dest="command")

    p_search = sub.add_parser("search", parents=[search_opts],
                              help="Cari video berdasarkan keyword dan simpan ke Excel")
    p_search.add_argument("-o", "--output", help="File Excel output (default: youtube_hasil_<waktu>.xlsx)")
    p_search.set_defaults(func=cmd_search)

    p_dl = sub.add_parser("download", parents=[bitrate_opt],
                          help="Download MP3 dari file txt atau Excel berisi link")
    p_dl.add_argument("-i", "--input", help="File .txt (satu link per baris) atau .xlsx berisi link YouTube")
    p_dl.add_argument("-o", "--output", help=f"Folder output MP3 (default: {DEFAULT_OUTPUT_DIR})")
    p_dl.add_argument("--playlist", action="store_true", help="Download seluruh playlist jika link berisi playlist")
    p_dl.set_defaults(func=cmd_download)

    p_auto = sub.add_parser("auto", parents=[search_opts, bitrate_opt],
                            help="Cari berdasarkan keyword, simpan Excel, lalu download semua sebagai MP3")
    p_auto.add_argument("-o", "--output", help=f"Folder output MP3 + Excel (default: {DEFAULT_OUTPUT_DIR})")
    p_auto.set_defaults(func=cmd_auto)

    return parser


MENU = {
    "1": ("search", "Cari video berdasarkan keyword -> Excel"),
    "2": ("download", "Download MP3 dari file txt atau Excel"),
    "3": ("auto", "Cari berdasarkan keyword lalu langsung download MP3"),
}


def main():
    parser = build_parser()
    args = parser.parse_args()

    if not getattr(args, "func", None):
        print("=== YT Tool ===")
        for key, (_, label) in MENU.items():
            print(f"  {key}. {label}")
        print("  0. Keluar")
        choice = input("Pilih menu: ").strip()
        if choice not in MENU:
            sys.exit(0)
        args = parser.parse_args([MENU[choice][0]])  # semua opsi kosong -> akan ditanya satu per satu

    args.func(args)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit("\nDibatalkan oleh pengguna.")