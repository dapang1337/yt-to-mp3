#!/usr/bin/env python3
"""
Bulk YouTube -> MP3 downloader.

Cara pakai:
    python yt_bulk_mp3.py -i links.txt -o ./hasil_mp3
    python yt_bulk_mp3.py                      # mode interaktif (akan ditanya input & output)

Format file txt: satu link per baris. Baris kosong dan baris berawalan '#' diabaikan.

Kebutuhan:
    pip install -U yt-dlp
    ffmpeg harus terpasang dan ada di PATH.
"""

import argparse
import shutil
import sys
from pathlib import Path

try:
    import yt_dlp
except ImportError:
    sys.exit("yt-dlp belum terpasang. Jalankan: pip install -U yt-dlp")


def read_links(txt_path: Path) -> list[str]:
    """Baca link per baris, abaikan baris kosong/komentar, hapus duplikat (urutan dijaga)."""
    links, seen = [], set()
    with txt_path.open("r", encoding="utf-8-sig") as f:
        for line in f:
            url = line.strip()
            if not url or url.startswith("#"):
                continue
            if url not in seen:
                seen.add(url)
                links.append(url)
    return links


def build_options(output_dir: Path, bitrate: str, allow_playlist: bool) -> dict:
    return {
        "format": "bestaudio/best",
        # nama file = judul video
        "outtmpl": str(output_dir / "%(title)s.%(ext)s"),
        "windowsfilenames": True,  # buang karakter yang tidak valid di nama file
        "noplaylist": not allow_playlist,
        "postprocessors": [
            {
                "key": "FFmpegExtractAudio",
                "preferredcodec": "mp3",
                "preferredquality": bitrate,
            }
        ],
        "ignoreerrors": False,
        "quiet": True,
        "no_warnings": True,
        "noprogress": True,
    }


def download_all(links: list[str], output_dir: Path, bitrate: str, allow_playlist: bool):
    opts = build_options(output_dir, bitrate, allow_playlist)
    success, failed = [], []
    total = len(links)

    with yt_dlp.YoutubeDL(opts) as ydl:
        for idx, url in enumerate(links, start=1):
            print(f"[{idx}/{total}] Memproses: {url}")
            try:
                info = ydl.extract_info(url, download=True)
                title = info.get("title", "(tanpa judul)") if info else "(tanpa judul)"
                print(f"    ✔ Selesai: {title}.mp3")
                success.append(url)
            except Exception as e:  # satu link gagal tidak menghentikan yang lain
                msg = str(e).splitlines()[0] if str(e) else repr(e)
                print(f"    ✘ Gagal: {msg}")
                failed.append((url, msg))

    return success, failed


def main():
    parser = argparse.ArgumentParser(description="Bulk download YouTube ke MP3 dari file txt.")
    parser.add_argument("-i", "--input", help="Path file .txt berisi list link (1 link per baris)")
    parser.add_argument("-o", "--output", help="Folder tujuan penyimpanan MP3")
    parser.add_argument("-b", "--bitrate", default="192", help="Bitrate MP3 dalam kbps (default: 192)")
    parser.add_argument("--playlist", action="store_true",
                        help="Download seluruh playlist jika link berisi playlist")
    args = parser.parse_args()

    # Input & output dinamis: pakai argumen, kalau kosong tanya lewat prompt
    input_path = args.input or input("Path file txt berisi link: ").strip().strip('"')
    output_path = args.output or input("Folder output MP3 (kosongkan = ./downloads): ").strip().strip('"') or "downloads"

    txt_path = Path(input_path).expanduser()
    output_dir = Path(output_path).expanduser()

    if not txt_path.is_file():
        sys.exit(f"File input tidak ditemukan: {txt_path}")
    if shutil.which("ffmpeg") is None:
        sys.exit("ffmpeg tidak ditemukan di PATH. Install ffmpeg terlebih dahulu.")

    output_dir.mkdir(parents=True, exist_ok=True)

    links = read_links(txt_path)
    if not links:
        sys.exit("Tidak ada link yang valid di file input.")

    print(f"Ditemukan {len(links)} link. Output: {output_dir.resolve()}\n")
    success, failed = download_all(links, output_dir, args.bitrate, args.playlist)

    print("\n===== RINGKASAN =====")
    print(f"Berhasil : {len(success)}")
    print(f"Gagal    : {len(failed)}")

    if failed:
        failed_file = output_dir / "failed_links.txt"
        with failed_file.open("w", encoding="utf-8") as f:
            for url, reason in failed:
                f.write(f"{url}\n")
        print(f"Link yang gagal disimpan di: {failed_file} (bisa dipakai ulang sebagai input)")


if __name__ == "__main__":
    main()