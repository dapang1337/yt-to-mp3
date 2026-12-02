# YT Tool: YouTube Keyword Scraper & MP3 Downloader

Satu skrip Python (`yt_tool.py`) untuk mencari video YouTube berdasarkan kata kunci dan mengunduhnya sebagai MP3 secara massal. Panduan ini mencakup Windows dan Linux.

> [!WARNING]
> Gunakan skrip ini hanya untuk konten yang kamu punya haknya atau yang memang boleh diunduh. Mengunduh dari YouTube dapat melanggar ketentuan layanan YouTube dan hak cipta pemilik konten.

## 1. Gambaran Umum

`yt_tool.py` punya tiga perintah:

| Perintah | Fungsi |
|---|---|
| `search` | Mencari video berdasarkan keyword, lalu menyimpan hasilnya ke Excel dengan kolom: Judul Video, Akun YouTube, Kategori, Link YouTube. |
| `download` | Mengunduh video menjadi MP3 secara massal dari file `.txt` (satu link per baris) **atau file Excel `.xlsx`**. Nama file MP3 sesuai judul video. |
| `auto` | Gabungan keduanya: cari berdasarkan keyword, simpan ke Excel, lalu langsung unduh semua hasilnya sebagai MP3. |

Kalau dijalankan tanpa perintah (`python yt_tool.py`), skrip menampilkan menu interaktif dan menanyakan semua input satu per satu.

## 2. Kebutuhan Sistem

| Kebutuhan | Keterangan |
|---|---|
| Python | Versi 3.10 atau lebih baru |
| yt-dlp | Library untuk mengambil data dan mengunduh dari YouTube |
| openpyxl | Library untuk membuat file Excel |
| ffmpeg | Untuk konversi audio ke MP3 (dipakai oleh `download` dan `auto`) |
| Internet | Koneksi aktif saat skrip dijalankan |

## 3. Instalasi di Windows

### 3.1 Pasang Python

1. Unduh Python dari https://www.python.org/downloads/ lalu jalankan installer.
2. Pada layar pertama installer, **centang "Add python.exe to PATH"**, lalu klik Install Now.
3. Buka PowerShell baru dan cek versinya:

```powershell
python --version
```

Jika `python` tidak dikenali, coba `py --version`. Jika memakai `py`, ganti `python` dengan `py` di semua perintah di bawah.

### 3.2 Pasang ffmpeg

Cara termudah adalah lewat winget:

```powershell
winget install Gyan.FFmpeg
```

Setelah selesai, **tutup dan buka lagi terminal** (kalau memakai VS Code, tutup VS Code sepenuhnya) karena PATH baru hanya terbaca di terminal yang dibuka setelah instalasi. Lalu cek:

```powershell
ffmpeg -version
```

Alternatif lain:

- Chocolatey: `choco install ffmpeg`
- Scoop: `scoop install ffmpeg`
- Manual: unduh `ffmpeg-release-essentials.zip` dari https://www.gyan.dev/ffmpeg/builds/, ekstrak ke `C:\ffmpeg`, lalu tambahkan `C:\ffmpeg\bin` ke PATH lewat *Edit the system environment variables* > *Environment Variables* > *Path* > *New*.

### 3.3 Siapkan virtual environment (disarankan)

```powershell
cd D:\PROJECT\yt-to-mp3
python -m venv venv
.\venv\Scripts\Activate.ps1
```

Jika muncul error execution policy, jalankan sekali:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

### 3.4 Pasang library Python

```powershell
pip install -U yt-dlp openpyxl
```

## 4. Instalasi di Linux

Perintah di bawah ditulis untuk Ubuntu/Debian. Untuk distro lain, lihat tabel di bagian 4.2.

### 4.1 Pasang Python dan pip

```bash
sudo apt update
sudo apt install -y python3 python3-pip python3-venv
python3 --version
```

### 4.2 Pasang ffmpeg

| Distro | Perintah |
|---|---|
| Ubuntu / Debian | `sudo apt install -y ffmpeg` |
| Fedora | `sudo dnf install -y ffmpeg-free` (atau `ffmpeg` jika repositori RPM Fusion sudah aktif) |
| Arch / Manjaro | `sudo pacman -S ffmpeg` |
| openSUSE | `sudo zypper install ffmpeg` |

```bash
ffmpeg -version
```

### 4.3 Siapkan virtual environment

Pada Ubuntu/Debian versi baru, `pip install` langsung ke sistem sering ditolak dengan pesan *externally-managed-environment*, jadi virtual environment sangat disarankan.

```bash
cd ~/yt-to-mp3
python3 -m venv venv
source venv/bin/activate
```

### 4.4 Pasang library Python

```bash
pip install -U yt-dlp openpyxl
```

## 5. Perintah `search` (Keyword ke Excel)

```powershell
# Windows
python .\yt_tool.py search -k "belajar python" -n 50 -o hasil.xlsx
```

```bash
# Linux
python3 yt_tool.py search -k "belajar python" -n 50 -o hasil.xlsx
```

Beberapa keyword sekaligus (setiap keyword diapit tanda kutip):

```bash
python3 yt_tool.py search -k "lagu santai" "podcast bisnis" -n 30
```

Keyword dari file txt (satu keyword per baris, baris berawalan `#` diabaikan):

```bash
python3 yt_tool.py search --keywords-file keywords.txt -n 100
```

Mode cepat tanpa kategori dan urut berdasarkan upload terbaru:

```bash
python3 yt_tool.py search -k "berita teknologi" -n 40 --fast --date
```

### Opsi `search`

| Opsi | Keterangan | Default |
|---|---|---|
| `-k`, `--keywords` | Satu atau lebih keyword | Ditanya saat dijalankan |
| `--keywords-file` | File txt berisi keyword, satu per baris | - |
| `-n`, `--limit` | Jumlah video per keyword | 25 |
| `-o`, `--output` | Nama atau path file Excel output | `youtube_hasil_<tanggal_waktu>.xlsx` |
| `--date` | Urutkan hasil berdasarkan upload terbaru | Nonaktif |
| `--fast` | Lewati pengambilan kategori, jauh lebih cepat | Nonaktif |
| `--workers` | Jumlah thread paralel untuk mengambil detail video | 5 |

### Format file Excel

Sheet bernama **Hasil Pencarian** dengan kolom berikut:

| Kolom | Isi |
|---|---|
| A | Judul Video |
| B | Akun YouTube (nama channel yang mengunggah) |
| C | Kategori video (misalnya Music, Education, Gaming) |
| D | Link YouTube (bisa diklik langsung) |

Header diberi warna dan dibekukan, serta filter sudah aktif. Jika memakai beberapa keyword, video yang sama hanya ditulis satu kali. Jika detail sebuah video gagal diambil, video itu tetap masuk ke Excel dengan kategori `-`.

Kategori tidak tersedia di hasil pencarian biasa, sehingga skrip harus membuka setiap video satu per satu. Untuk jumlah video yang besar, prosesnya bisa memakan waktu beberapa menit. Gunakan `--fast` jika kategori tidak diperlukan.

## 6. Perintah `download` (Bulk Download MP3)

Input bisa berupa file teks (`.txt`) atau file Excel (`.xlsx` / `.xlsm`). Jenis file dikenali otomatis dari ekstensinya.

### 6.1 Siapkan file daftar link

**Opsi A: file teks.** Buat file, misalnya `links.txt`, dengan satu link per baris. Baris kosong dan baris yang diawali `#` akan diabaikan. Link yang sama hanya diproses satu kali.

```
https://www.youtube.com/watch?v=xxxxxxxxxxx
https://youtu.be/yyyyyyyyyyy
# baris ini komentar, dilewati
https://www.youtube.com/watch?v=zzzzzzzzzzz
```

**Opsi B: file Excel.** Skrip memindai semua sheet dan semua sel, lalu mengambil setiap link YouTube yang ditemukan (`youtube.com`, `youtu.be`, termasuk Shorts). Yang dikenali:

- link yang ditulis sebagai teks biasa di sel, di kolom mana pun
- hyperlink tertanam, walaupun teks yang tampil berbeda dari alamat tujuannya (misalnya teks "klik di sini")
- rumus `=HYPERLINK("https://...", "teks")`

Artinya, file Excel hasil perintah `search` bisa langsung dipakai sebagai input tanpa perlu diubah. Kalau ada baris yang tidak ingin diunduh, hapus saja barisnya di Excel sebelum menjalankan `download`. Link non-YouTube diabaikan, link yang sama hanya diproses satu kali, dan format Excel lama `.xls` tidak didukung (simpan ulang sebagai `.xlsx`). Tutup file Excel-nya dulu sebelum menjalankan skrip.

### 6.2 Menjalankan

```powershell
# Windows
python .\yt_tool.py download -i links.txt -o .\hasil_mp3
python .\yt_tool.py download -i "D:\Data Saya\links.txt" -o "D:\Musik\YouTube" -b 320
```

```bash
# Linux
python3 yt_tool.py download -i links.txt -o ./hasil_mp3
python3 yt_tool.py download -i "/home/user/data/links.txt" -o "/home/user/Musik/YouTube" -b 320
```

Input dari Excel (perintahnya sama, hanya file input yang berbeda):

```powershell
# Windows
python .\yt_tool.py download -i hasil.xlsx -o .\hasil_mp3
```

```bash
# Linux
python3 yt_tool.py download -i hasil.xlsx -o ./hasil_mp3
```

Jika path mengandung spasi, selalu apit dengan tanda kutip.

### Opsi `download`

| Opsi | Keterangan | Default |
|---|---|---|
| `-i`, `--input` | Path file `.txt` atau `.xlsx` berisi daftar link | Ditanya saat dijalankan |
| `-o`, `--output` | Folder tujuan penyimpanan MP3 (dibuat otomatis jika belum ada) | `./downloads` |
| `-b`, `--bitrate` | Bitrate MP3 dalam kbps, misalnya 128, 192, 320 | 192 |
| `--playlist` | Unduh seluruh isi playlist jika link berisi playlist | Nonaktif (hanya satu video) |

### Hasil yang diharapkan

- Setiap video disimpan sebagai `<judul video>.mp3` di folder output.
- Karakter yang tidak valid untuk nama file otomatis dibersihkan.
- Jika sebuah link gagal, proses tetap berlanjut ke link berikutnya.
- Link yang gagal dicatat di `failed_links.txt` di folder output. File ini bisa langsung dipakai lagi sebagai input untuk mencoba ulang.
- Di akhir proses ditampilkan ringkasan jumlah yang berhasil dan gagal.

## 7. Perintah `auto` (Cari lalu Langsung Download)

Satu perintah untuk seluruh alur: cari berdasarkan keyword, simpan daftar ke Excel, lalu unduh semua hasilnya sebagai MP3. MP3 dan file Excel disimpan di folder output yang sama.

```powershell
# Windows
python .\yt_tool.py auto -k "lagu santai" -n 20 -o .\musik
```

```bash
# Linux
python3 yt_tool.py auto -k "lagu santai" "podcast bisnis" -n 20 -o ./musik -b 320
```

`auto` menerima semua opsi `search` (`-k`, `--keywords-file`, `-n`, `--date`, `--fast`, `--workers`) ditambah `-b` untuk bitrate. Opsi `-o` di sini adalah **folder** output, bukan file Excel. Dengan `--fast`, kategori di Excel akan kosong (`-`), tetapi proses unduh tidak terpengaruh.

Periksa dulu jumlah `-n` sebelum menjalankan `auto`, karena semua video hasil pencarian akan langsung diunduh. Kalau kamu ingin memilih video secara manual, pakai `search` dulu, hapus baris video yang tidak diinginkan di Excel, lalu jalankan `download -i hasil.xlsx`.

## 8. Menu Interaktif

Jalankan tanpa perintah:

```powershell
# Windows
python .\yt_tool.py
```

```bash
# Linux
python3 yt_tool.py
```

Menu yang muncul:

```
=== YT Tool ===
  1. Cari video berdasarkan keyword -> Excel
  2. Download MP3 dari file txt atau Excel
  3. Cari berdasarkan keyword lalu langsung download MP3
  0. Keluar
```

Setelah memilih, skrip menanyakan input yang dibutuhkan (keyword, jumlah, path file, folder output) satu per satu. Pada menu 2, path file boleh diisi file `.txt` maupun `.xlsx`.

## 9. Pemecahan Masalah

| Pesan atau gejala | Penyebab | Solusi |
|---|---|---|
| `ffmpeg tidak ditemukan di PATH` | ffmpeg belum terpasang atau belum terbaca di terminal | Pasang ffmpeg (bagian 3.2 atau 4.2), tutup lalu buka lagi terminal, cek dengan `ffmpeg -version` |
| `'python' is not recognized` (Windows) | Python belum masuk PATH | Coba `py` sebagai pengganti `python`, atau pasang ulang Python dengan mencentang *Add python.exe to PATH* |
| `Activate.ps1 cannot be loaded` (Windows) | Execution policy PowerShell | Jalankan `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` |
| `externally-managed-environment` (Linux) | Distro melarang pip ke Python sistem | Gunakan virtual environment (bagian 4.3) |
| `yt-dlp belum terpasang` atau `openpyxl belum terpasang` | Library belum dipasang, atau virtual environment belum aktif | Aktifkan venv lalu jalankan `pip install -U yt-dlp openpyxl` |
| `Tidak ada link YouTube yang ditemukan di file input` | File Excel/txt tidak berisi link YouTube, atau sel berisi gambar/objek, bukan teks | Pastikan link ada di sel sebagai teks atau hyperlink |
| `Format .xls (Excel lama) tidak didukung` | File berformat `.xls` | Buka di Excel, lalu Save As `.xlsx` |
| `Gagal membuka file Excel` | File rusak, diberi password, atau bukan file Excel asli | Buka manual di Excel, hilangkan password, simpan ulang sebagai `.xlsx` |
| `File input tidak ditemukan` | Path salah atau file tidak ada di folder saat ini | Gunakan path lengkap dan apit dengan tanda kutip jika ada spasi |
| `PermissionError` saat menyimpan Excel | File Excel dengan nama sama masih terbuka | Tutup file di Excel lalu jalankan ulang, atau pakai nama output lain |
| Banyak link gagal dengan pesan HTTP 429 atau permintaan ditolak | YouTube membatasi jumlah request | Kurangi `--workers`, kecilkan `-n`, jalankan dalam beberapa batch, tunggu beberapa saat |
| Video gagal diunduh atau muncul pesan konfirmasi bukan bot | Perubahan di sisi YouTube atau yt-dlp versi lama | Perbarui dengan `pip install -U yt-dlp`, lalu coba lagi |
| Video tertentu gagal | Video privat, dibatasi umur atau wilayah, atau sudah dihapus | Cek link secara manual di browser |
| Judul di nama file tampak berbeda dari judul asli | Karakter terlarang untuk nama file diganti otomatis | Perilaku normal, tidak perlu diperbaiki |

## 10. Perawatan Rutin

YouTube sering mengubah sistemnya, sehingga yt-dlp perlu diperbarui secara berkala, terutama jika tiba-tiba banyak unduhan gagal:

```bash
pip install -U yt-dlp
```

Pastikan virtual environment sedang aktif saat menjalankan perintah ini. Untuk keluar dari virtual environment, jalankan `deactivate`. Pada sesi berikutnya, aktifkan lagi dengan `.\venv\Scripts\Activate.ps1` (Windows) atau `source venv/bin/activate` (Linux) sebelum menjalankan skrip.