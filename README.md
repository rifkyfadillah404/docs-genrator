# docs-genrator

Generator sederhana untuk membuat dokumen Word `.docx` bergaya laporan menggunakan Microsoft Word COM Automation dan PowerShell.

## Isi repo
- `generate_word.ps1` — script generator dokumen Word
- `manual_book_content.txt` — sumber isi dokumen
- `manual-book-peminjaman-barang.docx` — hasil generate contoh

## Cara pakai
1. Pastikan Microsoft Word terpasang di Windows.
2. Edit isi dokumen di `manual_book_content.txt`.
3. Jalankan:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\generate_word.ps1
```

4. File hasil akan dibuat / diperbarui di:

```text
manual-book-peminjaman-barang.docx
```

## Catatan format
- Heading 1 dipakai untuk BAB
- Heading 2 dipakai untuk subbab
- BAB ditulis 2 baris, misalnya:
  - `BAB I`
  - `PENDAHULUAN`
- Margin kiri 4 cm, kanan 3 cm
- Font Times New Roman
