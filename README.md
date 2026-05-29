<p align="center">
  <img src="assets/aksara-logo.png" alt="Aksara logo" width="180">
</p>

# Aksara

Aksara adalah aplikasi word processing berbasis PySide6 dengan tampilan ribbon bergaya Microsoft Word, tema coklat, pola batik, logo kustom, dan workflow dokumen utama berbasis `.docx`.

## Menjalankan

```powershell
pip install -r requirements.txt
python main.py
```

## Build EXE

```powershell
pyinstaller --noconfirm --clean --onefile --windowed --name Aksara --icon assets\aksara-logo.ico --add-data "assets;assets" main.py
```

## Fitur Utama

- Buka dan simpan dokumen Word `.docx`, dengan opsi teks biasa `.txt`.
- Default dokumen menggunakan Times New Roman.
- Dokumen rich text dengan format tebal, miring, garis bawah, coret, warna teks, dan sorotan.
- Clipboard lengkap dengan paste, paste plain text, cut, copy, select all, dan format painter.
- Styles preset: Normal, Title, Subtitle, Heading 1, Heading 2, dan Quote.
- Page setup untuk ukuran kertas, orientasi, dan margin.
- Recent documents dan Auto Save.
- Find sidebar dengan next, previous, replace, dan replace all.
- Statistik dokumen detail untuk kata, karakter, paragraf, estimasi halaman, dan waktu baca.
- Header, footer, watermark, dan warna halaman.
- Export tambahan ke HTML dan Markdown.
- Zoom preset, navigation pane, toggle dark brown mode, dan toggle animasi batik.
- Scroll progress indicator di sisi halaman dan status bar.
- Spellcheck Bahasa Indonesia sederhana dengan underline dan saran kata.
- Table tools untuk tambah/hapus baris-kolom, merge cell, dan style tabel.
- Template dokumen: surat resmi, laporan, proposal, undangan, dan esai.
- Pilihan font, ukuran font, spasi baris, alignment, bullet list, numbered list, indent, dan outdent.
- New, open, save, save as, export PDF, print, dan print preview.
- Insert gambar, tabel, serta tanggal/jam.
- Cari dan ganti teks, word count, character count, posisi baris/kolom, dan zoom.
- UI ribbon bergaya Word dengan tab File, Home, Insert, dan Review, memakai palet coklat dan pola batik bergerak.
