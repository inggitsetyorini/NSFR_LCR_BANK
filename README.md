# LCR Classification Tool - Streamlit

## Struktur folder
- `app.py`: antarmuka Streamlit untuk upload empat file, menjalankan proses, dan mengunduh hasil.
- `processors/nfcr_lcr.py`: logika pengolahan dan klasifikasi dari script sumber.
- `requirements.txt`: library eksternal.

## Instalasi
Jalankan dari folder project:

```powershell
python -m pip install -r requirements.txt
```

## Menjalankan

```powershell
python -m streamlit run app.py
```

## File input
1. File Data: TXT atau CSV (delimiter `;`)
2. File LPS: TXT atau CSV (delimiter `;`)
3. File M5RE: XLS atau XLSX
4. File M4CU: XLS atau XLSX

## Catatan penting
- File output Excel mengikuti nama file Data dan periode data, sebagaimana script sumber.
- Script sumber saat ini mengekspor dua sheet ringkasan: `Summary Bucket` dan `Summary Bucket Non Operasional`.
- Baris ekspor detail per segmen pada script sumber masih dikomentari; tidak diaktifkan atau diubah.
- Pembacaan M5RE dan M4CU pada script sumber menggunakan `engine="xlrd"`. xlrd modern membaca format `.xls`, bukan `.xlsx`; jika file M5RE/M4CU berupa `.xlsx`, proses dapat gagal pada bagian pembacaan tersebut. Untuk mempertahankan perilaku sumber, kode engine belum diubah.
- Semua aturan klasifikasi, mask, bucket, rate LPS, serta perhitungan nominal dipertahankan dari script sumber. Perubahan dilakukan pada cara menerima path input, penentuan folder output, dan penanganan error agar dapat ditampilkan oleh Streamlit.
