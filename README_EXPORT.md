# 📊 Export to Excel - Documentation

## Overview
Feature export ke Excel dengan format multi-sheet. Setiap test name akan dipisahkan ke sheet berbeda, dan setiap testChildName akan menjadi kolom.

## Test Names yang Valid
Hanya 5 test names berikut yang akan diexport:
1. `[596]Constant test`
2. `[596]Single phase No-load test`
3. `[596]Single-phase basic error(active)`
4. `[596]Single-phase basic error(reactive)`
5. `[596]Single-phase startup test`

## Format Excel Output

### Multi-Sheet Structure
- **Sheet 1**: [596]Constant test
- **Sheet 2**: [596]Single phase No-load test
- **Sheet 3**: [596]Single-phase basic error(active)
- **Sheet 4**: [596]Single-phase basic error(reactive)
- **Sheet 5**: [596]Single-phase startup test

### Column Structure (per sheet)
```
| Serial Number | Status | TestChildName1 | TestChildName2 | TestChildName3 | ... |
|---------------|--------|----------------|----------------|----------------|-----|
| 01250000      | Success| value10: 1.2   | value10: 3.4   | value10: 5.6   | ... |
```

- **Serial Number**: Serial number produk
- **Status**: Success / Failed / Cancel
- **TestChildName columns**: Setiap test child name menjadi kolom tersendiri
  - Isi kolom: values yang sesuai mapping (format: "value10: nilai, value11: nilai, ...")

## Konfigurasi Mapping (test_mapping.json)

File `test_mapping.json` berisi konfigurasi untuk setiap test name:

```json
{
  "[596]Constant test": {
    "description": "Constant test",
    "values": [10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20]
  },
  ...
}
```

### Struktur Mapping
- **key**: Nama test (harus exact match dengan data di database)
- **description**: Deskripsi test (opsional)
- **values**: Array berisi nomor value yang akan diambil dari TestItemChild
  - Contoh: `[10, 11, 12]` akan mengambil value10, value11, value12
  - Range: 10-30 (sesuai struktur database)

### Cara Mengubah Mapping
1. Edit file `test_mapping.json`
2. Ubah array `values` untuk test name yang ingin dimodifikasi
3. Contoh: Jika hanya ingin ambil value10-15 untuk Constant test:
   ```json
   "[596]Constant test": {
     "description": "Constant test",
     "values": [10, 11, 12, 13, 14, 15]
   }
   ```
4. Save file dan restart Flask server
5. Export akan menggunakan mapping yang baru

## API Endpoints

### 1. Get Test Names for Export
**Endpoint**: `POST /api/get-test-names-for-export`

**Request Body**:
```json
{
  "serialNumbers": ["01250000", "01250001"],
  "startDate": "2026-02-01",  // optional
  "endDate": "2026-02-06"     // optional
}
```

**Response**:
```json
[
  "[596]Constant test",
  "[596]Single phase No-load test"
]
```

### 2. Export to Excel
**Endpoint**: `POST /api/export-to-excel`

**Request Body**:
```json
{
  "serialNumbers": ["01250000", "01250001"],
  "testNames": ["[596]Constant test", "[596]Single phase No-load test"],
  "startDate": "2026-02-01",  // optional
  "endDate": "2026-02-06"     // optional
}
```

**Response**: Excel file (.xlsx)

## Cara Menggunakan

1. **Input Serial Numbers**
   - Masukkan serial numbers di textarea
   - Pisahkan dengan koma atau enter (newline)
   - Contoh:
     ```
     01250000
     01250001
     01250002
     ```

2. **Pilih Date Range (Optional)**
   - Start Date: Tanggal mulai (berdasarkan starttest di TestItem)
   - End Date: Tanggal akhir (berdasarkan starttest di TestItem)

3. **Load Test Names**
   - Klik button "🔍 Load Test Names"
   - System akan menampilkan test names yang tersedia sesuai filter

4. **Pilih Test Names**
   - Secara default semua test names tercentang
   - Uncheck test names yang tidak ingin diexport
   - Gunakan "✅ Pilih Semua" atau "❌ Hapus Semua" untuk kemudahan

5. **Export ke Excel**
   - Klik "📊 Export ke Excel"
   - File akan otomatis terdownload dengan format: `test_results_YYYYMMDD_HHMMSS.xlsx`

## Notes

- Setiap test name akan menjadi sheet tersendiri di Excel
- Sheet name max 31 karakter (limitation Excel)
- Karakter invalid untuk sheet name (`\`, `/`, `*`, `?`, `:`, `[`, `]`) akan diganti dengan `_`
- TestChildName yang sama akan digabung dalam kolom yang sama
- Jika tidak ada data untuk test child tertentu, akan tampil `-`
- Column width disesuaikan otomatis

## Troubleshooting

### Test name tidak muncul
- Pastikan test name exact match dengan yang ada di `test_mapping.json`
- Cek apakah ada data di database untuk serial number dan date range yang dipilih

### Export gagal
- Pastikan minimal 1 serial number dan 1 test name dipilih
- Cek koneksi ke database
- Cek apakah ada data yang sesuai filter

### Column terlalu banyak
- Edit `test_mapping.json` untuk mengurangi jumlah values yang diambil
- Restart Flask server setelah edit

