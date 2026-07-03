# Laporan Harian - Daily Report Logger

Aplikasi desktop untuk mencatat dan mengelola laporan harian aktivitas (Logbook) dalam format Excel. Aplikasi ini dirancang khusus untuk mempermudah dalam membuat laporan harian.

## 📋 Fitur Utama

- **Interface GUI yang user-friendly** menggunakan Tkinter
- **Otomatis menyimpan tanggal dan hari** dalam bahasa Indonesia
- **Manajemen kegiatan pintar**:
  - Opsi untuk menggunakan kegiatan yang sama dengan hari sebelumnya
  - Opsi untuk memasukkan kegiatan baru
- **Merge Cell Otomatis** untuk kegiatan yang sama secara berturut-turut
- **Format Excel profesional** dengan:
  - Header terformat dengan warna
  - Border dan alignment yang rapi
  - Penanda hari libur (Sabtu & Minggu) dengan warna merah
  - Header bulan yang terpisah
- **Validasi data** - memastikan kegiatan dan uraian tidak kosong
- **Buat file otomatis** jika file Excel belum ada

## 🚀 Cara Menggunakan

### Persyaratan

- Python 3.6+
- Library yang diperlukan:
  - `openpyxl` - untuk manipulasi file Excel
  - `tkinter` - untuk GUI (biasanya sudah termasuk dalam Python)

### Instalasi

1. Clone atau download project ini
2. Install dependencies:

```bash
pip install openpyxl
```

### 📥 Cara Cepat (Untuk Pengguna Biasa / Non-Programmer)

Jika Anda hanya ingin langsung memakai aplikasinya tanpa repot menginstal Python:

1. Perhatikan menu di sebelah kanan halaman GitHub ini, lalu klik tulisan **Releases**.
2. Download file versi terbarunya (misal: `Laporan_harian.exe`).
3. **⚠️ PENTING:** Pastikan file `.exe` yang baru didownload diletakkan berdampingan di dalam **satu folder yang sama** dengan file Excel Anda.
   - File Excel **harus** diberi nama: `Logbook_PKL.xlsx` (jangan ubah nama ini)
   - Jika belum ada file Excel, aplikasi akan membuatnya otomatis dengan nama tersebut
4. Cukup klik 2x aplikasi tersebut, dan isi laporan sesuai yang diperlukan

### Menjalankan Aplikasi (Untuk Developer/Python)

```bash
python Laporan_harian.py
```

Setelah menjalankan, aplikasi akan:

1. Menampilkan jendela dialog untuk input laporan harian
2. Menampilkan tanggal otomatis dalam format: "Senin, 3 Juli 2026"
3. Memberikan pilihan:
   - **Kegiatan sama dengan kemarin** (Merge Cell otomatis di Excel)
   - **Kegiatan berbeda** (Isi kegiatan baru)
4. Menyimpan data ke file `Logbook_PKL.xlsx`

## 📊 Struktur File Excel

| No | Hari, Tanggal      | Kegiatan   | Uraian Kegiatan               |
| -- | ------------------ | ---------- | ----------------------------- |
| 1  | Senin, 3 Juli 2026 | Perkenalan | Dijelaskan mengenai divisi... |

**Fitur tambahan:**

- Header bulan otomatis ketika berganti bulan
- Hari libur ditandai dengan warna merah dan "Libur"
- Merge Cell untuk kegiatan yang berulang

## 📦 Build ke Executable

Aplikasi ini sudah dikonfigurasi dengan PyInstaller. Untuk membuat executable:

```bash
pip install pyinstaller
pyinstaller Laporan_harian.spec
```

File executable akan tersedia di folder `dist/`.

## ⚙️ Konfigurasi / Setup

Anda dapat menyesuaikan berbagai aspek aplikasi sesuai kebutuhan dengan mengedit file `Laporan_harian.py`:

### 1. **Mengubah Nama File Excel**

Cari baris ini (sekitar baris 23):

```python
nama_file = "Logbook_PKL.xlsx"
```

Ubah menjadi nama file yang Anda inginkan, contoh:

```python
nama_file = "Logbook_Magang_2024.xlsx"
```

### 2. **Menyesuaikan Hari Libur**

Cari baris ini (sekitar baris 82):

```python
if nama_hari in ["Sabtu", "Minggu"]:
```

Ubah sesuai hari libur Anda. Contoh jika hanya Minggu yang libur:

```python
if nama_hari in ["Minggu"]:
```

Atau jika ingin tambah hari lain (misal Jumat):

```python
if nama_hari in ["Sabtu", "Minggu", "Jumat"]:
```

### 3. **Mengubah Nama Sheet Excel**

Cari baris ini (sekitar baris 35):

```python
sheet.title = "Laporan Harian"
```

Ubah menjadi nama yang diinginkan:

```python
sheet.title = "Logbook PKL"
```

### 4. **Menyesuaikan Warna Formatting**

Anda dapat mengubah kode warna heksadesimal untuk berbagai elemen:

- **Warna Header (Abu-abu)** - baris 42:

  ```python
  cell.fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
  ```

  Ubah `"D9D9D9"` dengan kode warna lain (lihat tabel di bawah)
- **Warna Header Bulan (Biru)** - baris 76:

  ```python
  sel_bulan.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
  ```
- **Warna Hari Libur (Merah)** - baris 185:

  ```python
  warna_merah = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
  ```

**Referensi Warna RGB Heksadesimal:**

| Warna   | Kode   |
| ------- | ------ |
| Merah   | FF0000 |
| Hijau   | 00B050 |
| Biru    | 4F81BD |
| Kuning  | FFFF00 |
| Abu-abu | D9D9D9 |
| Oranye  | FFC000 |
| Ungu    | 7030A0 |

### 5. **Mengubah Ukuran Window Dialog**

Cari baris ini (sekitar baris 104):

```python
root.geometry("500x480")
```

Ubah ukuran sesuai preferensi (format: `"width x height"`):

```python
root.geometry("600x550")  # Lebih besar
```

### 6. **Mengubah Font dan Ukuran Font**

Anda dapat mengubah jenis font dan ukuran di berbagai tempat:

- **Header label** - baris 102:

  ```python
  tk.Label(root, text=f"Laporan untuk: {format_tanggal}", font=("Arial", 12, "bold"))
  ```

  Ubah `"Arial"` dengan font lain seperti `"Calibri"`, `"Times New Roman"`, dll
  Ubah `12` dengan ukuran font yang diinginkan
- **Font Excel** - bisa diubah di berbagai tempat menggunakan `Font()`

### 7. **Mengubah Warna Tombol Simpan**

Cari baris ini (sekitar baris 145):

```python
tk.Button(root, text="Simpan ke Excel", command=simpan_data, bg="#4CAF50", fg="white", ...)
```

- `bg="#4CAF50"` = warna background tombol (hijau)
- `fg="white"` = warna text tombol (putih)

Ubah dengan kode hex warna lain sesuai selera.

## 📁 Struktur Project

```
laphar/
├── Laporan_harian.py          # File utama aplikasi
├── Laporan_harian.spec        # Konfigurasi PyInstaller
├── README.md                  # File dokumentasi
├── build/                     # Folder build (dibuat saat PyInstaller)
└── Logbook_PKL.xlsx          # File Excel output (dibuat otomatis saat pertama kali dijalankan)
```

## 🎨 Fitur Formatting Excel

- **Header**: Background abu-abu dengan teks tebal
- **Hari Libur**: Background merah dengan teks putih
- **Bulan Header**: Background biru dengan teks putih dan tebal
- **Border**: Semua cell memiliki border tipis
- **Alignment**: Text rata tengah untuk No & Tanggal, rata kiri untuk Kegiatan & Uraian

## 🛠️ Teknologi yang Digunakan

- **Python 3** - Bahasa pemrograman
- **openpyxl** - Library untuk manipulasi Excel
- **Tkinter** - GUI framework
- **PyInstaller** - Tool untuk build executable

## 📝 Catatan

- Aplikasi akan membuat file `Logbook_PKL.xlsx` secara otomatis jika belum ada
- Hari libur (Sabtu & Minggu) otomatis diisi dengan "Libur"
- Tanggal menggunakan nama hari dan bulan dalam bahasa Indonesia
- Merge Cell hanya terjadi jika kegiatan sama dengan hari sebelumnya
- Program ini fleksibel: kolom "Kegiatan" dan "Uraian" dapat disesuaikan untuk keperluan lain (misalnya: "Task" & "Deskripsi", "Aktivitas" & "Detail", dll) dengan mengedit header di baris sheet atau mengubah nama file Excel

## 👨‍💻 Author

Program ini dikembangkan untuk memudahkan pencatatan laporan harian aktivitas selama PKL/Magang.

## 📄 Lisensi

Program ini bebas digunakan untuk keperluan pendidikan dan internship.
