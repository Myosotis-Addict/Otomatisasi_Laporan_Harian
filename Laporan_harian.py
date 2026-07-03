import openpyxl
import os
from datetime import datetime
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
import tkinter as tk
from tkinter import messagebox

# 1. Menerjemahkan hari dan bulan dari bahasa Inggris ke bahasa Indonesia
hari_indo = {
    "Monday": "Senin", "Tuesday": "Selasa", "Wednesday": "Rabu", 
    "Thursday": "Kamis", "Friday": "Jumat", "Saturday": "Sabtu", "Sunday": "Minggu"
}
bulan_indo = {
    "01": "Januari", "02": "Februari", "03": "Maret", "04": "April",
    "05": "Mei", "06": "Juni", "07": "Juli", "08": "Agustus",
    "09": "September", "10": "Oktober", "11": "November", "12": "Desember"
}

def isi_laporan_harian():
    nama_file = "Logbook_PKL.xlsx"
    sekarang = datetime.now()
    nama_hari = hari_indo[sekarang.strftime("%A")]
    tanggal = sekarang.strftime("%d")
    bulan = bulan_indo[sekarang.strftime("%m")]
    tahun = sekarang.strftime("%Y")
    
    format_tanggal = f"{nama_hari}, {int(tanggal)} {bulan} {tahun}"
    
    garis_tipis = Side(border_style="thin", color="000000")
    border_semua = Border(left=garis_tipis, right=garis_tipis, top=garis_tipis, bottom=garis_tipis)
    teks_tengah = Alignment(horizontal='center', vertical='center', wrap_text=True)
    teks_kiri = Alignment(horizontal='left', vertical='center', wrap_text=True)

    if not os.path.exists(nama_file):
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Laporan Harian"
        sheet.append(["No", "Hari, Tanggal", "Kegiatan", "Uraian Kegiatan"])
        for cell in sheet[1]:
            cell.font = Font(bold=True)
            cell.border = border_semua
            cell.alignment = teks_tengah
            cell.fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
        nomor_urut = 1
        last_bulan, last_kegiatan, last_uraian = bulan, "", ""
    else:
        wb = openpyxl.load_workbook(nama_file)
        sheet = wb.active
        nomor_urut = 1
        for r in range(sheet.max_row, 1, -1):
            val = sheet.cell(row=r, column=1).value
            if isinstance(val, int):
                nomor_urut = val + 1
                break
                
        last_bulan, last_kegiatan, last_uraian = "", "", ""
        for r in range(sheet.max_row, 1, -1):
            val_b = sheet.cell(row=r, column=2).value
            if val_b and isinstance(val_b, str) and "," in val_b:
                kata = val_b.split()
                if len(kata) >= 3:
                    last_bulan = kata[-2]
                    break
        for r in range(sheet.max_row, 1, -1):
            if sheet.cell(row=r, column=3).value:
                last_kegiatan = sheet.cell(row=r, column=3).value
                break
        for r in range(sheet.max_row, 1, -1):
            if sheet.cell(row=r, column=4).value:
                last_uraian = sheet.cell(row=r, column=4).value
                break

    ada_header_bulan = False
    if last_bulan != "" and last_bulan != bulan:
        sheet.append(["", f"BULAN {bulan.upper()}", "", ""])
        baris_bulan = sheet.max_row
        sheet.merge_cells(start_row=baris_bulan, start_column=1, end_row=baris_bulan, end_column=4)
        sel_bulan = sheet.cell(row=baris_bulan, column=1)
        sel_bulan.value = f"BULAN {bulan.upper()}"
        sel_bulan.font = Font(bold=True, size=12, color="FFFFFF")
        sel_bulan.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        sel_bulan.alignment = teks_tengah
        for col in range(1, 5):
            sheet.cell(row=baris_bulan, column=col).border = border_semua
        ada_header_bulan = True

    is_libur = False
    kegiatan = ""
    uraian = ""

    if nama_hari in ["Sabtu", "Minggu"]:
        kegiatan = "Libur"
        uraian = "Libur"
        is_libur = True
    else:
        # --- Pop-up window dengan fitur pilihan ---
        hasil_input = {"kegiatan": "", "uraian": "", "disimpan": False}
        
        def simpan_data():
            if pilihan_kegiatan.get() == 1:
                hasil_input["kegiatan"] = last_kegiatan
            else:
                hasil_input["kegiatan"] = entry_kegiatan.get().strip()
                
            hasil_input["uraian"] = text_uraian.get("1.0", tk.END).strip()
            
            # VALIDASI: Mencegah Uraian dikosongkan
            if not hasil_input["kegiatan"] or not hasil_input["uraian"]:
                messagebox.showwarning("Peringatan", "Kegiatan dan Uraian tidak boleh kosong! Silakan isi terlebih dahulu.")
                return # Membatalkan simpan dan menjaga jendela tetap terbuka
                
            hasil_input["disimpan"] = True
            root.destroy()

        root = tk.Tk()
        root.title("Pengisi Laporan Harian")
        root.geometry("500x480")
        root.eval('tk::PlaceWindow . center')
        root.attributes('-topmost', True)
        
        tk.Label(root, text=f"Laporan untuk: {format_tanggal}", font=("Arial", 12, "bold")).pack(pady=10)
        
        # --- Button Pilihan ---
        pilihan_kegiatan = tk.IntVar(value=1) # Default: 1 (Sama dengan kemarin)
        
        def on_pilihan_change():
            if pilihan_kegiatan.get() == 1:
                # 1. Mengisi dan mengunci Kegiatan
                entry_kegiatan.config(state='normal')
                entry_kegiatan.delete(0, tk.END)
                entry_kegiatan.insert(0, str(last_kegiatan) if last_kegiatan else "")
                entry_kegiatan.config(state='readonly') 
                
                # 2. Menampilkan Uraian kemarin buat diedit
                text_uraian.delete("1.0", tk.END)
                # PERBAIKAN: Penambahan str() agar uraian dipaksa masuk ke layar
                text_uraian.insert("1.0", str(last_uraian) if last_uraian else "") 
            else:
                # Jika beda: Buka kunci form, bersihkan semuanya
                entry_kegiatan.config(state='normal')
                entry_kegiatan.delete(0, tk.END)
                text_uraian.delete("1.0", tk.END)

        # Membuat area pilihan
        frame_pilihan = tk.Frame(root)
        frame_pilihan.pack(fill="x", padx=20, pady=5)
        
        tk.Radiobutton(frame_pilihan, text="Kegiatan sama dengan kemarin (Merge Cell Otomatis)", 
                       variable=pilihan_kegiatan, value=1, command=on_pilihan_change, font=("Arial", 10)).pack(anchor="w")
        tk.Radiobutton(frame_pilihan, text="Kegiatan berbeda (Isi Baru)", 
                       variable=pilihan_kegiatan, value=2, command=on_pilihan_change, font=("Arial", 10)).pack(anchor="w")
        
        tk.Label(root, text="Nama Kegiatan:", font=("Arial", 10, "bold")).pack(anchor="w", padx=20, pady=(10, 0))
        entry_kegiatan = tk.Entry(root, width=55, font=("Arial", 10))
        entry_kegiatan.pack(padx=20, pady=2)
        
        tk.Label(root, text="Uraian Kegiatan:", font=("Arial", 10, "bold")).pack(anchor="w", padx=20, pady=(10, 0))
        text_uraian = tk.Text(root, width=55, height=7, font=("Arial", 10))
        text_uraian.pack(padx=20, pady=2)
        
        # Panggil fungsi agar tampilan langsung menyesuaikan saat aplikasi pertama dibuka
        on_pilihan_change()
        
        tk.Button(root, text="Simpan ke Excel", command=simpan_data, bg="#4CAF50", fg="white", font=("Arial", 10, "bold")).pack(pady=15)
        
        root.mainloop() 
        
        if not hasil_input["disimpan"]:
            return 
            
        kegiatan = hasil_input["kegiatan"]
        uraian = hasil_input["uraian"]

    # Simpan ke Excel
    sheet.append([nomor_urut, format_tanggal, kegiatan, uraian])
    baris_baru = sheet.max_row
    
    sheet.cell(row=baris_baru, column=1).alignment = teks_tengah
    sheet.cell(row=baris_baru, column=2).alignment = teks_tengah
    sheet.cell(row=baris_baru, column=3).alignment = teks_kiri
    sheet.cell(row=baris_baru, column=4).alignment = teks_kiri
    
    for col in range(1, 5):
        sheet.cell(row=baris_baru, column=col).border = border_semua

    if is_libur:
        warna_merah = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
        for col in range(1, 5):
            sheet.cell(row=baris_baru, column=col).fill = warna_merah

    # Merge Cell otomatis jika kegiatan sama
    if kegiatan == last_kegiatan and not is_libur and not ada_header_bulan:
        merged_sebelumnya = None
        for merged_range in list(sheet.merged_cells.ranges):
            if merged_range.max_row == baris_baru - 1 and merged_range.min_col == 3 and merged_range.max_col == 3:
                merged_sebelumnya = merged_range
                break
        
        if merged_sebelumnya:
            start_row_merge = merged_sebelumnya.min_row
            sheet.merged_cells.remove(merged_sebelumnya)
            sheet.merge_cells(start_row=start_row_merge, start_column=3, end_row=baris_baru, end_column=3)
            sheet.cell(row=start_row_merge, column=3).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        else:
            sheet.merge_cells(start_row=baris_baru - 1, start_column=3, end_row=baris_baru, end_column=3)
            sheet.cell(row=baris_baru - 1, column=3).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    wb.save(nama_file)
    
    if not is_libur:
        root_sukses = tk.Tk()
        root_sukses.withdraw()
        messagebox.showinfo("Sukses", "Laporan berhasil ditambahkan ke Excel!")
        root_sukses.destroy()

if __name__ == "__main__":
    isi_laporan_harian()