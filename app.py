import os
import re
import shutil
import math
import pandas as pd
import img2pdf
from fpdf import FPDF
from PyPDF2 import PdfWriter, PdfReader
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# --- HELPER: Sanitize string agar aman untuk fpdf (latin-1 only) ---
def safe_str(text):
    if not isinstance(text, str):
        text = str(text)
    return text.encode('latin-1', errors='replace').decode('latin-1')

# --- FUNGSI PENGGABUNG PDF ---
def merge_attachments_to_invoice(invoice_pdf_path, attachment_paths):
    writer = PdfWriter()
    try:
        reader = PdfReader(invoice_pdf_path)
        for page in reader.pages:
            writer.add_page(page)
            
        for attachment in attachment_paths:
            ext = os.path.splitext(attachment)[1].lower()
            temp_pdf = attachment + "_temp.pdf"
            
            if ext in ['.jpg', '.jpeg', '.png']:
                with open(temp_pdf, "wb") as f:
                    f.write(img2pdf.convert(attachment))
                attach_reader = PdfReader(temp_pdf)
            elif ext == '.pdf':
                attach_reader = PdfReader(attachment)
            else: 
                continue
                
            for page in attach_reader.pages:
                writer.add_page(page)
                
            if os.path.exists(temp_pdf): 
                os.remove(temp_pdf)
                
        with open(invoice_pdf_path, "wb") as f:
            writer.write(f)
        return True
    except Exception as e:
        print(f"Error merging: {e}")
        return False

# --- KELAS PENGELOLA DATA ---
class InvoiceGenerator:
    def __init__(self, txt_path, excel_path):
        self.txt_path = txt_path
        self.excel_path = excel_path
        self.base_folder = "DOWNLOAD_PDF"
        if not os.path.exists(self.base_folder): os.makedirs(self.base_folder)
        self.customers = self.load_customer_data()
        self.invoices = self.parse_txt_data()

    def refresh_data(self):
        self.customers = self.load_customer_data()
        self.invoices = self.parse_txt_data()

    def get_next_invoice_counter(self):
        folders = [f for f in os.listdir(self.base_folder) if os.path.isdir(os.path.join(self.base_folder, f))]
        max_num = 0
        pattern = re.compile(r'^(\d{4})_')
        for f in folders:
            match = pattern.match(f)
            if match:
                num = int(match.group(1))
                if num > max_num: max_num = num
        return max_num + 1

    def load_customer_data(self):
        cols = ['Customer', 'alamat', 'detail_pengiriman', 'special_notes', 'NAMA PT']
        if not os.path.exists(self.excel_path):
            pd.DataFrame(columns=cols).to_excel(self.excel_path, index=False)
            return {}
        try:
            df = pd.read_excel(self.excel_path, engine='openpyxl')
            customer_dict = {}
            for _, row in df.iterrows():
                if pd.notna(row.get('Customer')):
                    nama_toko = " ".join(str(row['Customer']).split()).upper()
                    customer_dict[nama_toko] = {
                        'alamat': str(row.get('alamat', '')).strip(),
                        'detail_pengiriman': str(row.get('detail_pengiriman', '-')).strip(),
                        'special_notes': str(row.get('special_notes', '-')).strip(),
                        'nama_pt': str(row.get('NAMA PT', 'INDO UTAMA OTOPARTS')).strip().upper()
                    }
            return customer_dict
        except: return {}

    def save_new_customer(self, name, alamat, pengiriman, notes, pt_name):
        new_row = {
            'Customer': name.upper(), 
            'alamat': alamat, 
            'detail_pengiriman': pengiriman, 
            'special_notes': notes,
            'NAMA PT': pt_name.upper()
        }
        self.customers[name.upper()] = {
            'alamat': alamat, 'detail_pengiriman': pengiriman, 
            'special_notes': notes, 'nama_pt': pt_name.upper()
        }
        try:
            df = pd.read_excel(self.excel_path)
            df = df[df['Customer'].str.upper() != name.upper()]
            df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
            df.to_excel(self.excel_path, index=False)
        except Exception as e: print(f"Error Save Excel: {e}")

    def parse_txt_data(self):
        if not os.path.exists(self.txt_path): return {}
        bulan_map = {'Jan':'01','Feb':'02','Mar':'03','Apr':'04','May':'05','Jun':'06',
                     'Jul':'07','Aug':'08','Sep':'09','Oct':'10','Nov':'11','Dec':'12'}
        with open(self.txt_path, 'r', encoding='utf-8', errors='ignore') as f:
            lines = f.readlines()
        data_toko = {}
        current_toko = None
        for line in lines:
            line = line.strip()
            header_match = re.search(r"(\d{1,2}) (\w{3}) (\d{4}),\s*([^,;]+)", line)
            if header_match:
                day, month_str, year, raw_toko = header_match.groups()
                nama_bersih = " ".join(raw_toko.split()).upper()
                current_toko = raw_toko 
                if current_toko not in data_toko:
                    res_db = self.customers.get(nama_bersih, None)
                    data_toko[current_toko] = {
                        'date_display': f"{day} {month_str} {year}",
                        'date_serial': f"{day.zfill(2)}{bulan_map.get(month_str, '00')}{year}",
                        'alamat': res_db['alamat'] if res_db else "",
                        'DETAIL PENGIRIMAN': res_db['detail_pengiriman'] if res_db else "", 
                        'special_notes': res_db['special_notes'] if res_db else "",
                        'nama_pt': res_db['nama_pt'] if res_db else "INDO UTAMA OTOPARTS",
                        'items': []
                    }
                continue
            parts = [p.strip() for p in line.split(';')]
            if len(parts) > 13 and "CUKUP" in parts[13].upper() and current_toko:
                try:
                    harga_str = parts[7].replace('.', '').replace(',', '').strip()
                    float(harga_str)  # validasi numerik sebelum append
                    data_toko[current_toko]['items'].append({
                        'qty': parts[0], 'kode': parts[3],
                        'nama_barang': f"{parts[4]} {parts[5]} {parts[6]}".strip(),
                        'harga': harga_str
                    })
                except (ValueError, IndexError):
                    continue
        return data_toko

# --- KELAS DESAIN PDF ---
class PDFInvoice(FPDF):
    def header_content(self, pt_name):
        base_dir = os.path.dirname(os.path.abspath(__file__))
        
        if "ASIA JAYA" in pt_name.upper():
            logo_file, title = "logoajo.jpg", "PT ASIA JAYA OTOMOTIF"
        else:
            logo_file, title = "logo.jpg", "INDO UTAMA OTOPARTS"

        logo_path = os.path.join(base_dir, logo_file)
        if os.path.exists(logo_path):
            self.image(logo_path, 10, 8, 22)
        self.set_font('Arial', 'B', 12); self.set_x(38)
        self.cell(0, 6, safe_str(title), ln=False)
        self.set_font('Arial', 'B', 16); self.cell(0, 6, 'PROFORMA INVOICE', ln=True, align='R')
        self.set_font('Arial', '', 8); self.set_x(38)
        self.cell(0, 4, 'Komplek Ruko Gang Jangkung No. 11A', ln=True); self.ln(10)

    def create_pdf(self, toko, info, inv_no):
        pt_name = info.get('nama_pt', 'INDO UTAMA OTOPARTS')
        is_ajo_ppn = "(PPN)" in pt_name.upper()
        
        self.add_page()
        self.header_content(pt_name.replace("(PPN)", "").strip())
        
        suffix = "AJO" if "ASIA JAYA" in pt_name.upper() else "IUO"
        rekening = "TRANSFER BCA 074-010-5302 A/N PT ASIA JAYA OTOMOTIF" if suffix == "AJO" else "TRANSFER BCA 0741158590 A/N LIM STEPHEN"
        
        # --- HEADER INFO ---
        self.set_font('Arial', 'B', 9); curr_y = self.get_y()
        self.cell(100, 5, safe_str(f'CUSTOMER : {toko.upper()}'))
        inv_formatted = f"INV/{info['date_serial']}/{suffix}/{str(inv_no).zfill(4)}"
        self.set_font('Arial', '', 9); self.set_xy(140, curr_y)
        self.cell(60, 5, safe_str(f'INVOICE : {inv_formatted}'), align='R', ln=True)
        
        self.set_xy(10, curr_y + 5)
        self.set_font('Arial', 'B', 9); self.write(5, "ALAMAT   : ")
        self.set_font('Arial', '', 9); self.multi_cell(85, 5, safe_str(f'{info["alamat"]}'))
        
        after_address_y = self.get_y()
        self.set_xy(140, curr_y + 5)
        self.cell(60, 5, safe_str(f'TANGGAL : {info["date_display"]}'), align='R', ln=True)
        
        self.set_y(max(after_address_y, self.get_y()) + 5)
        
        # --- TABEL BARANG ---
        col_widths = [25, 95, 15, 25, 30]
        self.set_fill_color(240, 240, 240); self.set_font('Arial', 'B', 8)
        headers = ['SKU', 'DESKRIPSI', 'QTY', 'HARGA', 'TOTAL']
        for i, h in enumerate(headers): self.cell(col_widths[i], 7, h, 1, 0, 'C', True)
        self.ln()
        
        self.set_font('Arial', '', 8); total_dpp = 0
        for it in info['items']:
            try:
                qty = int(float(it['qty']))
                harga_raw = float(it['harga'])
            except (ValueError, TypeError):
                continue
            harga_satuan = math.floor(harga_raw / 1.11) if is_ajo_ppn else int(harga_raw)
            subtotal = qty * harga_satuan
            total_dpp += subtotal
            
            start_row_y = self.get_y()
            self.set_xy(10+col_widths[0], start_row_y)
            self.multi_cell(col_widths[1], 6, safe_str(it['nama_barang']), 1, 'L')
            h_row = max(6, self.get_y()-start_row_y)
            self.set_xy(10, start_row_y); self.cell(col_widths[0], h_row, safe_str(it['kode']), 1, 0, 'L')
            self.set_xy(10+col_widths[0]+col_widths[1], start_row_y); self.cell(col_widths[2], h_row, str(qty), 1, 0, 'C')
            self.cell(col_widths[3], h_row, f"{harga_satuan:,}", 1, 0, 'R')
            self.cell(col_widths[4], h_row, f"{subtotal:,}", 1, 1, 'R')
        
        # --- TOTALAN ---
        self.set_font('Arial', 'B', 9)
        if is_ajo_ppn:
            ppn_11 = math.floor(total_dpp * 0.11)
            grand_total = total_dpp + ppn_11
            self.cell(sum(col_widths[:4]), 7, 'TOTAL DPP', 1, 0, 'R')
            self.cell(col_widths[4], 7, f'{total_dpp:,}', 1, 1, 'R')
            self.cell(sum(col_widths[:4]), 7, 'PPN 11%', 1, 0, 'R')
            self.cell(col_widths[4], 7, f'{ppn_11:,}', 1, 1, 'R')
            self.cell(sum(col_widths[:4]), 8, 'GRAND TOTAL', 1, 0, 'R', True)
            self.cell(col_widths[4], 8, safe_str(f'Rp {grand_total:,}'), 1, 1, 'R', True)
        else:
            self.cell(sum(col_widths[:4]), 8, 'GRAND TOTAL', 1, 0, 'R', True)
            self.cell(col_widths[4], 8, safe_str(f'Rp {total_dpp:,}'), 1, 1, 'R', True)
            
        # --- FOOTER ---
        self.ln(5); self.set_font('Arial', 'B', 8); self.cell(0, 5, 'PEMBAYARAN :'); self.ln(5)
        self.cell(0, 5, safe_str(rekening)); self.ln(8)
        self.cell(0, 5, 'DETAIL PENGIRIMAN :'); self.ln(5)
        self.set_font('Arial', '', 8); self.multi_cell(0, 5, safe_str(f"{info['DETAIL PENGIRIMAN']}"))
        
        if info['special_notes'] and info['special_notes'] != '-':
            self.ln(3); self.set_font('Arial', 'B', 8); self.cell(0, 5, 'SPECIAL NOTES :'); self.ln(5)
            self.set_font('Arial', '', 8); self.multi_cell(0, 5, safe_str(f"{info['special_notes']}"))

        # --- CATATAN PENTING ---
        self.ln(5)
        self.set_font('Arial', 'B', 8); self.write(5, 'PENTING: ')
        self.set_font('Arial', 'I', 8)
        
        footer_msg = '- Kerusakan dalam proses pengiriman oleh jasa kurir bukan tanggung jawab kami, \n diskusikan keamanan paket dengan jasa kirim yang Anda Pilih.'
        
        if "PPN" in pt_name.upper():
            footer_msg += '\n- Faktur Pajak akan dikirimkan tanggal 15-20 setiap bulan depan berikutnya.'
            
        self.multi_cell(0, 5, safe_str(footer_msg))

# --- DIALOG BOX PENGISIAN ---
def ask_customer_data(toko_name, current_data=None):
    input_root = tk.Toplevel(); input_root.title(f"Data: {toko_name}"); input_root.geometry("600x880"); input_root.grab_set()
    
    old_alamat = current_data['alamat'] if current_data else ""
    old_kirim = current_data['DETAIL PENGIRIMAN'] if current_data else ""
    old_notes = current_data['special_notes'] if current_data else ""
    old_pt = current_data['nama_pt'] if current_data else "INDO UTAMA OTOPARTS"

    tk.Label(input_root, text=f"SETTING DATA: {toko_name}", font=("Arial", 12, "bold"), fg="blue").pack(pady=15)
    tk.Label(input_root, text="ALAMAT PENGIRIMAN:", font=("Arial", 10, "bold")).pack(pady=2)
    t_alamat = tk.Text(input_root, height=8, width=65, font=("Arial", 10)); t_alamat.pack(padx=20); t_alamat.insert("1.0", old_alamat)
    tk.Label(input_root, text="PENGIRIMAN (Expedisi/Motor):", font=("Arial", 10, "bold")).pack(pady=10)
    e_kirim = tk.Entry(input_root, width=70, font=("Arial", 10)); e_kirim.pack(); e_kirim.insert(0, old_kirim)
    tk.Label(input_root, text="SPECIAL NOTES:", font=("Arial", 10, "bold")).pack(pady=10)
    t_notes = tk.Text(input_root, height=8, width=65, font=("Arial", 10)); t_notes.pack(padx=20); t_notes.insert("1.0", old_notes)
    
    tk.Label(input_root, text="PILIH PT UNTUK INVOICE INI:", font=("Arial", 10, "bold"), fg="red").pack(pady=15)
    pt_var = tk.StringVar(value=old_pt)
    tk.Radiobutton(input_root, text="INDO UTAMA OTOPARTS", variable=pt_var, value="INDO UTAMA OTOPARTS").pack()
    tk.Radiobutton(input_root, text="PT ASIA JAYA OTOMOTIF", variable=pt_var, value="PT ASIA JAYA OTOMOTIF").pack()
    tk.Radiobutton(input_root, text="PT ASIA JAYA OTOMOTIF (PPN)", variable=pt_var, value="PT ASIA JAYA OTOMOTIF (PPN)", fg="darkgreen").pack()

    result = {}
    def save():
        result.update({'alamat': t_alamat.get("1.0", tk.END).strip(), 'pengiriman': e_kirim.get().strip() or "-", 
                        'notes': t_notes.get("1.0", tk.END).strip() or "-", 'nama_pt': pt_var.get()})
        input_root.destroy()

    tk.Button(input_root, text="SIMPAN & LANJUT", command=save, bg="green", fg="white", font=("Arial", 11, "bold"), pady=12, width=35).pack(pady=30)
    input_root.wait_window(); return result

# --- SELECTION WINDOW ---
def show_selection_window(gen):
    root = tk.Tk(); root.title("Invoice System"); root.geometry("950x650")
    
    def refresh_tree():
        for i in tree.get_children(): tree.delete(i)
        gen.refresh_data()
        next_num = gen.get_next_invoice_counter()
        for toko, data in gen.invoices.items():
            try:
                total = sum(int(float(it['qty'])) * int(float(it['harga'])) for it in data['items'])
            except (ValueError, TypeError):
                total = 0
            status = "OK ✅" if data['alamat'] else "BARU ❌"
            tree.insert('', tk.END, values=(str(next_num).zfill(4), toko.upper(), data['nama_pt'], status, f"Rp {total:,}"))
            next_num += 1

    top_frame = tk.Frame(root); top_frame.pack(pady=10)
    tk.Button(top_frame, text="📂 BUKA FOLDER DOWNLOAD", command=lambda: os.startfile(gen.base_folder), bg="gold", font=("Arial", 9, "bold")).pack(side="left", padx=5)
    tk.Button(top_frame, text="🔄 REFRESH DATA (TXT)", command=refresh_tree, bg="lightgrey", font=("Arial", 9)).pack(side="left", padx=5)

    tree = ttk.Treeview(root, columns=('no', 'toko', 'pt', 'status', 'total'), show='headings')
    tree.heading('no', text='No'); tree.heading('toko', text='Nama Toko'); tree.heading('pt', text='NAMA PT'); tree.heading('status', text='Status'); tree.heading('total', text='Total')
    tree.column('no', width=60); tree.column('pt', width=220); tree.column('status', width=100); tree.column('total', anchor='e')
    
    refresh_tree(); tree.pack(fill='both', expand=True, padx=20)

    selected_data = []
    def on_submit():
        if not tree.selection():
            messagebox.showwarning("Peringatan", "Pilih minimal satu toko!")
            return
        for item in tree.selection():
            t_name = tree.item(item)['values'][1]
            for o_name, data in gen.invoices.items():
                if o_name.upper() == t_name: selected_data.append((o_name, data))
        root.destroy()
    
    root.protocol("WM_DELETE_WINDOW", lambda: os._exit(0))
    tk.Button(root, text="PROSES TOKO TERPILIH", command=on_submit, bg="blue", fg="white", font=("Arial", 11, "bold"), pady=12).pack(pady=20)
    root.mainloop(); return selected_data

# --- JALANKAN PROGRAM UTAMA ---
if __name__ == "__main__":
    app_gen = InvoiceGenerator('laporanSO.txt', 'Customer.xlsx')
    
    while True:
        to_print = show_selection_window(app_gen)
        if to_print:
            for toko, data in to_print:
                u = ask_customer_data(toko.upper(), data)
                if u:
                    app_gen.save_new_customer(toko.upper(), u['alamat'], u['pengiriman'], u['notes'], u['nama_pt'])
                    data.update({'alamat': u['alamat'], 'DETAIL PENGIRIMAN': u['pengiriman'], 'special_notes': u['notes'], 'nama_pt': u['nama_pt']})
                    
                    safe_t = re.sub(r'[\\/*?:"<>|]', "", toko).replace(' ', '_').upper()
                    
                    existing_no = None
                    for folder in os.listdir(app_gen.base_folder):
                        folder_path = os.path.join(app_gen.base_folder, folder)
                        if os.path.isdir(folder_path) and folder.endswith("_" + safe_t):
                            match = re.match(r'^(\d{4})_', folder)
                            if match:
                                existing_no = match.group(1)
                                break
                    
                    if existing_no:
                        str_no = existing_no
                        curr_val = int(existing_no)
                    else:
                        curr_val = app_gen.get_next_invoice_counter()
                        str_no = str(curr_val).zfill(4)

                    folder_name = f"{str_no}_{safe_t}"
                    path_f = os.path.join(app_gen.base_folder, folder_name)
                    file_name = f"INV-{str_no}-{safe_t}.pdf"
                    p_pdf = os.path.join(path_f, file_name)

                    os.makedirs(path_f, exist_ok=True)

                    try:
                        pdf = PDFInvoice()
                        pdf.create_pdf(toko, data, curr_val)
                        pdf.output(p_pdf)
                        if not os.path.exists(p_pdf):
                            messagebox.showerror("Error", f"PDF gagal dibuat untuk {toko}.\nFile tidak ditemukan setelah output().")
                            continue
                    except Exception as e:
                        messagebox.showerror("Error Buat PDF", f"Gagal membuat PDF untuk {toko}:\n{e}")
                        continue

                    if messagebox.askyesno("Bukti Transfer", f"Apakah Anda ingin memasukkan BUKTI TRANSFER ke PDF {str_no}?\n(File akan digabungkan ke halaman berikutnya)"):
                        files = filedialog.askopenfilenames(
                            title=f"Pilih File Bukti (Gambar/PDF) untuk {toko}",
                            filetypes=[("All Files", "*.jpg *.jpeg *.png *.pdf"), ("Images", "*.jpg *.jpeg *.png"), ("PDF", "*.pdf")]
                        )
                        
                        if files:
                            p_bukti_folder = os.path.join(path_f, "BUKTI_TRANSFER")
                            os.makedirs(p_bukti_folder, exist_ok=True)
                            for f in files: shutil.copy(f, p_bukti_folder)
                            merge_attachments_to_invoice(p_pdf, files)
                            messagebox.showinfo("Sukses", f"Bukti Transfer berhasil ditambahkan ke Invoice {str_no}")
                else: 
                    continue
            
            messagebox.showinfo("Selesai", "Semua antrian toko telah diproses.")
        else:
            break