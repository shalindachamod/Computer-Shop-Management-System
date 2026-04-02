import pandas as pd
import customtkinter as ctk
from tkinter import messagebox, ttk, filedialog
import tkinter as tk
import os
import shutil
from datetime import datetime, timedelta
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from fpdf import FPDF 

# --- Themes & Styles ---
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

inventory_file = 'Shop_Inventory.xlsx'
history_file = 'Sales_History.xlsx'
backup_folder = 'Backup'
bills_folder = 'Bills'
cart_items = []

# --- පද්ධතිය ආරම්භයේදී Sample Items 20 ඇතුළත් කිරීම ---
def init_files():
    for folder in [backup_folder, bills_folder]:
        if not os.path.exists(folder): os.makedirs(folder)
    
    # Inventory File එක නැතිනම් හෝ අලුතින් සාදනවා නම් Sample Data දමන්න
    if not os.path.exists(inventory_file):
        cols = ['Item Name', 'Cost Price', 'Selling Price', 'Stock', 'Serial Number', 'Warranty', 'Supplier Name', 'Supplier Contact']
        sample_data = [
            ['HP Laptop 15s', 145000, 165000, 10, 'SN-HP-001', '24 Months', 'Abans', '0112334455'],
            ['Dell Vostro 3510', 155000, 175000, 8, 'SN-DE-992', '24 Months', 'Softlogic', '0117654321'],
            ['Logitech Wireless Mouse', 2500, 3800, 25, 'SN-LG-551', '12 Months', 'Techno', '0771234567'],
            ['Fantech Gaming Keyboard', 4500, 6500, 15, 'SN-FT-223', '6 Months', 'PC House', '0112233445'],
            ['Corsair 8GB DDR4 RAM', 7500, 9500, 20, 'SN-CS-881', 'Lifetime', 'Redline', '0714567890'],
            ['Samsung 980 500GB SSD', 14000, 18500, 12, 'SN-SS-441', '36 Months', 'EPSI', '0119876543'],
            ['WD Blue 1TB HDD', 12000, 15000, 4, 'SN-WD-111', '24 Months', 'Barclays', '0114455667'],
            ['ASUS 24" Monitor', 35000, 42000, 6, 'SN-AS-332', '36 Months', 'EPSI', '0119876543'],
            ['TP-Link Wi-Fi Router', 5500, 7800, 18, 'SN-TP-771', '12 Months', 'Singer', '0113344556'],
            ['Kingston 64GB Pen Drive', 1800, 2800, 30, 'SN-KN-001', '60 Months', 'Techno', '0771234567'],
            ['Canon G2010 Printer', 45000, 52000, 3, 'SN-CN-889', '12 Months', 'Metropolitan', '0115566778'],
            ['Intel Core i5 12th Gen', 58000, 68000, 7, 'SN-IN-552', '36 Months', 'PC House', '0112233445'],
            ['MSI RTX 3060 GPU', 115000, 135000, 2, 'SN-MS-306', '36 Months', 'Redline', '0714567890'],
            ['Gigabyte H610 MB', 28000, 34000, 9, 'SN-GB-610', '36 Months', 'Barclays', '0114455667'],
            ['SilverStone 500W PSU', 12500, 16500, 14, 'SN-SV-500', '24 Months', 'Nanotek', '0112223334'],
            ['Cooler Master Casing', 18000, 23500, 5, 'SN-CM-101', 'No', 'Nanotek', '0112223334'],
            ['JBL Quantum Headset', 9500, 14500, 11, 'SN-JB-441', '12 Months', 'Abans', '0112334455'],
            ['Hikvision 2MP Camera', 4500, 6800, 22, 'SN-HK-221', '24 Months', 'Security Pro', '0118877665'],
            ['Prolink 650VA UPS', 15500, 19500, 10, 'SN-PR-650', '24 Months', 'Singer', '0113344556'],
            ['HDMI Cable 3M', 800, 1500, 40, 'N/A', 'No', 'Techno', '0771234567']
        ]
        df = pd.DataFrame(sample_data, columns=cols)
        df.to_excel(inventory_file, index=False)
    
    if not os.path.exists(history_file):
        pd.DataFrame(columns=['Date', 'Time', 'Item Name', 'Qty', 'Cost', 'Revenue', 'Profit']).to_excel(history_file, index=False)

init_files()

# --- PDF Generation ---
class BillPDF(FPDF):
    def header(self):
        self.set_font('Arial', 'B', 20)
        self.cell(0, 10, "SHALINDA'S COMPUTER SHOP", ln=True, align='C')
        self.set_font('Arial', '', 10)
        self.cell(0, 5, "No. 123, Main Road, Colombo | Tel: 011-2345678", ln=True, align='C')
        self.ln(10)

def generate_pdf_bill(cust_name, items, total):
    pdf = BillPDF()
    pdf.add_page()
    bill_no = datetime.now().strftime("%Y%m%d%H%M")
    pdf.set_font('Arial', 'B', 12)
    pdf.cell(0, 10, f"BILL NO: {bill_no} | CUSTOMER: {cust_name.upper()}", ln=True)
    pdf.cell(0, 10, f"DATE: {datetime.now().strftime('%Y-%m-%d %H:%M')}", ln=True); pdf.ln(5)
    pdf.set_fill_color(200, 200, 200); pdf.set_font('Arial', 'B', 10)
    pdf.cell(90, 10, " ITEM NAME", 1, 0, 'L', True); pdf.cell(20, 10, " QTY", 1, 0, 'C', True)
    pdf.cell(40, 10, " UNIT (Rs.)", 1, 0, 'R', True); pdf.cell(40, 10, " TOTAL (Rs.)", 1, 1, 'R', True)
    pdf.set_font('Arial', '', 10)
    for i in items:
        pdf.cell(90, 10, f" {i['Name']}", 1); pdf.cell(20, 10, f" {i['Qty']}", 1, 0, 'C')
        pdf.cell(40, 10, f" {(i['Total']/i['Qty']):,.2f}", 1, 0, 'R'); pdf.cell(40, 10, f" {i['Total']:,.2f}", 1, 1, 'R')
    pdf.ln(5); pdf.set_font('Arial', 'B', 14); pdf.cell(150, 10, "GRAND TOTAL: ", 0, 0, 'R'); pdf.cell(40, 10, f"Rs. {total:,.2f}", 0, 1, 'R')
    path = f"{bills_folder}/Bill_{bill_no}.pdf"; pdf.output(path); return path

# --- Login Window ---
def show_login():
    login_win = ctk.CTk(); login_win.title("Login"); login_win.geometry("400x500")
    login_win.after(100, login_win.focus_force)
    ctk.CTkLabel(login_win, text="SECURE LOGIN", font=("Arial", 24, "bold")).pack(pady=40)
    u_ent = ctk.CTkEntry(login_win, placeholder_text="Username", width=250, height=40); u_ent.pack(pady=15)
    p_ent = ctk.CTkEntry(login_win, placeholder_text="Password", show="*", width=250, height=40); p_ent.pack(pady=15)
    def attempt():
        if u_ent.get() == "admin" and p_ent.get() == "1234": login_win.destroy(); run_main_app()
        else: messagebox.showerror("Error", "Login Failed!")
    ctk.CTkButton(login_win, text="LOGIN", command=attempt, width=200, height=45).pack(pady=30)
    login_win.mainloop()

# --- Main App ---
def run_main_app():
    global root, tree, entry_search, alert_label
    root = ctk.CTk(); root.title("Shalinda's Computer Shop v11.1"); root.geometry("1300x850")
    root.grid_columnconfigure(0, weight=1); root.grid_rowconfigure(3, weight=1)

    def update_low_stock_alert():
        try:
            df = pd.read_excel(inventory_file).fillna(0)
            low_items = df[df['Stock'] < 5]['Item Name'].tolist()
            if low_items: alert_label.configure(text=f"⚠️ LOW STOCK ALERT: {', '.join(low_items)}", text_color="#FF4C4C")
            else: alert_label.configure(text="✅ All items are well-stocked.", text_color="#4CAF50")
        except: pass

    def refresh_table(filtered_df=None):
        for row in tree.get_children(): tree.delete(row)
        try:
            df = pd.read_excel(inventory_file).fillna(0) if filtered_df is None else filtered_df.fillna(0)
            for _, r in df.iterrows():
                tag = 'lowstock' if r['Stock'] < 5 else 'normal'
                tree.insert("", "end", values=(r['Item Name'], f"{r['Selling Price']:.2f}", r['Stock'], r['Serial Number'], r['Warranty'], r['Supplier Name'], r['Supplier Contact']), tags=(tag,))
            update_low_stock_alert()
        except: pass

    def main_search(e):
        q = entry_search.get().strip().lower()
        df = pd.read_excel(inventory_file).fillna(0)
        refresh_table(df[df['Item Name'].str.lower().str.contains(q)])

    def create_form(t, bt, cb, ex=None):
        f_win = ctk.CTkToplevel(root); f_win.geometry("500x800"); f_win.attributes("-topmost", True); f_win.title(t)
        ctk.CTkLabel(f_win, text=t, font=("Arial", 20, "bold")).pack(pady=15)
        fields = [("Item Name", "Item Name"), ("Cost Price", "Cost Price"), ("Selling Price", "Selling Price"), ("Stock", "Stock"), ("Serial No", "Serial Number"), ("Warranty", "Warranty"), ("Supplier", "Supplier Name"), ("Contact", "Supplier Contact")]
        ents = {}
        for l, k in fields:
            fr = ctk.CTkFrame(f_win, fg_color="transparent"); fr.pack(fill="x", padx=40, pady=2)
            ctk.CTkLabel(fr, text=l).pack(anchor="w")
            e = ctk.CTkEntry(fr, width=400, height=35); e.pack(); ents[k] = e
            if ex is not None: e.insert(0, str(ex[k]))
        def sub():
            try:
                d = {k: (float(v.get()) if 'Price' in k else int(v.get()) if 'Stock' in k else v.get().strip().title()) for k, v in ents.items()}
                cb(d, f_win)
            except: messagebox.showerror("Error", "Check data inputs!")
        ctk.CTkButton(f_win, text=bt, command=sub, height=45, fg_color="green" if "ADD" in bt else "orange").pack(pady=20)

    def open_add():
        def cb(d, w):
            df = pd.read_excel(inventory_file).fillna(0)
            pd.concat([df, pd.DataFrame([d])], ignore_index=True).to_excel(inventory_file, index=False)
            refresh_table(); w.destroy(); messagebox.showinfo("Success", "Added!")
        create_form("ADD NEW STOCK", "SAVE ITEM", cb)

    def open_edit():
        sel = tree.selection()
        if not sel: return
        name = tree.item(sel)['values'][0]; df = pd.read_excel(inventory_file).fillna(0)
        def cb(d, w):
            df.loc[df['Item Name'] == name, d.keys()] = d.values()
            df.to_excel(inventory_file, index=False); refresh_table(); w.destroy()
        create_form("EDIT ITEM", "UPDATE", cb, ex=df[df['Item Name'] == name].iloc[0])

    def open_reports():
        rep_win = ctk.CTkToplevel(root); rep_win.title("Reports"); rep_win.geometry("900x600"); rep_win.attributes("-topmost", True)
        side = ctk.CTkFrame(rep_win, width=250); side.pack(side="left", fill="y", padx=10, pady=10)
        def export(d):
            df = pd.read_excel(history_file).fillna(0); df['Date'] = pd.to_datetime(df['Date'])
            fn = f"Report_{datetime.now().strftime('%Y%m%d')}.xlsx"; df[df['Date'] >= (datetime.now() - timedelta(days=d))].to_excel(fn, index=False)
            messagebox.showinfo("Success", f"Saved: {fn}")
        ctk.CTkButton(side, text="WEEKLY SALES", command=lambda: export(7)).pack(pady=10)
        ctk.CTkButton(side, text="MONTHLY SALES", command=lambda: export(30)).pack(pady=10)
        chart_f = ctk.CTkFrame(rep_win); chart_f.pack(side="right", fill="both", expand=True, padx=10, pady=10)
        try:
            df_h = pd.read_excel(history_file).fillna(0); today_s = df_h[df_h['Date'] == datetime.now().strftime("%Y-%m-%d")]
            if not today_s.empty:
                sum_d = today_s.groupby('Item Name')['Revenue'].sum()
                fig, ax = plt.subplots(figsize=(4, 4), dpi=100); fig.patch.set_facecolor('#2b2b2b')
                sum_d.plot(kind='pie', ax=ax, autopct='%1.1f%%', textprops={'color':"w"})
                ax.set_ylabel(''); ax.set_title("Today Sales", color='white')
                FigureCanvasTkAgg(fig, master=chart_f).get_tk_widget().pack(fill="both", expand=True)
            else: ctk.CTkLabel(chart_f, text="No sales data for today.").pack(pady=50)
        except: pass

    def open_billing():
        bill_win = ctk.CTkToplevel(root); bill_win.geometry("700x900"); bill_win.attributes("-topmost", True)
        c_name = ctk.CTkEntry(bill_win, placeholder_text="Customer Name", width=450); c_name.pack(pady=10)
        b_name = ctk.CTkEntry(bill_win, placeholder_text="Search Item...", width=450); b_name.pack(pady=5)
        listb = tk.Listbox(bill_win, width=60, height=5, bg="#2b2b2b", fg="white")
        def suggest(e):
            q = b_name.get().strip().lower(); listb.delete(0, tk.END)
            if q:
                m = pd.read_excel(inventory_file)[pd.read_excel(inventory_file)['Item Name'].str.lower().str.contains(q)]['Item Name'].tolist()
                if m: listb.pack(); [listb.insert(tk.END, x) for x in set(m)]
            else: listb.pack_forget()
        b_name.bind("<KeyRelease>", suggest); listb.bind("<<ListboxSelect>>", lambda e: (b_name.delete(0, tk.END), b_name.insert(0, listb.get(listb.curselection())), listb.pack_forget()))
        b_qty = ctk.CTkEntry(bill_win, placeholder_text="Qty", width=450); b_qty.pack(pady=10)
        cart_box = ctk.CTkTextbox(bill_win, width=600, height=250); cart_box.pack(pady=10)
        def add_i():
            n, q = b_name.get().strip().title(), int(b_qty.get()); df = pd.read_excel(inventory_file).fillna(0); row = df[df['Item Name'] == n]
            if not row.empty and row['Stock'].values[0] >= q:
                cart_items.append({'Name': n, 'Qty': q, 'Total': row['Selling Price'].values[0] * q})
                cart_box.delete("1.0", "end"); cart_box.insert("end", f"Total: Rs. {sum(i['Total'] for i in cart_items):,.2f}")
            else: messagebox.showerror("!", "Error!")
        def finalize():
            if not cart_items or not c_name.get(): return
            df_inv, df_his, now = pd.read_excel(inventory_file).fillna(0), pd.read_excel(history_file).fillna(0), datetime.now()
            for i in cart_items:
                c = float(df_inv[df_inv['Item Name'] == i['Name']]['Cost Price'].values[0])
                df_his = pd.concat([df_his, pd.DataFrame([{'Date': now.strftime("%Y-%m-%d"), 'Time': now.strftime("%H:%M:%S"), 'Item Name': i['Name'], 'Qty': i['Qty'], 'Cost': c*i['Qty'], 'Revenue': i['Total'], 'Profit': i['Total'] - (c*i['Qty'])}])], ignore_index=True)
                df_inv.loc[df_inv['Item Name'] == i['Name'], 'Stock'] -= i['Qty']
            df_his.to_excel(history_file, index=False); df_inv.to_excel(inventory_file, index=False)
            path = generate_pdf_bill(c_name.get(), cart_items, sum(i['Total'] for i in cart_items))
            cart_items.clear(); refresh_table(); bill_win.destroy(); os.startfile(path)
        ctk.CTkButton(bill_win, text="ADD TO CART", command=add_i, fg_color="orange").pack(pady=5)
        ctk.CTkButton(bill_win, text="FINISH & PRINT PDF", command=finalize, fg_color="green").pack(pady=10)

    # --- Main Dashboard ---
    ctk.CTkLabel(root, text="SHALINDA'S PRO SHOP MANAGER", font=("Arial", 26, "bold")).grid(row=0, column=0, pady=15)
    alert_label = ctk.CTkLabel(root, text="", font=("Arial", 13, "bold")); alert_label.grid(row=1, column=0, pady=5)
    entry_search = ctk.CTkEntry(root, placeholder_text="Search Item...", width=600, height=45); entry_search.grid(row=2, column=0, pady=10); entry_search.bind("<KeyRelease>", main_search)
    style = ttk.Style(); style.theme_use("clam"); style.configure("Treeview", background="#2b2b2b", foreground="white", fieldbackground="#2b2b2b", rowheight=35)
    tree = ttk.Treeview(root, columns=('n','p','s','sn','w','snm','sc'), show='headings')
    tree.tag_configure('lowstock', background='#4d1a1a', foreground='white')
    for c, h in zip(['n','p','s','sn','w','snm','sc'], ['Item Name', 'Price', 'Stock', 'Serial', 'Warranty', 'Supplier', 'Contact']): tree.heading(c, text=h)
    tree.grid(row=3, column=0, sticky="nsew", padx=20, pady=10)
    btn_f = ctk.CTkFrame(root, fg_color="transparent"); btn_f.grid(row=4, column=0, pady=30)
    ctk.CTkButton(btn_f, text="+ ADD ITEM", width=180, height=50, command=open_add).pack(side="left", padx=10)
    ctk.CTkButton(btn_f, text="✏️ EDIT", fg_color="#d35400", width=180, height=50, command=open_edit).pack(side="left", padx=10)
    ctk.CTkButton(btn_f, text="🧾 BILLING", fg_color="#1f538d", width=180, height=50, command=open_billing).pack(side="left", padx=10)
    ctk.CTkButton(btn_f, text="📊 REPORTS", fg_color="purple", width=180, height=50, command=open_reports).pack(side="left", padx=10)
    ctk.CTkButton(btn_f, text="❌ CLOSE", fg_color="#922b21", width=180, height=50, command=lambda: (shutil.copy(inventory_file, f"Backup/B_{datetime.now().strftime('%Y%m%d')}.xlsx"), root.destroy())).pack(side="left", padx=10)
    refresh_table(); root.mainloop()

if __name__ == "__main__": show_login()