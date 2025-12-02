import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pyodbc
import pandas as pd

# --- CẤU HÌNH KẾT NỐI SQL SERVER (GIỮ NGUYÊN) ---
def connect_db():
    try:
        conn = pyodbc.connect(
            'DRIVER={SQL Server};'
            'SERVER=LAPTOP-IPGTGPNE;'
            'DATABASE=quanlynhac;'
            'Trusted_Connection=yes;'
        )
        return conn
    except Exception as e:
        try:
            conn = pyodbc.connect(
                'DRIVER={ODBC Driver 17 for SQL Server};'
                'SERVER=LAPTOP-IPGTGPNE;'
                'DATABASE=quanlynhac;'
                'Trusted_Connection=yes;'
            )
            return conn
        except Exception as e2:
            messagebox.showerror("Lỗi kết nối", f"Không kết nối được CSDL.\nLỗi: {e}\nHoặc: {e2}")
            return None

# --- CÁC HÀM XỬ LÝ LOGIC (GIỮ NGUYÊN) ---
def xem_danh_sach():
    conn = connect_db()
    if conn:
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT * FROM baihat")
            rows = cursor.fetchall()
            
            for row in tree.get_children():
                tree.delete(row)
                
            for row in rows:
                tree.insert("", tk.END, values=list(row))
            
            conn.close()
        except Exception as e:
            messagebox.showerror("Lỗi hiển thị", f"Lỗi khi tải dữ liệu: {e}")

def them_bai_hat():
    ma = entry_ma.get()
    ten = entry_ten.get()
    casi = entry_casi.get()
    theloai = combo_theloai.get()
    nam = entry_nam.get()

    if ma == "" or ten == "":
        messagebox.showwarning("Thông báo", "Vui lòng nhập Mã và Tên bài hát!")
        return

    conn = connect_db()
    if conn:
        try:
            cursor = conn.cursor()
            sql = "INSERT INTO baihat (mabaihat, tenbaihat, casi, theloai, namphathanh) VALUES (?, ?, ?, ?, ?)"
            cursor.execute(sql, (ma, ten, casi, theloai, nam))
            conn.commit()
            conn.close()
            messagebox.showinfo("Thành công", "Thêm bài hát thành công!")
            xem_danh_sach()
            huy_bo()
        except Exception as e:
            messagebox.showerror("Lỗi", f"Lỗi khi thêm: {e}")

def sua_bai_hat():
    ma = entry_ma.get()
    ten = entry_ten.get()
    casi = entry_casi.get()
    theloai = combo_theloai.get()
    nam = entry_nam.get()

    if ma == "":
        messagebox.showwarning("Thông báo", "Vui lòng chọn bài hát cần sửa!")
        return

    conn = connect_db()
    if conn:
        try:
            cursor = conn.cursor()
            sql = "UPDATE baihat SET tenbaihat=?, casi=?, theloai=?, namphathanh=? WHERE mabaihat=?"
            cursor.execute(sql, (ten, casi, theloai, nam, ma))
            conn.commit()
            conn.close()
            messagebox.showinfo("Thành công", "Cập nhật thành công!")
            xem_danh_sach()
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể sửa: {e}")

def xoa_bai_hat():
    ma = entry_ma.get()
    if ma == "":
        messagebox.showwarning("Thông báo", "Vui lòng nhập Mã bài hát để xóa!")
        return
    
    xac_nhan = messagebox.askyesno("Xác nhận", "Bạn có chắc muốn xóa bài hát này?")
    if xac_nhan:
        conn = connect_db()
        if conn:
            try:
                cursor = conn.cursor()
                sql = "DELETE FROM baihat WHERE mabaihat=?"
                cursor.execute(sql, (ma,))
                conn.commit()
                conn.close()
                messagebox.showinfo("Thành công", "Đã xóa bài hát!")
                xem_danh_sach()
                huy_bo()
            except Exception as e:
                messagebox.showerror("Lỗi", f"Lỗi khi xóa: {e}")

def tim_kiem():
    tu_khoa = entry_timkiem.get()
    conn = connect_db()
    if conn:
        try:
            cursor = conn.cursor()
            sql = "SELECT * FROM baihat WHERE tenbaihat LIKE ? OR mabaihat LIKE ?"
            val = (f"%{tu_khoa}%", f"%{tu_khoa}%")
            cursor.execute(sql, val)
            rows = cursor.fetchall()
            
            for row in tree.get_children():
                tree.delete(row)
            for row in rows:
                tree.insert("", tk.END, values=list(row))
            conn.close()
        except Exception as e:
            messagebox.showerror("Lỗi", f"Lỗi tìm kiếm: {e}")

def xuat_excel():
    if len(tree.get_children()) < 1:
        messagebox.showwarning("Thông báo", "Danh sách trống, không có dữ liệu để xuất!")
        return

    file_path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                             filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                                             title="Lưu file Excel")
    
    if file_path:
        try:
            data = []
            for row_id in tree.get_children():
                row_data = tree.item(row_id)['values']
                data.append(row_data)
            
            columns = ["Mã Bài Hát", "Tên Bài Hát", "Ca Sĩ", "Thể Loại", "Năm Phát Hành"]
            df = pd.DataFrame(data, columns=columns)
            df.to_excel(file_path, index=False)
            messagebox.showinfo("Thành công", f"Đã xuất file thành công tại:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể xuất file Excel:\n{e}")

def huy_bo():
    entry_ma.delete(0, tk.END)
    entry_ten.delete(0, tk.END)
    entry_casi.delete(0, tk.END)
    combo_theloai.set('')
    entry_nam.delete(0, tk.END)

def get_row(event):
    selection = tree.selection()
    if selection:
        row_id = selection[0]
        data = tree.item(row_id)['values']
        huy_bo()
        entry_ma.insert(0, data[0])
        entry_ten.insert(0, data[1])
        entry_casi.insert(0, data[2])
        combo_theloai.set(data[3])
        entry_nam.insert(0, data[4])

# =========================================================================
# --- GIAO DIỆN (ĐÃ SỬA CỐ ĐỊNH GÓC TRÁI) ---
# =========================================================================

root = tk.Tk()
root.title("Quản Lý Bài Hát (SQL Server)")
root.geometry("1000x650") 

# --- 1. TIÊU ĐỀ ---
lbl_title = tk.Label(root, text="QUẢN LÝ BÀI HÁT", font=("Arial", 20, "bold"), fg="blue")
lbl_title.pack(pady=(10, 5))

# --- 2. TÌM KIẾM (Xếp ngay dưới tiêu đề) ---
frame_search = tk.Frame(root)
frame_search.pack(pady=5, fill=tk.X)

search_container = tk.Frame(frame_search)
search_container.pack()

tk.Label(search_container, text="Tìm kiếm (Tên/Mã):", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
entry_timkiem = tk.Entry(search_container, width=40, font=("Arial", 10))
entry_timkiem.pack(side=tk.LEFT, padx=5)

btn_timkiem = tk.Button(search_container, text="Tìm", command=tim_kiem, bg="#008CBA", fg="white")
btn_timkiem.pack(side=tk.LEFT, padx=5)

btn_hienthi = tk.Button(search_container, text="Xem tất cả", command=xem_danh_sach)
btn_hienthi.pack(side=tk.LEFT, padx=5)


# --- 3. CÁC NÚT CHỨC NĂNG (Xếp dưới thanh tìm kiếm) ---
frame_buttons = tk.Frame(root, bg="#f0f0f0", bd=1, relief=tk.GROOVE)
frame_buttons.pack(pady=10, fill=tk.X, padx=20)

button_container = tk.Frame(frame_buttons)
button_container.pack(pady=10)

btn_them = tk.Button(button_container, text="Thêm", width=12, command=them_bai_hat, bg="#4CAF50", fg="white", font=("Arial", 9, "bold"))
btn_them.grid(row=0, column=0, padx=5)

btn_sua = tk.Button(button_container, text="Sửa", width=12, command=sua_bai_hat, bg="#FFC107", font=("Arial", 9, "bold"))
btn_sua.grid(row=0, column=1, padx=5)

btn_xoa = tk.Button(button_container, text="Xóa", width=12, command=xoa_bai_hat, bg="#F44336", fg="white", font=("Arial", 9, "bold"))
btn_xoa.grid(row=0, column=2, padx=5)

btn_huy = tk.Button(button_container, text="Hủy / Mới", width=12, command=huy_bo, font=("Arial", 9))
btn_huy.grid(row=0, column=3, padx=5)

btn_excel = tk.Button(button_container, text="Xuất Excel", width=12, command=xuat_excel, bg="#2196F3", fg="white", font=("Arial", 9, "bold"))
btn_excel.grid(row=0, column=4, padx=5)

btn_thoat = tk.Button(button_container, text="Thoát", width=10, command=root.quit, bg="#555", fg="white")
btn_thoat.grid(row=0, column=5, padx=20)


# --- 4. PHẦN THÂN (Chia cột Trái/Phải) ---
frame_body = tk.Frame(root)
frame_body.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

# --- 4.1 CỘT NHẬP LIỆU (Neo góc trên bên trái) ---
# Dùng anchor='n' để nó dính lên trên cùng, không giãn xuống dưới
frame_left = tk.LabelFrame(frame_body, text="Thông tin bài hát", font=("Arial", 11, "bold"), padx=10, pady=10)
frame_left.pack(side=tk.LEFT, anchor="n", fill=tk.NONE, padx=(0, 10))

# Thứ tự bạn yêu cầu: Năm -> Mã -> Ca sĩ -> Thể loại -> Tên
tk.Label(frame_left, text="Năm phát hành:", font=("Arial", 10)).pack(anchor="w", pady=(5, 0))
entry_nam = tk.Entry(frame_left, font=("Arial", 10), width=30)
entry_nam.pack(pady=5)

tk.Label(frame_left, text="Mã bài hát:", font=("Arial", 10)).pack(anchor="w", pady=(10, 0))
entry_ma = tk.Entry(frame_left, font=("Arial", 10), width=30)
entry_ma.pack(pady=5)

tk.Label(frame_left, text="Ca sĩ:", font=("Arial", 10)).pack(anchor="w", pady=(10, 0))
entry_casi = tk.Entry(frame_left, font=("Arial", 10), width=30)
entry_casi.pack(pady=5)

tk.Label(frame_left, text="Thể loại:", font=("Arial", 10)).pack(anchor="w", pady=(10, 0))
combo_theloai = ttk.Combobox(frame_left, values=["Pop", "Rock", "Ballad", "R&B", "Rap", "Indie"], font=("Arial", 10), width=28)
combo_theloai.pack(pady=5)

tk.Label(frame_left, text="Tên bài hát:", font=("Arial", 10)).pack(anchor="w", pady=(10, 0))
entry_ten = tk.Entry(frame_left, font=("Arial", 10), width=30)
entry_ten.pack(pady=5)


# --- 4.2 BẢNG DỮ LIỆU (Bên phải - chiếm hết phần còn lại) ---
frame_right = tk.Frame(frame_body)
frame_right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

# Thêm thanh cuộn
scrollbar = tk.Scrollbar(frame_right)
scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

columns = ("ma", "ten", "casi", "theloai", "nam")
tree = ttk.Treeview(frame_right, columns=columns, show="headings", yscrollcommand=scrollbar.set)

tree.heading("ma", text="Mã Bài Hát")
tree.heading("ten", text="Tên Bài Hát")
tree.heading("casi", text="Ca Sĩ")
tree.heading("theloai", text="Thể Loại")
tree.heading("nam", text="Năm Phát Hành")

tree.column("ma", width=80)
tree.column("ten", width=200)
tree.column("casi", width=150)
tree.column("theloai", width=100)
tree.column("nam", width=80)

tree.pack(fill=tk.BOTH, expand=True)
scrollbar.config(command=tree.yview)

tree.bind('<ButtonRelease-1>', get_row)

xem_danh_sach()

root.mainloop()