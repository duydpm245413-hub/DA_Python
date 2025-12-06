import re
import mysql.connector
import threading
import random
import time
import tkinter as tk
from tkinter import messagebox, filedialog
from tkinter import ttk  # Vẫn cần ttk cho Treeview
from datetime import datetime, date, timedelta
from openpyxl import Workbook

# ********** SỬ DỤNG CUSTOMTKINTER (CTK) **********
import customtkinter as ctk

# Thiết lập chế độ mặc định của CustomTkinter
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

# =================================================================
#                         CẤU HÌNH DATABASE & ỨNG DỤNG
# =================================================================
db_config = {
    'host': 'localhost',
    'user': 'root',
    'password': '123456',  # <--- THAY BẰNG MẬT KHẨU MySQL CỦA BẠN (Thường là '' hoặc 'root')
    'database': 'qlsach'
}

# Mức phạt 5.000 VND/ngày cho sách quá hạn trả
FINE_PER_DAY = 5000.0


# =================================================================
#                         HÀM HỖ TRỢ VÀ DB
# =================================================================

def format_money(value):
    """Định dạng số thành tiền tệ: 100000 -> 100.000 VND"""
    if value is None: return "0 VND"
    try:
        formatted = f"{int(value):,}".replace(",", ".")
        return formatted + " VND"
    except (ValueError, TypeError):
        return str(value)


def parse_money_input(input_str):
    """Chuyển chuỗi tiền tệ thành số thực (float)"""
    if not input_str: return 0.0
    # Xóa tất cả dấu chấm, phẩy, khoảng trắng, VND, và chỉ giữ lại số
    cleaned_str = re.sub(r'[.,\s VND]', '', input_str)
    try:
        return float(cleaned_str)
    except ValueError:
        return 0.0  # Trả về 0 nếu không hợp lệ để tránh lỗi crash


def format_date_input(input_str):
    """Chuyển chuỗi ngày sang định dạng YYYY-MM-DD"""
    if not input_str: return None
    if input_str.lower() in ('', 'none'): return None
    try:
        # Nếu đã là YYYY-MM-DD
        return datetime.strptime(input_str, "%Y-%m-%d").strftime("%Y-%m-%d")
    except ValueError:
        try:
            # Thử định dạng DD/MM/YYYY
            return datetime.strptime(input_str, "%d/%m/%Y").strftime("%Y-%m-%d")
        except ValueError:
            raise ValueError("Định dạng ngày không hợp lệ. Vui lòng sử dụng YYYY-MM-DD hoặc DD/MM/YYYY.")


def connect_db(db_name=db_config['database'], raise_error=False):
    """Hàm kết nối đến database."""
    try:
        config = db_config.copy()
        if db_name == "server_only":
            if 'database' in config: del config['database']
        conn = mysql.connector.connect(**config)
        return conn
    except mysql.connector.Error as err:
        if raise_error: raise err
        print(f"Lỗi kết nối DB: {err}")
        return None


def create_tables():
    """Tạo database và các bảng cần thiết."""
    try:
        # 1. Tạo Database nếu chưa tồn tại
        server_conn = connect_db(db_name="server_only")
        if server_conn:
            cur = server_conn.cursor()
            cur.execute(f"CREATE DATABASE IF NOT EXISTS {db_config['database']}")
            cur.close()
            server_conn.close()
    except Exception as e:
        print(f"Lỗi tạo Database: {e}")
        return

    # 2. Kết nối đến Database vừa tạo và tạo bảng
    conn = connect_db()
    if not conn: return
    try:
        cur = conn.cursor()

        cur.execute("""
                    CREATE TABLE IF NOT EXISTS users
                    (
                        id
                        INT
                        AUTO_INCREMENT
                        PRIMARY
                        KEY,
                        username
                        VARCHAR
                    (
                        50
                    ) UNIQUE NOT NULL,
                        password VARCHAR
                    (
                        255
                    ) NOT NULL,
                        role VARCHAR
                    (
                        50
                    ) DEFAULT 'user'
                        )
                    """)
        cur.execute("""
                    CREATE TABLE IF NOT EXISTS books
                    (
                        ma_sach
                        VARCHAR
                    (
                        20
                    ) PRIMARY KEY,
                        ten_sach VARCHAR
                    (
                        255
                    ) NOT NULL,
                        the_loai VARCHAR
                    (
                        100
                    ),
                        nha_xb VARCHAR
                    (
                        150
                    ),
                        gia DECIMAL
                    (
                        10,
                        2
                    ),
                        so_luong INT DEFAULT 0,
                        ngay_nhap DATE,
                        tac_gia VARCHAR
                    (
                        150
                    )
                        )
                    """)
        cur.execute("""
                    CREATE TABLE IF NOT EXISTS sales
                    (
                        id
                        INT
                        AUTO_INCREMENT
                        PRIMARY
                        KEY,
                        ma_sach
                        VARCHAR
                    (
                        20
                    ) NOT NULL,
                        so_luong INT NOT NULL,
                        gia_moi_don_vi DECIMAL
                    (
                        10,
                        2
                    ) NOT NULL,
                        tong_tien DECIMAL
                    (
                        10,
                        2
                    ) NOT NULL,
                        thoi_gian_ban DATETIME DEFAULT CURRENT_TIMESTAMP,
                        FOREIGN KEY
                    (
                        ma_sach
                    ) REFERENCES books
                    (
                        ma_sach
                    ) ON DELETE CASCADE
                        )
                    """)
        cur.execute("""
                    CREATE TABLE IF NOT EXISTS loans
                    (
                        id
                        INT
                        AUTO_INCREMENT
                        PRIMARY
                        KEY,
                        ma_sach
                        VARCHAR
                    (
                        20
                    ) NOT NULL,
                        ten_nguoi_muon VARCHAR
                    (
                        255
                    ) NOT NULL,
                        sdt VARCHAR
                    (
                        20
                    ),
                        ngay_muon DATE NOT NULL,
                        ngay_tra DATE,
                        ngay_tra_thuc_te DATETIME,
                        tien_phat DECIMAL
                    (
                        10,
                        2
                    ) DEFAULT 0.0,
                        FOREIGN KEY
                    (
                        ma_sach
                    ) REFERENCES books
                    (
                        ma_sach
                    ) ON DELETE CASCADE
                        )
                    """)
        conn.commit()
        print("Kiểm tra và tạo bảng thành công.")

        # Chèn user admin mặc định
        cur.execute("SELECT COUNT(*) FROM users WHERE username = 'admin'")
        if cur.fetchone()[0] == 0:
            cur.execute("INSERT INTO users (username, password, role) VALUES ('admin', 'admin', 'admin')")
            print("Đã chèn user admin mặc định: admin/admin")
        conn.commit()

    except Exception as e:
        print(f"Lỗi tạo bảng: {e}")
    finally:
        if 'conn' in locals() and conn.is_connected(): conn.close()


def insert_initial_data():
    """Chèn dữ liệu mẫu cho bảng books nếu bảng trống."""
    conn = connect_db()
    if not conn: return
    try:
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM books")
        if cur.fetchone()[0] > 0: return

        categories = ["Khoa Học", "Tiểu Thuyết", "Lịch Sử", "Truyện Tranh", "Văn Học", "Kinh Doanh", "Công Nghệ",
                      "Triết Học", "Sách Giáo Khoa", "Du Lịch"]
        authors = ["Nguyễn Văn A", "Trần Thị B", "Lê Văn C", "Phạm Thị D", "Hoàng Văn E"]
        publishers = ["NXB Trẻ", "NXB Kim Đồng", "NXB Giáo Dục", "NXB Tổng Hợp", "NXB Văn Học"]

        books_data = []
        for i in range(1, 101):
            ma = f"S{i:03d}"
            ten = f"Tên Sách Mẫu {i}"
            the_loai = random.choice(categories)
            nha_xb = random.choice(publishers)
            gia = random.uniform(50000, 350000)
            so_luong = random.randint(5, 50)
            days_ago = random.randint(30, 730)
            ngay_nhap = (date.today() - timedelta(days=days_ago)).strftime("%Y-%m-%d")
            tac_gia = random.choice(authors)
            books_data.append((ma, ten, the_loai, nha_xb, gia, so_luong, ngay_nhap, tac_gia))

        cur.executemany("""
                        INSERT INTO books (ma_sach, ten_sach, the_loai, nha_xb, gia, so_luong, ngay_nhap, tac_gia)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                        """, books_data)

        conn.commit()
        print("Đã chèn dữ liệu mẫu thành công.")

    except Exception as e:
        print("insert_initial_data error:", e)
    finally:
        if conn and conn.is_connected(): conn.close()


# --- BookManagerCore: Lớp chứa toàn bộ logic thao tác với DB ---
class BookManagerCore:
    @staticmethod
    def add_book_record(data):
        conn = connect_db()
        if not conn: return False, "Lỗi kết nối DB"
        try:
            cur = conn.cursor()
            cur.execute("""
                        INSERT INTO books (ma_sach, ten_sach, the_loai, nha_xb, gia, so_luong, ngay_nhap, tac_gia)
                        VALUES (%(ma_sach)s, %(ten_sach)s, %(the_loai)s, %(nha_xb)s, %(gia)s, %(so_luong)s,
                                %(ngay_nhap)s, %(tac_gia)s)
                        """, data)
            conn.commit()
            return True, "Thêm sách thành công."
        except mysql.connector.IntegrityError:
            return False, f"Mã sách '{data['ma_sach']}' đã tồn tại."
        except Exception as e:
            return False, f"Lỗi thêm sách: {e}"
        finally:
            conn.close()

    @staticmethod
    def update_book_record(data):
        conn = connect_db()
        if not conn: return False, "Lỗi kết nối DB"
        try:
            cur = conn.cursor()
            cur.execute("""
                        UPDATE books
                        SET ten_sach=%(ten_sach)s,
                            the_loai=%(the_loai)s,
                            nha_xb=%(nha_xb)s,
                            gia=%(gia)s,
                            so_luong=%(so_luong)s,
                            ngay_nhap=%(ngay_nhap)s,
                            tac_gia=%(tac_gia)s
                        WHERE ma_sach = %(ma_sach)s
                        """, data)
            conn.commit()
            if cur.rowcount == 0: return False, f"Không tìm thấy sách có mã '{data['ma_sach']}'."
            return True, "Cập nhật sách thành công."
        except Exception as e:
            return False, f"Lỗi cập nhật sách: {e}"
        finally:
            conn.close()

    @staticmethod
    def delete_book_record(ma_sach):
        conn = connect_db()
        if not conn: return False, "Lỗi kết nối DB"
        try:
            cur = conn.cursor()
            cur.execute("DELETE FROM books WHERE ma_sach=%s", (ma_sach,))
            conn.commit()
            if cur.rowcount == 0: return False, f"Không tìm thấy sách có mã '{ma_sach}'."
            return True, "Xóa sách thành công."
        except mysql.connector.IntegrityError:
            return False, "Không thể xóa sách do có dữ liệu bán hàng/mượn liên quan."
        except Exception as e:
            return False, f"Lỗi xóa sách: {e}"
        finally:
            conn.close()

    @staticmethod
    def fetch_books(filter_text=None, category="All"):
        conn = connect_db()
        if not conn: return []
        sql = "SELECT ma_sach, ten_sach, the_loai, nha_xb, gia, so_luong, ngay_nhap, tac_gia FROM books WHERE 1=1"
        params = []
        if category and category != "All":
            sql += " AND the_loai = %s";
            params.append(category)
        if filter_text:
            sql += " AND (ma_sach LIKE %s OR ten_sach LIKE %s OR tac_gia LIKE %s)"
            search_pattern = f"%{filter_text}%";
            params.extend([search_pattern, search_pattern, search_pattern])
        sql += " ORDER BY ma_sach ASC"
        try:
            cur = conn.cursor();
            cur.execute(sql, tuple(params));
            return cur.fetchall()
        except Exception as e:
            print("fetch_books error:", e);
            return []
        finally:
            conn.close()

    @staticmethod
    def sell_book(ma_sach, so_luong, gia_moi_don_vi):
        conn = connect_db()
        if not conn: return False, "Lỗi kết nối DB"
        try:
            cur = conn.cursor()
            cur.execute("SELECT so_luong, gia FROM books WHERE ma_sach = %s", (ma_sach,));
            r = cur.fetchone()
            if not r: return False, f"Mã sách '{ma_sach}' không tồn tại."
            current_qty, default_price = r
            if current_qty < so_luong: return False, f"Không đủ sách trong kho. Hiện có: {current_qty} cuốn."
            if gia_moi_don_vi <= 0:
                gia_moi_don_vi = default_price or 0
                if gia_moi_don_vi == 0: return False, "Sách chưa có giá mặc định, vui lòng nhập giá bán."

            tong_tien = so_luong * gia_moi_don_vi

            # Giảm số lượng sách
            cur.execute("UPDATE books SET so_luong = so_luong - %s WHERE ma_sach = %s", (so_luong, ma_sach))

            # Ghi nhận giao dịch bán hàng
            cur.execute("INSERT INTO sales (ma_sach, so_luong, gia_moi_don_vi, tong_tien) VALUES (%s, %s, %s, %s)",
                        (ma_sach, so_luong, gia_moi_don_vi, tong_tien))
            conn.commit()
            return True, f"Đã bán thành công {so_luong} x {ma_sach}. Tổng tiền: {format_money(tong_tien)}."
        except Exception as e:
            conn.rollback();
            return False, f"Lỗi bán sách: {e}"
        finally:
            conn.close()

    @staticmethod
    def fetch_sales(limit=100):
        conn = connect_db()
        if not conn: return []
        try:
            cur = conn.cursor()
            cur.execute(
                "SELECT id, ma_sach, so_luong, gia_moi_don_vi, tong_tien, thoi_gian_ban FROM sales ORDER BY thoi_gian_ban DESC LIMIT %s",
                (limit,))
            return cur.fetchall()
        except Exception as e:
            print("fetch_sales error:", e);
            return []
        finally:
            conn.close()

    @staticmethod
    def borrow_book(ma_sach, ten_nguoi_muon, sdt, ngay_muon, ngay_tra=None):
        conn = connect_db()
        if not conn: return False, "Lỗi kết nối DB"
        try:
            cur = conn.cursor()
            cur.execute("SELECT so_luong FROM books WHERE ma_sach = %s", (ma_sach,));
            r = cur.fetchone()
            if not r: return False, f"Mã sách '{ma_sach}' không tồn tại."
            if r[0] < 1: return False, f"Mã sách '{ma_sach}' đã hết hàng."

            # Giảm số lượng sách
            cur.execute("UPDATE books SET so_luong = so_luong - 1 WHERE ma_sach = %s", (ma_sach,))

            # Ghi nhận mượn
            cur.execute(
                "INSERT INTO loans (ma_sach, ten_nguoi_muon, sdt, ngay_muon, ngay_tra) VALUES (%s, %s, %s, %s, %s)",
                (ma_sach, ten_nguoi_muon, sdt, ngay_muon, ngay_tra))
            conn.commit()
            return True, f"Ghi nhận mượn sách '{ma_sach}' thành công."
        except Exception as e:
            conn.rollback();
            return False, f"Lỗi mượn sách: {e}"
        finally:
            conn.close()

    @staticmethod
    def return_book(loan_id, fine_rate=FINE_PER_DAY):
        conn = connect_db()
        if not conn: return False, "Lỗi kết nối DB"
        try:
            cur = conn.cursor()
            cur.execute("SELECT ma_sach, ngay_tra, ngay_tra_thuc_te FROM loans WHERE id = %s", (loan_id,));
            r = cur.fetchone()
            if not r: return False, f"Không tìm thấy ID mượn '{loan_id}'."
            ma_sach, ngay_tra_hen, returned_at = r
            if returned_at is not None: return False, "Sách này đã được trả trước đó."

            tien_phat = 0.0;
            today = date.today()
            if ngay_tra_hen and today > ngay_tra_hen:
                days_overdue = (today - ngay_tra_hen).days
                if days_overdue > 0: tien_phat = days_overdue * fine_rate

            # Cập nhật thông tin trả sách
            cur.execute("UPDATE loans SET ngay_tra_thuc_te = NOW(), tien_phat = %s WHERE id = %s", (tien_phat, loan_id))

            # Tăng số lượng sách trong kho
            cur.execute("UPDATE books SET so_luong = so_luong + 1 WHERE ma_sach = %s", (ma_sach,))
            conn.commit()

            fine_msg = f" (Phí phạt: {format_money(tien_phat)})" if tien_phat > 0 else ""
            return True, f"Sách '{ma_sach}' đã được trả thành công.{fine_msg}"
        except Exception as e:
            conn.rollback();
            return False, f"Lỗi trả sách: {e}"
        finally:
            conn.close()

    @staticmethod
    def fetch_loans():
        conn = connect_db()
        if not conn: return []
        try:
            cur = conn.cursor()
            cur.execute("""
                        SELECT id,
                               ma_sach,
                               ten_nguoi_muon,
                               sdt,
                               ngay_muon,
                               ngay_tra,
                               CASE WHEN ngay_tra_thuc_te IS NULL THEN 'CHƯA TRẢ' ELSE 'ĐÃ TRẢ' END,
                               tien_phat,
                               IF(ngay_tra IS NOT NULL AND ngay_tra < CURDATE() AND ngay_tra_thuc_te IS NULL, 'QUÁ HẠN',
                                  'BÌNH THƯỜNG') AS trang_thai
                        FROM loans
                        ORDER BY id DESC
                        """)
            return cur.fetchall()
        except Exception as e:
            print("fetch_loans error:", e);
            return []
        finally:
            conn.close()

    @staticmethod
    def fetch_overdue_loans():
        conn = connect_db()
        if not conn: return []
        try:
            cur = conn.cursor()
            cur.execute("""
                        SELECT id, ma_sach, ten_nguoi_muon, sdt, ngay_muon, ngay_tra
                        FROM loans
                        WHERE ngay_tra_thuc_te IS NULL
                          AND ngay_tra < %s
                        """, (date.today().strftime("%Y-%m-%d"),))
            return cur.fetchall()
        except Exception as e:
            print("fetch_overdue_loans error:", e);
            return []
        finally:
            conn.close()

    @staticmethod
    def get_stats():
        conn = connect_db()
        stats = {"total_books": 0, "total_revenue": 0.0, "current_loans": 0, "overdue_loans": 0, "total_fines": 0.0}
        if not conn: return stats
        try:
            cur = conn.cursor()
            cur.execute("SELECT SUM(so_luong) FROM books");
            stats["total_books"] = cur.fetchone()[0] or 0
            cur.execute("SELECT SUM(tong_tien) FROM sales");
            stats["total_revenue"] = cur.fetchone()[0] or 0.0
            cur.execute("SELECT COUNT(*) FROM loans WHERE ngay_tra_thuc_te IS NULL");
            stats["current_loans"] = cur.fetchone()[0] or 0
            cur.execute("SELECT COUNT(*) FROM loans WHERE ngay_tra_thuc_te IS NULL AND ngay_tra < CURDATE()");
            stats["overdue_loans"] = cur.fetchone()[0] or 0
            cur.execute("SELECT SUM(tien_phat) FROM loans WHERE tien_phat > 0");
            stats["total_fines"] = cur.fetchone()[0] or 0.0
        except Exception as e:
            print("get_stats error:", e)
        finally:
            conn.close()
        return stats

    @staticmethod
    def get_top_sales_books(limit=10):
        conn = connect_db()
        if not conn: return []
        try:
            cur = conn.cursor()
            cur.execute("""
                        SELECT b.ma_sach, b.ten_sach, SUM(s.so_luong), SUM(s.tong_tien)
                        FROM sales s
                                 JOIN books b ON s.ma_sach = b.ma_sach
                        GROUP BY b.ma_sach, b.ten_sach
                        ORDER BY SUM(s.so_luong) DESC
                            LIMIT %s
                        """, (limit,))
            return cur.fetchall()
        except Exception as e:
            print("get_top_sales_books error:", e);
            return []
        finally:
            conn.close()

    @staticmethod
    def get_top_borrowed_books(limit=10):
        conn = connect_db()
        if not conn: return []
        try:
            cur = conn.cursor()
            cur.execute("""
                        SELECT b.ma_sach, b.ten_sach, COUNT(l.id) as total_loans
                        FROM loans l
                                 JOIN books b ON l.ma_sach = b.ma_sach
                        GROUP BY b.ma_sach, b.ten_sach
                        ORDER BY total_loans DESC
                            LIMIT %s
                        """, (limit,))
            return cur.fetchall()
        except Exception as e:
            print("get_top_borrowed_books error:", e);
            return []
        finally:
            conn.close()


# =================================================================
#                       LỚP GIAO DIỆN CHÍNH (Sử dụng CTk)
# =================================================================
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Library PRO - Dashboard Hiện Đại")
        self.geometry("1200x760")
        self.minsize(1050, 650)
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)

        self.is_logged_in = False
        self.current_username = ""
        self.notifications = []
        self.content_frames = {}
        self.search_var = ctk.StringVar()
        self.category_var = ctk.StringVar(value="All")
        self.password_visible = False  # Biến mới để theo dõi trạng thái ẩn/hiện mật khẩu

        # Các biến form cho Quản lý Sách
        self.fvars = {"ma": ctk.StringVar(), "ten": ctk.StringVar(), "theloai": ctk.StringVar(),
                      "nha_xb": ctk.StringVar(),
                      "gia": ctk.StringVar(), "so_luong": ctk.StringVar(), "ngay_nhap": ctk.StringVar(),
                      "tac_gia": ctk.StringVar()}

        # Các biến cho Đăng nhập
        self.login_user_var = ctk.StringVar()
        self.login_pass_var = ctk.StringVar()

        # Khởi tạo luồng kiểm tra quá hạn
        self.start_overdue_thread()

        # Khởi tạo giao diện Đăng nhập
        self.auth_frame = ctk.CTkFrame(self)
        self.auth_frame.place(relx=0.5, rely=0.5, anchor=ctk.CENTER)
        self.build_login_ui()

    # --- Threads & Notifications ---
    def start_overdue_thread(self):
        t = threading.Thread(target=self.overdue_check_loop, daemon=True)
        t.start()

    def overdue_check_loop(self):
        while True:
            if self.is_logged_in:
                overdue_loans = BookManagerCore.fetch_overdue_loans()
                if overdue_loans and not self.notifications:
                    self.push_notification(f"🔔 Cảnh báo: Có {len(overdue_loans)} sách đã quá hạn trả!")
            time.sleep(300)  # Kiểm tra mỗi 5 phút (300 giây)

    def push_notification(self, msg):
        ts = datetime.now().strftime("%H:%M:%S")
        self.notifications.insert(0, f"[{ts}] {msg}")
        if len(self.notifications) > 200: self.notifications.pop()
        if hasattr(self, 'lbl_unread'): self.lbl_unread.configure(text=str(len(self.notifications)))

    def show_notifications_popup(self):
        win = ctk.CTkToplevel(self)
        win.title("Thông báo")
        win.geometry("600x400")
        win.grab_set()

        ctk.CTkLabel(win, text="DANH SÁCH THÔNG BÁO", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)

        list_frame = ctk.CTkScrollableFrame(win)
        list_frame.pack(fill=ctk.BOTH, expand=True, padx=10, pady=(0, 10))

        if not self.notifications:
            ctk.CTkLabel(list_frame, text="Không có thông báo mới.", anchor="center").pack(fill="x", padx=5, pady=20)
        else:
            for n in self.notifications:
                ctk.CTkLabel(list_frame, text=n, anchor="w", fg_color="transparent").pack(fill="x", padx=5, pady=2)

        self.notifications = []
        self.lbl_unread.configure(text="0")

        ctk.CTkButton(win, text="Đóng", command=win.destroy).pack(pady=6)

    # --- Auth UI ---
    def build_login_ui(self):
        for widget in self.auth_frame.winfo_children(): widget.destroy()

        auth_card = ctk.CTkFrame(self.auth_frame, corner_radius=15, border_width=2, border_color="#3498db")
        auth_card.pack(padx=60, pady=60)

        ctk.CTkLabel(auth_card, text="LIBRARY PRO", font=ctk.CTkFont(size=24, weight="bold"),
                     text_color="#3498db").pack(pady=(25, 5))
        ctk.CTkLabel(auth_card, text="Đăng nhập quản lý", font=ctk.CTkFont(size=16)).pack(pady=(10, 20))

        # Tài khoản
        ctk.CTkLabel(auth_card, text="Tài khoản", anchor="w").pack(fill="x", padx=30, pady=(10, 0))
        ent_user = ctk.CTkEntry(auth_card, textvariable=self.login_user_var, width=280, corner_radius=8)
        ent_user.pack(padx=30, pady=(0, 10))

        # Mật khẩu
        ctk.CTkLabel(auth_card, text="Mật khẩu", anchor="w").pack(fill="x", padx=30, pady=(10, 0))

        # Khung chứa Entry và nút con mắt
        pass_frame = ctk.CTkFrame(auth_card, fg_color="transparent")
        pass_frame.pack(padx=30, pady=(0, 20), fill="x")
        pass_frame.grid_columnconfigure(0, weight=1)

        self.ent_pass = ctk.CTkEntry(pass_frame, textvariable=self.login_pass_var, show="*", width=240, corner_radius=8)
        self.ent_pass.grid(row=0, column=0, sticky="ew")

        # Nút con mắt để ẩn/hiện mật khẩu
        self.btn_toggle_pass = ctk.CTkButton(pass_frame, text="👁️", width=40, command=self.toggle_password_visibility,
                                             fg_color=self._apply_appearance_mode(
                                                 ctk.ThemeManager.theme["CTkEntry"]["fg_color"]),
                                             hover_color=self._apply_appearance_mode(
                                                 ctk.ThemeManager.theme["CTkEntry"]["border_color"]),
                                             text_color=self._apply_appearance_mode(
                                                 ctk.ThemeManager.theme["CTkLabel"]["text_color"]),
                                             corner_radius=8)
        self.btn_toggle_pass.grid(row=0, column=1, padx=(5, 0), sticky="e")

        # Nút Đăng nhập
        ctk.CTkButton(auth_card, text="Đăng nhập (admin/admin)",
                      command=lambda: self.do_login(ent_user.get(), self.ent_pass.get()),
                      fg_color="#27ae60", hover_color="#2ecc71", corner_radius=8).pack(pady=(10, 5), padx=30, fill="x")

        # Nút Kiểm tra DB
        ctk.CTkButton(auth_card, text="Kiểm tra DB", command=lambda: self.check_db_connection(),
                      fg_color="#34495e", hover_color="#49657c", corner_radius=8).pack(pady=(10, 25), padx=30, fill="x")

        ent_user.focus_set()

    def toggle_password_visibility(self):
        """Ẩn/hiện mật khẩu và thay đổi biểu tượng nút con mắt."""
        if self.password_visible:
            self.ent_pass.configure(show="*")
            self.btn_toggle_pass.configure(text="👁️")
            self.password_visible = False
        else:
            self.ent_pass.configure(show="")
            self.btn_toggle_pass.configure(text="🔒")
            self.password_visible = True

    def check_db_connection(self):
        """Kiểm tra kết nối DB và báo lỗi/thành công."""
        if connect_db():
            messagebox.showinfo("Kết nối", "Kết nối CSDL thành công!")
        else:
            messagebox.showerror("Lỗi", "DB lỗi - Kiểm tra mật khẩu trong db_config hoặc MySQL Server chưa chạy!")

    def do_login(self, u, p):
        conn = connect_db()
        if not conn: messagebox.showerror("Lỗi", "Lỗi kết nối CSDL"); return
        if not u or not p: messagebox.showerror("Lỗi", "Không được để trống tài khoản/mật khẩu"); return

        try:
            cur = conn.cursor()
            cur.execute("SELECT id FROM users WHERE username=%s AND password=%s", (u, p))
            r = cur.fetchone()
            if r:
                self.is_logged_in = True
                self.current_username = u
                self.auth_frame.place_forget()
                self.build_main_ui()
            else:
                messagebox.showerror("Lỗi", "Sai user hoặc password")
        except Exception as e:
            messagebox.showerror("Lỗi", str(e))
        finally:
            conn.close()

    def do_logout(self):
        if not messagebox.askyesno("Xác nhận", "Bạn có chắc chắn muốn đăng xuất?"): return
        self.is_logged_in = False
        self.current_username = ""
        self.login_user_var.set("")
        self.login_pass_var.set("")
        self.notifications = []

        for w in self.winfo_children(): w.destroy()

        self.auth_frame = ctk.CTkFrame(self)
        self.auth_frame.place(relx=0.5, rely=0.5, anchor=ctk.CENTER)
        self.build_login_ui()
        messagebox.showinfo("Thông báo", "Đã đăng xuất")

    # --- Main UI (Dashboard) ---
    def build_main_ui(self):
        # 1. Sidebar (Menu)
        self.sidebar_frame = ctk.CTkFrame(self, width=220, corner_radius=0,
                                          fg_color=ctk.ThemeManager.theme["CTkFrame"]["top_fg_color"])
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")

        logo_label = ctk.CTkLabel(self.sidebar_frame, text=" 📚 LIBRARY PRO",
                                  font=ctk.CTkFont(family="Arial", size=20, weight="bold"), text_color="#3498db")
        logo_label.pack(pady=(20, 10), padx=20)

        ctk.CTkLabel(self.sidebar_frame, text=f"Xin chào: {self.current_username.upper()}",
                     font=ctk.CTkFont(size=12, weight="bold")).pack(pady=(0, 20))

        self.menu_items = [
            ("🏠 Trang Chủ", "home"),
            ("📖 Quản Lý Sách", "book_management"),
            ("🤝 Mượn / Trả Sách", "loan_management"),
            ("📊 Báo Cáo & Thống Kê", "report_stats"),
            ("⚙️ Cài đặt", "settings")
        ]

        for text, name in self.menu_items:
            ctk.CTkButton(self.sidebar_frame, text=text, fg_color="transparent", hover_color="#34495e", anchor="w",
                          height=40, command=lambda n=name: self.show_content(n)).pack(fill="x", padx=10, pady=5)

        # Logout Button
        ctk.CTkButton(self.sidebar_frame, text="➡️ Đăng xuất", fg_color="#e74c3c", hover_color="#c0392b",
                      corner_radius=8, command=self.do_logout).pack(fill="x", padx=20, pady=(50, 20))

        # 2. Main Content Frame
        self.main_content_frame = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        self.main_content_frame.grid(row=0, column=1, sticky="nsew", padx=10, pady=10)
        self.main_content_frame.grid_rowconfigure(1, weight=1)
        self.main_content_frame.grid_columnconfigure(0, weight=1)

        # Header (Top Bar)
        self.header_frame = ctk.CTkFrame(self.main_content_frame, corner_radius=8, height=60)
        self.header_frame.grid(row=0, column=0, sticky="new", padx=10, pady=(0, 10))
        self.header_frame.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(self.header_frame, text="HỆ THỐNG QUẢN LÝ THƯ VIỆN",
                     font=ctk.CTkFont(size=22, weight="bold"), text_color="#3498db").grid(row=0, column=0, sticky="w",
                                                                                          padx=15, pady=15)

        # Notification Bell
        self.lbl_unread = ctk.CTkButton(self.header_frame, text="🔔 0", width=80, height=35, fg_color="#e74c3c",
                                        hover_color="#c0392b", command=self.show_notifications_popup)
        self.lbl_unread.grid(row=0, column=1, padx=15, pady=15, sticky="e")

        # 3. Content Area (Tab View)
        self.content_container = ctk.CTkFrame(self.main_content_frame, corner_radius=8, fg_color="transparent")
        self.content_container.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))
        self.content_container.grid_rowconfigure(0, weight=1)
        self.content_container.grid_columnconfigure(0, weight=1)

        # Khởi tạo các khung nội dung
        self.init_home_frame()
        self.init_book_management_frame()
        self.init_loan_management_frame()
        self.init_report_stats_frame()

        # Hiển thị mặc định trang chủ
        self.show_content("home")

    def show_content(self, name):
        """Hiển thị khung nội dung được chọn và ẩn các khung khác."""
        for frame_name, frame in self.content_frames.items():
            if frame_name == name:
                frame.grid(row=0, column=0, sticky="nsew")
            else:
                frame.grid_forget()

        # Cập nhật dữ liệu cho khung Báo Cáo khi hiển thị
        if name == "report_stats":
            self.refresh_report_stats()

    # --- Home Frame ---
    def init_home_frame(self):
        tab_home = ctk.CTkScrollableFrame(self.content_container, fg_color="transparent", label_text="TRANG CHỦ")
        self.content_frames["home"] = tab_home
        tab_home.grid_columnconfigure((0, 1, 2, 3), weight=1)

        # 1. Thống kê nhanh (Cards)
        cards_data = [
            ("Tổng Sách Tồn Kho", "total_books", "#3498db", "cuốn"),
            ("Tổng Doanh Thu", "total_revenue", "#2ecc71", "VND"),
            ("Đang Cho Mượn", "current_loans", "#f39c12", "lượt"),
            ("Sách Quá Hạn Trả", "overdue_loans", "#e74c3c", "lượt"),
            ("Tổng Tiền Phạt", "total_fines", "#9b59b6", "VND"),
        ]

        self.stats_cards = {}
        # Đảm bảo chỉ 4 cột được sử dụng, thẻ thứ 5 sẽ xuống dòng
        for i, (title, key, color, unit) in enumerate(cards_data):
            card = ctk.CTkFrame(tab_home, corner_radius=10, fg_color=color, height=120)
            card.grid(row=i // 4, column=i % 4, sticky="ew", padx=10, pady=20)
            tab_home.grid_columnconfigure(i % 4, weight=1)

            ctk.CTkLabel(card, text=title, font=ctk.CTkFont(size=14, weight="bold"), text_color="white").pack(
                pady=(10, 5))
            lbl_value = ctk.CTkLabel(card, text="...", font=ctk.CTkFont(size=28, weight="bold"), text_color="white")
            lbl_value.pack(pady=(0, 5))
            ctk.CTkLabel(card, text=unit, font=ctk.CTkFont(size=12, weight="bold"), text_color="white").pack(
                pady=(0, 10))
            self.stats_cards[key] = lbl_value

        # 2. Top 10 Sách (Sử dụng lại Treeview)
        # Khung chứa Top Sách Bán và Mượn
        top_books_frame = ctk.CTkFrame(tab_home, fg_color="transparent")
        top_books_frame.grid(row=1, column=0, columnspan=4, sticky="ew", padx=10, pady=10)
        top_books_frame.grid_columnconfigure((0, 1), weight=1)

        # Top Sales
        top_sales_frame = ctk.CTkFrame(top_books_frame, corner_radius=10)
        top_sales_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=10)
        top_sales_frame.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(top_sales_frame, text="📈 10 SÁCH BÁN CHẠY NHẤT", font=ctk.CTkFont(size=16, weight="bold")).pack(
            pady=10)
        self.top_sales_tree = ttk.Treeview(top_sales_frame, columns=("ma_sach", "ten_sach", "sl_ban", "doanh_thu"),
                                           show="headings", height=10)
        self.top_sales_tree.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        for col, h, w in zip(self.top_sales_tree["columns"], ["Mã Sách", "Tên Sách", "SL Bán", "Doanh Thu"],
                             [80, 200, 80, 150]):
            self.top_sales_tree.column(col, width=w, anchor=tk.CENTER);
            self.top_sales_tree.heading(col, text=h)

        # Top Borrowed
        top_borrow_frame = ctk.CTkFrame(top_books_frame, corner_radius=10)
        top_borrow_frame.grid(row=0, column=1, sticky="nsew", padx=(10, 0), pady=10)
        top_borrow_frame.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(top_borrow_frame, text="📖 10 SÁCH ĐƯỢC MƯỢN NHIỀU NHẤT",
                     font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)
        self.top_borrow_tree = ttk.Treeview(top_borrow_frame, columns=("ma_sach", "ten_sach", "total_loans"),
                                            show="headings", height=10)
        self.top_borrow_tree.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        for col, h, w in zip(self.top_borrow_tree["columns"], ["Mã Sách", "Tên Sách", "Số Lần Mượn"], [80, 200, 150]):
            self.top_borrow_tree.column(col, width=w, anchor=tk.CENTER);
            self.top_borrow_tree.heading(col, text=h)

        # Chạy lại hàm refresh_stats để cập nhật data cho frame này
        self.after(100, self.refresh_stats)

    def refresh_stats(self):
        """Cập nhật dữ liệu cho Trang Chủ và các Treeview Top 10."""
        stats = BookManagerCore.get_stats()
        # Cập nhật thẻ
        for key, lbl in self.stats_cards.items():
            if key == "total_revenue" or key == "total_fines":
                lbl.configure(text=format_money(stats.get(key, 0)))
            else:
                lbl.configure(text=str(stats.get(key, 0)))

        # Cập nhật Top Sales
        self.top_sales_tree.delete(*self.top_sales_tree.get_children())
        for row in BookManagerCore.get_top_sales_books():
            formatted_row = list(row)
            formatted_row[3] = format_money(row[3])
            self.top_sales_tree.insert("", "end", values=formatted_row)

        # Cập nhật Top Borrowed
        self.top_borrow_tree.delete(*self.top_borrow_tree.get_children())
        for row in BookManagerCore.get_top_borrowed_books():
            self.top_borrow_tree.insert("", "end", values=row)

        # Cập nhật tự động (cho Trang Chủ)
        if self.is_logged_in and self.content_frames["home"].winfo_ismapped():
            self.after(5000, self.refresh_stats)  # Cập nhật sau 5 giây

    # --- Book Management Frame ---
    def init_book_management_frame(self):
        tab_book_management = ctk.CTkScrollableFrame(self.content_container, fg_color="transparent",
                                                     label_text="QUẢN LÝ SÁCH")
        self.content_frames["book_management"] = tab_book_management
        tab_book_management.grid_columnconfigure(1, weight=1)
        tab_book_management.grid_rowconfigure(1, weight=1)

        # --- Left Form Area ---
        left_form = ctk.CTkFrame(tab_book_management, corner_radius=10, border_width=1)
        left_form.grid(row=1, column=0, sticky="nsw", padx=10, pady=(0, 10))
        left_form.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(left_form, text="THÔNG TIN SÁCH", font=ctk.CTkFont(size=16, weight="bold"),
                     text_color="#3498db").grid(row=0, column=0, columnspan=2, sticky="w", pady=(10, 5), padx=5)

        # Form fields
        labels_data = [
            ("Mã Sách", "ma"), ("Tên Sách", "ten"), ("Thể Loại", "theloai"), ("Nhà XB", "nha_xb"),
            ("Giá (VND)", "gia"), ("Số Lượng", "so_luong"), ("Ngày Nhập (YYYY-MM-DD)", "ngay_nhap"),
            ("Tác giả", "tac_gia")
        ]
        for i, (lab, key) in enumerate(labels_data):
            ctk.CTkLabel(left_form, text=lab, anchor="w", font=ctk.CTkFont(weight="bold")).grid(row=i + 1, column=0,
                                                                                                sticky="w",
                                                                                                pady=(10, 0),
                                                                                                padx=(10, 5))
            ctk.CTkEntry(left_form, textvariable=self.fvars[key], width=250, corner_radius=8).grid(row=i + 1, column=1,
                                                                                                   sticky="ew",
                                                                                                   pady=(0, 10),
                                                                                                   padx=(0, 10))

        # --- Form Buttons ---
        button_frame = ctk.CTkFrame(left_form, fg_color="transparent")
        button_frame.grid(row=len(labels_data) + 1, column=0, columnspan=2, pady=15, sticky="ew", padx=10)
        # Cập nhật: Thêm 5 cột để chứa nút Xuất Sách Đã Chọn
        button_frame.grid_columnconfigure((0, 1, 2, 3, 4), weight=1)

        ctk.CTkButton(button_frame, text="➕ Thêm", fg_color="#27ae60", hover_color="#2ecc71", corner_radius=8,
                      command=lambda: self.do_add()).grid(row=0, column=0, padx=3, sticky="ew")
        ctk.CTkButton(button_frame, text="✍️ Sửa", fg_color="#f39c12", hover_color="#f1c40f", corner_radius=8,
                      command=lambda: self.do_update()).grid(row=0, column=1, padx=3, sticky="ew")
        ctk.CTkButton(button_frame, text="🗑️ Xóa", fg_color="#e74c3c", hover_color="#c0392b", corner_radius=8,
                      command=lambda: self.do_delete(self.fvars["ma"].get())).grid(row=0, column=2, padx=3, sticky="ew")
        ctk.CTkButton(button_frame, text="🧹 Xóa Form", fg_color="#34495e", hover_color="#49657c", corner_radius=8,
                      command=self.clear_form).grid(row=0, column=3, padx=3, sticky="ew")
        # THÊM NÚT XUẤT SÁCH ĐÃ CHỌN
        ctk.CTkButton(button_frame, text="📄 Xuất Sách Đã Chọn", fg_color="#3498db", hover_color="#2980b9",
                      corner_radius=8, command=self.export_selected_book).grid(row=0, column=4, padx=3, sticky="ew")

        # --- Quick Sell Area ---
        sell_frame = ctk.CTkFrame(tab_book_management, corner_radius=10, border_width=1)
        sell_frame.grid(row=0, column=0, sticky="new", padx=10, pady=(10, 10))
        sell_frame.grid_columnconfigure(0, weight=1)
        sell_frame.grid_columnconfigure(1, weight=1)
        sell_frame.grid_columnconfigure(2, weight=1)

        ctk.CTkLabel(sell_frame, text="BÁN SÁCH NHANH (Quick Sell)", font=ctk.CTkFont(size=16, weight="bold"),
                     text_color="#2ecc71").grid(row=0, column=0, columnspan=3, sticky="w", pady=(10, 5), padx=5)

        self.sell_ma = ctk.CTkEntry(sell_frame, placeholder_text="Mã Sách", width=100, corner_radius=8)
        self.sell_ma.grid(row=1, column=0, padx=5, pady=(5, 10), sticky="ew")
        self.sell_qty = ctk.CTkEntry(sell_frame, placeholder_text="Số Lượng (mặc định 1)", width=100, corner_radius=8)
        self.sell_qty.grid(row=1, column=1, padx=5, pady=(5, 10), sticky="ew")
        self.sell_price = ctk.CTkEntry(sell_frame, placeholder_text="Giá bán (mặc định giá sách)", width=100,
                                       corner_radius=8)
        self.sell_price.grid(row=1, column=2, padx=5, pady=(5, 10), sticky="ew")

        ctk.CTkButton(sell_frame, text="💵 Bán", command=self.do_sell, fg_color="#e74c3c", hover_color="#c0392b",
                      corner_radius=8).grid(row=2, column=0, columnspan=3, padx=5, pady=(0, 10), sticky="ew")

        # --- Right Table Area ---
        right_area = ctk.CTkFrame(tab_book_management, fg_color="transparent")
        right_area.grid(row=1, column=1, sticky="nsew", padx=10, pady=(0, 0))
        right_area.grid_columnconfigure(0, weight=1)
        right_area.grid_rowconfigure(1, weight=1)

        # Search and Filter
        topf = ctk.CTkFrame(right_area, fg_color="transparent")
        topf.grid(row=0, column=0, sticky="ew", pady=(0, 5))
        topf.grid_columnconfigure(0, weight=1)
        ent_search = ctk.CTkEntry(topf, placeholder_text="Tìm kiếm (Mã/Tên/Tác giả)", textvariable=self.search_var,
                                  width=300, corner_radius=8)
        ent_search.pack(side="left", padx=(0, 10))
        self.search_var.trace_add("write",
                                  lambda *args: self.refresh_tree(self.search_var.get(), self.category_var.get()))
        ctk.CTkLabel(topf, text="Chuyên mục:").pack(side="left", padx=(10, 5))
        categories = ["All", "Khoa Học", "Tiểu Thuyết", "Lịch Sử", "Truyện Tranh", "Văn Học", "Kinh Doanh", "Công Nghệ",
                      "Triết Học", "Sách Giáo Khoa", "Du Lịch"]
        cb_cat = ctk.CTkComboBox(topf, values=categories, variable=self.category_var,
                                 command=lambda e: self.refresh_tree(self.search_var.get(), self.category_var.get()),
                                 width=150, corner_radius=8)
        cb_cat.pack(side="left")

        # Export Button
        ctk.CTkButton(topf, text="📥 Xuất Excel", command=self.export_to_excel, fg_color="#1abc9c",
                      hover_color="#16a085",
                      corner_radius=8).pack(side="right", padx=10)

        # Treeview (Bảng hiển thị sách)
        self.tree = ttk.Treeview(right_area, columns=(
            "ma_sach", "ten_sach", "the_loai", "nha_xb", "gia", "so_luong", "ngay_nhap", "tac_gia"), show="headings")
        self.tree.grid(row=1, column=0, sticky="nsew", pady=(0, 10))
        self.tree.bind('<<TreeviewSelect>>', self.on_tree_select)

        cols = {"ma_sach": ("Mã Sách", 80), "ten_sach": ("Tên Sách", 200), "the_loai": ("Thể Loại", 100),
                "nha_xb": ("Nhà XB", 100), "gia": ("Giá", 90), "so_luong": ("SL", 50),
                "ngay_nhap": ("Ngày Nhập", 90), "tac_gia": ("Tác Giả", 120)}
        for col, (h, w) in cols.items():
            self.tree.column(col, width=w, anchor=tk.CENTER);
            self.tree.heading(col, text=h)

        self.refresh_tree()

    def get_form_data(self):
        """Lấy dữ liệu từ form và chuẩn hóa."""
        data = {k: v.get().strip() for k, v in self.fvars.items()}
        # Chuẩn hóa giá trị
        data['gia'] = parse_money_input(data['gia'])
        data['so_luong'] = int(data['so_luong']) if data['so_luong'].isdigit() else 0
        data['ngay_nhap'] = format_date_input(data['ngay_nhap'])
        data['ma_sach'] = data['ma']
        del data['ma']  # Xóa key cũ, giữ key mới theo tên cột DB
        return data

    def clear_form(self):
        """Xóa trắng form nhập liệu."""
        for var in self.fvars.values(): var.set("")
        self.fvars["ngay_nhap"].set(date.today().strftime("%Y-%m-%d"))
        self.tree.selection_remove(self.tree.selection())

    def on_tree_select(self, event):
        """Đổ dữ liệu từ Treeview vào form khi chọn một dòng."""
        try:
            selected_item = self.tree.focus()
            if not selected_item: return
            values = self.tree.item(selected_item, 'values')
            if not values: return

            # Tên biến trong fvars: ma, ten, theloai, nha_xb, gia, so_luong, ngay_nhap, tac_gia
            keys = ["ma", "ten", "theloai", "nha_xb", "gia", "so_luong", "ngay_nhap", "tac_gia"]
            for i, key in enumerate(keys):
                val = str(values[i])
                if key == 'gia':
                    # Giá trị từ Treeview đã được format (vd: 100.000 VND), cần chuyển ngược lại
                    # để người dùng dễ dàng chỉnh sửa.
                    price_val = parse_money_input(val)
                    self.fvars[key].set(str(int(price_val)))
                else:
                    self.fvars[key].set(val)

            # Cập nhật ô bán sách nhanh
            self.sell_ma.delete(0, tk.END)
            self.sell_ma.insert(0, values[0])
            self.sell_price.delete(0, tk.END)
            # Lấy giá mặc định (chưa format) để đặt vào ô giá bán nhanh
            self.sell_price.insert(0, str(int(parse_money_input(values[4]))))


        except Exception as e:
            print("on_tree_select error:", e)

    def refresh_tree(self, filter_text=None, category="All"):
        """Tải lại dữ liệu sách vào Treeview."""
        self.tree.delete(*self.tree.get_children())
        books = BookManagerCore.fetch_books(filter_text, category)
        for row in books:
            # Format cột giá tiền trước khi hiển thị
            formatted_row = list(row)
            formatted_row[4] = format_money(row[4])
            self.tree.insert("", "end", values=formatted_row)

    def do_add(self):
        """Thực hiện chức năng thêm sách."""
        try:
            data = self.get_form_data()
            if not data['ma_sach'] or not data['ten_sach'] or not data['ngay_nhap']:
                messagebox.showerror("Lỗi", "Vui lòng điền đủ Mã sách, Tên sách và Ngày nhập.")
                return

            success, msg = BookManagerCore.add_book_record(data)
            if success:
                messagebox.showinfo("Thành công", msg)
            else:
                messagebox.showerror("Lỗi", msg)
            self.refresh_tree(self.search_var.get(), self.category_var.get())
            self.clear_form()
        except ValueError as e:
            messagebox.showerror("Lỗi nhập liệu", str(e))
        except Exception as e:
            messagebox.showerror("Lỗi hệ thống", f"Lỗi không xác định: {e}")

    def do_update(self):
        """Thực hiện chức năng sửa sách."""
        try:
            data = self.get_form_data()
            if not data['ma_sach']:
                messagebox.showerror("Lỗi", "Vui lòng chọn sách cần sửa hoặc điền Mã sách.");
                return

            success, msg = BookManagerCore.update_book_record(data)
            if success:
                messagebox.showinfo("Thành công", msg)
            else:
                messagebox.showerror("Lỗi", msg)
            self.refresh_tree(self.search_var.get(), self.category_var.get())
            self.clear_form()
        except ValueError as e:
            messagebox.showerror("Lỗi nhập liệu", str(e))
        except Exception as e:
            messagebox.showerror("Lỗi hệ thống", f"Lỗi không xác định: {e}")

    def do_delete(self, ma_sach):
        """Thực hiện chức năng xóa sách."""
        if not ma_sach:
            messagebox.showerror("Lỗi", "Vui lòng chọn sách cần xóa.");
            return
        if messagebox.askyesno("Xác nhận", f"Bạn có chắc chắn muốn xóa sách '{ma_sach}'?"):
            success, msg = BookManagerCore.delete_book_record(ma_sach)
            if success:
                messagebox.showinfo("Thành công", msg)
            else:
                messagebox.showerror("Lỗi", msg)
            self.refresh_tree(self.search_var.get(), self.category_var.get())
            self.clear_form()

    def do_sell(self):
        """Thực hiện chức năng bán sách nhanh."""
        ma_sach = self.sell_ma.get().strip()
        so_luong_str = self.sell_qty.get().strip() or "1"
        gia_str = self.sell_price.get().strip() or "0"
        try:
            so_luong = int(so_luong_str)
            gia = parse_money_input(gia_str)

            if so_luong <= 0: raise ValueError("Số lượng bán phải lớn hơn 0.")
            if not ma_sach: raise ValueError("Vui lòng nhập Mã Sách.")

            success, msg = BookManagerCore.sell_book(ma_sach, so_luong, gia)
            if success:
                messagebox.showinfo("Bán hàng thành công", msg)
                self.sell_ma.delete(0, tk.END)
                self.sell_qty.delete(0, tk.END)
                self.sell_price.delete(0, tk.END)
            else:
                messagebox.showerror("Lỗi bán hàng", msg)

            self.refresh_tree(self.search_var.get(), self.category_var.get())  # Cập nhật lại số lượng

        except ValueError as e:
            messagebox.showerror("Lỗi nhập liệu", str(e))
        except Exception as e:
            messagebox.showerror("Lỗi hệ thống", f"Lỗi không xác định: {e}")

    def export_to_excel(self):
        """Xuất dữ liệu sách hiện tại (theo bộ lọc) ra file Excel."""
        # Lấy thông số lọc hiện tại từ ô tìm kiếm và combobox Thể loại
        filter_text = self.search_var.get()
        category = self.category_var.get()
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
                                                 title="Lưu file Excel thống kê sách")
        if not file_path: return

        try:
            # Truyền tham số lọc vào hàm fetch_books
            books = BookManagerCore.fetch_books(filter_text, category)
            if not books:
                messagebox.showinfo("Thông báo", "Không có dữ liệu sách phù hợp với bộ lọc hiện tại để xuất.")
                return

            wb = Workbook()
            ws = wb.active
            # Đặt tên sheet rõ ràng hơn (nếu có lọc theo Thể loại)
            sheet_title = f"Sach_{category}" if category != "All" else "DuLieuSach"
            ws.title = sheet_title
            headers = ["Mã Sách", "Tên Sách", "Thể Loại", "Nhà XB", "Giá (VND)", "Số Lượng", "Ngày Nhập", "Tác Giả"]
            ws.append(headers)

            for row in books:
                data = list(row)
                data[4] = float(data[4])  # Chuyển giá sang float cho Excel
                ws.append(data)

            wb.save(file_path)
            messagebox.showinfo("Thành công", f"Đã xuất dữ liệu sách thành công ra:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Lỗi khi xuất Excel: {e}")

    def export_selected_book(self):
        """Xuất dữ liệu của cuốn sách đang được chọn trên Treeview ra file Excel (Xuất 1 cuốn)."""
        selected_item = self.tree.focus()
        if not selected_item:
            messagebox.showerror("Lỗi", "Vui lòng chọn một cuốn sách trong danh sách trước khi xuất.")
            return

        values = self.tree.item(selected_item, 'values')
        data_to_export = list(values)
        ma_sach = data_to_export[0]

        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
                                                 title=f"Lưu file Excel sách {ma_sach}")
        if not file_path: return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = f"Sach_{ma_sach}"  # Lấy Mã Sách làm tên sheet
            headers = ["Mã Sách", "Tên Sách", "Thể Loại", "Nhà XB", "Giá (VND)", "Số Lượng", "Ngày Nhập", "Tác Giả"]
            ws.append(headers)

            # Chuyển giá từ chuỗi tiền tệ (vd: '100.000 VND') sang float trước khi xuất
            try:
                price_float = parse_money_input(data_to_export[4])
                data_to_export[4] = price_float
            except Exception:
                pass  # Giữ nguyên nếu không parse được

            ws.append(data_to_export)

            wb.save(file_path)
            messagebox.showinfo("Thành công", f"Đã xuất dữ liệu sách đã chọn thành công ra:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Lỗi khi xuất Excel: {e}")

    # --- Loan Management Frame ---
    def init_loan_management_frame(self):
        tab_loan = ctk.CTkScrollableFrame(self.content_container, fg_color="transparent", label_text="QUẢN LÝ MƯỢN TRẢ")
        self.content_frames["loan_management"] = tab_loan
        tab_loan.grid_columnconfigure(0, weight=1)
        tab_loan.grid_rowconfigure(1, weight=1)

        # Loan Form
        loan_form_frame = ctk.CTkFrame(tab_loan, corner_radius=10, border_width=1)
        loan_form_frame.grid(row=0, column=0, sticky="ew", padx=5, pady=10)
        loan_form_frame.grid_columnconfigure((0, 1, 2, 3, 4), weight=1)

        self.lvars = {"ma_sach": ctk.StringVar(), "ten_nguoi_muon": ctk.StringVar(), "sdt": ctk.StringVar(),
                      "ngay_muon": ctk.StringVar(value=date.today().strftime("%Y-%m-%d")), "ngay_tra": ctk.StringVar()}
        labels_data = [
            ("Mã Sách", "ma_sach"), ("Người Mượn", "ten_nguoi_muon"), ("SĐT", "sdt"),
            ("Ngày Mượn (YYYY-MM-DD)", "ngay_muon"), ("Ngày Hẹn Trả (YYYY-MM-DD)", "ngay_tra")
        ]
        for i, (lab, key) in enumerate(labels_data):
            ctk.CTkLabel(loan_form_frame, text=lab, anchor="w").grid(row=0, column=i, sticky="w", padx=10, pady=(10, 0))
            ctk.CTkEntry(loan_form_frame, textvariable=self.lvars[key], width=180, corner_radius=8).grid(row=1,
                                                                                                         column=i,
                                                                                                         padx=10,
                                                                                                         pady=(0, 10))
        btn_frame = ctk.CTkFrame(loan_form_frame, fg_color="transparent")
        btn_frame.grid(row=0, column=5, rowspan=2, padx=10, pady=10)

        ctk.CTkButton(btn_frame, text="📥 Ghi Nhận Mượn", command=self.do_borrow, fg_color="#27ae60",
                      hover_color="#2ecc71", corner_radius=8).pack(pady=5, fill="x")
        ctk.CTkButton(btn_frame, text="🔄 Hủy Form", command=lambda: [self.lvars["ma_sach"].set(""),
                                                                     self.lvars["ten_nguoi_muon"].set(""),
                                                                     self.lvars["sdt"].set(""),
                                                                     self.lvars["ngay_tra"].set(""),
                                                                     self.lvars["ngay_muon"].set(
                                                                         date.today().strftime("%Y-%m-%d"))],
                      fg_color="#95a5a6", hover_color="#7f8c8d", corner_radius=8).pack(pady=5, fill="x")

        # Loan History Table
        history_frame = ctk.CTkFrame(tab_loan, corner_radius=10, border_width=1)
        history_frame.grid(row=1, column=0, sticky="nsew", padx=5, pady=10)
        history_frame.grid_columnconfigure(0, weight=1)
        history_frame.grid_rowconfigure(0, weight=1)

        # Treeview (Bảng lịch sử mượn)
        self.loan_tree = ttk.Treeview(history_frame, columns=(
            "id", "ma_sach", "ten_nguoi_muon", "sdt", "ngay_muon", "ngay_tra", "trang_thai", "tien_phat",
            "tinh_trang"), show="headings")
        self.loan_tree.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        self.loan_tree.tag_configure('overdue', background='#f79c9c')  # Màu nền cho sách quá hạn
        self.loan_tree.tag_configure('unreturned', background='#f7f79c')  # Màu nền cho sách chưa trả

        cols_loan = {"id": ("ID", 50), "ma_sach": ("Mã Sách", 80), "ten_nguoi_muon": ("Người Mượn", 150),
                     "sdt": ("SĐT", 100), "ngay_muon": ("Ngày Mượn", 100), "ngay_tra": ("Hẹn Trả", 100),
                     "trang_thai": ("Đã Trả", 80), "tien_phat": ("Phạt", 100), "tinh_trang": ("Tình Trạng", 100)}
        for col, (h, w) in cols_loan.items():
            self.loan_tree.column(col, width=w, anchor=tk.CENTER);
            self.loan_tree.heading(col, text=h)

        # Khung chứa các nút hành động (Trả sách và Xuất Excel)
        action_buttons_frame = ctk.CTkFrame(history_frame, fg_color="transparent")
        action_buttons_frame.grid(row=1, column=0, padx=10, pady=(0, 10), sticky="e")

        # Nút Trả Sách
        ctk.CTkButton(action_buttons_frame, text="✅ Ghi Nhận Trả Sách", command=self.do_return, fg_color="#3498db",
                      hover_color="#2980b9", corner_radius=8).pack(side="left", padx=(0, 10))

        # Nút Xuất Excel Lịch sử Mượn/Trả (Mục đã thêm)
        ctk.CTkButton(action_buttons_frame, text="📥 Xuất Excel", command=self.export_loans_to_excel, fg_color="#1abc9c",
                      hover_color="#16a085", corner_radius=8).pack(side="left")

        self.refresh_loans()

    def refresh_loans(self):
        """Tải lại dữ liệu mượn trả vào Treeview."""
        self.loan_tree.delete(*self.loan_tree.get_children())
        loans = BookManagerCore.fetch_loans()
        for row in loans:
            # row: id, ma_sach, ten_nguoi_muon, sdt, ngay_muon, ngay_tra, is_returned_text, tien_phat, trang_thai
            formatted_row = list(row)
            formatted_row[7] = format_money(row[7])
            trang_thai = row[8]
            is_returned = row[6]
            tags = ()
            if trang_thai == 'QUÁ HẠN':
                tags = ('overdue',)
            elif is_returned == 'CHƯA TRẢ':
                tags = ('unreturned',)

            self.loan_tree.insert("", "end", values=formatted_row, tags=tags)

    def do_borrow(self):
        """Thực hiện chức năng mượn sách."""
        try:
            data = {k: v.get().strip() for k, v in self.lvars.items()}
            data['ngay_muon'] = format_date_input(data['ngay_muon'])
            data['ngay_tra'] = format_date_input(data['ngay_tra'])

            if not data['ma_sach'] or not data['ten_nguoi_muon'] or not data['ngay_muon']:
                raise ValueError("Vui lòng điền đủ Mã sách, Tên người mượn, Ngày mượn.")

            success, msg = BookManagerCore.borrow_book(data['ma_sach'], data['ten_nguoi_muon'], data['sdt'],
                                                       data['ngay_muon'], data['ngay_tra'])
            if success:
                messagebox.showinfo("Thành công", msg);
                self.refresh_loans()
                self.refresh_tree(self.search_var.get(), self.category_var.get())  # Cập nhật SL sách
            else:
                messagebox.showerror("Lỗi", msg)
        except ValueError as e:
            messagebox.showerror("Lỗi nhập liệu", str(e))
        except Exception as e:
            messagebox.showerror("Lỗi hệ thống", f"Lỗi không xác định: {e}")

    def do_return(self):
        """Thực hiện chức năng trả sách."""
        selected_item = self.loan_tree.focus()
        if not selected_item:
            messagebox.showerror("Lỗi", "Vui lòng chọn giao dịch cần trả.");
            return

        values = self.loan_tree.item(selected_item, 'values')
        loan_id = values[0]
        ma_sach = values[1]

        if messagebox.askyesno("Xác nhận Trả Sách", f"Xác nhận trả sách '{ma_sach}' (ID: {loan_id})?"):
            success, msg = BookManagerCore.return_book(loan_id, FINE_PER_DAY)
            if success:
                messagebox.showinfo("Thành công", msg)
                self.refresh_loans()
                self.refresh_tree(self.search_var.get(), self.category_var.get())  # Cập nhật SL sách
            else:
                messagebox.showerror("Lỗi", msg)

    def export_loans_to_excel(self):
        """Xuất dữ liệu lịch sử mượn/trả sách ra file Excel."""
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
                                                 title="Lưu file Excel lịch sử mượn/trả sách")
        if not file_path: return

        try:
            loans = BookManagerCore.fetch_loans()
            if not loans:
                messagebox.showinfo("Thông báo", "Không có dữ liệu mượn/trả để xuất.")
                return

            wb = Workbook()
            ws = wb.active
            ws.title = "LichSuMuonTra"

            # Headers
            headers = ["ID", "Mã Sách", "Tên Người Mượn", "SĐT", "Ngày Mượn", "Ngày Hẹn Trả",
                       "Trạng Thái Trả", "Tiền Phạt (VND)", "Tình Trạng (Quá Hạn/Bình Thường)"]
            ws.append(headers)

            for row in loans:
                # row: id, ma_sach, ten_nguoi_muon, sdt, ngay_muon, ngay_tra, is_returned_text, tien_phat, trang_thai
                data = list(row)

                # Chuyển tiền phạt từ Decimal sang float/int (vị trí 7)
                try:
                    data[7] = float(data[7])
                except:
                    data[7] = 0.0

                ws.append(data)

            wb.save(file_path)
            messagebox.showinfo("Thành công", f"Đã xuất dữ liệu mượn/trả thành công ra:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Lỗi khi xuất Excel: {e}")

    # --- Report & Stats Frame ---
    def init_report_stats_frame(self):
        tab_report = ctk.CTkScrollableFrame(self.content_container, fg_color="transparent",
                                            label_text="BÁO CÁO VÀ THỐNG KÊ")
        self.content_frames["report_stats"] = tab_report
        tab_report.grid_columnconfigure(0, weight=1)
        tab_report.grid_columnconfigure(1, weight=1)

        # Stats Card (Tái sử dụng)
        stats_data = [
            ("Tổng Sách Tồn Kho", "total_books", "#3498db", "cuốn"),
            ("Tổng Doanh Thu", "total_revenue", "#2ecc71", "VND"),
            ("Đang Cho Mượn", "current_loans", "#f39c12", "lượt"),
            ("Sách Quá Hạn Trả", "overdue_loans", "#e74c3c", "lượt"),
            ("Tổng Tiền Phạt", "total_fines", "#9b59b6", "VND"),
        ]

        # TOP 10 SÁCH (Đã đổi lên row 0)
        ctk.CTkLabel(tab_report, text="TOP 10 SÁCH", font=ctk.CTkFont(size=18, weight="bold"),
                     text_color="#3498db").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=10, pady=(15, 0))

        # Khung chứa Top Sách Bán và Mượn (Đã đổi lên row 1)
        top_books_container = ctk.CTkFrame(tab_report, fg_color="transparent")
        top_books_container.grid(row=1, column=0, columnspan=2, sticky="ew", padx=10, pady=10)

        # SỐ LIỆU CHUNG (Đã đổi xuống row 2)
        ctk.CTkLabel(tab_report, text="SỐ LIỆU CHUNG", font=ctk.CTkFont(size=18, weight="bold"),
                     text_color="#2ecc71").grid(
            row=2, column=0, columnspan=2, sticky="w", padx=10, pady=(10, 0))

        # Khung chứa các thẻ thống kê (Đã đổi xuống row 3)
        stats_cards_frame = ctk.CTkFrame(tab_report, fg_color="transparent")
        stats_cards_frame.grid(row=3, column=0, columnspan=2, sticky="ew", padx=10, pady=5)

        self.report_stats_cards = {}
        for i, (title, key, color, unit) in enumerate(stats_data):
            card = ctk.CTkFrame(stats_cards_frame, corner_radius=10, fg_color=color, height=120)
            card.grid(row=i // 2, column=i % 2, sticky="ew", padx=10, pady=10)
            stats_cards_frame.grid_columnconfigure(i % 2, weight=1)

            ctk.CTkLabel(card, text=title, font=ctk.CTkFont(size=14, weight="bold"), text_color="white").pack(
                pady=(10, 5))
            lbl_value = ctk.CTkLabel(card, text="...", font=ctk.CTkFont(size=28, weight="bold"), text_color="white")
            lbl_value.pack(pady=(0, 5))
            ctk.CTkLabel(card, text=unit, font=ctk.CTkFont(size=12, weight="bold"), text_color="white").pack(
                pady=(0, 10))
            self.report_stats_cards[key] = lbl_value

        # Setup Top Books display (Treeviews)
        top_books_container.grid_columnconfigure(0, weight=1)
        top_books_container.grid_columnconfigure(1, weight=1)

        # Top Sales
        top_sales_frame = ctk.CTkFrame(top_books_container, corner_radius=10)
        top_sales_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=10)
        top_sales_frame.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(top_sales_frame, text="📈 10 SÁCH BÁN CHẠY NHẤT", font=ctk.CTkFont(size=14, weight="bold")).pack(
            pady=10)
        self.report_top_sales_tree = ttk.Treeview(top_sales_frame,
                                                  columns=("ma_sach", "ten_sach", "sl_ban", "doanh_thu"),
                                                  show="headings", height=10)
        self.report_top_sales_tree.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        for col, h, w in zip(self.report_top_sales_tree["columns"], ["Mã Sách", "Tên Sách", "SL Bán", "Doanh Thu"],
                             [80, 200, 80, 150]):
            self.report_top_sales_tree.column(col, width=w, anchor=tk.CENTER);
            self.report_top_sales_tree.heading(col, text=h)

        # Top Borrowed (Tái sử dụng Treeview)
        top_borrow_frame = ctk.CTkFrame(top_books_container, corner_radius=10)
        top_borrow_frame.grid(row=0, column=1, sticky="nsew", padx=(10, 0), pady=10)
        top_borrow_frame.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(top_borrow_frame, text="📖 10 SÁCH ĐƯỢC MƯỢN NHIỀU NHẤT",
                     font=ctk.CTkFont(size=14, weight="bold")).pack(pady=10)
        self.report_top_borrow_tree = ttk.Treeview(top_borrow_frame, columns=("ma_sach", "ten_sach", "total_loans"),
                                                   show="headings", height=10)
        self.report_top_borrow_tree.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        for col, h, w in zip(self.report_top_borrow_tree["columns"], ["Mã Sách", "Tên Sách", "Số Lần Mượn"],
                             [80, 200, 150]):
            self.report_top_borrow_tree.column(col, width=w, anchor=tk.CENTER);
            self.report_top_borrow_tree.heading(col, text=h)

        # Chạy lại hàm refresh_stats để cập nhật data cho frame này
        self.after(100, self.refresh_report_stats)

    def refresh_report_stats(self):
        """Cập nhật dữ liệu cho Báo Cáo & Thống Kê."""
        stats = BookManagerCore.get_stats()
        # Cập nhật thẻ
        for key, lbl in self.report_stats_cards.items():
            if key == "total_revenue" or key == "total_fines":
                lbl.configure(text=format_money(stats.get(key, 0)))
            else:
                lbl.configure(text=str(stats.get(key, 0)))

        # Cập nhật Top Sales
        self.report_top_sales_tree.delete(*self.report_top_sales_tree.get_children())
        for row in BookManagerCore.get_top_sales_books():
            formatted_row = list(row)
            formatted_row[3] = format_money(row[3])
            self.report_top_sales_tree.insert("", "end", values=formatted_row)

        # Cập nhật Top Borrowed
        self.report_top_borrow_tree.delete(*self.report_top_borrow_tree.get_children())
        for row in BookManagerCore.get_top_borrowed_books():
            self.report_top_borrow_tree.insert("", "end", values=row)

    # --- Settings Frame (Mục trống) ---
    def init_settings_frame(self):
        tab_settings = ctk.CTkFrame(self.content_container, fg_color="transparent")
        self.content_frames["settings"] = tab_settings
        ctk.CTkLabel(tab_settings, text="Cài đặt đang được phát triển...",
                     font=ctk.CTkFont(size=20, weight="bold")).pack(padx=20, pady=50)


if __name__ == "__main__":
    print("Khởi động ứng dụng quản lý thư viện...")
    try:
        # Bước 1: Khởi tạo DB và bảng
        create_tables()

        # Bước 2: Chèn dữ liệu mẫu nếu DB trống
        insert_initial_data()

        # Bước 3: Khởi chạy giao diện chính
        app = App()
        app.mainloop()
    except mysql.connector.Error as db_err:
        print("\n" + "=" * 50)
        print("🚨 LỖI KẾT NỐI DATABASE CHÍNH!")
        print("Vui lòng kiểm tra:")
        print("1. MySQL Server (XAMPP/Laragon) đã chạy chưa.")
        print("2. Mật khẩu trong biến 'db_config' (dòng 30) đã đúng chưa (thường là '' hoặc 'root').")
        print(f"Chi tiết lỗi: {db_err}")
        print("=" * 50 + "\n")
        messagebox.showerror("LỖI KHỞI ĐỘNG", "Không thể kết nối Database. Vui lòng xem Terminal/CMD để biết chi tiết.")
    except ImportError as e:
        print("\n" + "=" * 50)
        print("🚨 LỖI THIẾU THƯ VIỆN!")
        print("Vui lòng cài đặt các thư viện sau bằng lệnh trong CMD/Terminal:")
        print("pip install customtkinter")
        print("pip install mysql-connector-python")
        print("pip install openpyxl")
        print(f"Chi tiết lỗi: {e}")
        print("=" * 50 + "\n")
        messagebox.showerror("LỖI KHỞI ĐỘNG",
                             "Thiếu thư viện. Vui lòng xem Terminal/CMD để biết các lệnh cài đặt.")
    except Exception as e:
        print("\n" + "=" * 50)
        print("🚨 LỖI HỆ THỐNG!")
        print(f"Chi tiết lỗi: {e}")
        print("=" * 50 + "\n")
        messagebox.showerror("LỖI KHỞI ĐỘNG",
                             "Lỗi không xác định. Vui lòng xem Terminal/CMD để biết chi tiết.")