import tkinter as tk
from tkinter import ttk, messagebox
from PIL import Image, ImageTk
import pymysql
import os
import random
import re
from datetime import datetime, timedelta
from docx import Document
from docx.shared import Pt, RGBColor

# =================================================================================
# НАСТРОЙКИ
# =================================================================================

DB_HOST = 'localhost'
DB_USER = 'root'
DB_PASS = 'root'      
DB_NAME = 'library_db'

# Имена файлов (лежат в папке ../IMG/)
IMG_1 = "1.png" 
IMG_2 = "2.png"
IMG_3 = "3.png"
IMG_4 = "4.png"

COLOR_BG = "#FFFFFF"
COLOR_ACCENT = "#0078D7"
FONT_MAIN = ("Segoe UI", 10)
FONT_HEADER = ("Segoe UI", 16, "bold")
FONT_BOLD = ("Segoe UI", 10, "bold")

# =================================================================================
# БАЗА ДАННЫХ
# =================================================================================

def get_db_connection():
    try:
        return pymysql.connect(
            host=DB_HOST,
            user=DB_USER,
            password=DB_PASS,
            database=DB_NAME,
            cursorclass=pymysql.cursors.DictCursor
        )
    except pymysql.MySQLError as e:
        messagebox.showerror("Ошибка БД", f"Нет соединения с базой:\n{e}")
        return None

# =================================================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# =================================================================================

def center_window(win, width, height):
    sw = win.winfo_screenwidth()
    sh = win.winfo_screenheight()
    x = (sw - width) // 2
    y = (sh - height) // 2
    win.geometry(f'{width}x{height}+{x}+{y}')

# =================================================================================
# ФОРМА 1: КАПЧА
# =================================================================================

class CaptchaWindow(tk.Toplevel):
    def __init__(self, parent, user_login, on_success):
        super().__init__(parent)
        self.title("Безопасность")
        center_window(self, 480, 580)
        self.resizable(False, False)
        self.user_login = user_login
        self.on_success = on_success
        self.attempts = 0
        self.configure(bg=COLOR_BG)
        self.grab_set()

        tk.Label(self, text="Соберите пазл", font=FONT_HEADER, fg=COLOR_ACCENT, bg=COLOR_BG).pack(pady=10)
        tk.Label(self, text="Поменяйте картинки местами (1 -> 2 -> 3 -> 4)\nи нажмите кнопку 'Собрать'", font=FONT_MAIN, bg=COLOR_BG).pack(pady=5)

        self.frame_grid = tk.Frame(self, bg=COLOR_BG)
        self.frame_grid.pack(pady=10)

        self.images_files = [IMG_1, IMG_2, IMG_3, IMG_4]
        self.tk_images = []
        
        # --- ЛОГИКА ПУТЕЙ ДЛЯ НОВОЙ СТРУКТУРЫ ---
        try:
            # 1. Получаем путь к папке, где лежит main.py (папка Project)
            current_dir = os.path.dirname(os.path.abspath(__file__))
            # 2. Поднимаемся на уровень выше (папка Papka)
            root_dir = os.path.dirname(current_dir)
            # 3. Заходим в папку IMG
            img_dir = os.path.join(root_dir, 'IMG')

            for fname in self.images_files:
                # 4. Собираем полный путь к картинке
                path = os.path.join(img_dir, fname)
                
                # Проверка на случай, если папки нет
                if not os.path.exists(path):
                    raise FileNotFoundError(f"Не найден файл: {path}")

                img = Image.open(path).resize((160, 160))
                self.tk_images.append(ImageTk.PhotoImage(img))
                
        except Exception as e:
            messagebox.showerror("Ошибка ресурсов", f"Ошибка загрузки картинок:\n{e}\n\nПроверьте, что картинки лежат в папке 'IMG' рядом с папкой 'Project'.")
            self.destroy(); return
        # ----------------------------------------

        self.current_order = [0, 1, 2, 3]
        random.shuffle(self.current_order)
        self.buttons = []
        self.selected_idx = None
        self.draw_grid()

        ttk.Button(self, text="СОБРАТЬ", command=self.check_result).pack(pady=20, ipadx=20)

    def draw_grid(self):
        for widget in self.frame_grid.winfo_children(): widget.destroy()
        self.buttons = []
        for i, img_index in enumerate(self.current_order):
            border_c = "red" if self.selected_idx == i else "#ccc"
            border_w = 4 if self.selected_idx == i else 1
            frame = tk.Frame(self.frame_grid, highlightbackground=border_c, highlightthickness=border_w, bd=0)
            frame.grid(row=i//2, column=i%2, padx=5, pady=5)
            btn = tk.Button(frame, image=self.tk_images[img_index], bd=0, cursor="hand2", command=lambda pos=i: self.on_click(pos))
            btn.pack()
            self.buttons.append(btn)

    def on_click(self, position):
        if self.selected_idx is None:
            self.selected_idx = position
            self.draw_grid()
        else:
            if self.selected_idx != position:
                self.current_order[self.selected_idx], self.current_order[position] = \
                self.current_order[position], self.current_order[self.selected_idx]
            self.selected_idx = None
            self.draw_grid()
    
    def check_result(self):
        if self.current_order == [0, 1, 2, 3]:
            messagebox.showinfo("Успех", "Капча пройдена!")
            self.destroy()
            self.on_success()
        else:
            self.attempts += 1
            if self.attempts >= 3:
                conn = get_db_connection()
                if conn:
                    with conn.cursor() as c:
                        c.execute("UPDATE users SET is_blocked = 1 WHERE login = %s", (self.user_login,))
                    conn.commit()
                    conn.close()
                messagebox.showerror("БЛОКИРОВКА", "Вы 3 раза неверно собрали капчу.\nВаш аккаунт заблокирован!")
                self.destroy()
            else:
                messagebox.showerror("Ошибка", f"Неверно! Осталось попыток: {3 - self.attempts}")

# =================================================================================
# ФОРМА 2: ДОБАВЛЕНИЕ КНИГИ
# =================================================================================

class AddBookWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Новая книга")
        center_window(self, 400, 550)
        self.configure(bg=COLOR_BG)
        self.grab_set()
        
        self.authors_map = {}
        self.genres_map = {}

        tk.Label(self, text="Добавление книги", font=FONT_HEADER, fg=COLOR_ACCENT, bg=COLOR_BG).pack(pady=15)
        
        self.create_entry("Название книги:", "title")
        
        tk.Label(self, text="Автор (выбери или напиши):", font=FONT_MAIN, bg=COLOR_BG).pack(anchor="w", padx=40)
        self.cb_author = ttk.Combobox(self, width=37) 
        self.cb_author.pack(pady=(0, 10))

        tk.Label(self, text="Жанр (выбери или напиши):", font=FONT_MAIN, bg=COLOR_BG).pack(anchor="w", padx=40)
        self.cb_genre = ttk.Combobox(self, width=37)
        self.cb_genre.pack(pady=(0, 10))

        self.create_entry("Год издания:", "year")
        self.create_entry("Количество:", "qty")
        self.create_entry("Цена (0 - если бесплатно):", "price")
        
        ttk.Button(self, text="Сохранить", command=self.save_book).pack(pady=20, ipadx=20)
        self.load_data()

    def create_entry(self, label, var):
        tk.Label(self, text=label, font=FONT_MAIN, bg=COLOR_BG).pack(anchor="w", padx=40)
        e = ttk.Entry(self, width=40); e.pack(pady=(0, 10))
        setattr(self, f"e_{var}", e)

    def load_data(self):
        conn = get_db_connection()
        if not conn: return
        try:
            with conn.cursor() as c:
                c.execute("SELECT id, full_name FROM authors")
                for row in c.fetchall(): self.authors_map[row['full_name']] = row['id']
                c.execute("SELECT id, genre_name FROM genres")
                for row in c.fetchall(): self.genres_map[row['genre_name']] = row['id']
            self.cb_author['values'] = list(self.authors_map.keys())
            self.cb_genre['values'] = list(self.genres_map.keys())
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось загрузить списки: {e}")
        finally:
            conn.close()

    def save_book(self):
        title = self.e_title.get().strip()
        auth_name = self.cb_author.get().strip()
        genre_name = self.cb_genre.get().strip()
        year_str = self.e_year.get().strip()
        qty_str = self.e_qty.get().strip()
        price_str = self.e_price.get().strip()

        if not all([title, auth_name, genre_name, year_str, qty_str, price_str]):
            messagebox.showwarning("Внимание", "Заполните все поля!")
            return

        try:
            year = int(year_str)
            qty = int(qty_str)
            price = int(price_str)
        except ValueError:
            messagebox.showerror("Ошибка ввода", "Год, Количество и Цена должны быть числами!")
            return

        if price < 0 or qty < 0:
            messagebox.showerror("Ошибка", "Числа не могут быть отрицательными.")
            return

        conn = get_db_connection()
        if not conn: return
        
        try:
            with conn.cursor() as c:
                if auth_name in self.authors_map:
                    auth_id = self.authors_map[auth_name]
                else:
                    c.execute("INSERT INTO authors (full_name) VALUES (%s)", (auth_name,))
                    auth_id = c.lastrowid

                if genre_name in self.genres_map:
                    genre_id = self.genres_map[genre_name]
                else:
                    c.execute("INSERT INTO genres (genre_name) VALUES (%s)", (genre_name,))
                    genre_id = c.lastrowid

                c.execute("INSERT INTO books (title, author_id, genre_id, publish_year, quantity, price) VALUES (%s, %s, %s, %s, %s, %s)",
                          (title, auth_id, genre_id, year, qty, price))
            
            conn.commit()
            messagebox.showinfo("Успех", "Книга успешно добавлена!")
            self.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось сохранить: {e}")
        finally:
            conn.close()

# =================================================================================
# ПОКУПКА ПОДПИСКИ
# =================================================================================

class BuySubWindow(tk.Toplevel):
    def __init__(self, parent, user_id, callback_refresh):
        super().__init__(parent)
        self.title("Оформление подписки")
        center_window(self, 350, 250)
        self.configure(bg=COLOR_BG)
        self.grab_set()
        self.user_id = user_id
        self.callback = callback_refresh

        tk.Label(self, text="PREMIUM ПОДПИСКА", font=FONT_HEADER, fg=COLOR_ACCENT, bg=COLOR_BG).pack(pady=15)
        tk.Label(self, text="Стоимость: 1000 руб.", font=("Segoe UI", 12), bg=COLOR_BG).pack(pady=5)
        tk.Label(self, text="Введите сумму для оплаты:", font=FONT_MAIN, bg=COLOR_BG).pack(pady=5)
        
        self.e_amount = ttk.Entry(self, width=20)
        self.e_amount.pack(pady=5)

        ttk.Button(self, text="ОПЛАТИТЬ", command=self.process_payment).pack(pady=20, ipadx=20)

    def process_payment(self):
        amount = self.e_amount.get().strip()
        if amount != "1000":
            messagebox.showerror("Ошибка", "Неверная сумма! Введите 1000.")
            return
        
        conn = get_db_connection()
        if not conn: return
        try:
            with conn.cursor() as c:
                c.execute("UPDATE users SET has_subscription = 1 WHERE id = %s", (self.user_id,))
            conn.commit()
            messagebox.showinfo("Успех", "Подписка оформлена!\nТеперь у вас скидка 12%.")
            self.callback()
            self.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка", f"{e}")
        finally:
            conn.close()

# =================================================================================
# ИСТОРИЯ И ВОЗВРАТ КНИГ
# =================================================================================

class HistoryWindow(tk.Toplevel):
    def __init__(self, parent, user_id, user_login):
        super().__init__(parent)
        self.title("Моя история")
        center_window(self, 900, 500)
        self.configure(bg=COLOR_BG)
        self.user_id = user_id
        self.user_login = user_login
        self.grab_set()
        
        tk.Label(self, text="Управление книгами", font=FONT_HEADER, fg=COLOR_ACCENT, bg=COLOR_BG).pack(pady=10)

        cols = ("loan_id", "title", "date_in", "date_out", "status")
        self.tree = ttk.Treeview(self, columns=cols, show="headings", height=12)
        
        self.tree.heading("loan_id", text="№ Выдачи")
        self.tree.column("loan_id", width=80, stretch=False)
        self.tree.heading("title", text="Книга (Название)")
        self.tree.column("title", width=300, stretch=True) 
        self.tree.heading("date_in", text="Взято")
        self.tree.column("date_in", width=100, stretch=False)
        self.tree.heading("date_out", text="Вернуть до")
        self.tree.column("date_out", width=100, stretch=False)
        self.tree.heading("status", text="Статус")
        self.tree.column("status", width=120, stretch=False)
        
        self.tree.pack(fill=tk.BOTH, expand=True, padx=20, pady=5)
        
        btn_frame = tk.Frame(self, bg=COLOR_BG)
        btn_frame.pack(pady=20)
        ttk.Button(btn_frame, text="⬅ Вернуть книгу в библиотеку", command=self.return_book).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="🖨 Скачать отчет (.docx)", command=self.generate_report).pack(side=tk.LEFT, padx=10)
        
        self.load_history()

    def load_history(self):
        for i in self.tree.get_children(): self.tree.delete(i)
        conn = get_db_connection()
        if not conn: return
        try:
            with conn.cursor() as c:
                sql = """
                SELECT l.id, b.title, l.issue_date, l.return_date, l.status
                FROM loans l
                JOIN books b ON l.book_id = b.id
                WHERE l.user_id = %s
                ORDER BY l.issue_date DESC
                """
                c.execute(sql, (self.user_id,))
                rows = c.fetchall()
                for r in rows:
                    self.tree.insert("", tk.END, values=(r['id'], r['title'], r['issue_date'], r['return_date'], r['status']))
        finally:
            conn.close()

    def return_book(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("!", "Выберите книгу для возврата.")
            return
        
        item = self.tree.item(sel[0])
        loan_id = item['values'][0]
        status = item['values'][4]
        
        if status == "Возвращена":
            messagebox.showinfo("Инфо", "Эта книга уже возвращена.")
            return
        
        conn = get_db_connection()
        if not conn: return
        try:
            with conn.cursor() as c:
                c.execute("UPDATE loans SET status = 'Возвращена' WHERE id = %s", (loan_id,))
            conn.commit()
            messagebox.showinfo("Успех", "Книга успешно возвращена!")
            self.load_history()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось вернуть книгу: {e}")
        finally:
            conn.close()

    def generate_report(self):
        conn = get_db_connection()
        if not conn: return
        try:
            with conn.cursor() as c:
                sql = """SELECT b.title, a.full_name, l.issue_date, l.return_date, l.status
                         FROM loans l JOIN books b ON l.book_id = b.id JOIN authors a ON b.author_id = a.id
                         WHERE l.user_id = %s ORDER BY l.issue_date DESC"""
                c.execute(sql, (self.user_id,))
                rows = c.fetchall()
        finally:
            conn.close()

        if not rows:
            messagebox.showinfo("Инфо", "История пуста, отчет не создан."); return

        try:
            doc = Document()
            p = doc.add_paragraph(); p.alignment = 1
            r = p.add_run('ОТЧЕТ: ИСТОРИЯ ЧИТАТЕЛЯ'); r.bold = True; r.font.size = Pt(16)
            doc.add_paragraph(f"\nПользователь: {self.user_login}")
            doc.add_paragraph(f"Дата формирования: {datetime.now().strftime('%d.%m.%Y')}")
            doc.add_paragraph("-" * 40)

            table = doc.add_table(rows=1, cols=4); table.style = 'Table Grid'
            hdr = table.rows[0].cells
            hdr[0].text = 'Книга'; hdr[1].text = 'Выдана'; hdr[2].text = 'Вернуть'; hdr[3].text = 'Статус'

            for row in rows:
                cells = table.add_row().cells
                cells[0].text = f"{row['title']} ({row['full_name']})"
                cells[1].text = str(row['issue_date'])
                cells[2].text = str(row['return_date'])
                cells[3].text = row['status']

            fname = f"History_{self.user_login}.docx"
            doc.save(fname)
            messagebox.showinfo("Готово", "Отчет сформирован и открыт!"); os.startfile(fname)
        except Exception as e:
            messagebox.showerror("Ошибка Word", f"{e}")

# =================================================================================
# ГЛАВНОЕ ПРИЛОЖЕНИЕ
# =================================================================================

class LibraryApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("ИС Библиотека")
        w, h = 1100, 700
        center_window(self, w, h)
        self.configure(bg=COLOR_BG)
        self.current_user = None
        self.login_attempts = 0
        
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("TFrame", background=COLOR_BG)
        style.configure("TLabel", background=COLOR_BG, font=FONT_MAIN)
        style.configure("TButton", font=FONT_BOLD, background="#E1E1E1", padding=6)
        style.map("TButton", background=[("active", "#D1D1D1")])
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=25)
        style.configure("Treeview.Heading", font=FONT_BOLD, background="#F0F0F0")

        self.show_login_frame()

    def clear_window(self):
        for widget in self.winfo_children(): widget.destroy()

    # --- ВХОД ---
    def show_login_frame(self):
        self.clear_window()
        main_frame = tk.Frame(self, bg=COLOR_BG)
        main_frame.place(relx=0.5, rely=0.5, anchor=tk.CENTER)

        tk.Label(main_frame, text="ИС БИБЛИОТЕКА", font=("Segoe UI", 24, "bold"), fg=COLOR_ACCENT, bg=COLOR_BG).pack(pady=(0, 10))
        tk.Label(main_frame, text="Вход в систему", font=("Segoe UI", 12), fg="#777", bg=COLOR_BG).pack(pady=(0, 30))
        
        tk.Label(main_frame, text="Логин", font=FONT_BOLD, bg=COLOR_BG).pack(anchor="w")
        self.entry_login = ttk.Entry(main_frame, width=35, font=("Segoe UI", 11)); self.entry_login.pack(pady=(5, 15), ipady=3)

        tk.Label(main_frame, text="Пароль", font=FONT_BOLD, bg=COLOR_BG).pack(anchor="w")
        self.entry_pass = ttk.Entry(main_frame, width=35, show="•", font=("Segoe UI", 11)); self.entry_pass.pack(pady=(5, 20), ipady=3)

        ttk.Button(main_frame, text="ВОЙТИ", command=self.start_login_process).pack(fill=tk.X, pady=5)
        ttk.Button(main_frame, text="Создать аккаунт", command=self.show_register_window).pack(fill=tk.X, pady=5)

    def start_login_process(self):
        login = self.entry_login.get().strip()
        password = self.entry_pass.get().strip()
        
        if not login or not password:
            messagebox.showwarning("Внимание", "Пожалуйста, заполните все поля!")
            return

        conn = get_db_connection()
        if not conn: return
        try:
            with conn.cursor() as c:
                c.execute("SELECT * FROM users WHERE login = %s", (login,))
                user = c.fetchone()
                if user:
                    if user['is_blocked']:
                        messagebox.showerror("Блок", "Аккаунт заблокирован администратором."); return
                    if user['password'] == password:
                        CaptchaWindow(self, login, lambda: self.login_success(user))
                    else:
                        self.handle_failed_attempt(login, conn)
                else:
                    messagebox.showerror("Ошибка", "Неверный логин или пароль.")
        finally:
            conn.close()

    def handle_failed_attempt(self, login, conn):
        self.login_attempts += 1
        if self.login_attempts >= 3:
            with conn.cursor() as c: c.execute("UPDATE users SET is_blocked = 1 WHERE login = %s", (login,))
            conn.commit()
            messagebox.showerror("Блок", "Слишком много попыток. Блокировка!"); self.login_attempts = 0
        else:
            messagebox.showerror("Ошибка", f"Неверный пароль! ({self.login_attempts}/3)")

    def login_success(self, user):
        self.login_attempts = 0
        self.current_user = user
        if user['role_id'] == 1: self.show_admin_panel()
        else: self.show_user_panel()

    # --- РЕГИСТРАЦИЯ ---
    def show_register_window(self):
        if hasattr(self, 'reg_win') and self.reg_win.winfo_exists():
            self.reg_win.focus(); return

        self.reg_win = tk.Toplevel(self)
        self.reg_win.title("Регистрация")
        center_window(self.reg_win, 380, 400)
        self.reg_win.configure(bg=COLOR_BG)
        self.reg_win.grab_set() 
        
        tk.Label(self.reg_win, text="Регистрация", font=FONT_HEADER, fg=COLOR_ACCENT, bg=COLOR_BG).pack(pady=15)
        
        tk.Label(self.reg_win, text="Логин:", bg=COLOR_BG).pack(anchor="w", padx=40)
        e_login = ttk.Entry(self.reg_win, width=30); e_login.pack(pady=5)

        tk.Label(self.reg_win, text="Пароль:", bg=COLOR_BG).pack(anchor="w", padx=40)
        e_pass = ttk.Entry(self.reg_win, width=30); e_pass.pack(pady=5)
        tk.Label(self.reg_win, text="Нужны: Заглавная, строчная, цифра, спецсимвол", font=("Segoe UI", 8), fg="#777", bg=COLOR_BG).pack(pady=5)

        def perform_reg():
            l, p = e_login.get().strip(), e_pass.get().strip()
            
            if not l or not p:
                messagebox.showwarning("Внимание", "Все поля должны быть заполнены!")
                return

            if not re.match(r'^(?=.*[a-z])(?=.*[A-Z])(?=.*\d)(?=.*[^a-zA-Z0-9]).{4,}$', p):
                messagebox.showerror("Пароль", "Пароль слишком простой!\nНужны: A-Z, a-z, 0-9 и спецсимвол."); return

            conn = get_db_connection()
            if not conn: return
            with conn.cursor() as c:
                c.execute("SELECT id FROM users WHERE login = %s", (l,))
                if c.fetchone(): messagebox.showerror("Ошибка", "Логин занят"); return
                c.execute("INSERT INTO users (login, password, role_id, has_subscription) VALUES (%s, %s, 2, 0)", (l, p))
            conn.commit(); conn.close()
            messagebox.showinfo("Успех", "Аккаунт создан!"); self.reg_win.destroy()

        ttk.Button(self.reg_win, text="Создать", command=perform_reg).pack(pady=20)

    # --- АДМИНКА ---
    def show_admin_panel(self):
        self.clear_window()
        top_bar = tk.Frame(self, bg=COLOR_ACCENT, height=60)
        top_bar.pack(fill=tk.X)
        tk.Label(top_bar, text=f"Администратор: {self.current_user['login']}", font=("Segoe UI", 14, "bold"), fg="white", bg=COLOR_ACCENT).pack(side=tk.LEFT, padx=20, pady=10)
        tk.Button(top_bar, text="Выйти", command=self.show_login_frame, bg="#005a9e", fg="white", bd=0, font=FONT_BOLD).pack(side=tk.RIGHT, padx=20)

        content = tk.Frame(self, bg=COLOR_BG); content.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        btn_box = tk.Frame(content, bg=COLOR_BG); btn_box.pack(fill=tk.X, pady=(0, 10))
        ttk.Button(btn_box, text="+ Пользователь", command=self.show_register_window).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_box, text="+ Книга", command=lambda: AddBookWindow(self)).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_box, text="Обновить", command=self.load_users).pack(side=tk.LEFT, padx=5)
        
        # Кнопки управления справа
        ttk.Button(btn_box, text="Блок/Разблок", command=self.toggle_block).pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn_box, text="👑 Подписка Вкл/Выкл", command=self.toggle_subscription).pack(side=tk.RIGHT, padx=5)

        cols = ("id", "login", "role", "sub", "blocked")
        self.tree = ttk.Treeview(content, columns=cols, show="headings", height=15)
        self.tree.heading("id", text="№"); self.tree.column("id", width=50)
        self.tree.heading("login", text="Логин")
        self.tree.heading("role", text="Роль")
        self.tree.heading("sub", text="Подписка")
        self.tree.heading("blocked", text="Статус")
        self.tree.tag_configure('blocked', background='#ffcccc')
        self.tree.pack(fill=tk.BOTH, expand=True)
        self.load_users()

    def load_users(self):
        for i in self.tree.get_children(): self.tree.delete(i)
        conn = get_db_connection()
        if not conn: return
        with conn.cursor() as c:
            sql = """
            SELECT u.id, u.login, r.role_name, u.has_subscription, u.is_blocked 
            FROM users u
            JOIN roles r ON u.role_id = r.id
            """
            c.execute(sql)
            for r in c.fetchall():
                status = "Заблокирован" if r['is_blocked'] else "Активен"
                sub = "ЕСТЬ" if r['has_subscription'] else "Нет"
                tags = ('blocked',) if r['is_blocked'] else ()
                self.tree.insert("", tk.END, values=(r['id'], r['login'], r['role_name'], sub, status), tags=tags)
        conn.close()

    def toggle_block(self):
        sel = self.tree.selection()
        if not sel: messagebox.showwarning("!", "Выберите пользователя"); return
        item = self.tree.item(sel[0])
        uid, stat = item['values'][0], item['values'][4]
        new_s = 0 if stat == "Заблокирован" else 1
        conn = get_db_connection()
        with conn.cursor() as c: c.execute("UPDATE users SET is_blocked = %s WHERE id = %s", (new_s, uid))
        conn.commit(); conn.close()
        self.load_users()

    # УПРАВЛЕНИЕ ПОДПИСКОЙ (АДМИН)
    def toggle_subscription(self):
        sel = self.tree.selection()
        if not sel: messagebox.showwarning("!", "Выберите пользователя"); return
        item = self.tree.item(sel[0])
        uid, sub_stat = item['values'][0], item['values'][3]
        
        new_sub = 0 if sub_stat == "ЕСТЬ" else 1
        
        conn = get_db_connection()
        with conn.cursor() as c: c.execute("UPDATE users SET has_subscription = %s WHERE id = %s", (new_sub, uid))
        conn.commit(); conn.close()
        self.load_users()
        msg = "Подписка выдана!" if new_sub else "Подписка отключена!"
        messagebox.showinfo("Успех", msg)

    # --- ЧИТАТЕЛЬ ---
    def show_user_panel(self):
        self.clear_window()
        top_bar = tk.Frame(self, bg=COLOR_ACCENT, height=60)
        top_bar.pack(fill=tk.X)
        
        user_info = f"Читатель: {self.current_user['login']}"
        if self.current_user['has_subscription']: user_info += " (👑 Premium)"
        
        tk.Label(top_bar, text=user_info, font=("Segoe UI", 14, "bold"), fg="white", bg=COLOR_ACCENT).pack(side=tk.LEFT, padx=20, pady=10)
        
        btn_bar = tk.Frame(top_bar, bg=COLOR_ACCENT)
        btn_bar.pack(side=tk.RIGHT, padx=20)
        tk.Button(btn_bar, text="Выйти", command=self.show_login_frame, bg="#005a9e", fg="white", bd=0, font=("Segoe UI", 9, "bold")).pack(side=tk.RIGHT, padx=5)

        content = tk.Frame(self, bg=COLOR_BG); content.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        # Фильтр
        filter_frame = tk.Frame(content, bg=COLOR_BG)
        filter_frame.pack(fill=tk.X, pady=(0, 10))
        tk.Label(filter_frame, text="Поиск (Название/Автор/Жанр):", bg=COLOR_BG).pack(side=tk.LEFT)
        self.entry_search = ttk.Entry(filter_frame, width=40)
        self.entry_search.pack(side=tk.LEFT, padx=10)
        ttk.Button(filter_frame, text="Найти", command=self.load_books).pack(side=tk.LEFT)
        ttk.Button(filter_frame, text="Сброс", command=self.reset_search).pack(side=tk.LEFT, padx=5)

        # Таблица
        cols = ("id", "title", "author", "genre", "year", "qty", "price")
        self.tree_books = ttk.Treeview(content, columns=cols, show="headings", height=15)
        
        headers = {"id": "№", "title": "Название", "author": "Автор", "genre": "Жанр", "year": "Год", "qty": "Наличие", "price": "Цена"}
        for col, text in headers.items():
            self.tree_books.heading(col, text=text, command=lambda c=col: self.sort_treeview(c, False))
            self.tree_books.column(col, width=100 if col != "title" else 250)

        self.tree_books.column("id", width=40, stretch=False)
        self.tree_books.column("price", width=80)
        self.tree_books.pack(fill=tk.BOTH, expand=True)

        # НИЖНЯЯ ПАНЕЛЬ
        bottom_bar = tk.Frame(content, bg=COLOR_BG)
        bottom_bar.pack(fill=tk.X, pady=15)
        
        ttk.Button(bottom_bar, text="📄 Оформить книгу (Чек)", command=self.issue_book).pack(side=tk.RIGHT, padx=5)
        
        # Передаем self.current_user['login'] в окно истории
        ttk.Button(bottom_bar, text="📜 Моя история (Возврат)", command=lambda: HistoryWindow(self, self.current_user['id'], self.current_user['login'])).pack(side=tk.RIGHT, padx=5)
        
        if not self.current_user['has_subscription']:
            ttk.Button(bottom_bar, text="💎 Купить подписку", command=lambda: BuySubWindow(self, self.current_user['id'], self.refresh_user_data)).pack(side=tk.LEFT, padx=5)

        self.load_books()

    def refresh_user_data(self):
        conn = get_db_connection()
        if not conn: return
        with conn.cursor() as c:
            c.execute("SELECT * FROM users WHERE id = %s", (self.current_user['id'],))
            self.current_user = c.fetchone()
        self.show_user_panel()

    def sort_treeview(self, col, reverse):
        l = [(self.tree_books.set(k, col), k) for k in self.tree_books.get_children('')]
        try: l.sort(key=lambda t: int(t[0]), reverse=reverse)
        except ValueError: l.sort(key=lambda t: t[0].lower(), reverse=reverse)
        for index, (val, k) in enumerate(l): self.tree_books.move(k, '', index)
        self.tree_books.heading(col, command=lambda: self.sort_treeview(col, not reverse))

    def reset_search(self):
        self.entry_search.delete(0, tk.END)
        self.load_books()

    def load_books(self):
        for i in self.tree_books.get_children(): self.tree_books.delete(i)
        search_text = self.entry_search.get().strip()
        search_pattern = f"%{search_text}%"
        conn = get_db_connection()
        if not conn: return
        with conn.cursor() as c:
            sql = """SELECT b.id, b.title, a.full_name, g.genre_name, b.publish_year, b.quantity, b.price
            FROM books b JOIN authors a ON b.author_id = a.id JOIN genres g ON b.genre_id = g.id
            WHERE b.title LIKE %s OR a.full_name LIKE %s OR g.genre_name LIKE %s"""
            c.execute(sql, (search_pattern, search_pattern, search_pattern))
            for r in c.fetchall():
                price_text = f"{r['price']} руб." if r['price'] > 0 else "Бесплатно"
                self.tree_books.insert("", tk.END, values=(r['id'], r['title'], r['full_name'], r['genre_name'], r['publish_year'], r['quantity'], price_text))
        conn.close()

    def issue_book(self):
        sel = self.tree_books.selection()
        if not sel: messagebox.showwarning("!", "Выберите книгу"); return
        item = self.tree_books.item(sel[0])
        bid, title, auth = item['values'][0], item['values'][1], item['values'][2]
        
        conn = get_db_connection()
        with conn.cursor() as c:
            c.execute("SELECT price FROM books WHERE id = %s", (bid,))
            db_price = c.fetchone()['price']
        
        final_price = db_price
        discount_info = "Нет"
        if db_price > 0 and self.current_user['has_subscription']:
            final_price = int(db_price * 0.88)
            discount_info = "12% (Подписка)"

        d_now = datetime.now()
        d_ret = d_now + timedelta(days=14)

        try:
            with conn.cursor() as c:
                c.execute("INSERT INTO loans (user_id, book_id, issue_date, return_date) VALUES (%s, %s, %s, %s)",
                          (self.current_user['id'], bid, d_now.date(), d_ret.date()))
            conn.commit()
        except Exception as e:
            messagebox.showerror("Ошибка", f"{e}"); conn.close(); return
        conn.close()

        try:
            doc = Document()
            p = doc.add_paragraph(); p.alignment = 1
            r = p.add_run('БИБЛИОТЕЧНЫЙ ЧЕК'); r.bold = True; r.font.size = Pt(18)
            doc.add_paragraph(f'ID Транзакции: {random.randint(10000,99999)}')
            doc.add_paragraph(f'Дата: {d_now.strftime("%d.%m.%Y")}\nЧитатель: {self.current_user["login"]}')
            doc.add_paragraph("-" * 30)
            p = doc.add_paragraph()
            p.add_run(f"Книга: {title}\nАвтор: {auth}\n")
            p.add_run(f"Цена: {db_price} руб.\n")
            if discount_info != "Нет":
                r_disc = p.add_run(f"Скидка: {discount_info}\n")
                r_disc.font.color.rgb = RGBColor(0, 150, 0)
            
            p_total = doc.add_paragraph()
            r_total = p_total.add_run(f"ИТОГО: {final_price} руб.")
            r_total.bold = True; r_total.font.size = Pt(14)
            p = doc.add_paragraph(); p.alignment = 1
            r = p.add_run(f'\nВЕРНУТЬ ДО: {d_ret.strftime("%d.%m.%Y")}')
            r.bold = True; r.font.size = Pt(16); r.font.color.rgb = RGBColor(255, 0, 0)
            doc.save(f"Check_{bid}.docx")
            messagebox.showinfo("Успех", f"Книга оформлена!\nК оплате: {final_price} руб."); os.startfile(f"Check_{bid}.docx")
        except Exception as e:
            messagebox.showerror("Word Error", f"{e}")

if __name__ == "__main__":
    app = LibraryApp()
    app.mainloop()