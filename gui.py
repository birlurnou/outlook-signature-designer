import time
import customtkinter as ctk
import tkinter as tk
from tkinter import messagebox
import os
import win32com.client
import re

class SignatureApp(ctk.CTk):
    def __init__(self, signatures_data=None):
        super().__init__()
        self.title("Менеджер подписей")
        # Настраиваем размер и центрируем окно
        window_width = 1000
        window_height = 745
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.geometry(f"{window_width}x{window_height}+{x}+{y}")

        # Устанавливаем тёмную тему и синий цвет
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        # Попытка установить глобальный шрифт для вкладок
        ctk.CTkFont(family="Arial", size=16)
        # Значения по умолчанию для новых подписей
        self.default_values = {
            "Имя": "",
            "Должность": "",
            "Отдел": "",
            "Почта": "",
            "Добавить сайт": "",
            "Номер для короткой подписи": "",
            "Своё обращение": "",
            "Телефоны": []
        }

        # Хранилище подписей
        self.signatures = {}
        self.signature_widgets = {}  # Хранилище виджетов для каждой подписи
        self.unsaved_changes = False  # Флаг несохранённых изменений
        self.current_signature = None  # Текущая выбранная подпись
        self.main_signature = None  # Основная подпись (по умолчанию None)
        self.signatures_data = signatures_data  # Сохраняем signatures_data
        self.initializing = True  # Флаг для предотвращения активации кнопки "Сохранить" при инициализации

        # Инициализация подписей из переданных данных
        if signatures_data:
            for sig_data in signatures_data:
                self.initialize_signature(sig_data)

        # Если данные не переданы, создаём подпись по умолчанию
        if not self.signatures:
            self.signatures["Signature 1"] = {
                "content": "",
                "options": {
                    "Баннер": True,
                    "Обновление подписи": True,
                    "Убрать почтовый адрес": False,
                    "Убрать номера телефонов": False,
                    "Добавить 'С уважением,'": False,
                    "Убрать имя": False,
                    "Убрать должность": False,
                    "Убрать отели": False,
                    "Выбор отеля": "Hyatt Regency",
                    "Язык подписи": "Русский",
                    "Тип подписи": "Полная",
                    "Имя": self.default_values["Имя"],
                    "Должность": self.default_values["Должность"],
                    "Отдел": self.default_values["Отдел"],
                    "Почта": self.default_values["Почта"],
                    "Добавить сайт": self.default_values["Добавить сайт"],
                    "Номер для короткой подписи": self.default_values["Номер для короткой подписи"],
                    "Своё обращение": self.default_values["Своё обращение"],
                    "Телефоны": self.default_values["Телефоны"].copy()
                }
            }

        # Создаём основную панель вкладок
        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=10, pady=10)
        self.main_tab = self.tabview.add("Главная вкладка")
        # Отладка: выводим информацию о дочерних виджетах вкладок
        for tab_name in self.tabview._tab_dict:
            print(f"Tab: {tab_name}")
            for child in self.tabview._tab_dict[tab_name].winfo_children():
                print(f"  Child type: {type(child)}")
                try:
                    print(f"    Text: {child.cget('text')}, Font: {child.cget('font')}")
                except:
                    print(f"    No text or font attribute")
        # Попытка изменения шрифта для всех возможных виджетов
        for tab_name in self.tabview._tab_dict:
            for child in self.tabview._tab_dict[tab_name].winfo_children():
                try:
                    child.configure(font=("Arial", 16))
                except:
                    pass
            self.tabview._tab_dict[tab_name].update()
        # Попытка изменения шрифта через canvas
        try:
            self.tabview._canvas.itemconfigure("all", font=("Arial", 16))
            self.tabview._canvas.update()
        except:
            pass
        self.create_main_tab()

        # Создаём вкладки для существующих подписей
        for name in self.signatures:
            self.create_signature_tab(name)
            self.update_signature_widgets(name)

        self.initializing = False  # Отключаем флаг после инициализации

    def initialize_signature(self, sig_data):
        """Инициализирует подпись из переданных данных"""
        name = sig_data.get("a_name", f"Signature {len(self.signatures) + 1}")
        self.signatures[name] = {
            "content": "",
            "options": {
                "Баннер": sig_data.get("a_pus", True),
                "Обновление подписи": sig_data.get("b_pus", True),
                "Убрать почтовый адрес": sig_data.get("c_pus", False),
                "Убрать номера телефонов": sig_data.get("d_pus", False),
                "Добавить 'С уважением,'": sig_data.get("e_pus", False),
                "Убрать имя": sig_data.get("f_pus", False),
                "Убрать должность": sig_data.get("g_pus", False),
                "Убрать отели": sig_data.get("h_pus", False),
                "Выбор отеля": sig_data.get("a_os", "Hyatt Regency"),
                "Язык подписи": sig_data.get("b_os", "Русский"),
                "Тип подписи": sig_data.get("c_os", "Полная"),
                "Имя": sig_data.get("a_prs", ""),
                "Должность": sig_data.get("b_prs", ""),
                "Отдел": sig_data.get("c_prs", ""),
                "Почта": sig_data.get("d_prs", ""),
                "Добавить сайт": sig_data.get("e_cs", ""),
                "Номер для короткой подписи": sig_data.get("e_prs", ""),
                "Своё обращение": sig_data.get("f_prs", ""),
                "Телефоны": []
            }
        }
        # Инициализация телефонов
        phone_types = ["Рабочий 1", "Рабочий 2", "Личный", "WhatsApp"]
        phone_numbers = [
            sig_data.get("a_cs", ""),
            sig_data.get("b_cs", ""),
            sig_data.get("c_cs", ""),
            sig_data.get("d_cs", "")
        ]
        for phone, p_type in zip(phone_numbers, phone_types):
            if phone:
                self.signatures[name]["options"]["Телефоны"].append({"type": p_type, "number": phone})
        # Установка основной подписи
        if sig_data.get("a_main") == name:
            self.main_signature = name

    def create_main_tab(self):
        """Создаёт основную вкладку со списком подписей и кнопками действий"""
        main_frame = ctk.CTkFrame(self.main_tab)
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)

        # Делим вкладку на левую и правую части
        left_frame = ctk.CTkFrame(main_frame)
        left_frame.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        right_frame = ctk.CTkFrame(main_frame, width=150)
        right_frame.pack(side="right", fill="y", padx=5, pady=5)

        # Список подписей
        ctk.CTkLabel(left_frame, text="Список подписей", font=("Arial", 14, "bold")).pack(pady=5)
        self.signatures_list = ctk.CTkScrollableFrame(left_frame, height=300)
        self.signatures_list.pack(fill="both", expand=True, padx=5, pady=5)

        self.signature_buttons = []
        for name in self.signatures:
            btn = ctk.CTkButton(
                self.signatures_list,
                text=name,
                command=lambda n=name: self.select_signature(n),
                fg_color="transparent",
                text_color=("black", "white"),
                hover_color=("#e0e0e0", "#333333"),
                anchor="w",
                font=("Arial", 16)
            )
            btn.pack(fill="x", pady=2)
            self.signature_buttons.append(btn)

        # Кнопки действий
        ctk.CTkLabel(right_frame, text="Действия", font=("Arial", 14, "bold")).pack(pady=10)
        self.btn_create = ctk.CTkButton(
            right_frame, text="Создать", command=self.create_signature, height=40, width=140,
            fg_color="#3b8ed0", hover_color="#1f6aa5", text_color="white",
            font=("Arial", 14)
        )
        self.btn_create.pack(pady=5)
        self.btn_edit = ctk.CTkButton(
            right_frame, text="Изменить", command=self.edit_signature, height=40, width=140,
            fg_color="#a0a0a0", hover_color="#a0a0a0", text_color="white", text_color_disabled="white",
            state="disabled", font=("Arial", 14)
        )
        self.btn_edit.pack(pady=5)
        self.btn_rename = ctk.CTkButton(
            right_frame, text="Переименовать", command=self.rename_signature, height=40, width=140,
            fg_color="#a0a0a0", hover_color="#a0a0a0", text_color="white", text_color_disabled="white",
            state="disabled", font=("Arial", 14)
        )
        self.btn_rename.pack(pady=5)
        self.btn_delete = ctk.CTkButton(
            right_frame, text="Удалить", command=self.delete_signature, height=40, width=140,
            fg_color="#a0a0a0", hover_color="#a0a0a0", text_color="white", text_color_disabled="white",
            state="disabled", font=("Arial", 14)
        )
        self.btn_delete.pack(pady=5)
        self.btn_apply = ctk.CTkButton(
            right_frame, text="Применить", command=self.apply_signatures, height=40, width=140,
            fg_color="#44944A", hover_color="#3d8b40", text_color="white",
            font=("Arial", 14)
        )
        self.btn_apply.pack(pady=5)

    def apply_signatures(self):
        """Формирует строку в новом формате для вывода (для SQL)"""
        output = []
        count_sig = len(self.signatures)
        output.append(f"{count_sig}")

        # Определение индекса основной подписи (1-based)
        main_sig_int = None
        for idx, name in enumerate(self.signatures.keys(), start=1):
            if name == self.main_signature:
                main_sig_int = idx
                break
        if main_sig_int is None:
            main_sig_int = 1  # По умолчанию первая

        # Маппинги для кодов (обратные mappings из парсера)
        hotel_map = {'Hyatt Regency': 'r', 'Hyatt Place': 'p', 'Regency & Place': 'b'}
        language_map = {'Русский': 'r', 'Английский': 'e'}
        sig_type_map = {'Полная': 'f', 'Короткая': 'c'}

        for name, data in self.signatures.items():
            output.append(f"#{main_sig_int}%{name}%")

            # Public settings (flags)
            public_settings = [
                data["options"]["Баннер"],
                data["options"]["Обновление подписи"],
                data["options"]["Убрать почтовый адрес"],
                data["options"]["Убрать номера телефонов"],
                data["options"]["Добавить 'С уважением,'"],
                data["options"]["Убрать имя"],
                data["options"]["Убрать должность"],
                data["options"]["Убрать отели"]
            ]
            flags_str = ''.join('T' if val else 'F' for val in public_settings)
            output.append(f"{flags_str}%")

            # Private settings (name, job, dept)
            priv_name = data["options"]["Имя"]
            priv_job = data["options"]["Должность"]
            priv_dept = data["options"]["Отдел"]
            output.append(f"{priv_name}%{priv_job}%{priv_dept}%")

            # Optional settings (hotel, lang, type as codes)
            hotel_code = hotel_map.get(data["options"]["Выбор отеля"], 'r')
            lang_code = language_map.get(data["options"]["Язык подписи"], 'r')
            type_code = sig_type_map.get(data["options"]["Тип подписи"], 'f')
            output.append(f"{hotel_code}{lang_code}{type_code}%")

            # Contact enables
            phone_enabled = [False] * 4
            if name in self.signature_widgets:
                for phone_data in self.signature_widgets[name]["phone_frames"]:
                    enabled = phone_data["enable_cb"].get()
                    p_type = phone_data["type"]
                    if p_type == "Рабочий 1":
                        phone_enabled[0] = enabled
                    elif p_type == "Рабочий 2":
                        phone_enabled[1] = enabled
                    elif p_type == "Личный":
                        phone_enabled[2] = enabled
                    elif p_type == "WhatsApp":
                        phone_enabled[3] = enabled
            contacts_enable_str = ''.join('T' if val else 'F' for val in phone_enabled)
            output.append(f"{contacts_enable_str}%")

            # Site (if enabled)
            site = ""
            if name in self.signature_widgets and self.signature_widgets[name]["website_frame"]["enable_cb"].get():
                site = data["options"]["Добавить сайт"]
            output.append(f"{site}%")

            # Other private
            cut_number = data["options"]["Номер для короткой подписи"]
            custom_greeting = data["options"]["Своё обращение"]
            mail = data["options"]["Почта"]
            output.append(f"{cut_number}%{custom_greeting}%{mail}%")

            # Phones
            phone_numbers = [""] * 4
            if name in self.signature_widgets:
                for phone_data in self.signature_widgets[name]["phone_frames"]:
                    phone = phone_data["phone_entry"].get()
                    p_type = phone_data["type"]
                    if p_type == "Рабочий 1":
                        phone_numbers[0] = phone
                    elif p_type == "Рабочий 2":
                        phone_numbers[1] = phone
                    elif p_type == "Личный":
                        phone_numbers[2] = phone
                    elif p_type == "WhatsApp":
                        phone_numbers[3] = phone
            output.append(f"{phone_numbers[0]}%{phone_numbers[1]}%{phone_numbers[2]}%{phone_numbers[3]}")

        output_sql = ''.join(output)
        print(output_sql)
        messagebox.showinfo("Применение изменений", "Изменения подписей применены")

    def create_signature_tab(self, name):
        """Создаёт вкладку для настройки подписи"""
        tab = self.tabview.add(name)
        # Отладка: выводим информацию о новой вкладке
        print(f"New tab: {name}")
        for child in self.tabview._tab_dict[name].winfo_children():
            print(f"  Child type: {type(child)}")
            try:
                print(f"    Text: {child.cget('text')}, Font: {child.cget('font')}")
            except:
                print(f"    No text or font attribute")
        # Попытка изменения шрифта
        for child in self.tabview._tab_dict[name].winfo_children():
            try:
                child.configure(font=("Arial", 16))
            except:
                pass
        self.tabview._tab_dict[name].update()
        self.signature_widgets[name] = {}
        main_container = ctk.CTkScrollableFrame(tab)
        main_container.pack(fill="both", expand=True, padx=10, pady=10)

        # Верхняя часть: предпросмотр и кнопки
        top_frame = ctk.CTkFrame(main_container)
        top_frame.pack(fill="x", pady=(0, 5))
        preview_frame = ctk.CTkFrame(top_frame)
        preview_frame.pack(side="left", fill="both", expand=True, padx=(0, 15))
        preview_text = tk.Text(preview_frame, wrap="word", font=("Arial", 12), height=10, bg="#FFFFFF", fg="#000000", state="disabled")
        preview_text.pack(fill="both", expand=True)
        self.signature_widgets[name]["preview_text"] = preview_text

        buttons_frame = ctk.CTkFrame(top_frame, width=150)
        buttons_frame.pack(side="right", fill="y", padx=(0, 10))
        save_btn = ctk.CTkButton(
            buttons_frame, text="Сохранить", command=lambda: self.save_signature(name), height=40, width=140,
            fg_color="#a0a0a0", hover_color="#a0a0a0", text_color="white", text_color_disabled="white", state="disabled", font=("Arial", 14)
        )
        save_btn.pack(pady=5)
        self.signature_widgets[name]["save_btn"] = save_btn
        main_btn_state = "disabled" if name == self.main_signature else "normal"
        main_btn_fg_color = "#a0a0a0" if name == self.main_signature else "#FFC107"
        main_btn_hover_color = "#a0a0a0" if name == self.main_signature else "#FFA000"
        main_btn = ctk.CTkButton(
            buttons_frame, text="Сделать основной", command=lambda: self.set_main_signature(name), height=40, width=140,
            fg_color=main_btn_fg_color, hover_color=main_btn_hover_color, text_color="white", text_color_disabled="white", state=main_btn_state, font=("Arial", 14)
        )
        main_btn.pack(pady=5)
        self.signature_widgets[name]["main_btn"] = main_btn
        rename_btn = ctk.CTkButton(buttons_frame, text="Переименовать", command=lambda: self.rename_signature_in_tab(name), height=40, width=140, font=("Arial", 14))
        rename_btn.pack(pady=5)
        delete_btn = ctk.CTkButton(buttons_frame, text="Удалить", command=lambda: self.delete_signature_in_tab(name), height=40, width=140, fg_color="#d9534f", hover_color="#c9302c", font=("Arial", 14))
        delete_btn.pack(pady=5)

        # Основной фрейм для настроек (два столбца)
        settings_main_frame = ctk.CTkFrame(main_container)
        settings_main_frame.pack(fill="both", expand=True, pady=(0, 20))

        # Левый столбец: Общие настройки и Контактная информация
        left_column_frame = ctk.CTkFrame(settings_main_frame)
        left_column_frame.pack(side="left", fill="both", expand=True, padx=(0, 5))

        checkbox_frame = ctk.CTkFrame(left_column_frame, fg_color="#2B2B2B", border_width=1)
        checkbox_frame.pack(side="top", fill="both", pady=(5, 0), padx=(5, 5), ipady=10)
        ctk.CTkLabel(checkbox_frame, text="Общие настройки", font=("Arial", 14, "bold")).pack(anchor="w", pady=(3, 0), padx=15)
        left_column = ctk.CTkFrame(checkbox_frame, fg_color="transparent")
        left_column.pack(side="left", expand=True)
        right_column = ctk.CTkFrame(checkbox_frame, fg_color="transparent")
        right_column.pack(side="left", expand=True)
        checkboxes = {}
        checkbox_options = [
            ("Баннер", self.signatures[name]["options"]["Баннер"]),
            ("Обновление подписи", self.signatures[name]["options"]["Обновление подписи"]),
            ("Убрать почтовый адрес", self.signatures[name]["options"]["Убрать почтовый адрес"]),
            ("Убрать номера телефонов", self.signatures[name]["options"]["Убрать номера телефонов"]),
            ("Добавить 'С уважением,'", self.signatures[name]["options"]["Добавить 'С уважением,'"]),
            ("Убрать имя", self.signatures[name]["options"]["Убрать имя"]),
            ("Убрать должность", self.signatures[name]["options"]["Убрать должность"]),
            ("Убрать отели", self.signatures[name]["options"]["Убрать отели"])
        ]
        for i, (option, default) in enumerate(checkbox_options):
            var = ctk.BooleanVar(value=default)
            cb = ctk.CTkCheckBox(left_column if i < 4 else right_column, text=option, variable=var)
            cb.pack(anchor="w", pady=2, padx=(8, 10))
            checkboxes[option] = var
            var.trace_add("write", lambda *args, n=name: self.on_option_change(n))

        contact_frame = ctk.CTkFrame(left_column_frame, fg_color="#2B2B2B", border_width=1)
        contact_frame.pack(side="top", fill="both", expand=True, pady=(5, 5), padx=(5, 5))
        ctk.CTkLabel(contact_frame, text="Контактная информация", font=("Arial", 14, "bold")).pack(anchor="w", pady=3, padx=15)
        self.signature_widgets[name]["phone_frames"] = []
        phone_labels = ["Рабочий 1", "Рабочий 2", "Личный", "WhatsApp"]
        phone_enabled = [False] * 4
        if self.signatures_data:
            for sig_data in self.signatures_data:
                if sig_data.get("a_name") == name:
                    phone_enabled = sig_data.get("z_cs", [True, False, False, False])
                    break
        for i, label in enumerate(phone_labels):
            phone_data = next((p for p in self.signatures[name]["options"]["Телефоны"] if p["type"] == label), None)
            self.add_phone_field(contact_frame, name, label, phone_data, phone_enabled[i])

        website_frame = ctk.CTkFrame(contact_frame, fg_color="transparent")
        website_frame.pack(fill="x", pady=(0, 8), padx=9)
        website_enable_var = ctk.BooleanVar(value=bool(self.signatures[name]["options"]["Добавить сайт"]))
        website_enable_cb = ctk.CTkCheckBox(website_frame, text="", variable=website_enable_var, width=20)
        website_enable_cb.pack(side="left", padx=(15, 5))
        website_lbl = ctk.CTkLabel(website_frame, text="Добавить сайт", width=80)
        website_lbl.pack(side="left", padx=(0, 5))
        website_entry = ctk.CTkEntry(website_frame, placeholder_text="https://example.com", corner_radius=6)
        website_entry.pack(side="left", fill="x", expand=True, padx=(5, 5))
        if self.signatures[name]["options"]["Добавить сайт"]:
            website_entry.insert(0, self.signatures[name]["options"]["Добавить сайт"])
        self.signature_widgets[name]["website_frame"] = {
            "frame": website_frame,
            "enable_cb": website_enable_var,
            "website_entry": website_entry
        }
        website_enable_cb.configure(command=lambda n=name: self.on_option_change(n))
        website_entry.bind("<KeyRelease>", lambda e, n=name: self.on_option_change(n))
        checkboxes["Добавить сайт"] = website_entry

        right_column_frame = ctk.CTkFrame(settings_main_frame)
        right_column_frame.pack(side="right", fill="both", expand=True, padx=(5, 0))

        input_frame = ctk.CTkFrame(right_column_frame, fg_color="#2B2B2B", border_width=1)
        input_frame.pack(side="top", fill="both", expand=True, pady=(5, 0), padx=(5, 5))
        ctk.CTkLabel(input_frame, text="Личная информация", font=("Arial", 14, "bold")).pack(anchor="w", pady=5, padx=15)
        input_fields = [
            ("Имя", self.signatures[name]["options"]["Имя"], ""),
            ("Должность", self.signatures[name]["options"]["Должность"], ""),
            ("Отдел", self.signatures[name]["options"]["Отдел"], ""),
            ("Почта", self.signatures[name]["options"]["Почта"], "user@example.ru"),
            ("Номер для короткой подписи", self.signatures[name]["options"]["Номер для короткой подписи"], "+7 123 123 1234 (*7123 / 67123)"),
            ("Своё обращение", self.signatures[name]["options"]["Своё обращение"], "С уважением,")
        ]
        for label, default, placeholder in input_fields:
            frame = ctk.CTkFrame(input_frame, fg_color="transparent")
            frame.pack(fill="x", pady=(0, 8), padx=9)
            lbl = ctk.CTkLabel(frame, text=label, width=80)
            lbl.pack(side="left", padx=(5, 0))
            entry = ctk.CTkEntry(frame, placeholder_text=placeholder, corner_radius=6)
            if default:
                entry.insert(0, default)
            entry.pack(side="left", fill="x", expand=True, padx=(10, 5))
            checkboxes[label] = entry
            entry.bind("<KeyRelease>", lambda e, n=name: self.on_option_change(n))

        combobox_frame = ctk.CTkFrame(right_column_frame, fg_color="#2B2B2B", border_width=1)
        combobox_frame.pack(side="top", fill="both", expand=True, pady=(5, 5), padx=(5, 5))
        ctk.CTkLabel(combobox_frame, text="Опциональные настройки", font=("Arial", 14, "bold")).pack(anchor="w", pady=5, padx=15)
        combobox_options = [
            ("Выбор отеля", ["Hyatt Regency", "Hyatt Place", "Regency & Place"], self.signatures[name]["options"]["Выбор отеля"]),
            ("Язык подписи", ["Русский", "Английский"], self.signatures[name]["options"]["Язык подписи"]),
            ("Тип подписи", ["Полная", "Короткая"], self.signatures[name]["options"]["Тип подписи"])
        ]
        for label, values, default in combobox_options:
            frame = ctk.CTkFrame(combobox_frame, fg_color="transparent")
            frame.pack(fill="x", pady=(0, 8), padx=9)
            lbl = ctk.CTkLabel(frame, text=label, width=100)
            lbl.pack(side="left", padx=5)
            var = ctk.StringVar(value=default)
            cb = ctk.CTkComboBox(frame, values=values, variable=var, state="readonly")
            cb.pack(side="left", fill="x", expand=True, padx=5)
            checkboxes[label] = var
            var.trace_add("write", lambda *args, n=name: self.on_option_change(n))

        self.signature_widgets[name]["checkboxes"] = checkboxes
        self.update_preview(name)

    def add_phone_field(self, parent, name, label, phone_data=None, enabled=False):
        """Добавляет поле для номера телефона с меткой"""
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.pack(fill="x", pady=(0, 8), padx=9)
        enable_var = ctk.BooleanVar(value=enabled)
        enable_cb = ctk.CTkCheckBox(frame, text="", variable=enable_var, width=20)
        enable_cb.pack(side="left", padx=(15, 0))
        lbl = ctk.CTkLabel(frame, text=label, width=80)
        lbl.pack(side="left", padx=(7, 5))
        phone_entry = ctk.CTkEntry(frame, placeholder_text="+7 XXX XXX XXXX", corner_radius=6)
        phone_entry.pack(side="left", fill="x", expand=True, padx=(11, 5))
        if phone_data and phone_data["number"]:
            phone_entry.insert(0, phone_data["number"])
        phone_data_widget = {
            "frame": frame,
            "enable_cb": enable_var,
            "phone_entry": phone_entry,
            "type": label
        }
        self.signature_widgets[name]["phone_frames"].append(phone_data_widget)
        enable_cb.configure(command=lambda n=name: self.on_option_change(n))
        phone_entry.bind("<KeyRelease>", lambda e, n=name: self.on_option_change(n))

    def set_main_signature(self, name):
        """Устанавливает подпись как основную"""
        if name not in self.signature_widgets:
            return
        self.main_signature = name
        for sig_name in self.signature_widgets:
            main_btn = self.signature_widgets[sig_name]["main_btn"]
            if sig_name == self.main_signature:
                main_btn.configure(state="disabled", fg_color="#a0a0a0", hover_color="#a0a0a0")
            else:
                main_btn.configure(state="normal", fg_color="#FFC107", hover_color="#FFA000")

    def rename_signature_in_tab(self, name):
        """Переименовывает подпись из вкладки"""
        self.current_signature = name
        self.rename_signature()

    def delete_signature_in_tab(self, name):
        """Удаляет подпись из вкладки"""
        self.current_signature = name
        self.delete_signature()

    def on_option_change(self, name):
        """Обрабатывает изменение настроек"""
        if name not in self.signature_widgets or self.initializing:
            return
        if "save_btn" in self.signature_widgets[name]:
            self.signature_widgets[name]["save_btn"].configure(state="normal", fg_color="#5cb85c", hover_color="#4cae4c")
        self.update_preview(name)
        self.unsaved_changes = True

    def update_preview(self, name):
        """Обновляет предпросмотр подписи"""
        checkboxes = self.signature_widgets[name]["checkboxes"]
        preview_text = self.signature_widgets[name]["preview_text"]
        preview_text.configure(state="normal")
        preview_text.delete("1.0", "end")

        hotel = checkboxes["Выбор отеля"].get()
        font_map = {
            "Hyatt Regency": ("Arial", 14),
            "Hyatt Place": ("Arial", 14),
            "Regency & Place": ("Arial", 14)
        }
        color_map = {
            "Hyatt Regency": '#441D61',
            "Hyatt Place": '#ED7D31',
            "Regency & Place": '#441D61'
        }
        default_color = "#000000"
        preview_text.configure(font=font_map.get(hotel, ("Arial", 12)))
        preview_text.tag_configure("hotel_color", foreground=color_map.get(hotel, "#000000"))
        preview_text.tag_configure("default_color", foreground=default_color)

        custom_field = checkboxes["Своё обращение"].get()
        name_field = checkboxes["Имя"].get()
        job = checkboxes["Должность"].get()
        department = checkboxes["Отдел"].get()
        email = checkboxes["Почта"].get()
        short_phone = checkboxes["Номер для короткой подписи"].get()
        website = checkboxes["Добавить сайт"].get()
        website_enabled = self.signature_widgets[name]["website_frame"]["enable_cb"].get()
        language = checkboxes["Язык подписи"].get()
        sig_type = checkboxes["Тип подписи"].get()

        if checkboxes["Добавить 'С уважением,'"].get() and not custom_field:
            preview_text.insert("end", "С уважением,\n\n", "default_color")
        if custom_field:
            preview_text.insert("end", f"{custom_field}\n\n", "default_color")

        if not checkboxes["Убрать имя"].get() and name_field:
            preview_text.insert("end", f"{name_field}\n", "hotel_color")

        if not checkboxes["Убрать должность"].get() and job:
            preview_text.insert("end", f"{job}\n", "default_color")

        if not checkboxes["Убрать отели"].get() and sig_type == 'Полная':
            if language == 'Английский':
                if hotel == 'Regency & Place':
                    preview_text.insert("end", f"\nHyatt Regency Yekaterinburg\nHyatt Place Yekaterinburg\n", "hotel_color")
                else:
                    preview_text.insert("end", f"\n{hotel} Yekaterinburg\n", "hotel_color")
                address_map = {
                    "Hyatt Regency": "620014, Russia, Yekaterinburg, Borisa Yeltsina str. 8",
                    "Hyatt Place": "620014, Russia, Yekaterinburg, Repina str. 1/2",
                    "Regency & Place": "620014, Russia, Yekaterinburg, Borisa Yeltsina str. 8"
                }
                address = address_map.get(hotel, "Lenina, 1")
                preview_text.insert("end", f"{address}\n", "default_color")
            else:
                if hotel == 'Regency & Place':
                    preview_text.insert("end", f"\nХаятт Ридженси\nХаятт Плейс\n", "hotel_color")
                elif hotel == 'Hyatt Regency':
                    preview_text.insert("end", f"\nХаятт Ридженси\n", "hotel_color")
                else:
                    preview_text.insert("end", f"\nХаятт Плейс\n", "hotel_color")
                address_map = {
                    "Hyatt Regency": "620014, Россия, Екатеринбург, ул. Бориса Ельцина, 8",
                    "Hyatt Place": "620014, Россия, Екатеринбург, ул. Репина 1/2",
                    "Regency & Place": "620014, Россия, Екатеринбург, ул. Бориса Ельцина, 8"
                }
                address = address_map.get(hotel, "Lenina, 1")
                preview_text.insert("end", f"{address}\n", "default_color")

        if (not checkboxes["Убрать номера телефонов"].get() or not checkboxes["Убрать почтовый адрес"].get()) and sig_type == 'Полная':
            preview_text.insert("end", "\n")

        if sig_type == 'Полная':
            if not checkboxes["Убрать номера телефонов"].get():
                phone_frames = self.signature_widgets[name]["phone_frames"]
                phone_lines = []
                for phone_data in phone_frames:
                    if phone_data["enable_cb"].get():
                        phone = phone_data["phone_entry"].get()
                        phone_type = phone_data["type"]
                        if phone:
                            phone_lines.append((phone_type, phone))

                phone_order = ["Рабочий 1", "Рабочий 2", "Личный", "WhatsApp"]
                sorted_phones = []
                work_count = 0
                for p_type in phone_order:
                    for phone_type, phone in phone_lines:
                        if (p_type == "Рабочий 1" and phone_type == "Рабочий 1") or (p_type == "Рабочий 2" and phone_type == "Рабочий 2"):
                            if work_count < 2:
                                sorted_phones.append(('T',"T   ", phone))
                                work_count += 1
                        elif p_type == "Личный" and phone_type == "Личный":
                            sorted_phones.append(('M',"M  ", phone))
                        elif p_type == "WhatsApp" and phone_type == "WhatsApp":
                            sorted_phones.append(('W',"WA  ", phone))
                        # else:
                        #     sorted_phones.append(('', ''))

                print(sorted_phones)
                phones_len = 0
                for i in sorted_phones:
                    phones_len += 1 # 4

                phones_len_ = 0
                for tag, prefix, phone in sorted_phones[:4]:
                    phones_len_ += 1
                    preview_text.insert("end", f"{prefix}", "hotel_color")
                    if tag == 'M' and phones_len_ < phones_len:
                        preview_text.insert("end", f"{phone}   ", "default_color")
                    else:
                        preview_text.insert("end", f"{phone}\n", "default_color")

        if sig_type == 'Короткая':
            if short_phone and short_phone != "+7 123 123 1234 (*7123 / 67123)":
                preview_text.insert("end", f"{short_phone}\n", "default_color")
            else:
                phone_frames = self.signature_widgets[name]["phone_frames"]
                phones = []
                for phone_data in phone_frames:
                    if phone_data["phone_entry"].get():
                        phone = phone_data["phone_entry"].get()
                        if phone:
                            phones.append(phone)
                phone_1 = phones[2] if len(phones) > 2 else phones[3] if len(phones) > 3 else None
                phone_2 = phones[0][-4:] if phones else phones[1][-4:] if len(phones) > 1 else None
                if phone_1 and phone_2:
                    preview_text.insert("end", f"{phone_1} (*{phone_2} / 6{phone_2})\n", "default_color")

        if not checkboxes["Убрать почтовый адрес"].get() and sig_type == 'Полная':
            if email and email != "user@example.ru":
                preview_text.insert("end", "E   ", "hotel_color")
                preview_text.insert("end", f"{email}\n", "default_color")

        if website_enabled and website and website != "https://example.com":
            preview_text.insert("end", f"\n{website}\n", "default_color")

        if checkboxes["Баннер"].get():
            banner = '''--------------------
--------------------
---- баннер ----
--------------------
--------------------'''
            preview_text.insert("end", f"\n{banner}", "default_color")

        preview_text.configure(state="disabled")

    def save_signature(self, name):
        """Сохраняет изменения подписи"""
        if name not in self.signature_widgets:
            return
        widgets = self.signature_widgets[name]
        self.signatures[name]["options"] = {}
        for option, widget in widgets["checkboxes"].items():
            if isinstance(widget, (ctk.BooleanVar, ctk.StringVar)):
                self.signatures[name]["options"][option] = widget.get()
            elif isinstance(widget, ctk.CTkEntry):
                value = widget.get()
                if value in ["user@example.ru", "+7 123 123 1234 (*7123 / 67123)", "https://example.com", "С уважением,"]:
                    self.signatures[name]["options"][option] = ""
                else:
                    self.signatures[name]["options"][option] = value
        self.signatures[name]["options"]["Телефоны"] = []
        for phone_data in widgets["phone_frames"]:
            phone = phone_data["phone_entry"].get()
            phone_type = phone_data["type"]
            if phone and phone != "+7 XXX XXX XXXX":
                self.signatures[name]["options"]["Телефоны"].append({"type": phone_type, "number": phone})
        widgets["save_btn"].configure(state="disabled", fg_color="#a0a0a0", hover_color="#a0a0a0")
        self.unsaved_changes = False

    def edit_signature(self):
        """Открывает выбранную подпись для редактирования"""
        if self.current_signature:
            self.tabview.set(self.current_signature)
        else:
            messagebox.showwarning("Ошибка", "Выберите подпись из списка")

    def create_signature(self):
        """Создаёт новую подпись с базовыми значениями или данными из signatures_data"""
        new_name = f"New Signature {len(self.signatures) + 1}"
        new_signature = {
            "content": "",
            "options": {
                "Баннер": True,
                "Обновление подписи": True,
                "Убрать почтовый адрес": False,
                "Убрать номера телефонов": False,
                "Добавить 'С уважением,'": False,
                "Убрать имя": False,
                "Убрать должность": False,
                "Убрать отели": False,
                "Выбор отеля": "Hyatt Regency",
                "Язык подписи": "Русский",
                "Тип подписи": "Полная",
                "Имя": self.default_values["Имя"],
                "Должность": self.default_values["Должность"],
                "Отдел": self.default_values["Отдел"],
                "Почта": self.default_values["Почта"],
                "Добавить сайт": self.default_values["Добавить сайт"],
                "Номер для короткой подписи": self.default_values["Номер для короткой подписи"],
                "Своё обращение": self.default_values["Своё обращение"],
                "Телефоны": []
            }
        }
        if self.signatures_data and len(self.signatures_data) > 0:
            sig_data = self.signatures_data[0]
            new_signature["options"]["Имя"] = sig_data.get("a_prs", "")
            new_signature["options"]["Должность"] = sig_data.get("b_prs", "")
            new_signature["options"]["Отдел"] = sig_data.get("c_prs", "")
            new_signature["options"]["Почта"] = sig_data.get("d_prs", "")
            phone_types = ["Рабочий 1", "Рабочий 2", "Личный", "WhatsApp"]
            phone_numbers = [
                sig_data.get("a_cs", ""),
                sig_data.get("b_cs", ""),
                sig_data.get("c_cs", ""),
                sig_data.get("d_cs", "")
            ]
            for phone, p_type in zip(phone_numbers, phone_types):
                if phone:
                    new_signature["options"]["Телефоны"].append({"type": p_type, "number": phone})

        self.signatures[new_name] = new_signature
        btn = ctk.CTkButton(
            self.signatures_list, text=new_name, command=lambda n=new_name: self.select_signature(n),
            fg_color="transparent", text_color=("black", "white"), hover_color=("#e0e0e0", "#333333"), anchor="w",
            font=("Arial", 16)
        )
        btn.pack(fill="x", pady=2)
        self.signature_buttons.append(btn)
        self.create_signature_tab(new_name)
        self.select_signature(new_name)
        self.tabview.set(new_name)

    def rename_signature(self):
        """Переименовывает подпись"""
        if not self.current_signature:
            return
        old_name = self.current_signature
        dialog = ctk.CTkToplevel(self)
        dialog.title("Переименовать подпись")
        dialog_width = 400
        dialog_height = 200
        x = self.winfo_x() + (self.winfo_width() - dialog_width) // 2
        y = self.winfo_y() + (self.winfo_height() - dialog_height) // 2
        dialog.geometry(f"{dialog_width}x{dialog_height}+{x}+{y}")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()
        label = ctk.CTkLabel(dialog, text=f"Введите новое имя для '{old_name}':")
        label.pack(pady=20)
        entry = ctk.CTkEntry(dialog, width=300)
        entry.pack(pady=10)
        entry.insert(0, old_name)
        entry.focus_set()

        def apply_rename():
            new_name = entry.get().strip()
            if not new_name:
                messagebox.showwarning("Ошибка", "Имя не может быть пустым")
                return
            if new_name == old_name:
                dialog.destroy()
                return
            if new_name in self.signatures:
                messagebox.showwarning("Ошибка", "Подпись с таким именем уже существует")
                return
            self.signatures[new_name] = self.signatures.pop(old_name)
            self.signature_widgets[new_name] = self.signature_widgets.pop(old_name)
            for btn in self.signature_buttons:
                if btn.cget("text") == old_name:
                    btn.configure(text=new_name, command=lambda n=new_name: self.select_signature(n))
                    break
            self.tabview.delete(old_name)
            self.create_signature_tab(new_name)
            if self.main_signature == old_name:
                self.main_signature = new_name
            self.current_signature = new_name
            self.select_signature(new_name)
            dialog.destroy()

        btn_frame = ctk.CTkFrame(dialog)
        btn_frame.pack(pady=20)
        ctk.CTkButton(btn_frame, text="Отмена", command=dialog.destroy).pack(side="left", padx=10)
        ctk.CTkButton(btn_frame, text="Применить", command=apply_rename).pack(side="right", padx=10)

    def delete_signature(self):
        """Удаляет выбранную подпись"""
        if not self.current_signature:
            messagebox.showwarning("Ошибка", "Выберите подпись из списка")
            return
        if messagebox.askyesno("Подтверждение", f"Удалить подпись '{self.current_signature}'?"):
            if self.current_signature == self.main_signature:
                self.main_signature = None
            del self.signatures[self.current_signature]
            del self.signature_widgets[self.current_signature]
            self.tabview.delete(self.current_signature)
            for btn in self.signature_buttons:
                if btn.cget("text") == self.current_signature:
                    btn.destroy()
                    self.signature_buttons.remove(btn)
                    break
            self.current_signature = None
            self.btn_edit.configure(
                state="disabled",
                fg_color="#a0a0a0",
                hover_color="#a0a0a0",
                text_color_disabled="white"
            )
            self.btn_rename.configure(
                state="disabled",
                fg_color="#a0a0a0",
                hover_color="#a0a0a0",
                text_color_disabled="white"
            )
            self.btn_delete.configure(
                state="disabled",
                fg_color="#a0a0a0",
                hover_color="#a0a0a0",
                text_color_disabled="white"
            )

    def select_signature(self, name):
        """Выбирает подпись из списка"""
        self.current_signature = name
        self.btn_edit.configure(
            state="normal",
            fg_color="#3b8ed0",
            hover_color="#1f6aa5",
            text_color="white",
            text_color_disabled="white"
        )
        self.btn_rename.configure(
            state="normal",
            fg_color="#3b8ed0",
            hover_color="#1f6aa5",
            text_color="white",
            text_color_disabled="white"
        )
        self.btn_delete.configure(
            state="normal",
            fg_color="#d9534f",
            hover_color="#c9302c",
            text_color="white",
            text_color_disabled="white"
        )
        for btn in self.signature_buttons:
            btn.configure(fg_color="transparent")
        for btn in self.signature_buttons:
            if btn.cget("text") == name:
                btn.configure(fg_color=("#e0e0e0", "#333333"))
                break

    def update_signature_widgets(self, name):
        """Обновляет виджеты подписи в соответствии с данными"""
        if name in self.signature_widgets:
            widgets = self.signature_widgets[name]["checkboxes"]
            for option, value in self.signatures[name]["options"].items():
                if option in widgets:
                    if isinstance(widgets[option], ctk.CTkEntry):
                        widgets[option].delete(0, "end")
                        if value:
                            widgets[option].insert(0, value)
                        if option == "Почта":
                            widgets[option].configure(placeholder_text="user@example.ru")
                        elif option == "Номер для короткой подписи":
                            widgets[option].configure(placeholder_text="+7 123 123 1234 (*7123 / 67123)")
                        elif option == "Своё обращение":
                            widgets[option].configure(placeholder_text="С уважением,")
                    elif isinstance(widgets[option], (ctk.BooleanVar, ctk.StringVar)):
                        widgets[option].set(value)
            for i, phone_data in enumerate(self.signature_widgets[name]["phone_frames"]):
                phone = next((p["number"] for p in self.signatures[name]["options"]["Телефоны"] if p["type"] == phone_data["type"]), "")
                phone_data["phone_entry"].delete(0, "end")
                if phone:
                    phone_data["phone_entry"].insert(0, phone)
                phone_data["phone_entry"].configure(placeholder_text="+7 XXX XXX XXXX")
                phone_enabled = [False] * 4
                if self.signatures_data:
                    for sig_data in self.signatures_data:
                        if sig_data.get("a_name") == name:
                            phone_enabled = sig_data.get("z_cs", [True, False, False, False])
                            break
                phone_types = ["Рабочий 1", "Рабочий 2", "Личный", "WhatsApp"]
                for idx, p_type in enumerate(phone_types):
                    if p_type == phone_data["type"]:
                        phone_data["enable_cb"].set(phone_enabled[idx])
                        break
            website_entry = self.signature_widgets[name]["website_frame"]["website_entry"]
            website_entry.delete(0, "end")
            if self.signatures[name]["options"]["Добавить сайт"]:
                website_entry.insert(0, self.signatures[name]["options"]["Добавить сайт"])
            website_entry.configure(placeholder_text="https://example.com")
            self.signature_widgets[name]["website_frame"]["enable_cb"].set(bool(self.signatures[name]["options"]["Добавить сайт"]))
            self.update_preview(name)

if __name__ == "__main__":

    import re

    user = os.environ["USERNAME"]
    ad = win32com.client.Dispatch("ADSystemInfo")
    user_info = win32com.client.Dispatch("ADsNameSpaces").GetObject("", f"LDAP://{ad.UserName}")
    fname = user_info.CN
    name = re.match(r"\w+\s\w+", fname).group(0)
    name = f"{name.split()[1]} {name.split()[0]}".upper()
    mail = user_info.mail

    # sql_out = ('2'
    #            '#1%Example_1%TTFFFFFF%name%job%department%rrf%TTTT%%1234%Thanks,%example@email.com%+7 343 283 7317%+7 932 609 8060%+7 963 449 5443%+7 932 610 8060'
    #            '#1%Example_2%TTFFFFFF%name2%job2%department2%bec%TTTT%%2345%Thanks2,%example2@email.com%+71 343 283 7317%+72 932 609 8060%+73 963 449 5443%+74 932 610 8060')
    sql_out = ()
    if sql_out == ():
        sql_out = ('1'
                   '#1%%%%%%%%%%%%%%%')

    # Дефолтные значения для всех полей
    defaults = {
        'main_idx': '1',
        'sig_name': 'Default Signature',
        'flags': 'TTFFFFFF',
        'name': f'',
        'job': f'',
        'dept': '',
        'hotel': 'r',
        'language': 'r',
        'sig_type': 'f',
        'contacts_enable': 'FFFF',
        'site': '',
        'cut_number': '',
        'custom_greeting': '',
        'mail': '',
        'work_number_1': '',
        'work_number_2': '',
        'personal_number': '',
        'whatsapp_number': '',
        'a_prs': '',
        'b_prs': '',
        'c_prs': ''
    }

    # Определённые значения для указанных полей
    defined_values = {
        'a_prs': f'{name.split(' ')[0].capitalize() + ' ' + name.split(' ')[1].capitalize()}',
        'b_prs': 'Specialist', # SQL
        'c_prs': 'IT', # SQL
        'mail': f'{mail}',
        'work_number_1': '+7 343 123 1234', # SQL
        'work_number_2': '+7 343 123 2345', # SQL
        'personal_number': '+7 343 123 3456', # SQL
        'whatsapp_number': '+7 343 123 4567' # SQL
    }

    # Маппинг для значений
    mappings = {
        'hotel': {'r': 'Hyatt Regency', 'p': 'Hyatt Place', 'b': 'Regency & Place'},
        'language': {'r': 'Русский', 'e': 'Английский'},
        'sig_type': {'f': 'Полная', 'c': 'Короткая'},
        'flag': {'T': True, 'F': False}
    }

    # Регулярное выражение для разбора подписи (обновлено с добавлением name, job, dept)
    pattern = re.compile(
        r'(\d+)%([^%]*)%([TF]{8}|%%)?%([^%]*)%([^%]*)%([^%]*)%([rpb]|%%)?([re]|%%)?([fc]|%%)?%([TF]{4}|%%)?%([^%]*)%([^%]*)%([^%]*)%([^%]*)%([^%]*)%([^%]*)%([^%]*)%([^%]*)')

    # Разделяем sql_out по '#'
    signatures = sql_out.split('#')
    all_signatures = []

    # Проверяем количество подписей
    try:
        num_signatures = int(signatures[0])
    except ValueError:
        print("Ошибка: некорректное количество подписей")
        num_signatures = 0

    # Проверяем, есть ли подписи
    if num_signatures == 0:
        if len(signatures) > 1:
            print("Ошибка: заявлено 0 подписей, но найдены данные")
        print(all_signatures)
    else:
        # Проверяем соответствие количества подписей
        if len(signatures) - 1 != num_signatures:
            print(f"Ошибка: заявлено {num_signatures} подписей, но найдено {len(signatures) - 1}")

        # Извлекаем main_idx из первой подписи (предполагаем, что оно одинаково для всех)
        main_idx = 1  # По умолчанию
        if num_signatures > 0:
            try:
                first_signature = signatures[1]
                main_idx_str = first_signature.split('%')[0]
                main_idx = int(main_idx_str)
            except (IndexError, ValueError):
                print("Ошибка: не удалось извлечь индекс основной подписи")
                main_idx = 1

        # Обрабатываем каждую подпись
        for idx, signature in enumerate(signatures[1:], start=1):
            match = pattern.match(signature)
            if not match:
                print(f"Ошибка формата подписи #{idx}: {signature}")
                continue

            # Извлекаем компоненты (обновлено с name, job, dept)
            groups = match.groups()
            _, sig_name, flags, priv_name, priv_job, priv_dept, hotel, language, sig_type, contacts_enable, site, cut_number, custom_greeting, mail, work_number_1, work_number_2, personal_number, whatsapp_number = groups

            # Обрабатываем пропуски (%% или пустые строки)
            sig_name = defaults['sig_name'] if sig_name in ('%%', None, '') else sig_name
            flags = defaults['flags'] if flags in ('%%', None, '') else flags
            priv_name = defaults['name'] if priv_name in ('%%', None, '') else priv_name
            priv_job = defaults['job'] if priv_job in ('%%', None, '') else priv_job
            priv_dept = defaults['dept'] if priv_dept in ('%%', None, '') else priv_dept
            hotel = defaults['hotel'] if hotel in ('%%', None, '') else hotel
            language = defaults['language'] if language in ('%%', None, '') else language
            sig_type = defaults['sig_type'] if sig_type in ('%%', None, '') else sig_type
            contacts_enable = defaults['contacts_enable'] if contacts_enable in ('%%', None, '') else contacts_enable
            site = defaults['site'] if site in ('%%', None, '') else site
            cut_number = defaults['cut_number'] if cut_number in ('%%', None, '') else cut_number
            custom_greeting = defaults['custom_greeting'] if custom_greeting in ('%%', None, '') else custom_greeting

            # Для полей с определёнными значениями (если не указаны в строке)
            a_prs = priv_name if priv_name not in ('%%', None, '') else defined_values['a_prs']
            b_prs = priv_job if priv_job not in ('%%', None, '') else defined_values['b_prs']
            c_prs = priv_dept if priv_dept not in ('%%', None, '') else defined_values['c_prs']
            mail = defined_values['mail'] if mail in ('%%', None, '') else mail
            work_number_1 = defined_values['work_number_1'] if work_number_1 in ('%%', None, '') else work_number_1
            work_number_2 = defined_values['work_number_2'] if work_number_2 in ('%%', None, '') else work_number_2
            personal_number = defined_values['personal_number'] if personal_number in (
            '%%', None, '') else personal_number
            whatsapp_number = defined_values['whatsapp_number'] if whatsapp_number in (
            '%%', None, '') else whatsapp_number

            # Валидация
            if len(flags) != 8 or not all(c in 'TF' for c in flags):
                print(f"Ошибка: некорректные флаги в подписи {sig_name}: {flags}")
                continue
            if hotel not in mappings['hotel']:
                print(f"Ошибка: некорректный отель в подписи {sig_name}: {hotel}")
                continue
            if language not in mappings['language']:
                print(f"Ошибка: некорректный язык в подписи {sig_name}: {language}")
                continue
            if sig_type not in mappings['sig_type']:
                print(f"Ошибка: некорректный тип подписи в подписи {sig_name}: {sig_type}")
                continue
            if contacts_enable != '%%' and (len(contacts_enable) != 4 or not all(c in 'TF' for c in contacts_enable)):
                print(f"Ошибка: некорректные флаги контактов в подписи {sig_name}: {contacts_enable}")
                continue

            # Преобразуем contacts_enable в список булевых значений
            z_cs = [mappings['flag'][c] for c in contacts_enable]

            # Создаём словарь для подписи
            arr = {
                'a_name': sig_name,
                # public_settings
                'a_pus': mappings['flag'][flags[0]],
                'b_pus': mappings['flag'][flags[1]],
                'c_pus': mappings['flag'][flags[2]],
                'd_pus': mappings['flag'][flags[3]],
                'e_pus': mappings['flag'][flags[4]],
                'f_pus': mappings['flag'][flags[5]],
                'g_pus': mappings['flag'][flags[6]],
                'h_pus': mappings['flag'][flags[7]],
                # private_settings
                'a_prs': a_prs,
                'b_prs': b_prs,
                'c_prs': c_prs,
                'd_prs': mail,
                'e_prs': cut_number,
                'f_prs': custom_greeting,
                # optional_settings
                'a_os': mappings['hotel'][hotel],
                'b_os': mappings['language'][language],
                'c_os': mappings['sig_type'][sig_type],
                # contact_settings
                'z_cs': z_cs,
                'a_cs': work_number_1,
                'b_cs': work_number_2,
                'c_cs': personal_number,
                'd_cs': whatsapp_number,
                'e_cs': site
            }

            # Добавляем a_main для подписи с индексом main_idx
            if idx == main_idx:
                arr['a_main'] = sig_name

            all_signatures.append(arr)
            # all_signatures = []

    # Вывод результата для проверки
    for sig in all_signatures:
        print(sig)


    '''
    signatures_data = [
        {
            "a_main": "MySig",
            "a_name": "MySig",
            # public_settings
            "a_pus": True,
            "b_pus": True,
            "c_pus": False,
            "d_pus": False,
            "e_pus": False,
            "f_pus": False,
            "g_pus": False,
            "h_pus": False,
            # private_settings
            "a_prs": "ИВАН СТАРИКОВ",
            "b_prs": "Специалист по информационным системам",
            "c_prs": "IT",
            "d_prs": "ivan.starikov@rg-ekaterinburghotel.ru",
            "e_prs": "",
            "f_prs": "",
            # optional_settings
            "a_os": "Regency & Place",
            "b_os": "Английский",
            "c_os": "Полная",
            # contact_settings
            "z_cs": [True, False, True, False],
            "a_cs": "+7 343 283 7317",
            "b_cs": "+7 932 609 8060",
            "c_cs": "+7 963 449 5443",
            "d_cs": "+7 932 610 8060",
            "e_cs": ""
        }
    ]
    app = SignatureApp(signatures_data=signatures_data)
    app.mainloop()'''
    app = SignatureApp(signatures_data=all_signatures)
    app.mainloop()