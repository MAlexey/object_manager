import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
import sys
from datetime import datetime
from dataclasses import dataclass, asdict
from typing import List, Optional

# ====================== МОДЕЛИ ДАННЫХ ======================
@dataclass
class InspectionObject:
    """Класс объекта осмотра"""
    id: int
    name: str
    inspection_date: str
    equipment_match: bool = False
    condition_ok: bool = False
    no_cockroaches: bool = False
    
    @classmethod
    def from_dict(cls, data: dict) -> 'InspectionObject':
        return cls(**data)
    
    def to_dict(self) -> dict:
        return asdict(self)

# ====================== УПРАВЛЕНИЕ ДАННЫМИ ======================
class DataManager:
    """Менеджер данных для хранения и загрузки объектов"""
    
    def __init__(self, filename: str = 'objects.json'):
        self.filename = filename
        self.objects: List[InspectionObject] = []
        self.current_id = 1
        self.load_data()
    
    def load_data(self) -> None:
        if os.path.exists(self.filename):
            try:
                with open(self.filename, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    self.objects = [InspectionObject.from_dict(obj) for obj in data]
                    if self.objects:
                        self.current_id = max(obj.id for obj in self.objects) + 1
            except Exception:
                self.objects = []
    
    def save_data(self) -> None:
        data = [obj.to_dict() for obj in self.objects]
        with open(self.filename, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    
    def add_object(self, name: str, equipment_match: bool = False, 
                   condition_ok: bool = False, no_cockroaches: bool = False) -> InspectionObject:
        current_date = datetime.now().strftime("%d:%m:%Y")
        obj = InspectionObject(
            id=self.current_id,
            name=name[:50],
            inspection_date=current_date,
            equipment_match=equipment_match,
            condition_ok=condition_ok,
            no_cockroaches=no_cockroaches
        )
        self.objects.append(obj)
        self.current_id += 1
        self.save_data()
        return obj
    
    def update_object(self, obj_id: int, name: str, equipment_match: bool,
                      condition_ok: bool, no_cockroaches: bool) -> Optional[InspectionObject]:
        for obj in self.objects:
            if obj.id == obj_id:
                obj.name = name[:50]
                obj.equipment_match = equipment_match
                obj.condition_ok = condition_ok
                obj.no_cockroaches = no_cockroaches
                self.save_data()
                return obj
        return None
    
    def delete_object(self, obj_id: int) -> bool:
        for i, obj in enumerate(self.objects):
            if obj.id == obj_id:
                del self.objects[i]
                self.save_data()
                return True
        return False
    
    def get_object(self, obj_id: int) -> Optional[InspectionObject]:
        for obj in self.objects:
            if obj.id == obj_id:
                return obj
        return None
    
    def get_all_objects(self) -> List[InspectionObject]:
        return sorted(self.objects, key=lambda x: x.id)
    
    def export_to_excel(self, filename: str = None) -> str:
        try:
            import openpyxl
            from openpyxl.styles import Font, Alignment, PatternFill
        except ImportError:
            raise ImportError("Установите openpyxl: pip install openpyxl")
        
        if not filename:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"objects_export_{timestamp}.xlsx"
        
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Объекты осмотра"
        
        headers = ["ID", "Наименование", "Дата осмотра", 
                   "Оснащение соответствует", "Внешнее состояние в норме", "Тараканов нет"]
        
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
        
        for row, obj in enumerate(self.objects, 2):
            ws.cell(row=row, column=1, value=obj.id)
            ws.cell(row=row, column=2, value=obj.name)
            ws.cell(row=row, column=3, value=obj.inspection_date)
            ws.cell(row=row, column=4, value="Да" if obj.equipment_match else "Нет")
            ws.cell(row=row, column=5, value="Да" if obj.condition_ok else "Нет")
            ws.cell(row=row, column=6, value="Да" if obj.no_cockroaches else "Нет")
        
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        wb.save(filename)
        return filename

# ====================== КАСТОМНЫЕ ВИДЖЕТЫ ======================
class ScrollableFrame(tk.Frame):
    """Прокручиваемый фрейм для мобильных устройств"""
    
    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.canvas = tk.Canvas(self, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = tk.Frame(self.canvas)
        
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )
        
        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)
    
    def _on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-1*(event.delta/120)), "units")

class MobileButton(tk.Button):
    def __init__(self, parent, *args, **kwargs):
        kwargs.setdefault('font', ('Arial', 14))
        kwargs.setdefault('height', 2)
        kwargs.setdefault('bd', 0)
        kwargs.setdefault('relief', 'ridge')
        super().__init__(parent, *args, **kwargs)

class MobileEntry(tk.Entry):
    def __init__(self, parent, *args, **kwargs):
        kwargs.setdefault('font', ('Arial', 14))
        super().__init__(parent, *args, **kwargs)

class MobileCheckbutton(tk.Checkbutton):
    def __init__(self, parent, *args, **kwargs):
        kwargs.setdefault('font', ('Arial', 12))
        super().__init__(parent, *args, **kwargs)

class MobileLabel(tk.Label):
    def __init__(self, parent, *args, **kwargs):
        kwargs.setdefault('font', ('Arial', 12))
        super().__init__(parent, *args, **kwargs)

# ====================== БАЗОВЫЙ ЭКРАН ======================
class BaseScreen(tk.Frame):
    def __init__(self, parent, controller, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.controller = controller
        self.data_manager = controller.data_manager
        self.configure(bg='#f0f0f0')
        self.pack_propagate(False)

# ====================== ЭКРАН СПИСКА ======================
class ListScreen(BaseScreen):
    def __init__(self, parent, controller, *args, **kwargs):
        super().__init__(parent, controller, *args, **kwargs)
        self.selected_object_id = None
        self.setup_ui()
    
    def setup_ui(self):
        title = MobileLabel(self, text="Список объектов", font=('Arial', 16, 'bold'))
        title.pack(pady=(20, 10))
        
        scroll_frame = ScrollableFrame(self)
        scroll_frame.pack(fill="both", expand=True, padx=20, pady=10)
        self.list_frame = scroll_frame.scrollable_frame
        self.list_frame.configure(bg='#f0f0f0')
        
        button_frame = tk.Frame(self, bg='#f0f0f0')
        button_frame.pack(fill="x", padx=20, pady=10)
        
        MobileButton(button_frame, text="Добавить объект", 
                    command=self.add_object, bg='#4CAF50', fg='white').pack(fill="x", pady=5)
        
        MobileButton(button_frame, text="Экспорт в Excel", 
                    command=self.export_data, bg='#2196F3', fg='white').pack(fill="x", pady=5)
        
        MobileButton(button_frame, text="Выход", 
                    command=self.controller.quit_app, bg='#f44336', fg='white').pack(fill="x", pady=5)
        
        self.refresh_list()
    
    def refresh_list(self):
        for widget in self.list_frame.winfo_children():
            widget.destroy()
        
        objects = self.data_manager.get_all_objects()
        if not objects:
            label = MobileLabel(self.list_frame, text="Нет объектов. Нажмите 'Добавить объект'")
            label.pack(pady=20)
            return
        
        for obj in objects:
            frame = tk.Frame(self.list_frame, bg='white', relief='ridge', bd=1)
            frame.pack(fill="x", pady=5, padx=5)
            text = f"{obj.name} (ID: {obj.id})"
            label = MobileLabel(frame, text=text, bg='white', anchor='w')
            label.pack(side="left", fill="x", expand=True, padx=10, pady=10)
            label.bind('<Button-1>', lambda e, obj_id=obj.id: self.on_item_click(obj_id))
            frame.bind('<Button-1>', lambda e, obj_id=obj.id: self.on_item_click(obj_id))
    
    def on_item_click(self, obj_id):
        self.selected_object_id = obj_id
        self.controller.show_action_screen(obj_id)
    
    def add_object(self):
        obj = self.data_manager.add_object("Новый объект")
        self.controller.show_object_screen(obj.id)
    
    def export_data(self):
        try:
            filename = self.data_manager.export_to_excel()
            messagebox.showinfo("Успех", f"Данные экспортированы в файл:\n{filename}")
        except ImportError as e:
            messagebox.showerror("Ошибка", f"Установите openpyxl: pip install openpyxl")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка экспорта:\n{str(e)}")

# ====================== ЭКРАН ВЫБОРА ДЕЙСТВИЯ ======================
class ActionScreen(BaseScreen):
    def __init__(self, parent, controller, *args, **kwargs):
        super().__init__(parent, controller, *args, **kwargs)
        self.obj_id = None
        self.setup_ui()
    
    def setup_ui(self):
        self.title_label = MobileLabel(self, text="Выберите действие", font=('Arial', 16, 'bold'))
        self.title_label.pack(pady=(20, 10))
        
        button_frame = tk.Frame(self, bg='#f0f0f0')
        button_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        MobileButton(button_frame, text="Редактировать", 
                    command=self.edit_object, bg='#FF9800', fg='white').pack(fill="x", pady=10)
        
        MobileButton(button_frame, text="Удалить", 
                    command=self.delete_object, bg='#f44336', fg='white').pack(fill="x", pady=10)
        
        MobileButton(button_frame, text="Назад", 
                    command=self.controller.show_list_screen, bg='#9E9E9E', fg='white').pack(fill="x", pady=10)
    
    def update_info(self, obj_id):
        self.obj_id = obj_id
        obj = self.data_manager.get_object(obj_id)
        if obj:
            self.title_label.config(text=f"Объект: {obj.name}")
    
    def edit_object(self):
        if self.obj_id:
            self.controller.show_object_screen(self.obj_id)
    
    def delete_object(self):
        if not self.obj_id:
            return
        if messagebox.askyesno("Подтверждение", "Вы уверены, что хотите удалить этот объект?"):
            if self.data_manager.delete_object(self.obj_id):
                messagebox.showinfo("Успех", "Объект удален")
                self.controller.show_list_screen()
            else:
                messagebox.showerror("Ошибка", "Не удалось удалить объект")

# ====================== ЭКРАН ОБЪЕКТА ======================
class ObjectScreen(BaseScreen):
    def __init__(self, parent, controller, *args, **kwargs):
        super().__init__(parent, controller, *args, **kwargs)
        self.obj_id = None
        self.setup_ui()
    
    def setup_ui(self):
        scroll_frame = ScrollableFrame(self)
        scroll_frame.pack(fill="both", expand=True)
        form_frame = scroll_frame.scrollable_frame
        form_frame.configure(bg='#f0f0f0')
        
        self.title_label = MobileLabel(form_frame, text="Редактирование объекта", font=('Arial', 16, 'bold'))
        self.title_label.pack(pady=(20, 10))
        
        # Поле "Наименование"
        name_frame = tk.Frame(form_frame, bg='#f0f0f0')
        name_frame.pack(fill="x", padx=20, pady=10)
        MobileLabel(name_frame, text="Наименование (до 50 символов):", bg='#f0f0f0').pack(anchor='w')
        self.name_var = tk.StringVar()
        self.name_entry = MobileEntry(name_frame, textvariable=self.name_var)
        self.name_entry.pack(fill="x", pady=5)
        
        # Дата осмотра
        date_frame = tk.Frame(form_frame, bg='#f0f0f0')
        date_frame.pack(fill="x", padx=20, pady=10)
        MobileLabel(date_frame, text="Дата осмотра:", bg='#f0f0f0').pack(anchor='w')
        self.date_label = MobileLabel(date_frame, text="", bg='#f0f0f0', fg='#666666')
        self.date_label.pack(anchor='w', pady=5)
        
        # Чекбоксы
        check_frame = tk.Frame(form_frame, bg='#f0f0f0')
        check_frame.pack(fill="x", padx=20, pady=10)
        self.equipment_var = tk.BooleanVar()
        self.condition_var = tk.BooleanVar()
        self.cockroaches_var = tk.BooleanVar()
        
        MobileCheckbutton(check_frame, text="Оснащение соответствует", 
                         variable=self.equipment_var, bg='#f0f0f0').pack(anchor='w', pady=5)
        MobileCheckbutton(check_frame, text="Внешнее состояние в норме", 
                         variable=self.condition_var, bg='#f0f0f0').pack(anchor='w', pady=5)
        MobileCheckbutton(check_frame, text="Тараканов нет", 
                         variable=self.cockroaches_var, bg='#f0f0f0').pack(anchor='w', pady=5)
        
        # Кнопки
        button_frame = tk.Frame(form_frame, bg='#f0f0f0')
        button_frame.pack(fill="x", padx=20, pady=20)
        MobileButton(button_frame, text="Сохранить", 
                    command=self.save_object, bg='#4CAF50', fg='white').pack(fill="x", pady=10)
        MobileButton(button_frame, text="Назад", 
                    command=self.controller.show_list_screen, bg='#9E9E9E', fg='white').pack(fill="x", pady=10)
    
    def update_info(self, obj_id):
        self.obj_id = obj_id
        obj = self.data_manager.get_object(obj_id)
        if obj:
            self.title_label.config(text=f"Редактирование: {obj.name}")
            self.name_var.set(obj.name)
            self.date_label.config(text=obj.inspection_date)
            self.equipment_var.set(obj.equipment_match)
            self.condition_var.set(obj.condition_ok)
            self.cockroaches_var.set(obj.no_cockroaches)
    
    def save_object(self):
        if not self.obj_id:
            return
        name = self.name_var.get().strip()
        if not name:
            messagebox.showerror("Ошибка", "Введите наименование объекта")
            return
        if len(name) > 50:
            name = name[:50]
        obj = self.data_manager.update_object(
            self.obj_id, name,
            self.equipment_var.get(),
            self.condition_var.get(),
            self.cockroaches_var.get()
        )
        if obj:
            messagebox.showinfo("Успех", "Данные сохранены")
            self.controller.show_list_screen()
        else:
            messagebox.showerror("Ошибка", "Не удалось сохранить данные")

# ====================== ОСНОВНОЕ ПРИЛОЖЕНИЕ ======================
class ObjectManagerApp:
    def __init__(self):
        self.root = tk.Tk()
        self.setup_window()
        self.data_manager = DataManager()
        self.container = tk.Frame(self.root)
        self.container.pack(fill="both", expand=True)
        self.screens = {}
        self.setup_screens()
        self.show_list_screen()
    
    def setup_window(self):
        self.root.title("Менеджер объектов осмотра")
        self.root.geometry("400x700")
        self.root.configure(bg='white')
        self.center_window()
        self.root.protocol("WM_DELETE_WINDOW", self.quit_app)
    
    def center_window(self):
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def setup_screens(self):
        list_screen = ListScreen(self.container, self)
        action_screen = ActionScreen(self.container, self)
        object_screen = ObjectScreen(self.container, self)
        self.screens['list'] = list_screen
        self.screens['action'] = action_screen
        self.screens['object'] = object_screen
        for screen in self.screens.values():
            screen.place(in_=self.container, x=0, y=0, relwidth=1, relheight=1)
    
    def show_screen(self, screen_name):
        screen = self.screens.get(screen_name)
        if screen:
            screen.tkraise()
            screen.focus_set()
            return screen
        return None
    
    def show_list_screen(self):
        screen = self.show_screen('list')
        if screen:
            screen.refresh_list()
    
    def show_action_screen(self, obj_id):
        screen = self.show_screen('action')
        if screen:
            screen.update_info(obj_id)
    
    def show_object_screen(self, obj_id):
        screen = self.show_screen('object')
        if screen:
            screen.update_info(obj_id)
    
    def quit_app(self):
        if messagebox.askyesno("Выход", "Вы уверены, что хотите выйти?"):
            self.root.quit()
            self.root.destroy()
            sys.exit()
    
    def run(self):
        self.root.mainloop()

# ====================== ЗАПУСК ======================
if __name__ == "__main__":
    app = ObjectManagerApp()
    app.run()
