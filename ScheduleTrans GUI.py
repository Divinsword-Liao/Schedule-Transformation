#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinterdnd2 import DND_FILES, TkinterDnD
import openpyxl
import json
import os
import sys
import re
import threading

def resource_path(relative_path):
    """获取资源文件的绝对路径，适用于 PyInstaller 打包"""
    try:
        # PyInstaller 会创建临时文件夹，将资源存储在 _MEIPASS 中
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

class ScheduleConverterApp(TkinterDnD.Tk):
    def __init__(self):
        super().__init__()
        self.title("课表转换工具 - 拖拽或浏览")
        self.geometry("600x400")
        self.resizable(False, False)

        self.excel_path = tk.StringVar()
        self.target_class = tk.StringVar()
        self.week = tk.StringVar(value="自动提取")
        self.output_dir = tk.StringVar()
        self.class_list = []

        self.create_widgets()
        self.setup_drag_drop()

    def create_widgets(self):
        tk.Label(self, text="课表转换工具", font=("微软雅黑", 14)).pack(pady=5)

        file_frame = tk.LabelFrame(self, text="Excel 课表文件", padx=10, pady=10)
        file_frame.pack(fill="x", padx=20, pady=5)

        self.file_entry = tk.Entry(file_frame, textvariable=self.excel_path, state="readonly", width=50)
        self.file_entry.pack(side="left", padx=(0, 10))

        btn_browse = tk.Button(file_frame, text="浏览...", command=self.browse_file)
        btn_browse.pack(side="left")

        tk.Label(file_frame, text="（也可拖拽文件到上方输入框）", fg="gray", font=("微软雅黑", 9)).pack(side="left", padx=10)

        self.file_entry.drop_target_register(DND_FILES)
        self.file_entry.dnd_bind('<<Drop>>', self.on_drop)

        class_frame = tk.LabelFrame(self, text="目标班级", padx=10, pady=10)
        class_frame.pack(fill="x", padx=20, pady=5)

        self.class_combo = ttk.Combobox(class_frame, textvariable=self.target_class, state="readonly", width=40)
        self.class_combo.pack(side="left", padx=5)
        self.class_combo.bind("<<ComboboxSelected>>", self.on_class_selected)

        btn_refresh = tk.Button(class_frame, text="刷新班级列表", command=self.refresh_classes)
        btn_refresh.pack(side="left", padx=5)

        week_frame = tk.LabelFrame(self, text="周次", padx=10, pady=10)
        week_frame.pack(fill="x", padx=20, pady=5)

        self.week_entry = tk.Entry(week_frame, textvariable=self.week, width=25)
        self.week_entry.pack(side="left", padx=5)
        tk.Label(week_frame, text="（支持自动从文件名提取，也可手动修改）", fg="gray").pack(side="left")

        out_frame = tk.LabelFrame(self, text="输出目录", padx=10, pady=10)
        out_frame.pack(fill="x", padx=20, pady=5)

        self.out_entry = tk.Entry(out_frame, textvariable=self.output_dir, width=45)
        self.out_entry.pack(side="left", padx=(0, 10))

        btn_out = tk.Button(out_frame, text="选择...", command=self.select_output_dir)
        btn_out.pack(side="left")

        self.btn_convert = tk.Button(self, text="开始转换", command=self.start_conversion, bg="#4CAF50", fg="white", font=("微软雅黑", 12), width=15)
        self.btn_convert.pack(pady=10)

        self.status_label = tk.Label(self, text="就绪", fg="blue")
        self.status_label.pack()

        self.output_dir.set(os.getcwd())

    def setup_drag_drop(self):
        pass

    def browse_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if file_path:
            self.excel_path.set(file_path)
            self.after_file_selected()

    def on_drop(self, event):
        files = self.tk.splitlist(event.data)
        if files:
            file_path = files[0]
            if os.path.isfile(file_path) and file_path.lower().endswith(('.xlsx', '.xls')):
                self.excel_path.set(file_path)
                self.after_file_selected()
            else:
                messagebox.showwarning("警告", "请拖拽 Excel 文件（.xlsx 或 .xls）")

    def after_file_selected(self):
        file_path = self.excel_path.get()
        if not file_path or not os.path.exists(file_path):
            return
        self.auto_extract_week(file_path)
        self.refresh_classes()

    def select_output_dir(self):
        dir_path = filedialog.askdirectory()
        if dir_path:
            self.output_dir.set(dir_path)

    def on_class_selected(self, event):
        pass

    def auto_extract_week(self, file_path):
        base = os.path.basename(file_path)
        match = re.search(r'[（(](\d+周)[）)]', base)
        if match:
            self.week.set(match.group(1))
        else:
            self.week.set("")

    def refresh_classes(self):
        excel_path = self.excel_path.get()
        if not excel_path or not os.path.exists(excel_path):
            messagebox.showwarning("警告", "请先选择有效的 Excel 文件")
            return

        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True)
            ws = wb.active
            classes = []
            row = 6
            while True:
                cell = ws.cell(row=row, column=1)
                if cell.value is None:
                    break
                class_name = str(cell.value).strip()
                if class_name:
                    classes.append(class_name)
                row += 2
            wb.close()
            if not classes:
                messagebox.showinfo("提示", "未找到任何班级，请检查 Excel 格式")
                self.class_combo['values'] = []
                self.target_class.set("")
                self.status_label.config(text="未找到班级", fg="red")
                return
            self.class_list = classes
            self.class_combo['values'] = classes
            if classes:
                self.target_class.set(classes[0])
            self.status_label.config(text=f"已加载 {len(classes)} 个班级", fg="green")
        except Exception as e:
            messagebox.showerror("错误", f"解析 Excel 失败：{e}")
            self.status_label.config(text="解析失败", fg="red")

    def start_conversion(self):
        excel_path = self.excel_path.get()
        if not excel_path or not os.path.exists(excel_path):
            messagebox.showwarning("警告", "请先选择 Excel 文件")
            return
        target_class = self.target_class.get()
        if not target_class:
            messagebox.showwarning("警告", "请选择目标班级")
            return
        week = self.week.get().strip()
        if not week:
            self.auto_extract_week(excel_path)
            week = self.week.get().strip()
            if not week:
                messagebox.showwarning("警告", "请手动输入周次，如 '18周'")
                return
        output_dir = self.output_dir.get()
        if not os.path.exists(output_dir):
            try:
                os.makedirs(output_dir)
            except:
                messagebox.showerror("错误", "无法创建输出目录")
                return

        template_file = resource_path("template.json")
        if not os.path.exists(template_file):
            messagebox.showerror("错误", "模板文件 template.json 不存在")
            return

        self.btn_convert.config(state="disabled", text="转换中...")
        self.status_label.config(text="正在转换...", fg="orange")

        thread = threading.Thread(target=self.do_conversion, args=(excel_path, target_class, week, output_dir, template_file))
        thread.daemon = True
        thread.start()

    def do_conversion(self, excel_path, target_class, week, output_dir, template_file):
        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True)
            ws = wb.active
            target_row = None
            row = 6
            while True:
                cell = ws.cell(row=row, column=1)
                if cell.value is None:
                    break
                if str(cell.value).strip() == target_class:
                    target_row = row
                    break
                row += 2
            wb.close()
            if target_row is None:
                self.after(0, lambda: self.show_error("未找到班级：" + target_class))
                return

            col_start, col_end = 4, 43
            col_map = {}
            day = 0
            period = 1
            for col in range(col_start, col_end+1):
                col_map[col] = (day, period)
                period += 1
                if period > 8:
                    period = 1
                    day += 1

            week_sched = {d: ["自习"] * 8 for d in range(5)}
            wb = openpyxl.load_workbook(excel_path, data_only=True)
            ws = wb.active
            for col in range(col_start, col_end+1):
                cell = ws.cell(row=target_row, column=col)
                course = cell.value if cell.value is not None else "自习"
                if col in col_map:
                    d, p = col_map[col]
                    if 0 <= d < 5 and 1 <= p <= 8:
                        week_sched[d][p-1] = str(course)
            wb.close()

            # 构建 schedule（不含"大课间"，只保留 8 节正课 + 2 节晚自习）
            sched = {}
            for d in range(5):
                arr = week_sched[d]  # 8节课
                entry = arr[:4] + ["自习"] + arr[4:] + ["自习", "自习"]  # 添加2节晚自习
                sched[str(d)] = entry
            sched["5"] = []
            sched["6"] = []

            with open(template_file, 'r', encoding='utf-8-sig') as f:
                result = json.load(f)
            result["schedule"] = sched

            output_filename = f"新课表_{target_class}_{week}.json"
            output_path = os.path.join(output_dir, output_filename)
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(result, f, ensure_ascii=False, indent=4)

            self.after(0, lambda: self.show_success(output_path))
        except Exception as e:
            self.after(0, lambda: self.show_error(str(e)))

    def show_success(self, output_path):
        self.btn_convert.config(state="normal", text="开始转换")
        self.status_label.config(text=f"转换成功！文件：{output_path}", fg="green")
        messagebox.showinfo("成功", f"课表已生成：\n{output_path}")

    def show_error(self, msg):
        self.btn_convert.config(state="normal", text="开始转换")
        self.status_label.config(text="转换失败", fg="red")
        messagebox.showerror("错误", msg)

if __name__ == "__main__":
    app = ScheduleConverterApp()
    app.mainloop()