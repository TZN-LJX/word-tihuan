"""
批量退件函生成工具
读取Excel数据，批量生成Word文档
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from datetime import datetime
import openpyxl
from docx import Document


class BatchDocGenerator:
    def __init__(self, root):
        self.root = root
        self.root.title("批量退件函生成工具 v1.0")
        self.root.geometry("700x550")
        self.root.resizable(True, True)

        # 文件路径
        self.excel_path = tk.StringVar()
        self.template_path = tk.StringVar()
        self.output_dir = tk.StringVar()

        self.create_ui()

    def create_ui(self):
        """创建界面"""
        # 标题
        title_frame = tk.Frame(self.root, pady=10)
        title_frame.pack()
        tk.Label(title_frame, text="批量退件函生成工具",
                font=("微软雅黑", 16, "bold")).pack()

        # 文件选择区域
        input_frame = tk.LabelFrame(self.root, text="1. 选择文件",
                                   font=("微软雅黑", 10, "bold"), padx=10, pady=10)
        input_frame.pack(fill="x", padx=20, pady=10)

        # Excel文件
        tk.Label(input_frame, text="Excel数据文件:").grid(row=0, column=0, sticky="w", pady=5)
        tk.Entry(input_frame, textvariable=self.excel_path, width=50).grid(row=0, column=1, pady=5, padx=5)
        tk.Button(input_frame, text="浏览...", command=self.select_excel).grid(row=0, column=2, pady=5)

        # Word模板
        tk.Label(input_frame, text="Word模板文件:").grid(row=1, column=0, sticky="w", pady=5)
        tk.Entry(input_frame, textvariable=self.template_path, width=50).grid(row=1, column=1, pady=5, padx=5)
        tk.Button(input_frame, text="浏览...", command=self.select_template).grid(row=1, column=2, pady=5)

        # 输出目录
        tk.Label(input_frame, text="输出目录:").grid(row=2, column=0, sticky="w", pady=5)
        tk.Entry(input_frame, textvariable=self.output_dir, width=50).grid(row=2, column=1, pady=5, padx=5)
        tk.Button(input_frame, text="浏览...", command=self.select_output).grid(row=2, column=2, pady=5)

        # 信息显示区域
        info_frame = tk.LabelFrame(self.root, text="2. 文件信息",
                                   font=("微软雅黑", 10, "bold"), padx=10, pady=10)
        info_frame.pack(fill="x", padx=20, pady=10)

        self.info_text = scrolledtext.ScrolledText(info_frame, height=8, width=80)
        self.info_text.pack(fill="both", expand=True)

        # 按钮
        button_frame = tk.Frame(self.root, pady=10)
        button_frame.pack()

        tk.Button(button_frame, text="预览数据", command=self.preview_data,
                 bg="#4CAF50", fg="white", font=("微软雅黑", 10), width=12).grid(row=0, column=0, padx=5)
        tk.Button(button_frame, text="开始生成", command=self.generate_docs,
                 bg="#2196F3", fg="white", font=("微软雅黑", 10), width=12).grid(row=0, column=1, padx=5)
        tk.Button(button_frame, text="退出", command=self.root.quit,
                 bg="#f44336", fg="white", font=("微软雅黑", 10), width=12).grid(row=0, column=2, padx=5)

        # 进度条
        self.progress_frame = tk.LabelFrame(self.root, text="进度",
                                           font=("微软雅黑", 10, "bold"), padx=10, pady=10)
        self.progress_frame.pack(fill="x", padx=20, pady=10)

        self.progress_label = tk.Label(self.progress_frame, text="等待操作...")
        self.progress_label.pack()

    def select_excel(self):
        """选择Excel文件"""
        filepath = filedialog.askopenfilename(
            title="选择Excel数据文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if filepath:
            self.excel_path.set(filepath)
            self.log(f"已选择Excel文件: {os.path.basename(filepath)}")
            # 自动设置输出目录为Excel文件所在目录
            if not self.output_dir.get():
                self.output_dir.set(os.path.dirname(filepath))

    def select_template(self):
        """选择Word模板"""
        filepath = filedialog.askopenfilename(
            title="选择Word模板文件",
            filetypes=[("Word文档", "*.docx"), ("所有文件", "*.*")]
        )
        if filepath:
            self.template_path.set(filepath)
            self.log(f"已选择模板文件: {os.path.basename(filepath)}")

    def select_output(self):
        """选择输出目录"""
        directory = filedialog.askdirectory(title="选择输出目录")
        if directory:
            self.output_dir.set(directory)
            self.log(f"已选择输出目录: {directory}")

    def log(self, message):
        """输出日志"""
        self.info_text.insert("end", message + "\n")
        self.info_text.see("end")

    def clear_log(self):
        """清空日志"""
        self.info_text.delete(1.0, "end")

    def preview_data(self):
        """预览Excel数据"""
        if not self.excel_path.get():
            messagebox.showwarning("警告", "请先选择Excel文件！")
            return

        try:
            wb = openpyxl.load_workbook(self.excel_path.get())
            ws = wb.active

            self.clear_log()
            self.log(f"="*60)
            self.log(f"Excel文件预览")
            self.log(f"="*60)
            self.log(f"总行数: {ws.max_row} (包含表头)")
            self.log(f"总列数: {ws.max_column}")
            self.log(f"")

            # 表头
            headers = [cell.value for cell in ws[1]]
            self.log(f"表头: {headers}")
            self.log(f"")

            # 数据行（最多显示前5行）
            self.log(f"数据预览（前5行）:")
            for i, row in enumerate(ws.iter_rows(min_row=2, max_row=6, values_only=True), 2):
                self.log(f"  第{i}行:")
                for j, val in enumerate(row):
                    header = headers[j] if j < len(headers) else f"列{j+1}"
                    # 格式化日期
                    if isinstance(val, datetime):
                        val = val.strftime("%Y年%m月%d日")
                    self.log(f"    {header}: {val}")
                self.log(f"")

            if ws.max_row > 6:
                self.log(f"... 还有 {ws.max_row - 6} 行数据")
                self.log(f"")

            self.log(f"="*60)

            # 检查模板
            if self.template_path.get():
                try:
                    doc = Document(self.template_path.get())
                    placeholders = set()
                    for para in doc.paragraphs:
                        import re
                        matches = re.findall(r'\[([^\]]+)\]', para.text)
                        placeholders.update(matches)

                    if placeholders:
                        self.log(f"模板中发现的占位符: {', '.join(sorted(placeholders))}")
                    else:
                        self.log(f"未在模板中发现占位符（格式: [名称]）")
                except Exception as e:
                    self.log(f"读取模板失败: {str(e)}")

        except Exception as e:
            messagebox.showerror("错误", f"读取Excel文件失败:\n{str(e)}")

    def sanitize_filename(self, filename):
        """清理文件名中的非法字符"""
        # Windows不允许的字符: \ / : * ? " < > |
        illegal_chars = ['\\', '/', ':', '*', '?', '"', '<', '>', '|']
        for char in illegal_chars:
            filename = filename.replace(char, '_')
        # 限制长度
        if len(filename) > 200:
            filename = filename[:200]
        return filename.strip()

    def generate_docs(self):
        """生成文档"""
        # 验证输入
        if not self.excel_path.get():
            messagebox.showwarning("警告", "请选择Excel文件！")
            return
        if not self.template_path.get():
            messagebox.showwarning("警告", "请选择Word模板！")
            return
        if not self.output_dir.get():
            messagebox.showwarning("警告", "请选择输出目录！")
            return

        # 确认开始
        if not messagebox.askyesno("确认", "开始生成文档？"):
            return

        try:
            self.clear_log()
            self.log(f"="*60)
            self.log(f"开始生成文档...")
            self.log(f"="*60)

            # 读取Excel
            wb = openpyxl.load_workbook(self.excel_path.get())
            ws = wb.active

            headers = [cell.value for cell in ws[1]]
            data_rows = list(ws.iter_rows(min_row=2, values_only=True))
            total_rows = len(data_rows)

            if total_rows == 0:
                messagebox.showwarning("警告", "Excel中没有数据！")
                return

            self.log(f"共 {total_rows} 行数据待处理")
            self.log(f"")

            # 读取模板
            template_doc = Document(self.template_path.get())

            # 创建占位符到列索引的映射
            placeholder_to_col = {}
            for col_idx, header in enumerate(headers):
                if header:
                    placeholder_to_col[str(header)] = col_idx

            self.log(f"占位符映射:")
            for placeholder, col_idx in sorted(placeholder_to_col.items()):
                self.log(f"  [{placeholder}] → 列{col_idx + 1}")
            self.log(f"")

            # 找到项目名称列（用于文件名）
            filename_col_idx = None
            for col_idx, header in enumerate(headers):
                if header == '[项目名称]':
                    filename_col_idx = col_idx
                    break

            if filename_col_idx is None:
                messagebox.showerror("错误", "Excel中没有找到'[项目名称]'列！")
                return

            # 生成文档
            success_count = 0
            failed_count = 0
            used_filenames = {}

            for row_idx, row in enumerate(data_rows, 2):
                try:
                    self.progress_label.config(text=f"正在处理: {row_idx - 1}/{total_rows}")
                    self.root.update()

                    # 获取项目名称作为文件名
                    project_name = str(row[filename_col_idx]) if row[filename_col_idx] else f"未命名项目_{row_idx}"
                    filename = self.sanitize_filename(project_name)

                    # 处理重名
                    if filename in used_filenames:
                        used_filenames[filename] += 1
                        filename = f"{filename}({used_filenames[filename]})"
                    else:
                        used_filenames[filename] = 0

                    output_path = os.path.join(self.output_dir.get(), f"{filename}.docx")

                    # 复制模板
                    new_doc = Document(self.template_path.get())

                    # 替换占位符（保留格式）
                    for para in new_doc.paragraphs:
                        # 检查段落中是否有未替换的占位符
                        para_text = para.text
                        remaining_placeholders = [p for p in placeholder_to_col.keys() if p in para_text]

                        if not remaining_placeholders:
                            continue

                        # 先尝试在run级别替换简单占位符（在单个run中的）
                        for run in para.runs:
                            for placeholder in list(remaining_placeholders):
                                if placeholder in run.text:
                                    col_idx = placeholder_to_col[placeholder]
                                    value = row[col_idx]
                                    # 格式化日期
                                    if isinstance(value, datetime):
                                        value = value.strftime("%Y年%m月%d日")
                                    elif value is None:
                                        value = ""
                                    else:
                                        value = str(value)

                                    run.text = run.text.replace(placeholder, value)
                                    remaining_placeholders.remove(placeholder)

                        # 如果还有未替换的占位符（跨run的），在段落级别处理
                        if remaining_placeholders:
                            # 重新获取段落文本（因为可能已经被run级别替换部分）
                            para_text = para.text
                            remaining_placeholders = [p for p in remaining_placeholders if p in para_text]

                            if remaining_placeholders and para.runs:
                                # 保存第一个run的格式
                                first_run = para.runs[0]
                                font_name = first_run.font.name
                                font_size = first_run.font.size
                                font_bold = first_run.font.bold
                                font_italic = first_run.font.italic
                                font_color = first_run.font.color.rgb if first_run.font.color and first_run.font.color.rgb else None

                                # 替换所有剩余占位符
                                new_text = para_text
                                for placeholder in remaining_placeholders:
                                    col_idx = placeholder_to_col[placeholder]
                                    value = row[col_idx]
                                    if isinstance(value, datetime):
                                        value = value.strftime("%Y年%m月%d日")
                                    elif value is None:
                                        value = ""
                                    else:
                                        value = str(value)
                                    new_text = new_text.replace(placeholder, value)

                                # 清空所有run并重新创建
                                for run in para.runs:
                                    run.text = ''

                                # 在第一个run中设置新文本和格式
                                if first_run:
                                    first_run.text = new_text
                                    if font_name:
                                        first_run.font.name = font_name
                                    if font_size:
                                        first_run.font.size = font_size
                                    if font_bold is not None:
                                        first_run.font.bold = font_bold
                                    if font_italic is not None:
                                        first_run.font.italic = font_italic
                                    if font_color:
                                        first_run.font.color.rgb = font_color

                    # 处理表格中的占位符（如果模板包含表格）
                    for table in new_doc.tables:
                        for row in table.rows:
                            for cell in row.cells:
                                for para in cell.paragraphs:
                                    for run in para.runs:
                                        for placeholder, col_idx in placeholder_to_col.items():
                                            value = row[col_idx]
                                            if isinstance(value, datetime):
                                                value = value.strftime("%Y年%m月%d日")
                                            elif value is None:
                                                value = ""
                                            else:
                                                value = str(value)

                                            if placeholder in run.text:
                                                run.text = run.text.replace(placeholder, value)

                    # 保存文档
                    new_doc.save(output_path)
                    success_count += 1

                    self.log(f"[{row_idx - 1}/{total_rows}] ✓ {filename}.docx")

                except Exception as e:
                    failed_count += 1
                    self.log(f"[{row_idx - 1}/{total_rows}] ✗ 失败: {str(e)}")

            # 完成
            self.log(f"")
            self.log(f"="*60)
            self.log(f"生成完成！")
            self.log(f"成功: {success_count} 个")
            if failed_count > 0:
                self.log(f"失败: {failed_count} 个")
            self.log(f"输出目录: {self.output_dir.get()}")
            self.log(f"="*60)

            self.progress_label.config(text=f"完成！成功 {success_count} 个，失败 {failed_count} 个")

            messagebox.showinfo("完成",
                              f"文档生成完成！\n\n成功: {success_count} 个\n失败: {failed_count} 个\n\n输出目录:\n{self.output_dir.get()}")

        except Exception as e:
            messagebox.showerror("错误", f"生成失败:\n{str(e)}")
            self.progress_label.config(text="生成失败")


def main():
    root = tk.Tk()
    app = BatchDocGenerator(root)
    root.mainloop()


if __name__ == "__main__":
    main()
