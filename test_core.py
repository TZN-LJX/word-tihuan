"""
测试核心功能 - 命令行版本
用实际数据测试生成功能
"""

import os
import sys
from datetime import datetime
import openpyxl
from docx import Document


def sanitize_filename(filename):
    """清理文件名中的非法字符"""
    illegal_chars = ['\\', '/', ':', '*', '?', '"', '<', '>', '|']
    for char in illegal_chars:
        filename = filename.replace(char, '_')
    if len(filename) > 200:
        filename = filename[:200]
    return filename.strip()


def test_generation(excel_path, template_path, output_dir):
    """测试文档生成"""
    print("=" * 60)
    print("批量文档生成测试")
    print("=" * 60)

    # 读取Excel
    print(f"\n1. 读取Excel文件: {os.path.basename(excel_path)}")
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    headers = [cell.value for cell in ws[1]]
    data_rows = list(ws.iter_rows(min_row=2, values_only=True))
    total_rows = len(data_rows)

    print(f"   总行数: {total_rows}")
    print(f"   表头: {headers}")

    # 读取模板
    print(f"\n2. 读取Word模板: {os.path.basename(template_path)}")
    template_doc = Document(template_path)

    # 创建占位符映射
    placeholder_to_col = {}
    for col_idx, header in enumerate(headers):
        if header:
            placeholder_to_col[str(header)] = col_idx

    print(f"   占位符映射: {list(placeholder_to_col.keys())}")

    # 创建输出目录
    os.makedirs(output_dir, exist_ok=True)
    print(f"\n3. 输出目录: {output_dir}")

    # 找到项目名称列
    filename_col_idx = None
    for col_idx, header in enumerate(headers):
        if header == '[项目名称]':
            filename_col_idx = col_idx
            break

    if filename_col_idx is None:
        print("\n错误: 未找到'[项目名称]'列")
        return False

    # 生成文档
    print(f"\n4. 开始生成...")
    success_count = 0
    used_filenames = {}

    for row_idx, row in enumerate(data_rows, 1):
        try:
            # 获取项目名称
            project_name = str(row[filename_col_idx]) if row[filename_col_idx] else f"未命名项目_{row_idx}"
            filename = sanitize_filename(project_name)

            # 处理重名
            if filename in used_filenames:
                used_filenames[filename] += 1
                filename = f"{filename}({used_filenames[filename]})"
            else:
                used_filenames[filename] = 0

            output_path = os.path.join(output_dir, f"{filename}.docx")

            # 复制模板并替换（保留格式）
            new_doc = Document(template_path)

            # 处理段落中的占位符
            for para in new_doc.paragraphs:
                # 检查未替换的占位符
                para_text = para.text
                remaining_placeholders = [p for p in placeholder_to_col.keys() if p in para_text]

                if not remaining_placeholders:
                    continue

                # run级别替换（单个run中的占位符）
                for run in para.runs:
                    for placeholder in list(remaining_placeholders):
                        if placeholder in run.text:
                            col_idx = placeholder_to_col[placeholder]
                            value = row[col_idx]
                            if isinstance(value, datetime):
                                value = value.strftime("%Y年%m月%d日")
                            elif value is None:
                                value = ""
                            else:
                                value = str(value)

                            run.text = run.text.replace(placeholder, value)
                            remaining_placeholders.remove(placeholder)

                # 段落级别替换（跨run的占位符）
                if remaining_placeholders:
                    para_text = para.text
                    remaining_placeholders = [p for p in remaining_placeholders if p in para_text]

                    if remaining_placeholders and para.runs:
                        # 保存格式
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

                        # 清空并重新创建run
                        for run in para.runs:
                            run.text = ''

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

            # 处理表格中的占位符
            for table in new_doc.tables:
                for table_row in table.rows:
                    for cell in table_row.cells:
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

            # 保存
            new_doc.save(output_path)
            success_count += 1
            print(f"   [{row_idx}/{total_rows}] [OK] {filename}.docx")

        except Exception as e:
            print(f"   [{row_idx}/{total_rows}] [FAIL] {str(e)}")

    print(f"\n" + "=" * 60)
    print(f"生成完成！成功: {success_count}/{total_rows}")
    print(f"输出目录: {output_dir}")
    print("=" * 60)

    return True


if __name__ == "__main__":
    # 使用用户提供的实际文件路径
    EXCEL_FILE = r"C:\Users\Administrator\Desktop\涉及清欠\退件\退件信息表.xlsx"
    TEMPLATE_FILE = r"C:\Users\Administrator\Desktop\涉及清欠\退件\退件模版.docx"
    OUTPUT_DIR = r"E:\code\cc-wordtihuan\test_output_final"

    # 检查文件是否存在
    if not os.path.exists(EXCEL_FILE):
        print(f"错误: Excel文件不存在: {EXCEL_FILE}")
        sys.exit(1)

    if not os.path.exists(TEMPLATE_FILE):
        print(f"错误: 模板文件不存在: {TEMPLATE_FILE}")
        sys.exit(1)

    # 运行测试
    success = test_generation(EXCEL_FILE, TEMPLATE_FILE, OUTPUT_DIR)

    if success:
        print(f"\n测试成功！请查看输出目录中的文件。")
        sys.exit(0)
    else:
        print(f"\n测试失败！")
        sys.exit(1)
