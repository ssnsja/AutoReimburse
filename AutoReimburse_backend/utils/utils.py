import os
import pandas as pd
import openpyxl
from pypinyin import pinyin, Style

def get_pinyin_initials(name: str) -> str:
    """将'张三'转为'zs'"""
    initials = pinyin(name, style=Style.FIRST_LETTER)
    return "".join([i[0] for i in initials]).lower()

# ==========================================
# 原版函数 (保留不动)
# ==========================================
def generate_reimburse_excel(data_list: list, output_path: str):
    """生成简单的普通列表式 Excel (原版)"""
    columns = ["序号", "报销人", "报销项目", "摘要", "日期", "金额"]
    df = pd.DataFrame(data_list, columns=columns)
    
    # 添加合计行
    total = df["金额"].sum()
    total_row = pd.DataFrame([["合计", "", "", "", "", total]], columns=columns)
    df = pd.concat([df, total_row], ignore_index=True)
    
    df.to_excel(output_path, index=False)

# ==========================================
# 新添加部分 (适配新版双网格 A5 模板)
# ==========================================

# 智能安全写入函数（专治合并单元格报错）
def safe_write(ws, coord, value):
    try:
        ws[coord] = value
    except AttributeError:
        for merged_range in ws.merged_cells.ranges:
            if coord in merged_range:
                top_left_coord = merged_range.coord.split(':')[0]
                ws[top_left_coord] = value
                break

# 终极升级版辅助：通用金额拆分网格 (支持步长和中文大写开关)
def fill_amount_to_grid(ws, row, amount, start_col, end_col, step=1, is_chinese=False):
    """
    start_col: 最右侧“分”位的列号
    end_col: 最左侧最高位的列号
    step: 步长。连续网格填 1，跳跃网格填 2
    is_chinese: 是否转换为大写中文 (零, 壹, 贰...)
    """
    amount_str = f"{float(amount):.2f}".replace(".", "")
    
    # 阿拉伯数字到中文大写的映射字典
    chinese_map = {
        '0': '零', '1': '壹', '2': '贰', '3': '叁', '4': '肆',
        '5': '伍', '6': '陆', '7': '柒', '8': '捌', '9': '玖'
    }
    
    for i, digit in enumerate(reversed(amount_str)):
        col_index = start_col - (i * step)
        
        if col_index >= end_col:  # 不超过指定的最高位
            if is_chinese:
                # 查字典，转成大写中文
                val = chinese_map[digit]
            else:
                # 保持阿拉伯数字
                val = int(digit)
                
            ws.cell(row=row, column=col_index, value=val)

# 主函数 1：生成 A5 模板 Excel
def generate_a5_reimburse_excel(data_list: list, output_path: str):
    if not data_list:
        return
        
    current_dir = os.path.dirname(__file__)
    template_path = os.path.abspath(os.path.join(current_dir, "AutoReimburse.xlsx"))
    
    print(f"DEBUG: 正在尝试读取模板: {template_path}")

    if not os.path.exists(template_path):
        raise FileNotFoundError(f"【严重错误】未找到模板文件！请确保文件存在于: {template_path}")
    
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    # --- 填写头部信息 ---
    raw_date = str(data_list[0][4])
    clean_date = raw_date.replace("-", "").replace("/", "").replace("年", "").replace("月", "").replace("日", "").strip()
    
    if len(clean_date) >= 8:
        safe_write(ws, 'J3', clean_date[0:4])
        safe_write(ws, 'L3', clean_date[4:6])
        safe_write(ws, 'N3', clean_date[6:8])
    else:
        safe_write(ws, 'J3', raw_date) 
        
    safe_write(ws, 'B3', data_list[0][1])

    # --- 填写明细与右侧金额网格 ---
    total_amount = 0
    for idx, item in enumerate(data_list):
        if idx >= 5: break  
        row = 6 + idx
        
        safe_write(ws, f'B{row}', item[2])  # 项目
        safe_write(ws, f'H{row}', item[3])  # 摘要
        
        amount = float(item[5])
        # 【上方网格】：连续的，步长默认为 1，填阿拉伯数字 (is_chinese=False)
        fill_amount_to_grid(ws, row, amount, start_col=23, end_col=14, step=1, is_chinese=False) 
        total_amount += amount

    # --- 填写合计数据 ---
    # 1. 填写第 11 行的合计 (上方右侧连续网格)
    fill_amount_to_grid(ws, 11, total_amount, start_col=23, end_col=14, step=1, is_chinese=False)
    
    # 2. 填写第 12 行的合计 (底部左侧跳跃网格)
    # 【改动重点】：传入 step=2 解决跳格，传入 is_chinese=True 自动转为 壹贰叁！
    fill_amount_to_grid(ws, 12, total_amount, start_col=20, end_col=2, step=2, is_chinese=True)

    wb.save(output_path)

# 主函数 2：将生成的 Excel 转为 PDF
def convert_excel_to_pdf(excel_path: str, pdf_path: str):
    import win32com.client
    import pythoncom
    
    pythoncom.CoInitialize()
    
    excel_abs_path = os.path.abspath(excel_path)
    pdf_abs_path = os.path.abspath(pdf_path)
    
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    
    wb = None
    try:
        wb = excel.Workbooks.Open(excel_abs_path)
        wb.ExportAsFixedFormat(0, pdf_abs_path)
        print(f"Successfully created PDF at: {pdf_abs_path}")
    except Exception as e:
        print(f"Excel 转 PDF 内部失败: {str(e)}")
        raise e
    finally:
        if wb:
            wb.Close(False)
        excel.Quit()
        pythoncom.CoUninitialize()