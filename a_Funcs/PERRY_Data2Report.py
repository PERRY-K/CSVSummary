import logging
import openpyxl
from openpyxl import load_workbook, Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2025.10.24
Update: 2025.10.24
Description: 在CPK结果XLSX文件中输出CPK报告格式Sheet
"""
def AACO_CPKSheet(Path_CPKFile, List_SheetName, List_CSV,
                         start_cell="A10", logger=logging.getLogger(__name__)):
    logger.info("> Start to output CPK report...")
    
    # 检查输入参数长度是否一致
    if len(List_CSV) != len(List_SheetName):
        raise ValueError("List_CSV和List_SheetName的长度必须一致")
    
    # 加载现有的Excel文件或创建新的
    try:
        workbook = load_workbook(Path_CPKFile)
    except FileNotFoundError:
        # 如果文件不存在，创建一个新的workbook
        workbook = Workbook()
        # 删除默认创建的sheet
        workbook.remove(workbook.active)
    
    # 创建字体样式
    calibri_10 = openpyxl.styles.Font(name='Calibri', size=10)
    
    # 创建表头填充样式
    header_fill = openpyxl.styles.PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    
    # 创建边框样式
    thin_border = openpyxl.styles.Border(left=openpyxl.styles.Side(style='thin'),
                        right=openpyxl.styles.Side(style='thin'),
                        top=openpyxl.styles.Side(style='thin'),
                        bottom=openpyxl.styles.Side(style='thin'))
    
    # 遍历每个DataFrame和对应的sheet名称
    for i, (df, sheet_name) in enumerate(zip(List_CSV, List_SheetName)):
        # 检查sheet名称是否已存在，如果存在则删除
        if sheet_name in workbook.sheetnames:
            del workbook[sheet_name]
        
        # 创建新的sheet
        sheet = workbook.create_sheet(title=sheet_name)
        
        # 解析起始单元格位置
        start_col = 1
        start_row = 1
        
        # 如果指定了起始单元格，解析行列号
        if start_cell != 'A1':
            # 将单元格地址转换为行列号（例如：'B3' -> 列=2, 行=3）
            col_letter = ''
            row_str = ''
            
            for char in start_cell:
                if char.isalpha():
                    col_letter += char
                elif char.isdigit():
                    row_str += char
            
            # 将列字母转换为数字（A=1, B=2, ..., Z=26, AA=27, 等等）
            col_num = 0
            for char in col_letter.upper():
                col_num = col_num * 26 + (ord(char) - ord('A') + 1)
            
            start_col = col_num
            start_row = int(row_str) if row_str else 1
        
        # 将DataFrame写入sheet的指定位置
        rows = list(dataframe_to_rows(df, index=False, header=True))
        
        for r_idx, row in enumerate(rows, start_row):
            for c_idx, value in enumerate(row, start_col):
                cell = sheet.cell(row=r_idx, column=c_idx, value=value)
                
                # 设置字体格式为Calibri 10
                cell.font = calibri_10
                # 设置边框
                cell.border = thin_border
                # 如果是表头行（第一行），设置填充色
                if r_idx == start_row:
                    cell.fill = header_fill
        
        logger.info(f"> Write sheet (start cell: {start_cell}): {sheet_name}")
    
    # 保存文件
    workbook.save(Path_CPKFile)
    logger.info(f"成功将 {len(List_CSV)} 个DataFrame写入文件: {Path_CPKFile}")

#======================================================================# << Function end