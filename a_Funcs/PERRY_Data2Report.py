import os
import re
import logging
import pandas as pd
import openpyxl
import openpyxl.styles
from openpyxl import load_workbook, Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2025.10.24
Update: 2025.11.04
Description: 在CPK结果XLSX文件中输出CPK报告格式Sheet
"""
def AACO_CPKSheet(Path_CPKFile, List_SheetName, List_Spec, List_CSV, PN_AAC, PN_Client="XM", ProjectStege="P0", 
                         start_cell="A10", logger=logging.getLogger(__name__)):
    logger.info("> Start to output CPK report...")
    
    # 检查输入参数长度是否一致
    if len(List_CSV) != len(List_Spec) and len(List_CSV) != len(List_SheetName):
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
    calibri_16 = openpyxl.styles.Font(name='Calibri', color='FFFFFF', bold='bold', size=16)
    # 创建填充样式
    header_fill = openpyxl.styles.PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    info_fill = openpyxl.styles.PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
    cpk_fill = openpyxl.styles.PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    InfoHeader_fill =  openpyxl.styles.PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    # 创建边框样式
    thin_border = openpyxl.styles.Border(left=openpyxl.styles.Side(style='thin'),
                        right=openpyxl.styles.Side(style='thin'),
                        top=openpyxl.styles.Side(style='thin'),
                        bottom=openpyxl.styles.Side(style='thin'))
    # 创建对齐样式
    center_align = openpyxl.styles.Alignment(horizontal='center', vertical='center')

    # 遍历每个DataFrame和对应的sheet名称
    for i, (df_spec, df_data, sheet_name) in enumerate(zip(List_Spec, List_CSV, List_SheetName)):

        # 使用正则表达式简化sheet名称
        pattern_station = r"(Resolution|Focus|OTP|AF|PDAF|OIS|OIScheck|OISVerify|Image|OQC|ORT|IQC|" \
                        + r"Image2|POG|POG2|POG3|VCMLife)_V[0-9]{1,2}_"
        sheet_name = re.sub(pattern_station, '', sheet_name)

        # 检查sheet名称是否已存在，如果存在则删除
        if sheet_name in workbook.sheetnames:
            del workbook[sheet_name]
        
        # 创建新的sheet
        sheet = workbook.create_sheet(title=sheet_name)
        sheet.sheet_properties.tabColor = 'FFFF00'
        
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
        
        # 将DataFrame写入sheet的指定位置(丢弃2个ID列中的1列)
        col1, col2 = df_data.columns[0], df_data.columns[1]
        if df_data[col2].isna().all() or (df_data[col2] == '\t').all(): 
            df_data = df_data.drop(columns=col2)
        else:
            df_data = df_data.drop(columns=col1)

        rows_Data = list(dataframe_to_rows(df_data, index=False, header=True))
        
        for r_idx, row in enumerate(rows_Data, start_row):
            for c_idx, value in enumerate(row, start_col):
                cell = sheet.cell(row=r_idx, column=c_idx, value=value)
                
                # 设置字体格式、边框、对齐样式、填充色
                cell.font = calibri_10
                cell.border = thin_border
                cell.alignment = center_align
                if r_idx == start_row:
                    cell.fill = header_fill
        
        # ---------------------------------------------------------写入规格、公式等信息
        # _CPKSheet_spec(start_row=2, start_col=2, df_Spec=df_Spec, sheet=sheet)
        df_spec = df_spec.iloc[[1, 0]] # 丢弃行第3行(索引2)，并交换第1和第2行(索引0和1)
        df_spec = df_spec.iloc[[0, 1]].apply(pd.to_numeric, errors='coerce')
        rows_Info = list(dataframe_to_rows(df_spec, index=False, header=True))
        data_a2_a7 = ['测试项目', '规格上限', '规格下限', '平均值', 'STDEV', 'CPK']
        for r_idx, value in enumerate(data_a2_a7, start=2):   # 从第 2 行开始
            cell = sheet.cell(row=r_idx, column=1, value=value)
            cell.font = calibri_10
            cell.border = thin_border
            cell.alignment = center_align
            cell.fill = info_fill if r_idx != 7 else cpk_fill

        # ---------- 基础参数 ----------
        data_start_row = 11                       # 数据起始行
        data_rows = df_data.shape[0]              # 数据总行数
        form_col_start = 2                        # 公式起始列（B）
        form_cols = df_spec.shape[1]              # 公式列数 = df_spec 列数
        form_row_usl = 3                          # USL
        form_row_lsl = 4                          # LSL
        form_row_avg = 5                          # AVERAGE 行（sheet 第 5 行）
        form_row_std = 6                          # STDEV  行（sheet 第 6 行）
        form_row_cpk = 7                          # CPK    行（sheet 第 7 行）

        # ---------- 逐列生成公式 ----------
        for col_offset in range(form_cols):
            col_letter = sheet.cell(row=1, column=form_col_start + col_offset).column_letter

            # 数据区域地址
            data_range = f'{col_letter}{data_start_row}:{col_letter}{data_start_row + data_rows - 1}'

            # 单元格引用
            cell_usl = f"{col_letter}{form_row_usl}"
            cell_lsl = f"{col_letter}{form_row_lsl}"
            cell_avg = f"{col_letter}{form_row_avg}"
            cell_std = f"{col_letter}{form_row_std}"

            # 三种情况
            usl = df_spec.iloc[0, col_offset]      # 上限
            lsl = df_spec.iloc[1, col_offset]      # 下限
            if pd.isna(usl) and pd.isna(lsl):
                cpk_formula = '""'
            elif pd.isna(usl):
                cpk_formula = f'({cell_avg}-{cell_lsl})/3/{cell_std}'
            elif pd.isna(lsl):
                cpk_formula = f'({cell_usl}-{cell_avg})/3/{cell_std}'
            else:
                cpk_formula = f'MIN(({cell_usl}-{cell_avg})/3/{cell_std}, ' \
                            f'({cell_avg}-{cell_lsl})/3/{cell_std})'

            # 组装三条公式
            formulas = [
                f'=AVERAGE({data_range})',
                f'=STDEV({data_range})',
                f'=IFERROR({cpk_formula},"")'
            ]

            # 写入当前列的 3 个公式
            for r_idx, formula in enumerate(formulas, start=form_row_avg):
                cell = sheet.cell(row=r_idx, column=form_col_start + col_offset, value=formula)
                cell.font = calibri_10
                cell.border = thin_border
                cell.alignment = center_align
                cell.number_format = '0.00'   # 保留 2 位小数
                cell.fill = info_fill if r_idx != form_row_cpk else cpk_fill

        # 设置Title
        num_Pixels = PN_AAC[1:3]
        if num_Pixels[0] == "0":
            num_Pixels = num_Pixels[1]
        elif num_Pixels[0] == "A":
            num_Pixels = "10"+num_Pixels[1]
        elif num_Pixels[0] == "B":
            num_Pixels = "20"+num_Pixels[1]

        title_text = f"{PN_Client}_{num_Pixels}M_{PN_AAC}_{ProjectStege}测试数据_{sheet_name}"          # 想写的标题
        end_col = form_cols + 1              # 合并到第 (df_spec列数+1) 列
        end_letter = openpyxl.utils.get_column_letter(end_col)

        sheet.merge_cells(f'A1:{end_letter}1')           # 合并
        title_cell = sheet['A1']
        title_cell.value = title_text
        title_cell.font = calibri_16
        title_cell.alignment = center_align
        title_cell.fill = InfoHeader_fill
        # 如果想给合并区域加边框，可额外扫一遍
        for col in range(1, end_col + 1):
            sheet.cell(row=1, column=col).border = thin_border

        start_row = 2
        start_col = 2
        for r_idx, row in enumerate(rows_Info, start_row):
            for c_idx, value in enumerate(row, start_col):
                cell = sheet.cell(row=r_idx, column=c_idx, value=value)
                cell.font = calibri_10
                cell.border = thin_border
                cell.alignment = center_align
                cell.fill = info_fill
        
        logger.info(f"> Write sheet: {sheet_name}")
    
    # 保存XLSX文件
    workbook.save(Path_CPKFile)
    logger.info(f"> Successfully wrote {len(List_CSV)} sheets to the file: {os.path.basename(Path_CPKFile)}")

#======================================================================# << Function end