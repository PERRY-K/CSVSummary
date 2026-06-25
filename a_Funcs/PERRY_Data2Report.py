import os
import re
import logging
from pathlib import Path
from typing import Dict
import itertools

import pandas as pd
import numpy as np
import openpyxl
import openpyxl.styles
from openpyxl.utils.dataframe import dataframe_to_rows
import xlwings as xw

#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2025.10.24
Update: 2025.11.04
Description: 在CPK结果XLSX文件中输出CPK报告格式Sheet
"""
def AACO_CPKSheet(Path_CPKFile, List_SheetName, List_Spec, List_CSV, PN_AAC, PN_Client="XM", ProjectStage="P0", 
                        logger=logging.getLogger(__name__)):
    
    # 检查输入参数长度是否一致
    if len(List_CSV) != len(List_Spec) and len(List_CSV) != len(List_SheetName):
        raise ValueError("List_CSV和List_SheetName的长度必须一致")
    
    # 加载现有的Excel文件或创建新的
    try:
        workbook = openpyxl.load_workbook(Path_CPKFile)
    except FileNotFoundError:
        # 如果文件不存在，创建一个新的workbook
        workbook = openpyxl.Workbook()
        # 删除默认创建的sheet
        workbook.remove(workbook.active)
    
    # 创建字体样式
    font_calibri_10 = openpyxl.styles.Font(name='Calibri', size=10)
    font_calibri_16 = openpyxl.styles.Font(name='Calibri', color='FFFFFF', bold='bold', size=16)
    # 创建填充样式
    fill_header = openpyxl.styles.PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    fill_info = openpyxl.styles.PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
    fill_cpk = openpyxl.styles.PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    fill_InfoHeader =  openpyxl.styles.PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    # 创建边框样式
    border_thin = openpyxl.styles.Border(left=openpyxl.styles.Side(style='thin'),
                        right=openpyxl.styles.Side(style='thin'),
                        top=openpyxl.styles.Side(style='thin'),
                        bottom=openpyxl.styles.Side(style='thin'))
    # 创建对齐样式
    align_center = openpyxl.styles.Alignment(horizontal='center', vertical='center')

    # 遍历每个DataFrame和对应的sheet名称
    for i, (df_spec, df_data, sheet_name) in enumerate(zip(List_Spec, List_CSV, List_SheetName)):

        # 使用正则表达式简化sheet名称
        pattern_station = r"(Resolution|Focus|OTP|AF|PDAF|OIS|OIScheck|OISVerify|Image|OQC|ORT|IQC|" \
                        + r"Image2|POG|POG2|POG3|VCMLife)_V[0-9]{1,2}_"
        sheet_name = re.sub(pattern_station, '', sheet_name)

        # 检查sheet名称是否已存在，如果存在则增加数字后缀
        if sheet_name in workbook.sheetnames:
            idx = 1
            new_sheet_name = f"{sheet_name}_{idx}"
            while new_sheet_name in workbook.sheetnames:
                idx += 1
                new_sheet_name = f"{sheet_name}_{idx}"
            sheet_name = new_sheet_name
        
        # 创建新的sheet
        sheet = workbook.create_sheet(title=sheet_name)
        sheet.sheet_properties.tabColor = 'FFFF00'
        
        # 数据写入起始位置
        start_col = 1
        start_row = 10
        
        # 删除数据中的空列 注意跳过前两列（Camera ID和Fuse ID）
        cols_to_check = df_data.columns[2:] 
        cols_to_drop = cols_to_check[df_data[cols_to_check].isna().all()]
        df_data = df_data.drop(columns=cols_to_drop)
        df_spec = df_spec.drop(columns=cols_to_drop)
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
                cell.font = font_calibri_10
                cell.border = border_thin
                cell.alignment = align_center
                if r_idx == start_row:
                    cell.fill = fill_header
        
        # ---------------------------------------------------------写入规格、公式等信息
        df_spec = df_spec.iloc[[1, 0]] # 丢弃行第3行(索引2)，并交换第1和第2行(索引0和1)
        df_spec = df_spec.iloc[[0, 1]].apply(pd.to_numeric, errors='coerce')
        rows_Info = list(dataframe_to_rows(df_spec, index=False, header=True))
        data_a2_a7 = ['测试项目', '规格上限', '规格下限', '平均值', 'STDEV', 'CPK']
        for r_idx, value in enumerate(data_a2_a7, start=2):   # 从第 2 行开始
            cell = sheet.cell(row=r_idx, column=1, value=value)
            cell.font = font_calibri_10
            cell.border = border_thin
            cell.alignment = align_center
            cell.fill = fill_info if r_idx != 7 else fill_cpk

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
                cell.font = font_calibri_10
                cell.border = border_thin
                cell.alignment = align_center
                cell.number_format = '0.00'   # 保留 2 位小数
                cell.fill = fill_info if r_idx != form_row_cpk else fill_cpk

        # 设置Title
        num_Pixels = PN_AAC[1:3]
        if num_Pixels[0] == "0":
            num_Pixels = num_Pixels[1]
        elif num_Pixels[0] == "A":
            num_Pixels = "10"+num_Pixels[1]
        elif num_Pixels[0] == "B":
            num_Pixels = "20"+num_Pixels[1]

        title_text = f"{PN_Client}_{num_Pixels}M_{PN_AAC}_{ProjectStage}测试数据_{sheet_name}"          # 想写的标题
        end_col = form_cols + 1              # 合并到第 (df_spec列数+1) 列
        end_letter = openpyxl.utils.get_column_letter(end_col)

        sheet.merge_cells(f'A1:{end_letter}1')           # 合并
        title_cell = sheet['A1']
        title_cell.value = title_text
        title_cell.font = font_calibri_16
        title_cell.alignment = align_center
        title_cell.fill = fill_InfoHeader
        # 如果想给合并区域加边框，可额外扫一遍
        for col in range(1, end_col + 1):
            sheet.cell(row=1, column=col).border = border_thin

        start_row = 2
        start_col = 2
        for r_idx, row in enumerate(rows_Info, start_row):
            for c_idx, value in enumerate(row, start_col):
                cell = sheet.cell(row=r_idx, column=c_idx, value=value)
                cell.font = font_calibri_10
                cell.border = border_thin
                cell.alignment = align_center
                cell.fill = fill_info
        
        logger.info(f"> Write CPK sheet: {sheet_name}")
    
    # 保存XLSX文件
    workbook.save(Path_CPKFile)
    logger.info(f"> Successfully wrote {len(List_CSV)} sheets to the file: {os.path.basename(Path_CPKFile)}")

#======================================================================# << Function end
#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2025.12.08
Update: 2025.12.08
"""
class GoldenReportGenerator:
    """
    Description: 将测试数据写入Golden挑选报告模板同步调整报告公式与格式等内容
    """
    
    def __init__(self, Dir_CSV, Path_GRTemplate, MAP_SheetName, num_Set=1, EncodingFormat="GB2312", logger=logging.getLogger(__name__)):
        logger.info("Goden Report Generator is initializing..")
        # 定义XLSX单元格样式
        self.font_calibri_10 = openpyxl.styles.Font(name='Calibri', size=10)
        self.align_center = openpyxl.styles.Alignment(horizontal='center', vertical='center')
        self.border_thin = openpyxl.styles.Border(left=openpyxl.styles.Side(style='thin'), 
                                                  right=openpyxl.styles.Side(style='thin'), 
                                                  top=openpyxl.styles.Side(style='thin'), 
                                                  bottom=openpyxl.styles.Side(style='thin'))
        # 初始化所需相关参数
        self.ID_0 = "Camera ID"
        self.ID_1 = "Fuse ID"
        self.Dir_CSV = Dir_CSV
        self.Path_XLSXTemplate = Path_GRTemplate
        self.SheetNames = MAP_SheetName
        self.WB = None
        self.EncodingFormat = EncodingFormat
        self.logger = logger
        # 初始化数据变量
        self.Dict_SheetDF = self.LoadCSVData()
        self.DF_Result = pd.DataFrame({"No.": [], self.ID_0: [], self.ID_1: [], "Platform": None, "SetNo.": [], "Mark": None})
        self.num_Set = num_Set
        # 创建文件输出路径
        self.Dir_Save = rf"{Dir_CSV}\Golden_Selection"
        if not os.path.exists(self.Dir_Save):
            os.makedirs(self.Dir_Save)
    
    def _delete_rows(self, keep_rows=20):
        """
        删除指定sheet中指定行及其之后的所有行内容
        """
        WorkBook = self.WB
        MaxRow = 99999

        # 处理Total Golden
        WorkBook["Total Golden"].delete_rows(keep_rows + 1, MaxRow - keep_rows)
        WorkBook["Total Golden"].sheet_properties.tabColor = '00ffff'

        # 若Sheet无数据则删除，否则清空大部分单元格内容
        for sheet_name, value in self.SheetNames.items():
            sheet = WorkBook[sheet_name]
            if value == "":
                # sheet无数据则删除
                WorkBook.remove(sheet)
                self.logger.info(f"Delete sheet <{sheet_name}>")
            elif keep_rows < MaxRow:
                    # 删除keep_rows之后的所有行
                    sheet.delete_rows(keep_rows + 1, MaxRow - keep_rows)
                    sheet.sheet_properties.tabColor = '00ffff'

        # 当Qualcomm LSC数据为空时删除相关Sheet
        keys_to_check = ["QC_LSC_R", "QC_LSC_Gr", "QC_LSC_Gb", "QC_LSC_B"]
        sheets_to_delete = ["QC_Shading data diff", "QC_Shading data_total", "QC_Y", "QC_RG", "QC_BG", "QC_G=(Gr+Gb)×0.5"]
        if any(self.SheetNames[key] == "" for key in keys_to_check):
            # 删除4通道数据sheet
            for Sheet2Del in keys_to_check:
                if self.SheetNames[Sheet2Del] != "":
                    WorkBook.remove(WorkBook[Sheet2Del])
                    self.logger.info(f"Delete sheet <{Sheet2Del}>")
            # 删除中间计算sheet
            for Sheet2Del in sheets_to_delete:
                WorkBook.remove(WorkBook[Sheet2Del])
                self.logger.info(f"Delete sheet <{Sheet2Del}>")
        elif keep_rows < MaxRow:
            for Sheet2Del in sheets_to_delete:
                WorkBook[Sheet2Del].delete_rows(keep_rows + 1, MaxRow - keep_rows)
                WorkBook[Sheet2Del].sheet_properties.tabColor = 'ffff00'
        # 当MTK LSC数据为空时删除相关Sheet
        sheets_to_delete = ["MTK_LSC_Tmp", "MTK_LSC_Golden", "MTK_LSC_Corner"]
        if self.SheetNames["MTK_LSC_Raw_data"] == "":
            for Sheet2Del in sheets_to_delete:
                WorkBook.remove(WorkBook[Sheet2Del])
                self.logger.info(f"Delete sheet <{Sheet2Del}>")
        elif keep_rows < MaxRow:
            for Sheet2Del in sheets_to_delete:
                WorkBook[Sheet2Del].delete_rows(keep_rows + 1, MaxRow - keep_rows)
                WorkBook[Sheet2Del].sheet_properties.tabColor = 'ffff00'

        self.logger.info("Delete done.")
        return True

    def _find_unique_csv_files(self) -> Dict[str, str]:
        """
        根据字典中的非空值查找唯一的CSV文件
        """
        target_dir = Path(self.Dir_CSV)
        
        # 获取所有CSV文件
        csv_files = [f.name for f in target_dir.glob("*.csv") if f.is_file()]
        
        result = {}
        
        for key, value in self.SheetNames.items():
            if not value:
                continue
                
            search_term = str(value).strip()
            matches = [f for f in csv_files if search_term in f]
            
            if not matches:
                raise FileNotFoundError(f"未找到包含 '{search_term}' 的文件")
            if len(matches) > 1:
                raise ValueError(f"找到多个包含 '{search_term}' 的文件: {matches}")
                
            result[key] = matches[0]
        
        return result
    
    def LoadCSVData(self) -> Dict[str, pd.DataFrame]:
        """
        读取CSV文件数据
        """
        # 1. 首先查找CSV文件
        csv_files = self._find_unique_csv_files()
        
        # 2. 读取并处理每个CSV文件
        df_dict = {}
        for key, filename in csv_files.items():
            file_path = os.path.join(self.Dir_CSV, filename)
            
            try:
                # 读取CSV文件->删除规格行->存放字典中
                raw_df = pd.read_csv(file_path, sep=',', encoding=self.EncodingFormat)
                raw_df.drop(index=[0, 1, 2], inplace=True) if raw_df.iloc[0:3, 0:2].isna().all().all() else raw_df
                raw_df.reset_index(drop=True, inplace=True)
                df_dict[key] = raw_df
                self.logger.info(f"* Loaded: {key} (Size: {len(raw_df)}) <- '{filename}'")
            except Exception as e:
                raise RuntimeError(f"处理文件 '{filename}' 时出错: {str(e)}")
        
        return df_dict

    def _Calc_WB_QC(self):
        """
        读取Qualcomm MTK数据到二维numpy数组中计算，最终返回Dist结果。
        """
        # 处理表头(原始数据 or Distance)
        List_DistHeader = ["RG", "BG", "AWB_Dist"]

        str_SheetHeader = "QC_WB_Golden"
        List_DataHeader = ["OTP_RG", "OTP_BG"]

        # 读取原始数据到numpy数组进行计算
        np_OTP = self.Dict_SheetDF[str_SheetHeader].loc[:, List_DataHeader].values
        np_Gain = (np_OTP-0.5)/1024 # RG, BG
        np_Gain_Diff = np.mean(np_Gain, axis=0, keepdims=True) - np_Gain # 中心化: RG-meanRG, BG-meanBG
        np_Dist = np.c_[np_Gain, np.linalg.norm(np_Gain_Diff, axis=1, keepdims=True)] # 计算样本到数据中心点的欧氏距离：Dist.
        
        # 创建df变量存储Dist计算结果并返回
        df_Calc = self.Dict_SheetDF[str_SheetHeader][[self.ID_0, self.ID_1]]
        df_Calc.loc[:, List_DistHeader] = np_Dist
        
        return df_Calc, List_DistHeader

    def _Calc_WB_MTK(self):
        """
        读取WB MTK数据到二维numpy数组中计算，最终返回Dist结果。
        """
        # 处理表头(原始数据 or Distance)
        List_DistHeader = ["5100K_R/G", "5100K_B/G", "5100K_Dist"]

        str_SheetHeader = "MTK_WB_Golden"
        List_DataHeader = ["OTP_R", "OTP_Gr", "OTP_Gb", "OTP_B"]

        # 读取原始数据到numpy数组进行计算
        np_OTP = self.Dict_SheetDF[str_SheetHeader].loc[:, List_DataHeader].values
        np_Gain = np.c_[np_OTP[:, [0]] / np.mean(np_OTP[:, 1:3], axis=1, keepdims=True), 
                        np_OTP[:, [3]] / np.mean(np_OTP[:, 1:3], axis=1, keepdims=True)] # RG, BG
        np_Gain_Diff = 1 - np_Gain / np.mean(np_Gain, axis=0, keepdims=True) # 中心化: 1-RG/meanRG, 1-BG/meanBG
        np_Dist = np.c_[np_Gain, np.linalg.norm(np_Gain_Diff, axis=1, keepdims=True)] # 计算样本到数据中心点的欧氏距离：Dist.
        
        # 创建df变量存储Dist计算结果并返回
        df_Calc = self.Dict_SheetDF[str_SheetHeader][[self.ID_0, self.ID_1]]
        df_Calc.loc[:, List_DistHeader] = np_Dist
        
        return df_Calc, List_DistHeader

    def _Calc_LSC_QC(self):
        """
        读取Qualcomm LSC数据到二维numpy数组中计算，最终返回Dist结果。
        """
        # 参数设置
        coef = [0.299, 0.587, 0.114]
        ROI_25Blocks = [1, 5, 9, 13, 17, 52, 56, 60, 64, 68, 103, 107, 111, 115, 119, 154, 158, 162, 166, 170, 205, 209, 213, 217, 221]
        idx_5 = [0, 4, 12, 20, 24]
        
        # 处理表头(原始数据 or Distance)
        List_Block_R = [f"BlockR[{i}]" for i in ROI_25Blocks]
        List_Block_Gr = [f"BlockGr[{i}]" for i in ROI_25Blocks]
        List_Block_Gb = [f"BlockGb[{i}]" for i in ROI_25Blocks]
        List_Block_B = [f"BlockB[{i}]" for i in ROI_25Blocks]

        # 读取原始数据到numpy数组进行计算
        np_R = self.Dict_SheetDF["QC_LSC_R"].loc[:, List_Block_R].values
        np_Gr = self.Dict_SheetDF["QC_LSC_Gr"].loc[:, List_Block_Gr].values
        np_Gb = self.Dict_SheetDF["QC_LSC_Gb"].loc[:, List_Block_Gb].values
        np_B = self.Dict_SheetDF["QC_LSC_B"].loc[:, List_Block_B].values

        # 计算Y Shading Dist.
        np_G = (np_Gr+np_Gb)/2
        np_Y = coef[0]*np_R[:, idx_5] + coef[1]*np_G[:, idx_5] + coef[2]*np_B[:, idx_5]
        np_Y_Dist = np_Y[:, [0, 1, 3, 4]] / np_Y[:, [2]]
        np_Y_Dist = np_Y_Dist - np.mean(np_Y_Dist, axis=0)
        np_Y_Dist = np.c_[np_Y_Dist, np.linalg.norm(np_Y_Dist, axis=1, keepdims=True)]
        # 计算Color Shading Dist.
        np_RG_Dist = np_R/np_G
        np_RG_Dist = np_RG_Dist - np.mean(np_RG_Dist, axis=0)
        np_RG_Dist = np.c_[np_RG_Dist, np.linalg.norm(np_RG_Dist, axis=1, keepdims=True)]
        np_BG_Dist = np_B/np_G
        np_BG_Dist = np_BG_Dist - np.mean(np_BG_Dist, axis=0)
        np_BG_Dist = np.c_[np_BG_Dist, np.linalg.norm(np_BG_Dist, axis=1, keepdims=True)]
        # 计算Total Shading Dist.
        np_Total_Dist = np.linalg.norm(np.c_[np_Y_Dist[:, [4]], np_RG_Dist[:, [24]], np_BG_Dist[:, [24]]], axis=1, keepdims=True)

        # 创建df变量存储Dist计算结果并返回
        df_Calc = self.Dict_SheetDF["QC_LSC_R"][[self.ID_0, self.ID_1]].copy()
        df_Calc.loc[:, "Total_Dis"] = np_Total_Dist

        # 导出csv文件验证功能
        sw_Check = True
        if sw_Check:
            List_ROI_Y4 = [f"Y{i+1}/Y13" for i in [0, 4, 12, 20, 24]]
            List_ROI_RG25 = [f"Block_RG_{i}" for i in ROI_25Blocks]
            List_ROI_BG25 = [f"Block_BG_{i}" for i in ROI_25Blocks]
            df_Tmp = self.Dict_SheetDF["QC_LSC_R"][[self.ID_0, self.ID_1]]
            df_Tmp.loc[:, [*List_ROI_Y4, *List_ROI_RG25, *List_ROI_BG25]] = np.c_[np_Y_Dist[:, 0:5], np_RG_Dist[:, 0:25], np_BG_Dist[:, 0:25]]
            Path_toSave = os.path.join(self.Dir_Save, "Check_LSC_Dist_QC.csv")
            df_Tmp.to_csv(Path_toSave, index=False, encoding=self.EncodingFormat)

        return df_Calc, "Total_Dis"

    def _Calc_SFR(self):
        """
        读取SFR数据到二维numpy数组中计算，最终返回Dist结果。
        """
        # 处理表头(原始数据 or Distance)
        List_DistHeader = ["SFR_DIS", "0.8F Corner Vari_MAX", "0F_Min", "0.3F_Min", "0.5F_Min", "0.8F_Min"]

        List_Field = ["F0.3", "F0.5", "F0.7"] if "F0.7_RB36_H" in self.Dict_SheetDF["SFR"].columns else [["F0.3", "F0.5", "F0.8"]]
        List_Angle = ["RB36", "LB144", "LT216", "RT324"]
        List_HV = ["H", "V"]
        List_DataHeader = ["F0.0_Center0_H", "F0.0_Center0_V"]
        List_DataHeader.extend([f"{a}_{b}_{c}" for a, b, c in itertools.product(List_Field, List_Angle, List_HV)])

        # 读取原始数据到numpy数组进行计算
        np_SFR = self.Dict_SheetDF["SFR"].loc[:, List_DataHeader].values
        np_SFR_Diff = np.sqrt(np.square(np_SFR - np.mean(np_SFR, axis=0, keepdims=True)))
        np_Delta_Dist = np.c_[np.mean(np_SFR_Diff[:, :2], axis=1, keepdims=True), 
                              np.mean(np_SFR_Diff[:, 18:26], axis=1, keepdims=True)]
        np_Delta_Dist = np.c_[np_Delta_Dist, 3*np_Delta_Dist[:, [0]]+2*np_Delta_Dist[:, [1]]]

        np_Corner_Vari = np.c_[1 - np.min(np_SFR[:, [18, 20, 22, 24]], axis=1)/np.max(np_SFR[:, [18, 20, 22, 24]], axis=1),
                               1 - np.min(np_SFR[:, [19, 21, 23, 25]], axis=1)/np.max(np_SFR[:, [19, 21, 23, 25]], axis=1),]
        np_Corner_Vari = np.c_[np_Corner_Vari, np.max(np_Corner_Vari[:, :2], axis=1)]
        
        # 处理挑选SFR Golden所需的Dist数据
        np_SFR_Dist = np.c_[np_Delta_Dist[:, [2]], np_Corner_Vari[:, [2]]]
        n_select = int(np.ceil(len(np_SFR_Dist) * 0.9)) # 前90%的数据量
        top_indices = np.argsort(-np_SFR_Dist[:, 0])[:n_select] # 第1列从大到小前90%的索引
        np_SFR_Dist[top_indices, 1] += 5 # 第2列对应索引的元素自加
        
        # 计算SFR Limit挑选所需数据
        np_Min4 = np.c_[np.min(np_SFR[:, :2], axis=1, keepdims=True), 
                        np.min(np_SFR[:, 2:10], axis=1, keepdims=True), 
                        np.min(np_SFR[:, 10:18], axis=1, keepdims=True), 
                        np.min(np_SFR[:, 18:26], axis=1, keepdims=True), ]
        
        # 创建df变量存储Dist计算结果并返回
        df_Calc = self.Dict_SheetDF["SFR"][[self.ID_0, self.ID_1]]
        df_Calc.loc[:, List_DistHeader] = np.c_[np_SFR_Dist, np_Min4]
        
        # 验证计算过程
        sw_Check = True
        if sw_Check:
            df_Tmp = self.Dict_SheetDF["SFR"][[self.ID_0, self.ID_1]]
            df_Tmp.loc[:, ["SFR_DIS", "0.8F Corner Vari_MAX"]] = np_SFR_Dist
            Path_toSave = os.path.join(self.Dir_Save, "Check_SFR.csv")
            df_Tmp.to_csv(Path_toSave, index=False, encoding=self.EncodingFormat)
            print(np_SFR[:, :2].shape)
            print(np_SFR[:, 2:10].shape)
            print(np_SFR[:, 10:18].shape)
            print(np_SFR[:, 18:26].shape)

        return df_Calc, List_DistHeader

    def _Calc_OB(self):
        """
        读取OB数据到二维numpy数组中计算，最终返回Dist结果。
        """
        # 处理表头(原始数据 or Distance)
        List_DistHeader = ["OB_Dis"]

        str_SheetHeader = "Black Level"
        List_DataHeader = ["ob_R", "ob_Gr", "ob_Gb", "ob_B"]

        # 读取原始数据到numpy数组进行计算
        np_OB = self.Dict_SheetDF[str_SheetHeader].loc[:, List_DataHeader].values
        np_OB_Delta = np.sqrt(np.square(np_OB - np.mean(np_OB, axis=0, keepdims=True)))
        np_Dist = np.sum(np_OB_Delta, axis=1, keepdims=True)

        # 创建df变量存储Dist计算结果并返回
        df_Calc = self.Dict_SheetDF[str_SheetHeader][[self.ID_0, self.ID_1]]
        df_Calc.loc[:, List_DistHeader] = np_Dist
        
        return df_Calc, List_DistHeader

    def _Calc_AEC(self):
        """
        读取AEC数据到二维numpy数组中计算，最终返回Dist结果。
        """
        # 处理表头(原始数据 or Distance)
        List_DistHeader = ["AEC_Dist"]

        str_SheetHeader = "AEC"
        List_DataHeader = ["Exposure"]

        # 读取原始数据到numpy数组进行计算
        np_AEC = self.Dict_SheetDF[str_SheetHeader].loc[:, List_DataHeader].values
        np_AEC *= 1000
        np_Dist = np.sqrt(np.square(np_AEC - np.mean(np_AEC, axis=0, keepdims=True)))

        # 创建df变量存储Dist计算结果并返回
        df_Calc = self.Dict_SheetDF[str_SheetHeader][[self.ID_0, self.ID_1]]
        df_Calc.loc[:, List_DistHeader] = np_Dist
        
        return df_Calc, List_DistHeader

    def _Calc_LSC_MTK(self):
        """
        读取MTK LSC数据到二维numpy数组中计算，最终返回Dist结果。
        """
        # 处理表头(原始数据 or Distance)
        List_DistHeader = ["Golden", "RG_Max", "RG_Min", "BG_Max", "BG_Min"]

        str_SheetHeader = "MTK_LSC_Raw_data"
        List_DataHeader = [f"{a}_{b}" for a, b in itertools.product(["RG", "BG"], list(range(1, 14)))]

        # 读取原始数据到numpy数组进行计算
        np_LSC_MTK = self.Dict_SheetDF[str_SheetHeader].loc[:, List_DataHeader].values
        np_LSC_MTK_Golden = np.abs(np_LSC_MTK - np.mean(np_LSC_MTK, axis=0, keepdims=True))
        np_Dist = np.c_[np.sum(np_LSC_MTK_Golden, axis=1, keepdims=True),
                        np.max(np_LSC_MTK[:, 0:13], axis=1, keepdims=True),
                        np.min(np_LSC_MTK[:, 0:13], axis=1, keepdims=True),
                        np.max(np_LSC_MTK[:, 13:26], axis=1, keepdims=True),
                        np.min(np_LSC_MTK[:, 13:26], axis=1, keepdims=True)]

        # 创建df变量存储Dist计算结果并返回
        df_Calc = self.Dict_SheetDF[str_SheetHeader][[self.ID_0, self.ID_1]]
        df_Calc.loc[:, List_DistHeader] = np_Dist

        # 验证计算过程
        sw_Check = True
        if sw_Check:
            df_Tmp = self.Dict_SheetDF[str_SheetHeader][[self.ID_0, self.ID_1]]
            df_Tmp.loc[:, List_DataHeader] = np_LSC_MTK
            Path_toSave = os.path.join(self.Dir_Save, "Check_LSC_MTK.csv")
            df_Tmp.to_csv(Path_toSave, index=False, encoding=self.EncodingFormat)

        return df_Calc, List_DistHeader

    def _SelectByData(self, df_Result, df_Tmp, id_column, data_column, 
                      SortMin2Max=True, num_samples=14, Platform='QC', Mark='WB_GS'):
        """
        根据测试数据、排序方式、挑选数量、挑选套数进行Sample挑选并返回各类标识。
        """
        # 确保df_Result有需要的列
        required_columns = [id_column, 'Platform', 'SetNo.', 'Mark']
        for col in required_columns:
            if col not in df_Result.columns:
                raise ValueError(f"df_Result必须包含'{col}'列")
        
        # 确保df_Tmp有ID列
        if id_column not in df_Tmp.columns:
            raise ValueError(f"df_Tmp必须包含'{id_column}'列")
        
        # 确保df_Tmp数据量满足挑选需求
        if self.num_Set * num_samples > len(df_Tmp):
            self.logger.info(f"样品数量少于<{Mark}>挑选需求!!")
            raise ValueError(f"样品数量少于<{Mark}>挑选需求!!")
        
        # 创建ID到索引的映射
        id_to_index = {id_val: idx for idx, id_val in enumerate(df_Result[id_column])}
        
        # 基于df数据排序(相同数据则按ID升序排列)
        tmp_sorted = df_Tmp.sort_values(by=[data_column, id_column], axis=0, ascending=[SortMin2Max, True])
        
        # 遍历并标注
        selected_count = 0
        
        for _, row in tmp_sorted.iterrows():
            sample_id = row[id_column]
            
            if sample_id in id_to_index:
                result_idx = id_to_index[sample_id]
                
                # 检查Mark是否为空
                current_mark = df_Result.at[result_idx, 'Mark']
                if pd.isna(current_mark) or str(current_mark).strip() == '':
                    # 标注这个样本
                    SetNo = selected_count//num_samples+1
                    df_Result.at[result_idx, 'Platform'] = Platform
                    df_Result.at[result_idx, 'SetNo.'] = SetNo
                    df_Result.at[result_idx, 'Mark'] = f"{Platform}{SetNo}_{Mark}"
                    selected_count += 1

                    if selected_count >= num_samples*self.num_Set:
                        break
        
        return df_Result

    def _Select_WB_QC(self, df_Result, df_Calc):
        # 参数设置信息
        Platform_QC = "QC"

        # WB Sample挑选任务信息
        List_Headers = ["AWB_Dist", "AWB_Dist", "RG", "RG", "BG", "BG"]
        List_Orders =  [True, False, False, True, False, True]
        List_NumSelect = [14, 5, 1, 1, 1, 1]
        List_Marks = ["WB_GS", "WB_Limit", "WB_RG_Max", "WB_RG_Min", "WB_BG_Max", "WB_BG_Min"]
        
        # Call Function >> 挑选Samples
        for i, (str_col, order, num_select, mark) in enumerate(zip(List_Headers, List_Orders, List_NumSelect, List_Marks)):
            df_Result = self._SelectByData(df_Result=df_Result, df_Tmp=df_Calc[[self.ID_0, str_col]], 
                                           SortMin2Max=order, 
                                           id_column=self.ID_0, data_column=str_col, 
                                           Platform=Platform_QC, num_samples=num_select, Mark=mark)
        
        self.logger.info("> WB Qulacomm golden and limit sample selected.")

        return df_Result

    def _Select_WB_MTK(self, df_Result, df_Calc):
        # 参数设置信息
        Platform_MTK = "MTK"

        # WB Sample挑选任务信息
        List_Headers = ["5100K_Dist", "5100K_Dist", "5100K_R/G", "5100K_R/G", "5100K_B/G", "5100K_B/G"]
        List_Orders =  [True, False, False, True, False, True]
        List_NumSelect = [12, 3, 1, 1, 1, 1]
        List_Marks = ["WB_GS", "WB_Limit", "WB_RG_Max", "WB_RG_Min", "WB_BG_Max", "WB_BG_Min"]

        # Call Function >> 挑选Samples
        for i, (str_col, order, num_select, mark) in enumerate(zip(List_Headers, List_Orders, List_NumSelect, List_Marks)):
            df_Result = self._SelectByData(df_Result=df_Result, df_Tmp=df_Calc[[self.ID_0, str_col]], 
                                           SortMin2Max=order, 
                                           id_column=self.ID_0, data_column=str_col, 
                                           Platform=Platform_MTK, num_samples=num_select, Mark=mark)
        
        self.logger.info("> WB MTK golden and limit sample selected.")

        return df_Result

    def _Select_LSC_QC(self, df_Result, df_Calc):
        # 参数设置信息
        Platform_QC = "QC"

        # LSC Sample挑选任务信息
        List_Headers = ["Total_Dis", "Total_Dis"]
        List_Orders =  [True, False]
        List_NumSelect = [6, 3]
        List_Marks = ["Shading_GS", "Shading_Limit"]

        # Call Function >> 挑选Samples
        for i, (str_col, order, num_select, mark) in enumerate(zip(List_Headers, List_Orders, List_NumSelect, List_Marks)):
            df_Result = self._SelectByData(df_Result=df_Result, df_Tmp=df_Calc[[self.ID_0, str_col]], 
                                           SortMin2Max=order, 
                                           id_column=self.ID_0, data_column=str_col, 
                                           Platform=Platform_QC, num_samples=num_select, Mark=mark)
        
        self.logger.info("> Shading golden and limit sample selected.(Qualcomm)")

        return df_Result

    def _Select_LSC_MTK(self, df_Result, df_Calc):
        # 参数设置信息
        Platform_MTK = "MTK"

        # LSC Sample挑选任务信息
        List_Headers = ["Golden", "RG_Max", "RG_Min", "BG_Max", "BG_Min"]
        List_Orders =  [True, False, True, False, True]
        List_NumSelect = [7, 3, 2, 3, 2]
        List_Marks = ["Shading_GS", "Shading_RG_Max", "Shading_RG_Min", "Shading_BG_Max", "Shading_BG_Min"]

        # Call Function >> 挑选Samples
        for i, (str_col, order, num_select, mark) in enumerate(zip(List_Headers, List_Orders, List_NumSelect, List_Marks)):
            df_Result = self._SelectByData(df_Result=df_Result, df_Tmp=df_Calc[[self.ID_0, str_col]], 
                                           SortMin2Max=order, 
                                           id_column=self.ID_0, data_column=str_col, 
                                           Platform=Platform_MTK, num_samples=num_select, Mark=mark)
        
        self.logger.info("> Shading golden and limit sample selected.(MTK)")

        return df_Result

    def _Select_SFR(self, df_Result, df_Calc, Platform="QC"):
        # 参数设置信息

        # SFR Sample挑选任务信息
        List_Headers = ["0.8F Corner Vari_MAX", "0F_Min", "0.3F_Min", "0.5F_Min", "0.8F_Min"]
        List_Orders =  [True, True, True, True, True]
        List_NumSelect = [4, 1, 1, 1, 1]
        List_Marks = ["SFR_GS", "SFR_0.0F_Min", "SFR_0.3F_Min", "SFR_0.5F_Min", "SFR_0.8F_Min"]

        # Call Function >> 挑选Samples
        for i, (str_col, order, num_select, mark) in enumerate(zip(List_Headers, List_Orders, List_NumSelect, List_Marks)):
            df_Result = self._SelectByData(df_Result=df_Result, df_Tmp=df_Calc[[self.ID_0, str_col]], 
                                           SortMin2Max=order, 
                                           id_column=self.ID_0, data_column=str_col, 
                                           Platform=Platform, num_samples=num_select, Mark=mark)
        self.logger.info("> SFR golden and limit sample selected.(Qualcomm)")

        return df_Result

    def _Select_OB(self, df_Result, df_Calc, Platform="QC"):

        # OB Sample挑选任务信息
        List_Headers = ["OB_Dis"]
        List_Orders =  [True]
        List_NumSelect = [3]
        List_Marks = ["OB_GS"]

        # Call Function >> 挑选Samples
        for i, (str_col, order, num_select, mark) in enumerate(zip(List_Headers, List_Orders, List_NumSelect, List_Marks)):
            df_Result = self._SelectByData(df_Result=df_Result, df_Tmp=df_Calc[[self.ID_0, str_col]], 
                                           SortMin2Max=order, 
                                           id_column=self.ID_0, data_column=str_col, 
                                           Platform=Platform, num_samples=num_select, Mark=mark)
        self.logger.info(f"> OB golden selected. ({Platform})")

        return df_Result

    def _Select_AE(self, df_Result, df_Calc, Platform="QC"):

        # AEC Sample挑选任务信息
        List_Headers = ["AEC_Dist"]
        List_Orders =  [True]
        List_NumSelect = [2]
        List_Marks = ["AE_GS"]

        # Call Function >> 挑选Samples
        for i, (str_col, order, num_select, mark) in enumerate(zip(List_Headers, List_Orders, List_NumSelect, List_Marks)):
            df_Result = self._SelectByData(df_Result=df_Result, df_Tmp=df_Calc[[self.ID_0, str_col]], 
                                           SortMin2Max=order, 
                                           id_column=self.ID_0, data_column=str_col, 
                                           Platform=Platform, num_samples=num_select, Mark=mark)
        self.logger.info(f"> AE golden selected. ({Platform})")

        return df_Result
    
    def _Select_Total(self, df_Result, df_Dist, List_Header=[], List_Percentiles=[0.1, 0.35, 0.5, 0.6], Platform="QC"):

        # 参数设置
        num_QC, num_MTK = [6, 4]
        str_Dist = "No."

        # 基于4个测试项数据Dist筛选Samples
        Dict_Percentiles = dict(zip(List_Header, List_Percentiles))

        # 1. 计算每列的PERCENTILE.EXC（排除0%和100%）
        thresholds = {}
        for col, q in Dict_Percentiles.items():
            if q <= 0 or q >= 1:
                raise ValueError(f"百分位数必须在0和1之间（不含），当前{col}列的{q}无效")
            
            # 模拟Excel的PERCENTILE.EXC
            sorted_vals = df_Dist[col].sort_values().values
            n = len(sorted_vals)
            position = (n + 1) * q
            
            if position.is_integer():
                idx = int(position) - 1
                thresholds[col] = sorted_vals[idx]
            else:
                k = int(np.floor(position)) - 1
                d = position - np.floor(position)
                thresholds[col] = sorted_vals[k] + d * (sorted_vals[k+1] - sorted_vals[k])
        
        self.logger.info("各列筛选阈值:")
        for col, threshold in thresholds.items():
            self.logger.info(f"  {col}: {threshold:.4f} (PERCENTILE.EXC {Dict_Percentiles[col]*100}%)")
        
        # 2. 创建筛选条件（所有条件必须同时满足）
        condition = pd.Series([True] * len(df_Dist), index=df_Dist.index)
        for col, threshold in thresholds.items():
            condition = condition & (df_Dist[col] < threshold)

        # 3. 筛选数据
        df_Dist[f'Result_{Platform}'] = np.where(condition, 'OK', 'NG')
        df_Dist = pd.concat([df_Dist, df_Result[str_Dist]])

        # 挑选Total Golden Sample
        if Platform == "QC":
            df_Result = self._SelectByData(df_Result=df_Result, df_Tmp=df_Dist.loc[condition, [self.ID_0, str_Dist]], id_column=self.ID_0, data_column=str_Dist, 
                                        SortMin2Max=True, num_samples=num_QC, 
                                        Platform=Platform, Mark="Total_GS")
        elif Platform == "MTK":
            df_Result = self._SelectByData(df_Result=df_Result, df_Tmp=df_Dist.loc[condition, [self.ID_0, str_Dist]], id_column=self.ID_0, data_column=str_Dist, 
                                        SortMin2Max=True, num_samples=num_MTK, 
                                        Platform=Platform, Mark="Total_GS")

        return df_Result

    def SelectSamples(self, TimeStamp="xxxx_xxxx_xxxxxx"):
        Map_SheetData = self.SheetNames
        # 挑选需求参数
        Platform_QC = "QC"
        Platform_MTK = "MTK"
        NumSet = 2
        Path_toSave = os.path.join(self.Dir_Save, f"0_Selection_Result_{TimeStamp}")

        # 创建结果df
        Dict_SheetDF = self.Dict_SheetDF
        self.DF_Result[[self.ID_0, self.ID_1]] = next(iter(Dict_SheetDF.values()))[[self.ID_0, self.ID_1]]
        self.DF_Result.iloc[:, 0] = range(1, len(self.DF_Result) + 1)
        df_Result = self.DF_Result
        
        # 获取各类型测试数据的Dist数据
        if Map_SheetData["SFR"] != "":
            df_Dist_SFR, [str_SFRDis, str_Dist_SFR, str_0FMin, str_03FMin, str_05FMin, str_08FMin] = self._Calc_SFR()
        if Map_SheetData["Black Level"] != "":
            df_Dist_OB, [str_Dist_OB] = self._Calc_OB()
        if Map_SheetData["AEC"] != "":
            df_Dist_AE, [str_AEC_Dist] = self._Calc_AEC()

        if Map_SheetData["QC_WB_Golden"] != "":
            df_Dist_WB_QC, [str_RG_QC, str_BG_QC, str_Dist_WB_QC] = self._Calc_WB_QC()
        keys_to_check = ["QC_LSC_R", "QC_LSC_Gr", "QC_LSC_Gb", "QC_LSC_B"]
        if all(Map_SheetData[key] != "" for key in keys_to_check):
            df_Dist_LSC_QC, str_Dist_LSC_QC = self._Calc_LSC_QC()
        
        if Map_SheetData["MTK_WB_Golden"] != "":
            df_Dist_WB_MTK, [str_RG_MTK, str_BG_MTK, str_Dist_WB_MTK] = self._Calc_WB_MTK()
        if Map_SheetData["MTK_LSC_Raw_data"] != "":
            df_Dist_LSC_MTK, [str_Dist_LSC_MTK, str_RGMax, str_RGMin, str_BGMax, str_BGMin] = self._Calc_LSC_MTK()

        # 按顺序进行Sample挑选
        #  挑选Total Samples(Qualcomm)
        # keys_to_check = ["QC_WB_Golden", "QC_LSC_R", "QC_LSC_Gr", "QC_LSC_Gb", "QC_LSC_B", "MTK_LSC_Raw_data", "SFR", "Black Level"]
        # if all(Map_SheetData[key] != "" for key in keys_to_check):
        #     df_Total_QC = pd.concat([
        #         df_Result[[self.ID_0, self.ID_1]], 
        #         df_Dist_WB_QC[[str_Dist_WB_QC]], 
        #         df_Dist_LSC_QC[[str_Dist_LSC_QC]], 
        #         df_Dist_OB[[str_Dist_OB]], 
        #         df_Dist_SFR[[str_SFRDis]]
        #         ], axis=1)
        #     df_Result = self._Select_Total(df_Result=df_Result, df_Dist=df_Total_QC, 
        #                                 List_Header=[str_Dist_WB_QC, str_Dist_LSC_QC, str_Dist_OB, str_SFRDis], 
        #                                 List_Percentiles=[0.1, 0.35, 0.5, 0.6], 
        #                                 Platform=Platform_QC)
        # 挑选Total Samples(MTK)
        keys_to_check = ["MTK_WB_Golden", "MTK_LSC_Raw_data", "SFR", "Black Level"]
        if all(Map_SheetData[key] != "" for key in keys_to_check):
            df_Total_MTK = pd.concat([
                df_Result[[self.ID_0, self.ID_1]], 
                df_Dist_WB_MTK[[str_Dist_WB_MTK]], 
                df_Dist_LSC_MTK[[str_Dist_LSC_MTK]], 
                df_Dist_OB[[str_Dist_OB]], 
                df_Dist_SFR[[str_SFRDis]]
                ], axis=1)
            df_Result = self._Select_Total(df_Result=df_Result, df_Dist=df_Total_MTK, 
                                        List_Header=[str_Dist_WB_MTK, str_Dist_LSC_MTK, str_Dist_OB, str_SFRDis], 
                                        List_Percentiles=[0.1, 0.35, 0.55, 0.6], 
                                        Platform=Platform_MTK)

        
        # # 挑选WB Samples(Qualcomm)
        # df_Result = self._Select_WB_QC(df_Result=df_Result, df_Calc=df_Dist_WB_QC)
        # 挑选WB Samples(MTK)
        if Map_SheetData["MTK_WB_Golden"] != "":
            df_Result = self._Select_WB_MTK(df_Result=df_Result, df_Calc=df_Dist_WB_MTK)
        
        # # 挑选LSC Samples(Qualcomm)
        # df_Result = self._Select_LSC_QC(df_Result=df_Result, df_Calc=df_Dist_LSC_QC)
        # 挑选LSC Samples(MTK)
        if Map_SheetData["MTK_LSC_Raw_data"] != "":
            df_Result = self._Select_LSC_MTK(df_Result=df_Result, df_Calc=df_Dist_LSC_MTK)
        
        # # 挑选SFR Samples(Qualcomm)
        # df_Result = self._Select_SFR(df_Result=df_Result, df_Calc=df_Dist_SFR, Platform=Platform_QC)
        # 挑选SFR Samples(MTK)
        if Map_SheetData["SFR"] != "":
            df_Result = self._Select_SFR(df_Result=df_Result, df_Calc=df_Dist_SFR, Platform=Platform_MTK)
        
        # # 挑选OB Samples(Qualcomm)
        # df_Result = self._Select_OB(df_Result=df_Result, df_Calc=df_Dist_OB, Platform=Platform_QC)
        # 挑选OB Samples(MTK)
        if Map_SheetData["Black Level"] != "":
            df_Result = self._Select_OB(df_Result=df_Result, df_Calc=df_Dist_OB, Platform=Platform_MTK)
        
        # # 挑选AE Samples(Qualcomm)
        # df_Result = self._Select_AE(df_Result=df_Result, df_Calc=df_Dist_AE, Platform=Platform_QC)
        # 挑选AE Samples(MTK)
        if Map_SheetData["AEC"] != "":
            df_Result = self._Select_AE(df_Result=df_Result, df_Calc=df_Dist_AE, Platform=Platform_MTK)

        # 保存筛选结果
        df_Result.to_csv(rf"{Path_toSave}.csv", index=False, encoding=self.EncodingFormat)
        # 创建一个 ExcelWriter 对象，指定输出文件和引擎
        # with pd.ExcelWriter(rf"{Path_toSave}.xlsx", engine='openpyxl') as writer:
        #     # 保存筛选结果
        #     df_Result.to_excel(writer, sheet_name="Summary", index=False)

    def Process_GoldenReport(self, PN_Client, PN_AAC, TimeStamp="xxxx_xxxx_xxxxxx"):
        """基于Golden报告模板写入数据..."""
        Map_Sheet = self.SheetNames
        ID_0 = self.ID_0
        ID_1 = self.ID_1
        data_size = len(self.DF_Result)

        # 打开XLSX文件
        self.WB = openpyxl.load_workbook(self.Path_XLSXTemplate)

        # 清空部分数据
        self.logger.info("Delete template data..")
        self._delete_rows(keep_rows=22)

        # 删除可变光圈Summary Sheet
        self.WB.remove(self.WB["Summary(QC-可变光圈)"])
        self.WB.remove(self.WB["Summary(MTK-可变光圈)"])
        
        # 写入Total Golden基数样品ID数据
        self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name="Total Golden", start_col='M', start_row=8, sw_border=True)
        self._Write2Sheet(df=self.DF_Result[["No.", ID_1, ID_0]], sheet_name="Total Golden", start_col='A', start_row=8, sw_border=True)
        # 复制公式
        self._CopyRowFormula(sheet_name="Total Golden", source_row=8, start_col="D", span_cols=9, span_rows=data_size, preserve_formatting=True)
        
        # 写入Qualcomm WB数据
        sheet_name = "QC_WB_Golden"
        if Map_Sheet[sheet_name] != "":
            self.logger.info(f"Writing data to sheet '{sheet_name}'..")
            df_Temp = self.Dict_SheetDF[sheet_name][[ID_1, ID_0, "OTP_RG", "OTP_BG"]]
            df_Temp.insert(0, 'No.', range(1, data_size + 1))
            self._Write2Sheet(df=df_Temp, sheet_name=sheet_name, start_col='A', start_row=8, sw_border=True)
            self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name=sheet_name, start_col='I', start_row=8, sw_border=True)
            # 写入公式
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=AVERAGE", start_col="D", fma_row=2, target_row=8, len_col=4, data_rows=data_size)
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=MAX", start_col="D", fma_row=3, target_row=8, len_col=4, data_rows=data_size)
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=MIN", start_col="D", fma_row=4, target_row=8, len_col=4, data_rows=data_size)
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=MEDIAN", start_col="D", fma_row=5, target_row=8, len_col=4, data_rows=data_size)
            # 复制公式
            self._CopyRowFormula(sheet_name=sheet_name, source_row=8, start_col="F", span_cols=3, span_rows=data_size, preserve_formatting=True)
        
        # 写入MTK WB数据
        sheet_name = "MTK_WB_Golden"
        if Map_Sheet[sheet_name] != "":
            self.logger.info(f"Writing data to sheet '{sheet_name}'..")
            df_Temp = self.Dict_SheetDF[sheet_name][[ID_1, ID_0, "OTP_R", "OTP_Gr", "OTP_Gb", "OTP_B"]]
            df_Temp.insert(0, 'No.', range(1, data_size + 1))
            self._Write2Sheet(df=df_Temp, sheet_name=sheet_name, start_col='A', start_row=8, sw_border=True)
            self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name=sheet_name, start_col='K', start_row=8, sw_border=True)
            # 写入公式
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=AVERAGE", start_col="D", fma_row=2, target_row=8, len_col=6, data_rows=data_size)
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=MAX", start_col="D", fma_row=3, target_row=8, len_col=6, data_rows=data_size)
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=MIN", start_col="D", fma_row=4, target_row=8, len_col=6, data_rows=data_size)
            # 复制公式
            self._CopyRowFormula(sheet_name=sheet_name, source_row=8, start_col="H", span_cols=3, span_rows=data_size, preserve_formatting=True)

        # 写入Qualcomm LSC数据
        List_QCLSC_Channel = ["QC_LSC_R", "QC_LSC_Gr", "QC_LSC_Gb", "QC_LSC_B"]
        if all(Map_Sheet[key] != "" for key in List_QCLSC_Channel):
            List_QCLSC_Header = [
                [ID_1, ID_0] + [f"BlockR[{i+1}]" for i in range(221)],
                [ID_1, ID_0] + [f"BlockGr[{i+1}]" for i in range(221)],
                [ID_1, ID_0] + [f"BlockGb[{i+1}]" for i in range(221)],
                [ID_1, ID_0] + [f"BlockB[{i+1}]" for i in range(221)]
            ]
            # 写入挑选结果
            self._Write2Sheet(df=self.DF_Result[["No.", ID_1, ID_0]], sheet_name="QC_G=(Gr+Gb)×0.5", start_col='B', start_row=3, sw_border=False)
            self._Write2Sheet(df=self.DF_Result[["No.", ID_1, ID_0]], sheet_name="QC_RG", start_col='B', start_row=4, sw_border=False)
            self._Write2Sheet(df=self.DF_Result[["No.", ID_1, ID_0]], sheet_name="QC_BG", start_col='B', start_row=4, sw_border=False)
            self._Write2Sheet(df=self.DF_Result[["No.", ID_1, ID_0]], sheet_name="QC_Y", start_col='B', start_row=4, sw_border=False)
            self._Write2Sheet(df=self.DF_Result[["No.", ID_1, ID_0]], sheet_name="QC_Shading data_total", start_col='B', start_row=10, sw_border=False)
            self._Write2Sheet(df=self.DF_Result[["No.", ID_1, ID_0]], sheet_name="QC_Shading data diff", start_col='A', start_row=5, sw_border=True)
            self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name="QC_Shading data diff", start_col='BK', start_row=5, sw_border=True)
            # 复制公式
            self._CopyRowFormula(sheet_name="QC_G=(Gr+Gb)×0.5", source_row=3, start_col="E", span_cols=221, span_rows=data_size, preserve_formatting=True)
            self._CopyRowFormula(sheet_name="QC_RG", source_row=4, start_col="E", span_cols=221, span_rows=data_size, preserve_formatting=True)
            self._CopyRowFormula(sheet_name="QC_BG", source_row=4, start_col="E", span_cols=221, span_rows=data_size, preserve_formatting=True)
            self._CopyRowFormula(sheet_name="QC_Y", source_row=4, start_col="E", span_cols=25, span_rows=data_size, preserve_formatting=True)
            self._CopyRowFormula(sheet_name="QC_Shading data_total", source_row=10, start_col="E", span_cols=54, span_rows=data_size, preserve_formatting=True)
            self._CopyRowFormula(sheet_name="QC_Shading data diff", source_row=5, start_col="D", span_cols=58, span_rows=data_size, preserve_formatting=True)
            # 写入4通道数据
            for sheet_name, header in zip(List_QCLSC_Channel, List_QCLSC_Header):
                self.logger.info(f"Writing data to sheet '{sheet_name}'..")
                df_Temp = self.Dict_SheetDF[sheet_name][header]
                df_Temp.insert(0, 'No.', range(1, data_size + 1))
                self._Write2Sheet(df=df_Temp, sheet_name=sheet_name, start_col='B', start_row=3, sw_border=False)

        # 写入MTK LSC数据
        sheet_name = "MTK_LSC_Raw_data"
        if Map_Sheet[sheet_name] != "":
            self.logger.info(f"Writing data to sheet '{sheet_name}'..")
            df_Temp = self.Dict_SheetDF[sheet_name].drop(columns=[ID_1, "Test time"])
            df_Temp.insert(0, 'No.', range(1, data_size + 1))
            self._Write2Sheet(df=df_Temp, sheet_name=sheet_name, start_col='A', start_row=2, sw_border=False)
            self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name="MTK_LSC_Golden", start_col='AE', start_row=4, sw_border=True)
            self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name="MTK_LSC_Corner", start_col='Q', start_row=4, sw_border=True)
            self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name="MTK_LSC_Corner", start_col='AG', start_row=4, sw_border=True)
            # 复制公式
            self._CopyRowFormula(sheet_name="MTK_LSC_Tmp", source_row=4, start_col="A", span_cols=28, span_rows=data_size, preserve_formatting=True)
            self._CopyRowFormula(sheet_name="MTK_LSC_Golden", source_row=4, start_col="A", span_cols=30, span_rows=data_size, preserve_formatting=True)
            self._CopyRowFormula(sheet_name="MTK_LSC_Corner", source_row=4, start_col="A", span_cols=30, span_rows=data_size, preserve_formatting=True)
            self._CopyRowFormula(sheet_name="MTK_LSC_Corner", source_row=4, start_col="A", span_cols=32, span_rows=data_size, preserve_formatting=True)

        # 写入SFR数据
        sheet_name = "SFR"
        List_Field = ["F0.3", "F0.5", "F0.7"] if "F0.7_RB36_H" in self.Dict_SheetDF["SFR"].columns else [["F0.3", "F0.5", "F0.8"]]
        List_Angle = ["RB36", "LB144", "LT216", "RT324"]
        List_HV = ["H", "V"]
        List_DataHeader = [ID_1, ID_0, "F0.0_Center0_H", "F0.0_Center0_V"]
        List_DataHeader.extend([f"{a}_{b}_{c}" for a, b, c in itertools.product(List_Field, List_Angle, List_HV)])
        if Map_Sheet[sheet_name] != "":
            self.logger.info(f"Writing data to sheet '{sheet_name}'..")
            df_Temp = self.Dict_SheetDF[sheet_name][List_DataHeader]
            df_Temp.insert(0, 'No.', range(1, data_size + 1))
            self._Write2Sheet(df=df_Temp, sheet_name=sheet_name, start_col='A', start_row=5, sw_border=True)
            self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name=sheet_name, start_col='BP', start_row=5, sw_border=True)
            # 写入公式
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=AVERAGE", start_col="D", fma_row=2, target_row=5, len_col=26, data_rows=data_size)
            # 复制公式
            self._CopyRowFormula(sheet_name=sheet_name, source_row=5, start_col="AE", span_cols=36, span_rows=data_size, preserve_formatting=True)

        # 写入OB数据
        sheet_name = "Black Level"
        if Map_Sheet[sheet_name] != "":
            self.logger.info(f"Writing data to sheet '{sheet_name}'..")
            df_Temp = self.Dict_SheetDF[sheet_name][[ID_1, ID_0, "ob_R", "ob_Gr", "ob_Gb", "ob_B"]]
            df_Temp.insert(0, 'No.', range(1, data_size + 1))
            self._Write2Sheet(df=df_Temp, sheet_name=sheet_name, start_col='B', start_row=7, sw_border=True)
            self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name=sheet_name, start_col='N', start_row=7, sw_border=True)
            # 写入公式
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=AVERAGE", start_col="E", fma_row=2, target_row=7, len_col=4, data_rows=data_size)
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=MAX", start_col="E", fma_row=3, target_row=7, len_col=4, data_rows=data_size)
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=MIN", start_col="E", fma_row=4, target_row=7, len_col=4, data_rows=data_size)
            # 复制公式
            self._CopyRowFormula(sheet_name=sheet_name, source_row=7, start_col="I", span_cols=5, span_rows=data_size, preserve_formatting=True)

        # 写入AEC数据
        sheet_name = "AEC"
        if Map_Sheet[sheet_name] != "":
            self.logger.info(f"Writing data to sheet '{sheet_name}'..")
            df_Temp = self.Dict_SheetDF[sheet_name][[ID_1, ID_0, "Exposure"]]
            df_Temp.loc[:, 'Exposure'] = df_Temp['Exposure'] / 1000
            df_Temp.insert(0, 'No.', range(1, data_size + 1))
            self._Write2Sheet(df=df_Temp, sheet_name=sheet_name, start_col='A', start_row=7, sw_border=True)
            self._Write2Sheet(df=self.DF_Result[["Mark"]], sheet_name=sheet_name, start_col='F', start_row=7, sw_border=True)
            # 写入公式
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=AVERAGE", start_col="D", fma_row=2, target_row=7, len_col=1, data_rows=data_size)
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=MAX", start_col="D", fma_row=3, target_row=7, len_col=1, data_rows=data_size)
            self._WriteFormula_Range(sheet_name=sheet_name, fma="=MIN", start_col="D", fma_row=4, target_row=7, len_col=1, data_rows=data_size)
            # 复制公式
            self._CopyRowFormula(sheet_name=sheet_name, source_row=7, start_col="E", span_cols=1, span_rows=data_size, preserve_formatting=True)

        # 保存XLSX文件
        ReportName = f"{PN_Client}_{PN_AAC}_Golden挑选报告_Vx_{TimeStamp}"
        Path_SaveReport = os.path.join(self.Dir_Save, f"{ReportName}.xlsx")
        self.WB.save(Path_SaveReport)
        self.logger.info(f"Golden report saved: {Path_SaveReport}")

    def Letter2Num(self, letter: str) -> int:
        """将Excel列字母转换为列号（A=1, B=2, ...）"""
        letter = letter.upper()
        result = 0
        for char in letter:
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result
    
    def Num2Letter(self, index: int) -> str:
        """将数字索引转换为列字母（1=A, 2=B, ...）"""
        if index < 1:
            raise ValueError("列索引必须大于等于1")
        
        result = ""
        while index > 0:
            index, remainder = divmod(index - 1, 26)
            result = chr(65 + remainder) + result
        return result
    
    def _Write2Sheet(self, df, sheet_name, start_col='A', start_row=8, sw_border=True):
            # 处理Sheet
            sheet = self.WB[sheet_name]
            # 将列字母转换为列号
            if isinstance(start_col, str):
                start_col_num = self.Letter2Num(start_col)
            else:
                start_col_num = start_col

            # 获取数据形状
            n_rows, n_cols = df.shape
            
            # 第一步：批量写入所有数据
            for row_idx, row_data in enumerate(df.values, start=start_row):
                for col_idx, value in enumerate(row_data, start=start_col_num):
                    sheet.cell(row=row_idx, column=col_idx, value=value)

            # 第二步：批量设置样式（关键优化）
            end_row = start_row + n_rows - 1
            end_col = start_col_num + n_cols - 1
            
            if sw_border:
                # 一次性设置边框和字体、对齐
                for row in sheet.iter_rows(min_row=start_row, max_row=end_row,
                                        min_col=start_col_num, max_col=end_col):
                    for cell in row:
                        cell.font = self.font_calibri_10
                        cell.border = self.border_thin
                        cell.alignment = self.align_center
            else:
                # 只设置字体和对齐
                for row in sheet.iter_rows(min_row=start_row, max_row=end_row,
                                        min_col=start_col_num, max_col=end_col):
                    for cell in row:
                        cell.font = self.font_calibri_10
                        cell.alignment = self.align_center

            # # 写入数据并设置单元格样式
            # if sw_border:
            #     for row_idx, row_data in enumerate(df.values, start=start_row):
            #         for col_idx, value in enumerate(row_data, start=start_col_num):
            #             cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            #             cell.font = self.font_calibri_10
            #             cell.border = self.border_thin
            #             cell.alignment = self.align_center
            # else:
            #     for row_idx, row_data in enumerate(df.values, start=start_row):
            #         for col_idx, value in enumerate(row_data, start=start_col_num):
            #             cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            #             cell.font = self.font_calibri_10
            #             cell.alignment = self.align_center

            return True
    
    def _WriteFormula_Range(self, sheet_name, fma="=AVERAGE", start_col='D', fma_row=2, target_row=8, len_col=4, data_rows=300):
        """写入范围单元格公式，例如average(A1:D4)、max(A1:D4).."""
        sheet = self.WB[sheet_name]

        # 将列字母转换为列号
        if isinstance(start_col, str):
            start_col = self.Letter2Num(start_col)

        # 依次写入公式
        for col_offset in range(len_col):
            # 确定数据范围写入公式
            col_letter = sheet.cell(row=1, column=start_col+col_offset).column_letter
            data_range = f"{col_letter}{target_row}:{col_letter}{target_row + data_rows - 1}"
            str_formula = f"{fma}({data_range})"
            sheet.cell(row=fma_row, column=start_col+col_offset, value=str_formula)

        return True

    def _CopyRowFormula(self, sheet_name, source_row=4, start_col="A", span_cols=3, span_rows=200, preserve_formatting=True):
        """
        复制Excel公式到指定范围的行
        """
        
        # 参数验证
        if source_row < 1:
            raise ValueError("源行号必须大于等于1")
        if span_rows < source_row:
            raise ValueError(f"总行数({span_rows})必须大于等于源行号({source_row})")
        if span_cols < 1:
            raise ValueError("列数必须大于等于1")
        
        def adjust_formula(formula, row_offset) -> str:
            """
            调整公式中的相对行引用
            """
            if not formula or not isinstance(formula, str) or not formula.startswith('='):
                return formula
            
            # 正则匹配单元格引用：列字母 + 可选的$ + 行号
            pattern = r'([A-Za-z]+)(\$?)(\d+)'
            
            def adjust_match(match):
                col = match.group(1)          # 列字母
                dollar_sign = match.group(2)  # $符号
                row_num = int(match.group(3)) # 行号
                
                # 如果行是绝对引用（有$），则保持行号不变
                if dollar_sign == '$':
                    return f"{col}${row_num}"
                else:
                    # 相对引用：调整行号
                    new_row = row_num + row_offset
                    return f"{col}{new_row}"
            
            # 替换所有单元格引用
            return re.sub(pattern, adjust_match, formula)
        
        def get_column_range(start_col: str, span_cols: int) -> list[str]:
            """获取列字母范围列表"""
            start_idx = self.Letter2Num(start_col)
            return [self.Num2Letter(i) for i in range(start_idx, start_idx + span_cols)]
        
        try:
            # 获取要处理的列列表
            columns_to_process = get_column_range(start_col, span_cols)
            print(f"处理列: {', '.join(columns_to_process)}")
            
            # 检查工作表是否存在
            if sheet_name not in self.WB.sheetnames:
                available_sheets = ", ".join(self.WB.sheetnames)
                raise ValueError(f"工作表 '{sheet_name}' 不存在。可用工作表: {available_sheets}")
            
            ws = self.WB[sheet_name]

            # 复制每一列的公式
            for col in columns_to_process:
                source_cell = ws[f"{col}{source_row}"]
                source_value = source_cell.value
                source_formula = str(source_value) if source_value is not None else ""
                
                # 检查是否是公式
                is_formula = source_formula.startswith('=')
                # 跳过非公式列
                if not source_formula or not is_formula:
                    print(f"列 {col}: 跳过（{source_formula[:30]}...）")
                    continue
                
                print(f"列 {col}: {'公式' if is_formula else '值'} - {source_formula[:50]}...")
                for target_row in range(source_row + 1, source_row + span_rows):
                    row_offset = target_row - source_row
                    adjusted_formula = adjust_formula(source_formula, row_offset)
                    ws[f"{col}{target_row}"] = adjusted_formula
                    
                    # # 复制格式
                    # if preserve_formatting:
                    #     source_cell = ws[f"{col}{source_row}"]
                    #     target_cell = ws[f"{col}{target_row}"]
                        
                    #     # 复制字体
                    #     target_cell.font = openpyxl.styles.Font(
                    #         name=source_cell.font.name,
                    #         size=source_cell.font.size,
                    #         bold=source_cell.font.bold,
                    #         italic=source_cell.font.italic,
                    #         color=source_cell.font.color)

                    #     # 复制对齐
                    #     target_cell.alignment = openpyxl.styles.Alignment(
                    #         horizontal=source_cell.alignment.horizontal,
                    #         vertical=source_cell.alignment.vertical,
                    #         wrap_text=source_cell.alignment.wrap_text)

                    #     # 复制边框
                    #     target_cell.border = openpyxl.styles.Border(
                    #         left=source_cell.border.left,
                    #         right=source_cell.border.right,
                    #         top=source_cell.border.top,
                    #         bottom=source_cell.border.bottom)

        except Exception as e:
            print(f"处理文件时出错: {str(e)}")
            raise
        
#======================================================================# << Function end