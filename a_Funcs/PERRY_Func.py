import os
import sys
import re
import logging
from functools import lru_cache
from typing import List, Dict, Tuple
import warnings
import pandas as pd
import openpyxl
import openpyxl.styles
# from openpyxl import load_workbook, Workbook
# from openpyxl.utils.dataframe import dataframe_to_rows
import numpy as np
import matplotlib
matplotlib.use('Agg') # 防止GUI程序批量存图导致内存泄漏
import matplotlib.pyplot as plt
from scipy.stats import norm
# from rich.logging import RichHandler
# from rich.console import Console
# from rich.highlighter import ReprHighlighter
#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2025.01.18
Update: 2025.01.18
Description: 创建logger用于输出相关信息至终端和Log文件
"""
def CreateLogger(Dir_Log=r"D:", FileName_Log="PERRY_Func"):
    """创建logger用于输出相关信息至终端和Log文件"""

    # 创建并配置logger
    logger = logging.getLogger(__name__)
    logger.setLevel(logging.DEBUG) # 设置Log输出等级 输出等于或高于该级别的信息

    # 创建并配置File和Console Handler
    FileName_Log = rf"{Dir_Log}\{FileName_Log}.log"
    Formater_F = logging.Formatter("%(asctime)s [%(levelname)s]: %(message)s", datefmt='%Y-%m-%d %H:%M:%S')
    Formater_c = logging.Formatter("%(asctime)s [%(levelname)s]: %(message)s", datefmt='%Y-%m-%d %H:%M:%S')

    Handler_F = logging.FileHandler(FileName_Log, mode='a')
    Handler_F.setLevel(logging.DEBUG) # 设置File Handler Log等级
    Handler_F.setFormatter(Formater_F)

    Handler_C = logging.StreamHandler()
    Handler_C.setLevel(logging.INFO) # 设置Console Handler Log等级
    Handler_C.setFormatter(Formater_c)

    # # Rich 控制台处理器
    # Handler_C = RichHandler(
    #     level=logging.INFO,
    #     console=Console(soft_wrap=True, width=None),
    #     show_time=True,
    #     show_level=True,
    #     show_path=True,
    #     highlighter=ReprHighlighter(),
    #     rich_tracebacks=True,  # 美化异常堆栈
    #     tracebacks_show_locals=True,  # 显示局部变量
    #     markup=True,  # 启用富文本标记
    # )

    # 避免重复添加Handler
    if not logger.hasHandlers():
        logger.addHandler(Handler_F)
        logger.addHandler(Handler_C)

    logger.debug("logger has been created.")

    return logger
#======================================================================# << Function end
#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2025.10.20
Update: 2025.10.20
Description: 在指定目录中检索CSV文件并缓存文件路径
"""
class EfficientFileSearcher:
    def __init__(self, base_dir: str):
        self.base_dir = base_dir
        self._file_cache = None
        self._cache_timestamp = None
    
    def _scan_directory(self, logger=None) -> List[Tuple[str, str]]:
        """扫描目录并返回所有CSV文件列表 (root, filename)"""
        file_list = []
        if logger is None:
            logger = logging.getLogger(__name__)
        logger.info(f"> Scanning directory: {self.base_dir}")
        
        for root, dirs, files in os.walk(self.base_dir):
            for file in files:
                if file.lower().endswith('.csv'):
                    file_list.append((root, file))
        
        logger.info(f"> Found {len(file_list)} CSV files in directory")
        return file_list
    
    @property
    def cached_files(self) -> List[Tuple[str, str]]:
        """获取缓存的文件列表，如果缓存不存在或已过期则重新扫描"""
        if self._file_cache is None:
            self._file_cache = self._scan_directory()
            self._cache_timestamp = os.path.getmtime(self.base_dir)
        else:
            # 检查目录是否被修改（简单的时间戳检查）
            try:
                current_mtime = os.path.getmtime(self.base_dir)
                if current_mtime > self._cache_timestamp:
                    # logger.info("Directory modified, refreshing cache...")
                    self._file_cache = self._scan_directory()
                    self._cache_timestamp = current_mtime
            except OSError:
                # 如果无法获取时间戳，强制刷新缓存
                self._file_cache = self._scan_directory()
        
        return self._file_cache
    
    def find_item_files(self, item_name: str, search_type2: bool = False) -> List[str]:
        """查找特定Item的CSV文件"""
        # 构建匹配模式
        if search_type2:
            # 匹配: Item名称.csv 或 Item名称 (1).csv, Item名称 (2).csv 等
            pattern = re.compile(rf'.*{re.escape(item_name)}(?: \(\d+\))?\.csv$', re.IGNORECASE)
        else:
            # 只匹配: Item名称.csv
            pattern = re.compile(rf'.*{re.escape(item_name)}\.csv$', re.IGNORECASE)
        
        # 使用缓存进行搜索
        matched_files = []
        for root, filename in self.cached_files:
            if pattern.search(filename):
                matched_files.append(os.path.join(root, filename))
        
        return matched_files
    
    def clear_cache(self):
        """清除缓存，强制下次重新扫描"""
        self._file_cache = None
        self._cache_timestamp = None

    def find_multiple_items(self, item_names: List[str], search_type2: bool = False) -> Dict[str, List[str]]:
        """批量搜索多个Item，返回字典 {item_name: [file_paths]}"""
        results = {}
        
        # 一次性获取所有缓存文件
        cached_files = self.cached_files
        
        for item_name in item_names:
            # 为每个Item构建匹配模式
            if search_type2:
                pattern = re.compile(rf'.*{re.escape(item_name)}(?: \(\d+\))?\.csv$', re.IGNORECASE)
            else:
                pattern = re.compile(rf'.*{re.escape(item_name)}\.csv$', re.IGNORECASE)
            
            matched_files = []
            for root, filename in cached_files:
                if pattern.search(filename):
                    matched_files.append(os.path.join(root, filename))
            
            results[item_name] = matched_files
        
        return results
#======================================================================# << Function end
#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2024.10.18
Update: 2024.12.31
Description: 读取若干csv文件并对其进行合并与处理
"""
def MergeData(Path_ExcelFiles=[], 
              Str_Sep=',',ECD="GB2312", logger=CreateLogger, 
              str_ID='Camera ID', str_Time='Test time', str_Result='result', 
              sw_Sorting=True, rm_Duplicate=True, kp_Duplicate='last', rm_Fail=False, rm_Pass=False, 
              rm_NullCol=False, rm_NullRow=False, rm_NullID=False, 
              rm_Tab = True, rm_FuseIDTab = True, 
              SW_Check=False):
    """读取若干csv文件并对其进行合并与处理"""

    # -------> 如果没有找到任何文件，返回错误提示
    if not Path_ExcelFiles:
        return False, "\n-------> Error: No files found.\n"

    # Merge the same type of data under different paths!!
    # 读取Excel文件数据并将所遍历数据追加至总数据变量中
    missing_values = ['-nan(snan)', '-nan(ind)', '=-nan(ind)', 'nan', 'NaN', 'NAN', 'NULL', 'null', '', 'None', 'none', 'NONE', 
                      'NA', 'na', 'Na', '#N/A', '#NUM!', '#VALUE!', '#NAME?']
    try:
        df_Data = pd.read_csv(Path_ExcelFiles[0], sep=Str_Sep, na_values=missing_values, encoding=ECD)
    except pd.errors.ParserError as e:
        logger.error(f"读取CSV文件出错: {Path_ExcelFiles[0]}")
        return False, e

    df_Spec = df_Data.iloc[0:3, :]
    if len(Path_ExcelFiles) > 1:
        for Pfs in Path_ExcelFiles[1:]:
            try:
                df_temp = pd.read_csv(Pfs, sep=Str_Sep, na_values=missing_values, encoding=ECD)
            except pd.errors.ParserError as e:
                logger.error(f"读取csv文件出错: {Pfs}")
                return False, e

            df_Data = pd.concat([df_Data, df_temp], ignore_index=True)

    # 检查是否存在列名 >> 用于Check是否为Qualcomm LSC数据格式
    if ["FuseID", "SN", "Time"] == df_Data.columns[:3].tolist():
        # 修改Header至统一格式
        df_Data.rename(columns={'FuseID':'Fuse ID', 'SN':'Camera ID', 'Time':'Test time'}, inplace=True)
        df_Spec.rename(columns={'FuseID':'Fuse ID', 'SN':'Camera ID', 'Time':'Test time'}, inplace=True)
        # 在首列位置插入新列'result'，并设置所有值为'pass'
        df_Data.insert(0, 'result', 'pass')
        df_Spec.insert(0, 'result', 'pass')

    # -------> 检查是否读取了任何数据
    if df_Data.empty:
        return False, "\n-------> Error: No data loaded.\n"
    else:
        logger.info(f">>>> {len(df_Data)} pieces of data were collected.")

    # ----------------------------------------Check
    if SW_Check:
        logger.info("All_df.head(5)=", df_Data.head(5))
        logger.info("All_df.shape=", df_Data.shape)

    # Data process!!
    # 将ID数据转换为字符串，避免纯数字ID导出后变为科学计数法格式
    if "Camera ID" in df_Data.columns and "Fuse ID" in df_Data.columns:
        df_Data[['Camera ID','Fuse ID']].astype(str)

    # 清洗数据: "\t"-->""
    if rm_Tab and rm_FuseIDTab: 
        df_Data = df_Data.apply(lambda x: x.str.replace('\t', '', regex=True) if x.dtype == "object" else x) 
    elif rm_Tab and not rm_FuseIDTab:
        # "Fuse ID"列不做处理
        df_Data = df_Data.apply(lambda x: x.str.replace('\t', '', regex=True) if x.dtype == "object" and x.name != "Fuse ID" else x)
    
    # 删除空值列/行（axis=0为默认值，代表行；axis=1代表列）
    if rm_NullRow:
        Initial_Length = len(df_Data)
        df_Data.dropna(axis=0, how='all', inplace=True)
        Final_length  = len(df_Data)
        logger.info(f"<< {Initial_Length - Final_length} NA rows removed.")
    if rm_NullCol:
        Initial_Length = len(df_Data)
        df_Data.dropna(axis=1, how='all', inplace=True)
        Final_length  = len(df_Data)
        logger.info(f"<< {Initial_Length - Final_length} NA columns removed.")

    # 删除'ID'空值行
    if rm_NullID:
        Initial_Length = len(df_Data)
        df_Data.dropna(subset=[str_ID], inplace=True)
        df_Data[str_ID] = df_Data[str_ID].astype(str)
        df_Data.drop(df_Data[df_Data[str_ID].str.len()<1].index, inplace=True)
        Final_length  = len(df_Data)
        logger.info(f"<< {Initial_Length - Final_length} ID NA data is removed.")

    # 排序
    if sw_Sorting:
        # 将Time列转换为datetime类型，以便正确排序
        # TimeForamt = "%Y/%m/%d  %H:%M:%S"
        df_Data[str_Time] = pd.to_datetime(df_Data[str_Time], format='mixed', errors='raise')
        # 先按照ID升序排列，随后对相同ID的数据按照Time升序排列！！！
        df_Data.sort_values(by=[str_ID, str_Time], ascending=[True, True], inplace=True)

    # 删除重复数据
    if rm_Duplicate:
        Initial_Length = len(df_Data)
        df_Data.drop_duplicates(subset=str_ID, keep=kp_Duplicate, inplace=True)
        Final_length  = len(df_Data)
        logger.info(f"<< {Initial_Length - Final_length} duplicate data is removed.")

    # 删除'fail'数据
    if rm_Fail:
        Initial_Length = len(df_Data)
        df_Data.drop(df_Data[df_Data[str_Result]=="fail"].index, inplace=True)
        Final_length  = len(df_Data)
        logger.info(f"<< {Initial_Length - Final_length} fail data is removed.")

    # 删除'pass'数据
    if rm_Pass:
        Initial_Length = len(df_Data)
        df_Data.drop(df_Data[df_Data[str_Result]=="pass"].index, inplace=True)
        Final_length  = len(df_Data)
        logger.info(f"<< {Initial_Length - Final_length} pass data is removed.")
    df_Data.dropna(subset=[str_ID], inplace=True)
    # ----------------------------------------Check
    if SW_Check:
        logger.info("All_df.head(5):\n", df_Data.head(5))
        logger.info("All_df.shape():\n", df_Data.shape)

    # 合并Spec信息数据(Python解释器会报警告 导入warnings库忽略警告)
    warnings.filterwarnings('ignore', category=FutureWarning, message='.*DataFrame concatenation with empty or all-NA entries.*')
    if df_Spec[str_Result].isna().any() and df_Spec[str_Time].isna().any():
        df_All = pd.concat([df_Spec, df_Data], ignore_index=True)
    else:
        df_All = df_Data

    # 统计pass和fail数据条数
    cnt_Pass = (df_Data[str_Result] == 'pass').sum()
    cnt_Fail = (df_Data[str_Result] == 'fail').sum()

    logger.info(f">>>> {len(df_Data)} pieces of data({cnt_Pass} pass + {cnt_Fail} fail) are saved.")
    logger.info("Data merging and processing is complete!!")
    
    return True, df_All
#======================================================================# << Function end
#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2025.01.02
Update: 2025.01.02
Description: 基于ID列对若干个df变量取交集
Warning: 请勿使用Merge 在数据量较大时可能崩溃
"""
def FilterDataID(List_DF, str_ID="Camera ID", str_ID_sensor="Fuse ID"):
    """
    基于ID列对若干个df变量取交集(注意对返回值新增空行筛选Spec信息)。
    """

    # -------> 检查List是否为空
    if not List_DF:
        return pd.DataFrame()

    # 检查 str_ID 是否在所有 DataFrame 中存在
    for df in List_DF:
        if str_ID not in df.columns:
            raise ValueError(f"<<< Column '{str_ID}' does not exist in one of the DataFrames.")
        
    # -------> 如果list中仅有1个df元素
    if len(List_DF) == 1:
        df_ID = List_DF[0][[str_ID, str_ID_sensor]]
        # 删除空值行 > 首列插入编号列
        df_ID.dropna(axis=0, how='all', inplace=True)
        df_ID.insert(0, 'No.', range(1, len(df_ID) + 1))
        
        return df_ID
    
    # 针对列表中的其他 DataFrame 依次循环取交集合并
    df_ID = List_DF[0][[str_ID]]

    # 使用集合操作计算交集
    id_sets = [set(df[str_ID]) for df in List_DF]
    common_ids = set.intersection(*id_sets)

    # 保留第一个 DataFrame 中 str_ID 列的顺序
    first_df_ids = List_DF[0][str_ID]
    ordered_common_ids = [id_ for id_ in first_df_ids if id_ in common_ids]

    # 将结果转换为 DataFrame
    df_ID = pd.DataFrame({str_ID: ordered_common_ids})

    # 删除空值行 > 增加Fuse ID列 > 首列插入编号列
    df_ID.dropna(axis=0, how='all', inplace=True)
    df_ID = df_ID.merge(List_DF[0][[str_ID, str_ID_sensor]], on=str_ID, how='left')
    df_ID.insert(0, 'No.', range(1, len(df_ID) + 1))

    return df_ID
#======================================================================# << Function end
#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2025.01.09
Update: 2025.01.09
Description: 将MTK LSC数据文件resultssummary.txt转换为resultssummary.csv并增加表头信息 MTK OTP Tool Version为20200903
"""
def MTKLSC2CSV(Path_TXTFiles, Header=0, logger=logging.getLogger(__name__)):
    """将MTK LSC数据文件resultssummary.txt转换为resultssummary.csv并增加表头信息 MTK OTP Tool Version为20200903"""
    # -------> 如果没有找到任何文件，返回错误提示
    if not Path_TXTFiles:
        return "-------> Warning: The resultssummary.txt was not found.\n"
    
    # 定义表头信息存储至List中, 两种ID排列顺序
    if Header == 0:
        List_MTKLSCHeader = [
            "Camera ID", "Fuse ID", "Test time", "result_Cali", "result", "NULL_1", "rawName",
            "H_TotalTime", "Total time", 
            "H_R_Center", "NULL_2", "R_Center", 
            "H_G_Center", "NULL_3", "G_Center", 
            "H_B_Center", "NULL_4", "B_Center"
        ]
    elif Header == 1:
        List_MTKLSCHeader = [
            "Fuse ID", "Camera ID", "Test time", "result_Cali", "result", "NULL_1", "rawName",
            "H_TotalTime", "Total time", 
            "H_R_Center", "NULL_2", "R_Center", 
            "H_G_Center", "NULL_3", "G_Center", 
            "H_B_Center", "NULL_4", "B_Center"
        ]

    for i in range(1,14):
        List_HnV_1 = [
            f"H_RG_Pre_{i}", f"RG_Pre_{i}",
            f"H_BG_Pre_{i}", f"BG_Pre_{i}",
            f"H_RG_{i}", f"RG_{i}",
            f"H_BG_{i}", f"BG_{i}",
            f"H_Y_Decay_{i}", f"Y_Decay_{i}"
            ]
        List_MTKLSCHeader += List_HnV_1
    List_HnV_2 = [
        "H_Center_Lum", "Center_Lum",
        "H_RG_Pre_RTO", "RG_Pre_RTO",
        "H_BG_Pre_RTO", "BG_Pre_RTO",
        "H_Max_Color_Diff", "Max_Color_Diff",
        "H_Max_Y_Decay", "Max_Y_Decay",
        "H_RTO", "RTO",
        "H_Color_Pre_Spec", "Color_Pre_Spec",
        "H_RG_Spec", "RG_Spec",
        "H_BG_Spec", "BG_Spec",
        "H_Y_Decay_Spec", "Y_Decay_Spec",
    ]
    List_MTKLSCHeader += List_HnV_2

    for path in Path_TXTFiles:
        # 读取以tab为分隔符的txt文件
        df = pd.read_csv(path, index_col=False, header=None, names=List_MTKLSCHeader, sep='\t')
        # 修改文件扩展名
        root, ext = os.path.splitext(path)
        Path_CSV = root + ".csv"
        # 在与txt相同位置导出同名csv文件
        df.to_csv(Path_CSV, index=False)
        logger.info(f"> CSV saved: {Path_CSV}")

    return "The file format conversion was successful!!\n"
#======================================================================# << Function end
#======================================================================# >> Function begin
def Get_ProjectName(Dir_CSVFolder, 
                    Pattern=r"[FMNPRTW]{1}[0-9AB]{1}[0-9]{1}[AFMPSY]{1}[AC-EHILMP-TV-Z]{1}[0-9]{2}", 
                    logger=CreateLogger):
    
    # 定义变量
    matches = []
    ProjectName = ""
    # 遍历指定文件夹中的所有文件并检查是否为CSV文件
    for file_name in os.listdir(Dir_CSVFolder):
        if file_name.endswith('.csv'):
            match = re.search(Pattern, file_name)
            if match:
                matches.append(match.group())

    # 根据匹配结果生成输出文件名
    if len(matches) == 0:
        ProjectName = ""
    elif len(set(matches)) == 1:
        ProjectName = matches[0]
    else:
        ProjectName = matches[0]
        logger.warning(f" In directory -> {Dir_CSVFolder}.")
        logger.warning(f" {len(set(matches))} different project names have been detected, please check.")

    return ProjectName

#======================================================================# << Function end
#======================================================================# >> Function begin
'''
Input: 文件夹路径, 输出文件名称特征, Log记录器
Description: 将多个CSV文件汇总成1个XLSX文件
'''
def SummaryCSV(Dir_CSVFolder, Path_Output, 
               Pattern_ToRemove = r'^[a-zA-Z]*_|[FMNPRTW]{1}[0-9AB]{1}[0-9]{1}[AFMPSY]{1}[AC-EHILMP-TV-Z]{1}[0-9]{2}_|DoThink_|_[0-9]{8}_[0-9]{6}$', 
               List_SheetName=None, FontSetting=False, Font_Name="Times New Roman", Font_Size=11, BorderSideStyle=None, 
               logger=logging.getLogger(__name__), ECD='GB2312'):

    # 创建一个 ExcelWriter 对象，指定输出文件和引擎
    logger.info(f"The Excel file is being written...")
    with pd.ExcelWriter(rf"{Path_Output}.xlsx", engine='openpyxl') as writer:
        # 遍历指定文件夹中的所有文件并检查是否为CSV文件
        for file_name in os.listdir(Dir_CSVFolder):
            if file_name.endswith('.csv'):
                file_path = os.path.join(Dir_CSVFolder, file_name)
                df = pd.read_csv(file_path, encoding=ECD)
                # 使用CSV文件名称作为工作表名称 并使用正则表达式删除冗余
                sheet_name = os.path.splitext(file_name)[0]
                sheet_name = re.sub(Pattern_ToRemove, '', sheet_name)
                sheet_name = re.sub(r'_[0-9]{8}_[0-9]{6}$', '', sheet_name)
                # 将df数据写入XLSX文件中的工作表
                logger.info(f"> Write excel sheet: {sheet_name}")
                Cond_1 = df.shape[1] <= 2 # 没有第3列
                Cond_2 = ~df.iloc[:3, :3].isna().all().all() # 前3行的前3列不全为空
                if Cond_1 or Cond_2:
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                elif df.shape[1] > 2:
                    # 单独处理规格数据部分并写入XLSX
                    specs_df = df.iloc[:2].map(lambda x: np.nan if str(x).strip() == '-' else x)
                    for col in specs_df.select_dtypes(include='object').columns:
                        # 如果转换后至少有一个非 NaN 值，说明这一列是“数字型字符串”
                        temp = pd.to_numeric(specs_df[col], errors='coerce')
                        if not temp.isna().all():
                            specs_df[col] = temp.astype('float64')
                    specs_df.to_excel(writer, sheet_name=sheet_name, startrow=0, index=False, header=True)

                    # 单独将规格单位写入XLSX
                    units = df.iloc[2:3]
                    units.to_excel(writer, sheet_name=sheet_name, startrow=3, index=False, header=False)

                    # 单独处理数据部分并写入XLSX
                    data_df = df.iloc[3:].copy()
                    sub_df = df.iloc[3:, 2:].copy()
                    for col in sub_df.select_dtypes(include='object').columns:
                        # 如果转换后至少有一个非 NaN 值，说明这一列是“数字型字符串”
                        temp = pd.to_numeric(data_df[col], errors='coerce')
                        if not temp.isna().all():
                            data_df[col] = temp.astype('float64')
                    data_df.to_excel(writer, sheet_name=sheet_name, startrow=4, index=False, header=False)
        logger.info(f"Saving...")

    if FontSetting: 
        # 设置XLSX文件中字体和字号
        SetCellsFont(f"{Path_Output}.xlsx", 
                     List_SheetName=List_SheetName, Font_Name=Font_Name, Font_Size=Font_Size, BorderSideStyle=BorderSideStyle)
    logger.info(f"> XLSX saved: {os.path.basename(Path_Output)}.xlsx\n")

#======================================================================# << Function end
#======================================================================# >> Function begin
def Get_CSVDataAndNames(Path_Folder, 
                        str_ID1='Camera ID', str_ID2='Fuse ID', Str_Filter='Filter', logger=CreateLogger, ECD='GB2312'):
    """获取需要计算CPK的CSV文件数据"""
    
    # 创建空List 用于存储相应的数据
    List_ID = []
    List_Spec = []
    List_Data = []
    List_Names = []
    # 基于ID进行判断
    logger.debug(f'ID1 = {str_ID1}')
    logger.debug(f'ID2 = {str_ID2}')
    # 遍历指定文件夹
    for filename in os.listdir(Path_Folder):
        # 检查文件扩展名是否为.csv
        if filename.endswith(".csv") and filename != f"{Str_Filter}.csv":
            # 读取CSV文件数据
            full_path = os.path.join(Path_Folder, filename)
            df_CSV = pd.read_csv(full_path, sep=",", encoding=ECD)
            # 判断该CSV文件是否需要纳入List >> ID列的前3行若均为非空或者所有列均为空 则跳过
            condition1 = df_CSV[[str_ID1, str_ID2]].iloc[0].notna().any()
            condition2 = df_CSV.iloc[0:3].isna().all().all()
            if condition1 or condition2:
                continue
            
            # 清洗数据 >> 保留ID列数据
            df_ID = df_CSV[[str_ID1, str_ID2]][~(df_CSV[str_ID1].isna() & df_CSV[str_ID2].isna())]
            # 清洗数据 >> 保留Spec & 具有Spec的对应测试数据
            df_Spec = df_CSV.iloc[0:3]
            columns_to_drop = df_Spec.columns[df_Spec.isna().all()]
            # 检查第1行和第2行的数据类型是否为数值
            for col in df_Spec.columns:
                try:
                    # 尝试将第1行和第2行的数据转换为数值
                    pd.to_numeric(df_Spec[col].iloc[0:2], errors='raise')
                except (ValueError, TypeError):
                    # 如果转换失败，则将该列加入到columns_to_drop中
                    columns_to_drop = columns_to_drop.append(pd.Index([col]))
            df_Spec = df_Spec.drop(columns=columns_to_drop)
            df_Data = df_CSV.drop(columns=columns_to_drop)

            # 将相关数据存储到List中
            List_ID.append(df_ID)
            List_Spec.append(df_Spec)
            List_Data.append(df_Data)
            List_Names.append(os.path.splitext(filename)[0])

    return List_ID, List_Spec, List_Data, List_Names
#======================================================================# << Function end
#======================================================================# >> Function begin
"""
Update: 2025.04.08
Description: 计算CPK值
"""
def _Calculate_CPK(mean, std, lower_limit=None, upper_limit=None, num_Sigma=3):
    # 判断是否存在值无效情况
    if std == 0 or num_Sigma == 0 or np.isnan(std) or np.isnan(num_Sigma):
        return None
    
    # 根据规格配置情况选择适当CPK计算公式
    Denominator_CPK = num_Sigma*std
    if lower_limit is not None and upper_limit is not None:
        # 针对实际情况调整！
        if lower_limit == 0: 
            cpk = (upper_limit - mean) / Denominator_CPK
        else:
            cpk = min((mean - lower_limit) / Denominator_CPK, (upper_limit - mean) / Denominator_CPK)
    elif lower_limit is not None:
        cpk = (mean - lower_limit) / Denominator_CPK
    elif upper_limit is not None:
        cpk = (upper_limit - mean) / Denominator_CPK
    else:
        cpk = None
    return cpk
#======================================================================# << Function end
#======================================================================# >> Function begin
'''
绘制正态分布图并将结果返回Figure对象
'''
def _Plot_NormalDistribution(test_item, data, mean, L_Limit, U_Limit, Spec_Unit, std, cpk, n_samples, Font_Name_ENG='Times New Roman', Font_Name_CHN='SimSun'):
    # 设置全局字体
    plt.rcParams['font.family'] = f'{Font_Name_ENG}, {Font_Name_CHN}'  # 设置字体族 "英文, 中文"
    plt.rcParams['mathtext.fontset'] = 'stix'  # 设置数学公式字体为stix

    # Figure属性参数设置
    Conf_FontSize = 9
    Conf_LineWidth = 1
    color1 = 'green'
    color2 = 'black'

    # 绘制正态分布图
    Fig, ax1 = plt.subplots()
    try:
        ax1.hist(data, bins='auto', density=False, alpha=0.6, color='g')
        # 设置第1个纵轴的标题、标签
        ax1.set_title(f'Normal Distribution for {test_item}')
        ax1.set_xlabel(f'Value({Spec_Unit})' if Spec_Unit else 'Value')
        ax1.set_ylabel('Frequency', color=color1)
        ax1.tick_params(axis='x', direction='in')
        ax1.tick_params(axis='y', direction='in', labelcolor=color1, color=color1)

        # 创建第2个纵坐标轴
        ax2 = ax1.twinx()
        # 设置范围 确保曲线覆盖整个数据范围
        x = np.linspace(mean-4*std, mean+4*std, 1000)
        p = norm.pdf(x, mean, std)
        ax2.plot(x, p, color=color2, linewidth=Conf_LineWidth+0.5)
        # 绘制规格竖线
        ax2.axvline(mean, color='magenta', linestyle='--', linewidth=Conf_LineWidth, label='μ')
        ax2.axvline(mean-3*std, color='gray', linestyle=':', linewidth=Conf_LineWidth, label='μ-3σ')
        ax2.axvline(mean+3*std, color='gray', linestyle=':', linewidth=Conf_LineWidth, label='μ+3σ')
        if L_Limit is not None:
            ax2.axvline(L_Limit, color='red', linestyle='-.', linewidth=Conf_LineWidth, label='LSL')
        if U_Limit is not None:
            ax2.axvline(U_Limit, color='blue', linestyle='-.', linewidth=Conf_LineWidth, label='USL')
        # 设置第2纵轴标签
        ax2.set_ylabel('Probability Density', color=color2)  # 右侧纵坐标轴标签
        ax2.tick_params(axis='y', direction='in', labelcolor=color2, color=color2)  # 右侧纵坐标轴刻度颜色
        ax2.spines['left'].set_color(color1)  # 设置左边轴线的颜
        ax2.spines['right'].set_color(color2)  # 设置左边轴线的颜
        
        ax2.set_ylim(0, None)

        # 判断CPK是否符合目标要求
        CPK_Color = "red" if cpk < 1.33 else "green"

        # 判断数据信息放置位置
        Text_Loc_X = 0.05 if L_Limit is not None else 0.80
        ax2.legend(loc="upper right" if L_Limit is not None else "upper left")

        # 添加文字注释
        txt_kw = dict(transform=ax1.transAxes, fontsize=Conf_FontSize, va='top')
        ax1.text(Text_Loc_X, 0.95, f'Size: {n_samples}', **txt_kw)
        ax1.text(Text_Loc_X, 0.90, f'μ: {mean:.4f}', **txt_kw)
        ax1.text(Text_Loc_X, 0.85, f'σ: {std:.4f}', **txt_kw)
        ax1.text(Text_Loc_X, 0.80, f'LSL: {L_Limit}', **txt_kw)
        ax1.text(Text_Loc_X, 0.75, f'USL: {U_Limit}', **txt_kw)
        ax1.text(Text_Loc_X, 0.70, f'CPK: {cpk:.4f}', color=CPK_Color, weight='bold', **txt_kw)
        return Fig
    except Exception:
        plt.close(Fig)
        raise

#======================================================================# << Function end
#======================================================================# >> Function begin
def convert_percentage_columns(df):
    """自动检测并转换包含百分号的列"""
    percentage_columns = []
    
    for col in df.columns:
        # 检查列中是否包含百分号（只检查字符串类型的值）
        if df[col].dtype == 'object':  # 对象类型通常包含字符串
            # 检查是否至少有一个值包含百分号
            has_percentage = df[col].astype(str).str.contains('%', na=False).any()
            if has_percentage:
                percentage_columns.append(col)
                # 转换该列
                df[col] = pd.to_numeric(df[col].astype(str).str.replace('%', ''), errors='coerce') / 100
    
    return percentage_columns
#======================================================================# << Function end
#======================================================================# >> Function begin
def Process_CSVData(filename, df_Data, Dir_SaveFig, FiguresFolderName="Normal_Distribution", SW_Plot=True, logger=CreateLogger):
    """处理原始数据格式并计算CPK"""

    # 若数据不足则抛出异常
    if df_Data.shape[0] < 3:
        raise ValueError('<<< The data is less than 3 lines and cannot be processed further!')

    # 初始化结果列表
    results = []
    # 提取规格单位后将其从df数据中清除
    units = df_Data.iloc[2, :].tolist()
    df_Data = df_Data.drop(index=2) # Warning: 使用inplace=True将导致函数外的对应变量被修改!
    convert_percentage_columns(df_Data) # 转换百分比数据
    df_Data = df_Data.astype(float)
    # 提取测试项名称、规格下限和上限
    test_items = df_Data.columns
    lower_limits = df_Data.iloc[0, :].tolist()
    upper_limits = df_Data.iloc[1, :].tolist()
    # 清除规格信息行
    df_Data = df_Data.iloc[2:, :]
    # 遍历每个测试项
    for i, test_item in enumerate(test_items):
        # data = df_Data[test_item].dropna()  # 去除空值
        data = df_Data[test_item]
        mean = data.mean()
        std = data.std()
        L_Limit = lower_limits[i] if pd.notna(lower_limits[i]) else None
        U_Limit = upper_limits[i] if pd.notna(upper_limits[i]) else None
        Spec_Unit = units[i] if pd.notna(units[i]) else None
        # 调用函数 >>> 计算CPK
        cpk = _Calculate_CPK(mean, std, L_Limit, U_Limit)
        Data_Max = data.max()
        Data_Min = data.min()
        n_samples = len(data)
        # 保存结果
        results.append([filename, test_item, cpk, L_Limit, U_Limit, Spec_Unit, Data_Min, Data_Max, mean, std, n_samples])

        # 绘制正态分布图
        if SW_Plot and cpk is not None:
            # 调用函数 >>> 绘制正态分布图
            Fig = _Plot_NormalDistribution(test_item=test_item, data=data, 
                                          mean=mean, std=std, cpk=cpk, 
                                          L_Limit=L_Limit, U_Limit=U_Limit, Spec_Unit=Spec_Unit, 
                                          n_samples=n_samples)
            try: 
                # 保存图像
                Dir_ToSave = os.path.join(Dir_SaveFig, FiguresFolderName)
                os.makedirs(Dir_ToSave, exist_ok=True)
                FileName_PNG = f"Norm_{test_item.replace("/", "")}.png"
                Dir_SavePNG = os.path.join(Dir_ToSave, FileName_PNG)
                Fig.savefig(Dir_SavePNG, dpi=600, bbox_inches='tight')
                logger.info(f"> Figure saved: {FileName_PNG}")
            finally: 
                Fig.clf()
                plt.close(Fig)
            plt.close('all')

    # 输出单个CSV文件CPK数据
    columns_name = ['File', 'Test Item', 'CPK', 'LSL', 'USL', 'Unit', 'Min', 'Max', 'Mean', 'Standard Deviation', 'Sample Size']
    df_CPK = pd.DataFrame(results, columns=columns_name)

    return df_CPK
#======================================================================# << Function end
#======================================================================# >> Function begin
"""合并某列的连续相同单元格"""
def MergeCommonCells(Path_XLSX, SheetName='Summary', Column='A', StartRow=1):
    wb = openpyxl.load_workbook(Path_XLSX)
    ws = wb[SheetName]
    col_idx = openpyxl.utils.column_index_from_string(Column)

    # 收集该列所有“非合并”单元格的真实值
    values = []
    for row in range(1, ws.max_row + 1):
        cell = ws.cell(row=row, column=col_idx)
        # 如果已经被合并，就读它所属合并区间的左上角值
        for rng in ws.merged_cells.ranges:
            if cell.coordinate in rng:
                cell = ws[rng.coord.split(':')[0]]
                break
        values.append(cell.value)

    # 找连续相同值的区间
    i = StartRow - 1
    while i < len(values):
        val = values[i]
        j = i + 1
        while j < len(values) and values[j] == val:
            j += 1

        # 需要合并
        if j - i > 1:
            ws.merge_cells(
                start_row=i + 1,
                end_row=j,
                start_column=col_idx,
                end_column=col_idx
            )
            # 样式只给左上角
            ws.cell(row=i+1, column=col_idx).alignment = openpyxl.styles.Alignment(
                horizontal='center', vertical='center')
        i = j

    wb.save(Path_XLSX)
#======================================================================# << Function end
#======================================================================# >> Function begin
"""设置XLSX文件中字体格式"""
def SetCellsFont(Dir_XLSX, List_SheetName=None, Font_Name="Times New Roman", Font_Size=11, BorderSideStyle=None, 
                 logger=logging.getLogger(__name__)):
    # 检查文件是否存在
    if not os.path.exists(Dir_XLSX):
        return  logger.warning(f"!! File '{Dir_XLSX}' does not exist.")
    
    # 加载工作簿
    workbook = openpyxl.load_workbook(Dir_XLSX)
    # 创建字体对象
    Cell_Font = openpyxl.styles.Font(name=Font_Name, size=Font_Size)
    border_side = openpyxl.styles.Side(border_style=BorderSideStyle, color='000000')
    Cell_Border = openpyxl.styles.Border(left=border_side, right=border_side, top=border_side, bottom=border_side)
    # 设置单元格格式（字体）
    if List_SheetName is not None:
        # 遍历指定工作表(需检查工作表是否存在)
        for sheet_name in List_SheetName:
            if sheet_name in workbook.sheetnames:
                for row in workbook[sheet_name].iter_rows():
                    for cell in row:
                        cell.font = Cell_Font
                        cell.border = Cell_Border
            else:
                logger.warning(f"!! Sheet '{sheet_name}' does not existand has been skipped.")

    # 保存修改后的工作簿
    workbook.save(Dir_XLSX)

#======================================================================# << Function end
#======================================================================# >> Function begin
"""
@PERRY
Bulid: 2025.05.12
Update: 2025.05.12
Description: 输出数据汇总的配置信息
"""
def Print_ConfigurationInfo(logger=CreateLogger, Dict_Conf=[], FolderName=[], List_FileName=[]):
    Temp_FuncState = "是"
    if Dict_Conf["sw_Sorting"]: Temp_FuncState = " 1.ID升序 -> 2.时间升序"
    else: Temp_FuncState = "无排序"
    logger.info(f"排序方式: {Temp_FuncState}")

    if Dict_Conf["rm_Duplicate"]: Temp_FuncState = "是"
    else: Temp_FuncState = "否"
    logger.info(f"是否去重: {Temp_FuncState}")

    if Dict_Conf["kp_Duplicate"] == 'first': Temp_FuncState = "最早(first)"
    elif Dict_Conf["kp_Duplicate"] == 'last': Temp_FuncState = "最新(last)"
    logger.info(f"若去重，则保留数据类型为: {Temp_FuncState}")

    if Dict_Conf["rm_Fail"]: Temp_FuncState = "去除"
    else: Temp_FuncState = "保留"
    logger.info(f"Fail数据处理方式: {Temp_FuncState}")

    if Dict_Conf["rm_Pass"]: Temp_FuncState = "去除"
    else: Temp_FuncState = "保留"
    logger.info(f"Pass数据处理方式: {Temp_FuncState}")

    if Dict_Conf["sw_SearchType2"]: Temp_FuncState = "是"
    else: Temp_FuncState = "否"
    logger.info(f"是否开启后缀括号编号区分的副本格式检索: {Temp_FuncState}")

    if Dict_Conf["rm_Tab"] and Dict_Conf["rm_FuseIDTab"]: Temp_FuncState = "删除所有数据制表位后缀"
    elif Dict_Conf['rm_Tab'] and not Dict_Conf["rm_FuseIDTab"]: Temp_FuncState = "除“Fuse ID”列数据外的其他数据删除制表位后缀"
    else: Temp_FuncState = "保留原始数据格式"
    logger.info(rf"是否清洗数据: {Temp_FuncState}")

    if Dict_Conf["sw_ToXLSX"]: Temp_FuncState = "是"
    else: Temp_FuncState = "否"
    logger.info(f"是否输出汇总不同测试项数据的XLSX文件: {Temp_FuncState}")

    if Dict_Conf["sw_PlotNorm"]: Temp_FuncState = "是"
    else: Temp_FuncState = "否"
    logger.info(f"是否绘制正态分布曲线: {Temp_FuncState}")

    logger.info(f"若绘制正态分布曲线，则使用的数据来源为: {FolderName[Dict_Conf["sw_DirData4CPK"]]}\n")

    logger.warning(f"注意！请确认是否删除Image或其他检测站位的QC和MTK的LSC数据！\n")

#======================================================================# << Function end