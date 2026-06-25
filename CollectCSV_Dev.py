"""
@PERRY
Bulid: 2024.09
Update: 2025.12.16
Version: Ver 1.9.4
Description: 在指定目录下搜索符合命名匹配规则的CSV数据文件进行数据的合并、筛选、计算CPK与结果输出.
env: Python3.12.1/UTF-8/64-bit
pip install: numpy/pandas/openpyxl/matplotlib/scipy/rich
"""
import os
import sys
import re
import datetime
import time
import glob
import configparser
import json
import pandas as pd
import numpy as np
import openpyxl

from a_Funcs import PERRY_Func as gpkf
from a_Funcs import PERRY_Data2Report as gpk_d2r
# import Mapping as gpk_map

def CollectCSV_task():
    """在指定目录下搜索符合命名匹配规则的CSV数据文件进行数据的合并、筛选、计算CPK与结果输出。"""
    # 记录开始时间
    curTime = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    start_time = time.time()
    # 程序运行提示/时间戳/分割线
    num_SplitLine = 100
    print("\nProgram starts running...")
    print(f"Time stamp: {curTime}")
    print("*"*num_SplitLine + "  BEGIN")
    #################################################################################################### CODE BEGIN
    # ====================================================================== # Configuration information.
    # 文件编码格式：Encoding = "UTF-8"/"GB2312"
    EncodingFormat = "GB2312"
    EncodingFormat_2 = "UTF-8"

    # 配置信息文件名称 含扩展名
    FileName_INI = "_1_Configurations.ini"
    FileName_JSON = "_2_CSVFiles.json"

    # 使用文件夹区分数据处理不同阶段的输出
    FolderName = ["S1_Merged", "S2_Filtered", "S3_CPK"]

    # 正则表达式
    Pattern_ProjectName = r"[FMNPRTW]{1}[0-9AB]{1}[0-9]{1}[AFMPSY]{1}[AC-EHILMP-TV-Z]{1}[0-9]{2}"
    Pattern_ToRemove = r"^[a-zA-Z]*_|"+Pattern_ProjectName+r"_"+r"|DoThink_|_[0-9]{8}_[0-9]{6}$"

    # 获取当前文件夹路径 同时赋值JSON和INI文件路径
    Folder_Cur = Folder_Cur = os.path.dirname(os.path.abspath(sys.argv[0]))
    Path_JSON = os.path.join(Folder_Cur, FileName_JSON)
    Path_INI = os.path.join(Folder_Cur, FileName_INI)

    # 从JSON文件中读取目标数据文件名称
    with open(Path_JSON, 'r') as file:
        data = json.load(file)
    List_FileName = data['FileName_TestItem']
    Dict_SheetName = data['SheetName_GoldenReport']

    # 实例化ConfigParser对象
    conf = configparser.ConfigParser(inline_comment_prefixes=(';', '#'))
    # 从INI文件中读取相关配置信息
    try:
        # 先尝试 GB2312
        with open(Path_INI, 'r', encoding=EncodingFormat) as f:
            conf.read_file(f)
    except UnicodeDecodeError:
        # 失败再用 UTF-8
        with open(Path_INI, 'r', encoding=EncodingFormat_2) as f:
            conf.read_file(f)
    # conf.read(Path_INI)
    # 数据处理设置
    Dir_Load = conf['Directory']['Dir_Load'] # 数据文件 >> 加载路径
    Dir_Save = conf['Directory']['Dir_Save'] # 数据文件 << 输出路径
    Dict_kwargs_setting = {
        "str_ID": conf.get('Header','ID'),
        "str_Time": conf.get('Header','Time'),
        "str_Result": conf.get('Header','Result'),
        "kp_Duplicate": conf.get('Setting','Keep_Duplicate'),
        "sw_Sorting": conf.getboolean('Setting','Enable_Sorting'),
        "rm_Duplicate": conf.getboolean('Setting','Remove_Duplicate'),
        "rm_Fail": conf.getboolean('Setting','Remove_Fail'),
        "rm_Pass": conf.getboolean('Setting','Remove_Pass'),
        "rm_NullID": conf.getboolean('Setting','Remove_NullID'),
        "rm_NullCol": conf.getboolean('Setting','Remove_NullCol'),
        "rm_NullRow": conf.getboolean('Setting','Remove_NullRow'), 
        "rm_Tab": conf.getboolean('Setting','Remove_Tab'), 
        "rm_FuseIDTab": conf.getboolean('Setting','Remove_FuseIDTab')
        }
    # 功能开关设置
    Dict_kwargs_switch = {
        "sw_SearchType2": conf.getboolean('Switch','Switch_SearchType2'), 
        "sw_ToXLSX": conf.getboolean('Switch','Switch_ToXLSX'), 
        "sw_CalculateCPK_SaveData": conf.getboolean('Switch','Switch_CalculateCPK_SaveData'), 
        "sw_PlotNorm": conf.getboolean('Switch','Switch_PlotNormalDistribution'), 
        "sw_DirData4CPK": conf.getint('Switch','Switch_DirDataForCPK'),
        "sw_GoldenReport": conf.getboolean('Switch','Switch_GoldenReport'),
    }
    # 项目信息配置
    Dict_kwargs_ProjectInfo = {
        "PN_Client": conf.get('ProjectInfo','ProjectName_Client'), 
        "ProjectStage": conf.get('ProjectInfo','ProjectStage_Client')
    }
    # 表头信息配置
    Dict_kwargs_Header = {
        "ID": conf.get('Header','ID'), 
        "time": conf.get('Header','time'), 
        "result": conf.get('Header','result'), 
        "MTKLSC_Header": conf.getint('Header','MTKLSC_Header'), 
    }
    # Golden报告信息
    Dict_kwargs_GoldenReport = {
        "Report_Path": conf.get('GoldenReprotInfo','Report_Path'), 
        "Summary_Type": conf.getint('GoldenReprotInfo','Summary_Type'), 
        "Summary_Num": conf.getint('GoldenReprotInfo','Summary_Num'), 
    }

    #### Check Settings 
    if Dict_kwargs_switch["sw_GoldenReport"]:

        # 检查并抛出异常
        if not all(value in List_FileName for value in Dict_SheetName.values() if value != ''):
            missing_values = [value for value in Dict_SheetName.values() 
                            if value != '' and value not in List_FileName]
            raise ValueError(f"PERRY Warning: GS数据{missing_values}未进行汇总，请Check JSON配置文件！")

    # ====================================================================== # Setting logger.

    # 检查程序本次运行的数据输出路径是否存在 否则创建
    Dir_Save = rf"{Dir_Save}\Collected_{curTime}"
    if not os.path.exists(Dir_Save):
        os.makedirs(Dir_Save)

    # 调用函数 >>> 创建logger用于输出信息到终端与Log文件
    logger = gpkf.CreateLogger(Dir_Log=Dir_Save, FileName_Log="RunningInfo")
    # 输出配置信息至Log文件
    logger.debug("="*num_SplitLine + " Configutations")
    logger.debug("-"*num_SplitLine + " PATH")
    logger.debug(f"Load = {Dir_Load}")
    logger.debug(f"Save = {Dir_Save}")
    logger.debug("-"*num_SplitLine + " SETTING")
    for key, value in Dict_kwargs_setting.items():
        logger.debug(f"{key} = {value}")
    logger.debug("-"*num_SplitLine + " SWITCH")
    for key, value in Dict_kwargs_switch.items():
        logger.debug(f"{key} = {value}")
    logger.debug("-"*num_SplitLine + " HEADER")
    for key, value in Dict_kwargs_Header.items():
        logger.debug(f"{key} = {value}")
    logger.debug("-"*num_SplitLine + " PROJECT INFO")
    for key, value in Dict_kwargs_ProjectInfo.items():
        logger.debug(f"{key} = {value}")
    logger.debug("-"*num_SplitLine + " FILENAME")
    for DataFile in List_FileName:
        logger.debug(f"Data filename = \"{DataFile}\"")
    logger.debug(f"Number of target filename = {len(List_FileName)}")

    # ====================================================================== # Collect and merge.
    # 将MTKLSC数据的TXT文件格式转换为CSV格式
    Str_MTKLSC = "resultssummary"
    if Str_MTKLSC in List_FileName:
        logger.info("="*num_SplitLine + " TXT to CSV..")
        Path_TXTFiles = glob.glob(rf'{Dir_Load}\**\{Str_MTKLSC}*.txt', recursive=True)
        logger.info(gpkf.MTKLSC2CSV(Path_TXTFiles, Header=Dict_kwargs_Header["MTKLSC_Header"], logger=logger))

    # 创建空List用于储存若干DF数据变量和文件路径
    List_DF = []
    List_Path = []

    # 依次对所要收集的若干数据文件进行收集与处理
    logger.info("="*num_SplitLine + " Collect & Process..")
    logger.info(f"> Folder created: {Dir_Save}")

    # 调用函数 >>> 初始化搜索器（在循环外部）
    file_searcher = gpkf.EfficientFileSearcher(Dir_Load)
    # 使用批量搜索（如果Item之间没有依赖关系）
    all_results = file_searcher.find_multiple_items(List_FileName, Dict_kwargs_switch["sw_SearchType2"])

    for FileName_Load in List_FileName:
        logger.info("-"*num_SplitLine + f" Searching \"{FileName_Load}\"")
        # 定义输出文件名称格式
        if FileName_Load[0] != "_":
            FileName_Save = f"ALL_{FileName_Load}_{curTime}"
        else:
            FileName_Save = f"ALL{FileName_Load}_{curTime}"


        # 获取所有匹配目标文件名称的文件路径 >>> 注意文件名称后缀匹配规则!! >>> 耗时较长!
        Path_ExcelFiles = []

        # Path_ExcelFiles += glob.glob(rf'{Dir_Load}\**\*{FileName_Load}.csv', recursive=True)
        # # 开启：副本格式的CSV文件进行汇总 即针对括号后缀区分同名CSV文件情况进行汇总
        # if Dict_kwargs_switch["sw_SearchType2"]:
        #     Path_ExcelFiles += glob.glob(rf'{Dir_Load}\**\*{FileName_Load} (*).csv', recursive=True)

        # 使用缓存的搜索方法 - 这里会很快！
        Path_ExcelFiles = file_searcher.find_item_files(FileName_Load, Dict_kwargs_switch["sw_SearchType2"])

        # 输出根据匹配规则所检索到的数据文件路径信息 >>> 如果没有找到则抛出ERROR
        if not len(Path_ExcelFiles):
            logger.error(f"No file matching the \"{FileName_Load}\".")
            logger.error("Please check the CSV file name.")
            raise ValueError(f"There is no file matching the \"{FileName_Load}\" file name.")
        for Pfs in Path_ExcelFiles[:]:
            logger.info(f"> Found: {Pfs}")
        logger.info(f"> {len(Path_ExcelFiles)} files matching the name rule were found.")

        # 调用函数 >>> 将分散在不同位置的同类型数据进行合并与处理!!!
        logger.info("."*num_SplitLine + " Processing")
        success, result = gpkf.MergeData(Path_ExcelFiles, ECD=EncodingFormat, logger=logger, **Dict_kwargs_setting)
        if success:
            df_All = result
        else:
            raise Exception(result)

        # 检查路径是否存在 否则创建
        Dir_S1_Merged = rf"{Dir_Save}\{FolderName[0]}"
        Dir_TempPath = rf"{Dir_S1_Merged}\{FileName_Save}.csv"
        if not os.path.exists(Dir_S1_Merged):
            os.makedirs(Dir_S1_Merged)
            logger.info(f"> Folder created: {Dir_S1_Merged}")
        # 输出数据至CSV文件
        df_All.to_csv(Dir_TempPath, index=False, encoding=EncodingFormat)
        logger.info(f"> CSV saved: {FileName_Save}.csv\n")

        # 将收集的DF数据和文件路径储存在List中
        List_DF.append(df_All)
        List_Path.append(Dir_TempPath)

    # 调用函数 >>> 获取文件夹中所有CSV文件名
    ProjectName = gpkf.Get_ProjectName(Dir_CSVFolder=Dir_S1_Merged, Pattern=Pattern_ProjectName, logger=logger)
    if ProjectName == "":
        FileName_S1 = rf"{Dir_S1_Merged}\0_Merged_{curTime}"
    else:
        FileName_S1 = rf"{Dir_S1_Merged}\0_{ProjectName}_Merged_{curTime}"
    # 调用函数 >>> 将若干CSV数据文件整合成1个XLSX文件
    if Dict_kwargs_switch["sw_ToXLSX"]:
        logger.info("-"*num_SplitLine + f" Output XLSX")
        gpkf.SummaryCSV(Dir_CSVFolder=Dir_S1_Merged, Path_Output=FileName_S1, 
                        Pattern_ToRemove=Pattern_ToRemove, logger=logger)
    else: logger.warning("The function of aggregating multiple CSV files into one XLSX file is not enabled\n")

    # ====================================================================== # Filter data by ID.
    logger.info("="*num_SplitLine + " Filtering..")
    # 检查路径是否存在 否则创建
    Dir_S2_Filtered = rf"{Dir_Save}\{FolderName[1]}"
    if not os.path.exists(Dir_S2_Filtered):
        os.makedirs(Dir_S2_Filtered)
        logger.info(f"> Folder created: {Dir_S2_Filtered}")
    logger.info("-"*num_SplitLine + " Saving..")

    # 调用函数 >>> 筛选交集ID
    ser_Filter = gpkf.FilterDataID(List_DF, Dict_kwargs_setting["str_ID"])
    Str_FN_Filter = f"Filter_{curTime}"
    # 输出交集ID至CSV文件
    ser_Filter.to_csv(rf"{Dir_S2_Filtered}\{Str_FN_Filter}.csv", index=False, encoding=EncodingFormat)
    logger.info(f"> CSV saved: {Str_FN_Filter}.csv")

    # 首行插入空行用于筛选规格信息
    empty_row = pd.DataFrame({col: [np.nan] for col in ser_Filter.columns})
    ser_Filter = pd.concat([empty_row, ser_Filter], ignore_index=True)

    # 基于交集ID依次针文件中的数据进行筛选
    for i, df in enumerate(List_DF):
        df = df[df[Dict_kwargs_setting["str_ID"]].isin(ser_Filter[Dict_kwargs_setting["str_ID"]])]
        # 定义输出文件名称格式
        if List_FileName[i][0] != "_":
            Str_FileName = f"Filtered_{List_FileName[i]}_{curTime}"
        else:
            Str_FileName = f"Filtered{List_FileName[i]}_{curTime}"
        # 输出经过筛选的数据至CSV文件
        df.to_csv(rf"{Dir_S2_Filtered}\{Str_FileName}.csv", index=False, encoding=EncodingFormat)
        logger.info(f"> CSV saved: {Str_FileName}.csv")

    # 调用函数 >>> 获取文件夹中所有CSV文件名
    ProjectName = gpkf.Get_ProjectName(Dir_CSVFolder=Dir_S2_Filtered, Pattern=Pattern_ProjectName, logger=logger)
    if ProjectName == "":
        FileName_S2 = rf"{Dir_S2_Filtered}\0_Filtered_{curTime}"
    else:
        FileName_S2 = rf"{Dir_S2_Filtered}\0_{ProjectName}_Filtered_{curTime}"
    # 调用函数 >>> 将若干CSV数据文件整合成1个XLSX文件
    if Dict_kwargs_switch["sw_ToXLSX"]:
        logger.info("-"*num_SplitLine + f" Output XLSX")
        gpkf.SummaryCSV(Dir_CSVFolder=Dir_S2_Filtered, Path_Output=FileName_S2, 
                        logger=logger)
    else: logger.warning("The function of aggregating multiple CSV files into one XLSX file is not enabled\n")

    # ====================================================================== # Calculate CPK and output.
    logger.info("="*num_SplitLine + " Calculating CPK..")
    # 用于计算CPK的数据目录路径
    Dir_DataForCPK = rf"{Dir_Save}\{FolderName[Dict_kwargs_switch['sw_DirData4CPK']]}"
    # 检查路径是否存在 否则创建
    Dir_S3_CPK = rf"{Dir_Save}\{FolderName[2]}"
    if not os.path.exists(Dir_S3_CPK):
        os.makedirs(Dir_S3_CPK)
        logger.info(f"> Folder created: {Dir_S3_CPK}")

    # 调用函数 >>> 读取CSV文件路径与文件名称
    List_ID, List_Spec, List_Data, List_CSVNames = gpkf.Get_CSVDataAndNames(
        Dir_DataForCPK, str_ID1='Camera ID', str_ID2='Fuse ID', Str_Filter=Str_FN_Filter, logger=logger)

    # 依次对符合要求的csv文件数据进行处理
    df_CPK = pd.DataFrame()
    List_CSV = []
    List_SheetName = []
    for i, (Name, df_ID, df_Data) in enumerate(zip(List_CSVNames, List_ID, List_Data)):
        # 处理CSV文件名称 利用正则表达式简化名称用于Sheet命名
        ProcessCSVName = os.path.splitext(Name)[0]
        ProcessCSVName = re.sub(Pattern_ToRemove, '', ProcessCSVName)
        ProcessCSVName = re.sub(r'_[0-9]{8}_[0-9]{6}$', '', ProcessCSVName)
        List_SheetName.append(ProcessCSVName)
        # 调用函数 >>> 计算CPK并绘制正态分布图 (可选功能 -> 绘制正态分布图)
        df = gpkf.Process_CSVData(filename=Name, df_Data=df_Data, 
                                SW_Plot=Dict_kwargs_switch["sw_PlotNorm"], Dir_SaveFig=Dir_S3_CPK, FiguresFolderName=ProcessCSVName, 
                                logger=logger)
        logger.info(f"> CPK Calculated: \"{ProcessCSVName}\"")
        df_CPK = pd.concat([df_CPK, df], ignore_index=True)
        # 删除测试数据的规格信息并将dtype设置为Float并与ID数据合并
        df_Data.drop(index=[0, 1, 2], inplace=True)
        # 调用函数 >>> 转换百分比数据
        gpkf.convert_percentage_columns(df_Data)
        df_Data = df_Data.astype(float)
        df_CSV = pd.concat([df_ID, df_Data], axis=1)
        List_CSV.append(df_CSV)

    if len(List_CSV):
        # 使用 ExcelWriter 将多个 DataFrame 保存到不同的工作表apply
        Dir_TempPath = rf"{Dir_S3_CPK}\{ProjectName}_CPK_{curTime}.xlsx"
        with pd.ExcelWriter(Dir_TempPath, engine='openpyxl') as writer:
            # 将Summary信息保存至工作表 设置sheet标签填充色
            SheetName_Summary = "Summary"
            logger.info(f"> Write CPK sheet: {SheetName_Summary}")
            df_CPK.to_excel(writer, sheet_name=SheetName_Summary, index=False)
            writer.book[SheetName_Summary].sheet_properties.tabColor = '00b050'

            # 设置CPK（第3列）的条件格式（便于Check CPK是否OK）
            # 设置单元格字体和填充色样式
            logger.info("Setting exccel conditional format(CPK column)...")
            font_blank = openpyxl.styles.Font(color='000000')           # 黑色字体
            fill_blank = openpyxl.styles.PatternFill(fill_type=None)    # 无填充
            font_range = openpyxl.styles.Font(color='9c0006')           # 9c0006字体
            fill_range = openpyxl.styles.PatternFill(start_color='ffc7ce', end_color='ffc7ce', fill_type='solid')  # ffc7ce填充
            # 找到要加规则的列（这里假设是第 3 列，即 C 列）
            col_letter = openpyxl.utils.get_column_letter(3)            # 改成你需要的列
            col_range  = f'{col_letter}2:{col_letter}{writer.sheets[SheetName_Summary].max_row}'  # 从第 2 行开始略过表头
            # 规则 1：空值 → 黑色字体 + 无填充 + stopIfTrue
            rule_blank = openpyxl.formatting.rule.FormulaRule(
                formula=[f'ISBLANK({col_letter}2)'], font=font_blank, fill=fill_blank)
            rule_blank.stopIfTrue = True                                # 关键：满足即终止后续规则
            writer.sheets[SheetName_Summary].conditional_formatting.add(col_range, rule_blank)
            # 规则 2：-1.33 <= 值 <= 1.33 → 9c0006字体 + ffc7ce填充
            rule_range = openpyxl.formatting.rule.FormulaRule(
                formula=[f'AND({col_letter}2>=-1.33, {col_letter}2<=1.33)'], font=font_range, fill=fill_range)
            writer.sheets[SheetName_Summary].conditional_formatting.add(col_range, rule_range)

            # 调整列宽（美化Summary sheet界面） 模组字号11
            logger.info(f"Adjusting column width({SheetName_Summary} sheet)...")
            padding = -0.7
            for col in writer.sheets[SheetName_Summary].columns:
                max_length = 0
                col_letter = openpyxl.utils.get_column_letter(col[0].column)  # 列字母
                for cell in col:
                    if cell.value:
                        # 中文算 2 字符，英文算 1
                        length = sum(2 if ord(c) > 127 else 1 for c in str(cell.value))
                        max_length = max(max_length, length)
                writer.sheets[SheetName_Summary].column_dimensions[col_letter].width = max_length + padding

            logger.info(f"Saving...")

        # 设置单元格格式
        logger.info("Setting cell style...")
        gpkf.SetCellsFont(Dir_XLSX=Dir_TempPath, List_SheetName=[SheetName_Summary], 
                          Font_Name="Times New Roman", Font_Size=11 ,BorderSideStyle='thin')

        # 调用函数 >> 合并A列相同连续单元格
        logger.info("Merging column A with consecutive identical cells...")
        gpkf.MergeCommonCells(Path_XLSX=Dir_TempPath, SheetName="Summary", Column="A", StartRow=1)

        if Dict_kwargs_switch["sw_CalculateCPK_SaveData"]:
            # 调用函数 >> 输出CPK报告格式Sheet的详细数据
            logger.info("Start to output CPK report...")
            gpk_d2r.AACO_CPKSheet(Path_CPKFile=Dir_TempPath, 
                            List_SheetName=List_SheetName, List_Spec=List_Spec, List_CSV=List_CSV, PN_AAC=ProjectName, 
                            **Dict_kwargs_ProjectInfo, 
                            logger=logger)

        logger.info(f"> XLSX saved: {Dir_TempPath}\n")

    # ====================================================================== # Calculate CPK and output.
    if Dict_kwargs_switch["sw_GoldenReport"]:
        logger.info("="*num_SplitLine + " Processing Golden Report..")
        Path_GRTemplate = r"D:\CCM-00-R094-A9 Golden挑选报告_Vx.xlsx"
        GoldenReport = gpk_d2r.GoldenReportGenerator(Dir_CSV=Dir_S2_Filtered, Path_GRTemplate=Path_GRTemplate, 
                                                     MAP_SheetName=Dict_SheetName, 
                                                     num_Set=2, 
                                                     logger=logger)
        GoldenReport.SelectSamples(TimeStamp=curTime)
        GoldenReport.Process_GoldenReport(PN_Client=Dict_kwargs_ProjectInfo["PN_Client"], PN_AAC=ProjectName, TimeStamp=curTime)

    # ====================================================================== # Configurations.
    logger.info("="*num_SplitLine + " Configurations.")

    # 配置信息
    Dict_Conf = Dict_kwargs_setting
    Dict_Conf.update(Dict_kwargs_switch)
    # 调用函数 >> 输出数据汇总的配置信息
    gpkf.Print_ConfigurationInfo(logger=logger, Dict_Conf=Dict_Conf, FolderName=FolderName)

    #################################################################################################### CODE END
    # 记录当前时间并输出程序运行耗时
    end_time = time.time()
    print("*"*num_SplitLine + " >> END")
    logger.info("Program running completed.")
    logger.info(f"Program run time: {round(end_time-start_time, 3)} Seconds")
    logger.info("Congratulations! :]\n")

if __name__ == "__main__":
    CollectCSV_task()
    print("This is main~")
    os.system("pause") # 保持窗口打开便于查看打印信息 仅限Windows