"""
Update: 2025.10.21
设置中英对照Map用于GUI对应显示中文
"""

SECTION_NAME = {
    "Directory": "工作目录",
    "Setting":   "常规设置",
    "Header":  "高级选项",
    "Switch":  "其他功能",
}

KEY_NAME = {
    ("Directory", "dir_load"): "原始数据路径",
    ("Directory", "dir_save"): "结果导出路径",

    ("Setting", "enable_sorting"): "根据ID和时间升序排列",
    ("Setting", "remove_duplicate"): "相同ID数据去重",
    ("Setting", "keep_duplicate"): "相同ID保留最新或最早数据",
    ("Setting", "remove_fail"): "删除fail数据",
    ("Setting", "remove_pass"): "删除pass数据",
    ("Setting", "remove_nullid"): "删除空ID数据",
    ("Setting", "remove_nullcol"): "删除空列",
    ("Setting", "remove_nullrow"): "删除空行",
    ("Setting", "remove_tab"): "删除数据的制表位后缀",
    ("Setting", "remove_fuseidtab"): "删除“Fuse ID”列数据的制表位后缀",

    ("Header", "id"): "ID表头",
    ("Header", "time"): "时间表头",
    ("Header", "result"): "结果表头",

    ("Switch", "switch_searchtype2"): "开启后缀括号格式检索",
    ("Switch", "switch_toxlsx"): "输出汇总XLSX文件",
    ("Switch", "switch_calculatecpk_savedata"): "导出计算CPK的测试项数据",
    ("Switch", "switch_plotnormaldistribution"): "绘制正态分布图",
    ("Switch", "switch_dirdataforcpk"): "用于计算CPK的数据来源",
}
