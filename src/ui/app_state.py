"""
app_state：頁面清單(中文名 + 圖示)與側邊導覽順序。

圖示名稱對應 src/ui/fluent_icons_data.py(Fluent UI System Icons，MIT 授權)。
2026/11 起不再使用 emoji：emoji 在不同電腦的字型下大小與顏色不一致，深色模式也無法換色。
"""
# (中文名稱, 圖示名稱)
PAGES = [
    ("首頁", "home"),
    ("快速登打", "entry"),
    ("紀錄管理", "records"),
    ("統計分析", "stats"),
    ("設定", "settings"),
]
