r"""
產生 src/ui/fluent_icons_data.py（Fluent UI System Icons，MIT 授權）。

用法：
  1. 從 https://unpkg.com/@fluentui/svg-icons/icons/<名稱>.svg 下載下方 MAP 列出的 SVG 到一個資料夾。
  2. .venv\Scripts\python.exe tools/gen_fluent_icons.py <SVG資料夾> src/ui/fluent_icons_data.py
新增圖示時：在 MAP 加一行（程式用的名稱 → Fluent 檔名），重新下載並執行。
"""
import pathlib, re, sys
src = pathlib.Path(sys.argv[1]); out = pathlib.Path(sys.argv[2])
MAP = {
 "home":"home_24_regular","entry":"edit_24_regular","records":"text_bullet_list_ltr_24_regular",
 "stats":"data_bar_vertical_24_regular","settings":"settings_24_regular","save":"save_24_regular",
 "clear":"eraser_24_regular","refresh":"arrow_clockwise_24_regular","edit":"edit_24_regular",
 "delete":"delete_24_regular","export":"arrow_download_24_regular","add":"add_24_regular",
 "close":"dismiss_24_regular","folder":"folder_open_24_regular","import":"arrow_import_24_regular",
 "database":"database_24_regular","backup":"archive_24_regular","reminder":"alert_badge_24_regular",
 "keyword":"tag_24_regular","report":"document_text_24_regular","filter_clear":"filter_dismiss_24_regular",
 "apply":"checkmark_24_regular","light":"weather_sunny_24_regular","dark":"weather_moon_24_regular",
 "prev":"chevron_left_24_regular","next":"chevron_right_24_regular","search":"search_24_regular",
 "info":"info_24_regular","warning":"warning_24_regular","app":"clipboard_task_list_ltr_24_filled",
 "chevron_down":"chevron_down_24_regular",
}
lines = ['"""',
 "Fluent UI System Icons（微軟開源，MIT 授權）的 SVG 路徑資料。",
 "",
 "來源：@fluentui/svg-icons 1.1.345（https://github.com/microsoft/fluentui-system-icons）",
 "授權：MIT License, Copyright (c) 2020 Microsoft Corporation —— 全文見專案根目錄 THIRD_PARTY_NOTICES.md。",
 "",
 "內嵌成 Python 字串（不放外部檔案），打包時不需額外設定 datas。",
 "SVG 原檔沒有填色；顯示時由 src/ui/icons.py 依主題注入顏色。",
 "由 tools/gen_fluent_icons.py 產生，請勿手動修改。",
 '"""',
 "from __future__ import annotations", "", "SVG: dict[str, str] = {"]
for key, name in MAP.items():
    svg = (src / f"{name}.svg").read_text(encoding="utf-8").strip()
    assert svg.startswith("<svg") and "<script" not in svg and "href" not in svg, name
    svg = re.sub(r"\s+", " ", svg)
    lines.append(f"    # {name}")
    lines.append(f"    {key!r}: {svg!r},")
lines.append("}"); lines.append("")
out.write_text("\n".join(lines), encoding="utf-8"); print(len(MAP), "icons ->", out)
