"""驗證打包後的 exe 是否真的含有首頁日期功能(讀取 onefile 內的 home_page)。

執行： python tests/_verify_build_contains.py "dist\\OQC攜帶版\\OQC紀錄表登打小幫手.exe"
不修改任何正式檔案，僅在記憶體中解壓 PyInstaller 封存檔檢查。
"""
import io
import os
import sys

from PyInstaller.archive.readers import CArchiveReader, ZlibArchiveReader


def main() -> int:
    exe = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        "dist", "OQC攜帶版", "OQC紀錄表登打小幫手.exe")
    if not os.path.exists(exe):
        print("找不到檔案:", exe)
        return 2

    archive = CArchiveReader(exe)
    names = [k for k in archive.toc if k.lower().endswith(".pyz")]
    print("PYZ 項目:", names or "(無)")
    if not names:
        return 3
    pyz = archive.open_embedded_archive(names[0])
    target = [n for n in pyz.toc if n.endswith("home_page")]
    print("home_page 進入點:", target[:1] or "(無)")
    if not target:
        return 4
    value = pyz.extract(target[0])

    def code_text(co) -> str:
        """遞迴收集 code object 內所有常數與名稱(函式名在 co_names/co_consts 內)。"""
        parts = []
        stack = [co]
        while stack:
            cur = stack.pop()
            for const in getattr(cur, "co_consts", ()):
                parts.append(repr(const))
                if hasattr(const, "co_code"):
                    stack.append(const)
            parts.extend(getattr(cur, "co_names", ()))
            parts.extend(getattr(cur, "co_varnames", ()))
        return "\n".join(parts)

    source = code_text(value) if hasattr(value, "co_code") else repr(value)

    for token in ("refresh_today", "refresh_latest", "MAX_TABLE_ROWS",
                  "goto_today", "已刷新", "最近日期", "指定",
                  "區間數量合計", "區間箱數合計"):
        print(f"  {token!r:20} -> {'OK' if token in source else 'MISSING'}")

    ok = all(t in source for t in
             ("refresh_today", "refresh_latest", "MAX_TABLE_ROWS", "已刷新",
              "goto_today", "最近日期", "區間數量合計", "區間箱數合計"))
    print("EXE 含首頁新功能" if ok else "EXE 缺少首頁新功能")

    # --- 數量/箱數輸入框元件(修正「打不進數字/上下鈕失效」必須存在) ---
    entry = [n for n in pyz.toc if n.endswith("entry_page")]
    number_box = [n for n in pyz.toc if n.endswith("number_box")]
    print(f"  entry_page  : {entry[:1] or '(無)'}")
    print(f"  number_box  : {number_box[:1] or '(無)'}")

    nb_ok = bool(number_box)
    if nb_ok:
        nb_src = code_text(pyz.extract(number_box[0]))
        for token in ("NumberBox", "NumberEdit", "未填", "_step", "setValue"):
            hit = token in nb_src
            nb_ok &= hit
            print(f"    number_box {token!r:14} -> {'OK' if hit else 'MISSING'}")

    entry_ok = False
    if entry:
        ep_src = code_text(pyz.extract(entry[0]))
        entry_ok = "NumberBox" in ep_src and "setSpecialValueText" not in ep_src
        print(f"    entry_page 使用 NumberBox 且已移除 specialValueText -> "
              f"{'OK' if entry_ok else 'MISSING'}")

    ok &= nb_ok and entry_ok
    print("EXE 含新功能" if ok else "EXE 缺少新功能")

    # --- 數量 K / KK 顯示(helpers.format_qty + 各頁採用) ---
    helpers_mod = [n for n in pyz.toc if n.endswith("helpers") and "utils" in n]
    print(f"  helpers     : {helpers_mod[:1] or '(無)'}")
    fmt_ok = False
    if helpers_mod:
        hs = code_text(pyz.extract(helpers_mod[0]))
        fmt_ok = "format_qty" in hs and "KK" in hs
        print(f"    helpers 含 format_qty -> {'OK' if fmt_ok else 'MISSING'}")

    k_ok = fmt_ok
    for name in ("home_page", "records_page", "statistics_page", "entry_page",
                 "record_edit_dialog"):
        mod = [n for n in pyz.toc if n.endswith(name)]
        if not mod:
            print(f"    {name:20} -> (無此模組)")
            k_ok = False
            continue
        src = code_text(pyz.extract(mod[0]))
        hit = "format_qty" in src
        k_ok &= hit
        print(f"    {name:20} 使用 format_qty -> {'OK' if hit else 'MISSING'}")

    ok &= k_ok
    print("EXE 含數量 K/KK 顯示" if k_ok else "EXE 缺少數量 K/KK 顯示")

    # --- 介面最佳化 P0 / P1 / P2(2026/09/23) ---
    print("=== 介面最佳化 P0/P1/P2 ===")
    ui_ok = True

    def module_source(name: str) -> str:
        """取得指定模組的 bytecode 常數/名稱文字。

        優先精確比對 'src.ui.<name>' / 'src.utils.<name>' 等完整路徑，
        避免像 'theme' 這種短名誤抓到其他同尾字模組。
        """
        exact = [n for n in pyz.toc
                 if n == name or n.endswith("." + name)]
        mod = exact or [n for n in pyz.toc if n.endswith(name)]
        if not mod:
            print(f"    {name:26} -> (無此模組)")
            return ""
        return code_text(pyz.extract(mod[0]))

    # P0：表格共用樣式 + 卡片視覺層級 + 最後更新 + 筆數
    ts_src = module_source("src.ui.widgets.table_style")
    ts_ok = all(t in ts_src for t in
                ("setup_table", "fill_row", "make_item", "autosize"))
    print(f"    table_style(P0 表格共用)     -> {'OK' if ts_ok else 'MISSING'}")
    ui_ok &= ts_ok

    hp_src = module_source("src.ui.home_page")
    p0_tokens = ("CardValueHi", "setup_table", "fill_row", "MONO_COLS",
                 "_sync_update_label", "_sync_date_enabled", "count_lbl",
                 "empty_lbl")
    p0_ok = all(t in hp_src for t in p0_tokens)
    print(f"    home_page(P0)               -> {'OK' if p0_ok else 'MISSING'}")
    ui_ok &= p0_ok

    # P1：快捷篩選 / 排序 / 搜尋 / 分頁 / 快捷鍵
    p1_tokens = ("apply_quick_filter", "on_sort_changed", "_apply_search",
                 "goto_page", "PAGE_SIZE", "pager_shown",
                 "_on_search_debounce")
    p1_ok = all(t in hp_src for t in p1_tokens)
    print(f"    home_page(P1)               -> {'OK' if p1_ok else 'MISSING'}")
    ui_ok &= p1_ok

    # P2：Sidebar / Theme / Dark / DPI
    mw_src = module_source("src.ui.main_window")
    p2_tokens = ("SIDEBAR_WIDTH", "MIN_SIZE", "_mark_active_theme")
    p2_ok = all(t in mw_src for t in p2_tokens)
    print(f"    main_window(P2 Sidebar/DPI) -> {'OK' if p2_ok else 'MISSING'}")
    ui_ok &= p2_ok

    th_src = module_source("src.ui.theme")
    th_ok = all(t in th_src for t in
                ("CardValueHi", "CardSub", "QLabel#Hint", "QLabel#Brand",
                 "secondary", "QPushButton#ThemeBtn"))
    print(f"    theme(P0/P2 字級與色票)      -> {'OK' if th_ok else 'MISSING'}")
    ui_ok &= th_ok

    # records_page 的「—」空值一致化(P0-8)
    rp_src = module_source("src.ui.records_page")
    rp_ok = "setup_table" in rp_src and "—" in rp_src
    print(f"    records_page(P0-8 空值一致)  -> {'OK' if rp_ok else 'MISSING'}")
    ui_ok &= rp_ok

    ok &= ui_ok
    print("EXE 含介面最佳化 P0/P1/P2" if ui_ok else "EXE 缺少介面最佳化")

    # --- 2026/10 修正：登錄時間 / 跨日換日 / 首頁版面重構 ---
    print("=== 2026/10 修正（登錄時間／跨日換日／版面重構）===")
    oct_ok = True

    # 2026/11 DB 遷移：資料存在內建 SQLite；Excel 只剩匯入讀取與匯出新檔
    sq_src = module_source("src.services.sqlite_repository")
    sq_ok = all(t in sq_src for t in
                ("created_at", "SqliteRecordRepository", "list_export_rows",
                 "BEGIN IMMEDIATE", "OQCRecord"))
    print(f"    sqlite_repository(資料庫)    -> {'OK' if sq_ok else 'MISSING'}")
    oct_ok &= sq_ok

    import ast

    def has_code_object(src: str, name: str) -> bool:
        return f"<code object {name}" in src

    ex_src = module_source("src.services.excel_exporter")
    ex_ok = has_code_object(ex_src, "export_records") and "freeze_panes" in ex_src
    print(f"    excel_exporter(匯出新檔)     -> {'OK' if ex_ok else 'MISSING'}")
    oct_ok &= ex_ok

    es_src = module_source("src.services.excel_service")
    es_ok = (has_code_object(es_src, "iter_parsed_rows")
             and not has_code_object(es_src, "_write_record_at"))
    print(f"    excel_service(只剩唯讀解析)  -> {'OK' if es_ok else 'MISSING'}")
    oct_ok &= es_ok

    hp10_tokens = ("_check_day_rollover", "_today_marker", "showEvent",
                   "QHBoxLayout", "登錄時間")
    hp10_ok = all(t in hp_src for t in hp10_tokens)
    print(f"    home_page(換日/版面/欄位)    -> {'OK' if hp10_ok else 'MISSING'}")
    oct_ok &= hp10_ok
    _ = ast  # 保持 import 於本區塊可見（供未來擴充 AST 比對）

    # _today_marker 是「跨日不換日」的關鍵狀態，且 _check_day_rollover
    # 必須真的被定義成函式（bytecode 會出現 <code object ...>）
    rollover_ok = has_code_object(hp_src, "_check_day_rollover")
    print(f"    home_page(_check_day_rollover 存在) -> {'OK' if rollover_ok else 'MISSING'}")
    oct_ok &= rollover_ok

    ep_src = module_source("src.ui.entry_page")
    ep_ok = all(t in ep_src for t in
                ("created_at_edit", "_check_day_rollover", "_day_timer",
                 "focusInEvent", "_today_marker"))
    print(f"    entry_page(登錄時間/換日)    -> {'OK' if ep_ok else 'MISSING'}")
    oct_ok &= ep_ok

    sp_src = module_source("src.ui.settings_page")
    sp_ok = all(t in sp_src for t in
                ("change_db_location", "open_import_dialog", "backup_now",
                 "set_and_save"))
    print(f"    settings_page(資料庫設定)    -> {'OK' if sp_ok else 'MISSING'}")
    oct_ok &= sp_ok

    th10_ok = "Quick" in th_src and "CardValueHi" in th_src
    print(f"    theme(緊湊卡片/快捷鈕)       -> {'OK' if th10_ok else 'MISSING'}")
    oct_ok &= th10_ok

    # 全域跨日守門員：主視窗必須能通知所有頁面換日
    mw10_src = module_source("src.ui.main_window")
    mw10_ok = all(t in mw10_src for t in
                  ("_setup_day_guard", "check_day_rollover", "_day_marker",
                   "DAY_GUARD_MS"))
    print(f"    main_window(全域跨日)        -> {'OK' if mw10_ok else 'MISSING'}")
    oct_ok &= mw10_ok

    # 版本號(2026/10 新增)：exe 內必須真的含版本模組與各處顯示
    ver_src = module_source("src.version")
    mw_ver_src = module_source("src.ui.main_window")
    set_ver_src = module_source("src.ui.settings_page")
    ver_ok = (all(t in ver_src for t in
                  ("__version__", "BUILD_DATE", "CHANGELOG",
                   "window_title", "version_text", "version_with_date"))
              and all(t in mw_ver_src for t in
                      ("window_title", "BrandVersion", "addPermanentWidget"))
              and all(t in set_ver_src for t in
                      ("version_with_date", "changelog_text")))
    print(f"    版本號(version.py)           -> {'OK' if ver_ok else 'MISSING'}")
    oct_ok &= ver_ok

    # 統計頁「件數 vs 箱數」：需有獨立卡片標題與新的 service 方法
    st_src = module_source("src.ui.statistics_page")
    sv_src = module_source("src.services.statistics_service")
    box_ok = (all(t in st_src for t in
                  ("出口箱數", "國內箱數", "stats_period",
                   "exp_box", "dom_box"))   # 2026/11 統計改善：改依統計期間
              and all(t in sv_src for t in
                      ("box_count_by_shipment", "this_month_box_export",
                       "this_month_box_domestic")))
    print(f"    統計(件數/箱數分離)          -> {'OK' if box_ok else 'MISSING'}")
    oct_ok &= box_ok

    # 2026/11 統計改善第 3 天：匯出統計 Excel
    sx_src = module_source("src.services.statistics_exporter")
    sx_ok = (all(t in sx_src for t in
                 ("build_snapshot", "write_workbook", "default_filename",
                  "運送方式", "合併的寫法"))
             and all(t in st_src for t in
                     ("匯出統計", "export_statistics", "build_snapshot")))
    print(f"    統計匯出 Excel               -> {'OK' if sx_ok else 'MISSING'}")
    oct_ok &= sx_ok

    ok &= oct_ok
    print("EXE 含 2026/10 修正" if oct_ok else "EXE 缺少 2026/10 修正（過期版本，請重新打包）")

    # --- 日期年份防呆(2026/09/23 年份跳 2027 災情) ---
    print("=== 日期年份防呆 SafeDateEdit ===")
    date_ok = True

    sde_src = module_source("src.ui.widgets.safe_date_edit")
    if not sde_src:
        print("    safe_date_edit              -> MISSING")
        date_ok = False
    else:
        for token in ("SafeDateEdit", "wheelEvent", "keyPressEvent",
                      "Key_PageUp", "Key_PageDown", "show_date_faithfully",
                      "apply_plausible_range"):
            hit = token in sde_src
            date_ok &= hit
            print(f"    safe_date_edit {token!r:22} -> {'OK' if hit else 'MISSING'}")

    widgets_src = module_source("src.ui.widgets")
    w_ok = "SafeDateEdit" in widgets_src
    date_ok &= w_ok
    print(f"    widgets 匯出 SafeDateEdit     -> {'OK' if w_ok else 'MISSING'}")

    for name in ("src.ui.entry_page", "src.ui.record_edit_dialog"):
        src = module_source(name)
        hit = "SafeDateEdit" in src
        date_ok &= hit
        print(f"    {name:26} 使用 -> {'OK' if hit else 'MISSING'}")

    h_src = module_source("src.utils.helpers")
    h_ok = all(t in h_src for t in
               ("plausible_date_window", "is_plausible_date", "record_date"))
    date_ok &= h_ok
    print(f"    helpers 合理性檢查函式       -> {'OK' if h_ok else 'MISSING'}")

    ok &= date_ok
    print("EXE 已含日期年份防呆" if date_ok else "EXE 缺少日期年份防呆")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
