# 第三方開源資源聲明

本程式使用以下開源資源，依其授權條款保留著作權與授權聲明。

## Fluent UI System Icons

- 用途：側欄導覽、按鈕、程式圖示（exe／視窗／系統匣）所用的圖示
- 來源：https://github.com/microsoft/fluentui-system-icons（npm 套件 @fluentui/svg-icons 1.1.345）
- 使用方式：SVG 路徑內嵌於 `src/ui/fluent_icons_data.py`；程式圖示由 `tools/make_app_icon.py` 以其中的 clipboard_task_list_ltr 圖示加上底色產生
- 授權：MIT

```
MIT License

Copyright (c) 2020 Microsoft Corporation

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

---

## PySide6-Fluent-Widgets / PySideSix-Frameless-Window

- **專案**：https://github.com/zhiyiYo/PyQt-Fluent-Widgets
- **版本**：`PySide6-Fluent-Widgets 1.11.1`（GPLv3）、`PySideSix-Frameless-Window 0.8.2`（LGPLv3）
- **用途**：提供 Windows 11 Fluent Design（WinUI 3）風格卡片、按鈕、輸入框、滑動開關與表格元件（自 v2.0.0 起導入）。
