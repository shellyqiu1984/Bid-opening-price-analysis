pdf.js（PDF 解析组件）
========================

文件：pdf.min.js、pdf.worker.min.js
版本：pdfjs-dist 2.16.105（legacy UMD 构建）
来源：https://unpkg.com/pdfjs-dist@2.16.105/build/
用途：在「中标结果比对」页读取 PDF 版中标候选人公示，提取文字坐标以还原表格。
加载方式：先以普通脚本引入 pdf.worker.min.js（主线程解析，无需 Web Worker），再引入 pdf.min.js。

许可证：Apache License 2.0
版权：Copyright 2012 Mozilla Foundation
许可证全文见 https://www.apache.org/licenses/LICENSE-2.0

如需升级，替换这两个文件即可（保持 UMD 构建，勿用 .mjs 版本，否则 file:// 下无法加载）。

xlsx.full.min.js（旧版 .xls 读取组件）
======================================
文件：xlsx.full.min.js
版本：SheetJS Community Edition（从 https://www.niumadatabase.com.cn/vendor/xlsx.full.min.js 取得）
许可：Apache License 2.0
用途：仅在导入 .xls（BIFF）时按需加载；普通 .xlsx/.csv/.mhtml 仍由 xlsx-lite.js 解析。
加载方式：xlsx-lite.js 在浏览器中动态引入 vendor/xlsx.full.min.js，无需预先加载。
