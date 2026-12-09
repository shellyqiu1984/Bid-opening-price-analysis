# 国网投标价格分析系统（SGCC Bid Price Workbench）

纯静态的国网（含各省公司）物资类招标「开标记录 → 基准价 → 价格得分 → 中标比对/统计」工具。
无需联网、无需安装数据库，双击即用；数据全程在本机处理。

当前版本：**v1.42**

## 功能

| 页面 | 说明 |
| --- | --- |
| **单标段计算**（`app/batch.html`） | 一次导入一个工作簿，选评分方法、填参数，算出每个分包的基准价、价格得分、最终得分、名次，并导出带格式的 Excel |
| **多标段计算**（`app/multi.html`） | 一次导入多个工作簿 / 多个分标，**每个分标可单独设置评分方法与参数**，批量计算并汇总导出 |
| **中标结果比对**（`app/win.html`） | 导入「价格分析表」+ 平台公示的中标结果 PDF，比对关注厂家与中标厂家的报价、排名、基准价差异（按物资类别分组，只比对关注厂家参与过的包） |
| **中标结果统计**（`app/stat.html`） | 导入中标候选人公示 PDF，按厂家汇总中标包数与中标总金额，自动识别项目名称与招标编号 |

评分方法内置 6 种：区间平均价浮动法（金额/折扣率）、最低价法、次低价法、综合平均法、自定义系数法等；名次采用**密集排名**（同分并列，如 1,1,2,2,3）。

## 目录结构

```
app/                        网页版（纯静态，可直接双击 app/index.html 使用）
  batch.html batch.js       单标段计算
  multi.html multi.js       多标段计算
  win.html   win.js         中标结果比对
  stat.html  stat.js        中标结果统计
  batch-engine.js           计算引擎（6 种评分方法、基准价、密集排名）
  xlsx-lite.js              Excel 读写（zip + OOXML，含样式/合并单元格/打印设置）
  pdf-table.js              PDF 表格还原（兼容多种中标公示模板）
  vendor/                   pdf.js（Apache-2.0，UMD 2.16.105）
desktop/                    桌面版（WinForms + WebView2 外壳，build.ps1 一键打包单文件 exe）
tests/                      浏览器端冒烟测试（Edge 无头模式，无需 Node）
  run-smoke.ps1             运行入口
  engine-smoke.html 等       各模块断言
```

## 快速开始

**网页版**：打开 `app/index.html`（Chrome / Edge）。

**桌面版**（单文件 exe，离线运行）：

```powershell
cd desktop
.\build.ps1          # 需要 .NET Framework 4.x 的 csc.exe（Windows 自带）
# 产物：desktop\dist\国网投标价格分析系统\国网投标价格分析系统.exe
```

**跑测试**：

```powershell
cd tests
.\run-smoke.ps1                                  # 引擎 + Excel 读写，70 项
.\run-smoke.ps1 -Page ui-smoke.html              # 界面级点击测试，45 项
.\run-smoke.ps1 -Page win-smoke.html -Budget 300000
```

> 测试依赖 `../.fixtures/` 下的真实样例（开标记录、中标公示 PDF 等）。
> 样例含业务数据，**未纳入本仓库**，需要时自行放入。

## 设计要点

- **纯静态**：HTML + 原生 JS + UMD 模块，无构建步骤、无 npm 依赖，`file://` 直接可跑。
- **Excel 自研读写**：`xlsx-lite.js` 自行实现 ZIP/OOXML 读写，支持样式、合并单元格、行高列宽、打印区域，导出的表格可直接打印或二次编辑。
- **PDF 表格还原**：`pdf-table.js` 按文字坐标聚类还原表格，兼容「有/无分标编号」「有/无排序列」「名称跨行」「价格千分位与折行」「续页无表头」等多种公示模板。
- **名次口径**：最终得分密集排名；关注厂家表同时给出「得分排名」（同分并列）与「排名」（包内序号次序）。

## 版本

`v1.42`：关注厂家表新增「得分排名 / 排名」双列；中标公示 PDF 兼容东北、华北、华中川渝、西北西藏四种模板；「多分标批量」更名为「多标段计算」。

## 许可

内部工具，未附开源许可；如需公开请先补充 LICENSE。
