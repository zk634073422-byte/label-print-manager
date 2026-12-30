# 标签打印管理系统 V3.0（Label Print Manager）

Windows 桌面端标签批量打印与管理系统，使用 **C# / WinForms / .NET Framework 4.x** 编写。
面向「Excel 数据 + BarTender 模板」的标签生产场景：客户与标签方案管理、字段映射、序列号与份数、临时行补打、缩略图、日志、配置备份，以及无需 BarTender 的 **PDF 拼版打印**。

> 本仓库是从实际交付项目整理出的源代码，用于交流与二次开发。
> **授权签名私钥、注册包/生成器以及生产用试用密钥均不在仓库中**，详见文末「授权与安全说明」。

## 下载安装

- **最新安装程序（GitHub Releases）**：https://github.com/zk634073422-byte/label-print-manager/releases/latest
- **直接下载 V3.0 安装包**：https://github.com/zk634073422-byte/label-print-manager/releases/download/v3.0.0/LabelPrintManager_V3.0_Setup.exe
- 安装包大小约 9 MB，适用于 Windows x86 / .NET Framework 4.x。
- **首次运行自动开始 7 天免费试用，无需注册码**；试用期内可使用全部功能，到期后需输入注册码激活。
- 安装包只包含程序本体和运行依赖，不含注册包、注册机或任何授权私钥。
- 安装包未做代码签名，Windows SmartScreen 可能提示“未知发布者”，选择“仍要运行”即可。
## 功能特性

- **Excel 数据源**：读取 `.xls/.xlsx`（NPOI），表头映射、打印范围勾选、实时预览
- **客户 / 方案管理**：多客户、多标签模板、方案编辑与字段映射、常用标签
- **序列号 / 份数**：Excel 增加 `序列号数量` 列即可按序列号与份数批量打印
- **临时补打行**：表格左下角「＋」临时新增一行，不写回 Excel，参与预览/打印/日志
- **BarTender 自动化**：通过 VBS/COM 桥接 BarTender 打印模板（`src/BarTenderBridge.vbs`）
- **Zebra 打印**：ZPL 打印通道（依赖实际打印机）
- **中英文双语**：`src/lang/zh-CN.txt`、`en-US.txt`、`legacy-en.txt`
- **缩略图与日志**：方案缩略图一键刷新、打印日志、配置备份/恢复
- **PDF 拼版打印**（侧边栏「PDF 打印」）
  - 读取源 PDF 页数与页面尺寸；按标签纸行列高质量拼版
  - 纸张预设（内置 + 「自定义…」+ 保存/删除自定义预设）
  - 页面范围：打印全部 / 当前页 / 第几页到第几页；**打印份数**
  - 旋转、缩放方式（适应标签格 / 按百分比）、预览 DPI、打印偏移校准
  - 跳过空白格、左右交替排列、起始 PDF 页
  - 自定义分组（每组一行：组名 / 起始页 / 结束页），每组从新纸开始
  - 一键居中均分：标签之间及标签到纸边距离自动相等
  - 预览：纸张浅灰底、标签白色底，缩放按钮从矢量源重新渲染
  - **导出矢量拼版 PDF**（PDFsharp 的 XPdfForm，保留矢量文字/条码）
  - **非栅格化打印**：生成矢量 PDF 后交给已安装的 Adobe Reader/Acrobat、Foxit 或 SumatraPDF 命令行打印；未找到阅读器时提示改用导出，不会退化为位图打印

## 目录结构

```
src/
  LabelTool/            # C# WinForms 源码（主程序）
  lang/                 # 中英文界面资源
  keys/publicKey.xml    # 授权校验公钥（公开，可公开）
  contact_qr.png        # 客服二维码占位图（发布时请替换）
  icon.ico              # 程序图标
  BarTenderBridge.vbs   # BarTender 桥接脚本
lib/                    # 编译所需第三方 DLL 与 pdfium.dll
docs/                   # 使用说明（中/英）
build.ps1               # 一键编译脚本
THIRD-PARTY-NOTICES.txt # 第三方组件许可说明
```

## 编译

前置条件：Windows + .NET Framework 4.x（自带 `csc.exe`），PowerShell。

```powershell
git clone https://github.com/zk634073422-byte/label-print-manager.git
cd label-print-manager
.\build.ps1
```

脚本会调用 `csc.exe`（自动寻找 .NET Framework 4.x 的 32 位编译器）把 `src\LabelTool\*.cs` 编译为
`bin\LabelToolManager.exe`，并把 `lib` 下的运行库、`BarTenderBridge.vbs` 复制到 `bin`。
资源（图标、语言文件、公钥、占位二维码）通过 `/resource:` 嵌入。

> 程序与 `pdfium.dll`、PDFsharp、PdfiumViewer 均为 x86（32 位）编译目标。

## 运行环境

- Windows 7 SP1 及以上；.NET Framework 4.x
- 实际打印需要 BarTender（模板打印）或已安装的打印机驱动
- PDF 拼版打印打印时，需要本机已安装 Adobe Reader/Acrobat、Foxit Reader 或 SumatraPDF 之一

## 授权与安全说明（重要）

- `src\keys\privateKey.xml`（授权签名私钥）**未包含**在本仓库，也不会公开。
- **注册包 / 注册机 / 安装程序 / 客户版压缩包**不在本仓库中。
- `src\LabelTool\TrialService.cs` 中的 `GuardSecret` 已替换为占位字符串，直接编译出的程序只能用于功能体验；正式分发前请替换为你自己的试用签名密钥（至少 32 字符），且不要把它提交到公开仓库。
- `src\contact_qr.png` 已替换为说明性占位图，请换成你自己的客服二维码。
- `src\keys\publicKey.xml` 仅用于离线验证授权码，属于公钥，不泄露私钥。
- 配置目录下的客户数据、日志、`Config\*.xml`、`trial.dat` 等运行期文件均未包含在仓库中。

## 许可

本仓库未附带开源许可证，版权归作者所有；第三方组件许可见 `THIRD-PARTY-NOTICES.txt`。