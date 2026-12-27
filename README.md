# ![FEARLESS Excel Assistant · 让表格整理变得简单](docs/assets/banner.png)

把分散的订单、名单和报表合在一起，删掉重复内容，或把数据填进自己的 Excel 模板。先看结果，再生成一份新文件。

**Windows x64 · 1.0**　[**查看下载发布页**](https://github.com/1902424694-boop/fearless-excel-assistant-release/releases)

**下载正式版**　[Windows ZIP（推荐，70 MB）](https://github.com/1902424694-boop/fearless-excel-assistant-release/releases/download/v1.0/FEARLESS-Excel-Assistant-1.0-win-x64.zip) · [Windows 7z（47 MB）](https://github.com/1902424694-boop/fearless-excel-assistant-release/releases/download/v1.0/FEARLESS-Excel-Assistant-1.0-win-x64.7z)

![Windows 实机预览：填写前可以核对订单号、日期、金额、百分比及输出记录数](docs/assets/app-preview.png)

**本地离线 · 无需账号 · 无需安装 Excel · 保留原文件**

## 三步上手

### 1. 拖入表格

把一个或多个 XLSX、CSV 文件拖进窗口，先核对列名和前几条记录。

![实机界面的文件拖放区域和“选择数据表”按钮](docs/assets/step-import.png)

### 2. 选择任务

选一张任务卡片。比如「删除重复内容」，然后告诉软件哪一列相同就算重复。

![实机中的五张任务卡片，分别用于合并、去重、整理、统计和填模板](docs/assets/step-task.png)

### 3. 生成新文件

核对预览后点击「生成新文件」，选择一个新文件名。源表和原模板留在原处。

![实机预览底栏的“生成新文件”按钮](docs/assets/step-generate.png)

## 可以做什么

- **合并表格**。把各门店、渠道或同事交来的同类表接成一张。
- **删除重复内容**。例如同一个订单号出现多次，就保留第一条。
- **整理数据**。挑出要的记录，处理空白，或重新排序。
- **生成统计报表**。按地区、部门等类别数笔数，也能加总金额。
- **套用模板**。把数据填进现有的销售单或登记表，生成保留原版式的副本。

### 用自己的模板填表

先导入数据，再选单独的 XLSX 模板。在工作表里拖选列名行和要填写的空白格。软件推荐同名列，你可以核对或调整。生成的副本保留选区以外的标题、格式、公式和其他工作表。常用填写规则可以保存在本机，下次直接使用。

![实机模板窗口展示 B4:E8 填写范围和从源表到模板的列对应关系](docs/assets/template-fill.png)

### 两份订单，合成一张表

**合并前**　华东和华南各有一份订单文件，每份两条记录。

![实机导入页列出两个订单文件，正在预览华东文件的两条记录](docs/assets/merge-before.png)

**合并后**　同名列自动对齐，预览显示四条记录，可以一次另存为 XLSX。

![实机合并结果显示四条记录，保留订单号、区域及金额](docs/assets/merge-after.png)

以上实机截图均使用虚构数据。

## 安装、格式与限制

- **安装**。在 Windows x64 上下载正式版运行包并完整解压，双击 `FEARLESS Excel Assistant.exe`。运行包已带所需的 .NET 组件。程序目前未签名。
- **文件格式**。导入标准 `.xlsx` 和 `.csv`，模板使用 `.xlsx`，结果保存为新的 `.xlsx`。旧版 `.xls`、`.xlsm`、加密工作簿及 1904 日期系统暂不支持。
- **模板范围**。支持在可见工作表的一个普通矩形区域填写。选区第一行是列名，下方须为空白。合并格、公式和超链接应留在填写区外。能计算公式的表格软件会在打开副本后重算依赖填充值的公式。
- **处理失败**。如果部分文件导入失败，先查看清单，再重试、从任务移除，或确认仅处理成功的文件。

更多细节见[操作说明](docs/操作说明.md)。

## 开发者入口

当前版本为 **1.0**。项目使用 .NET 10、WPF 和 Open XML SDK。 [克隆、构建与验收](docs/开发与验收.md) · [项目 MIT 许可证](LICENSE) · [第三方依赖及素材说明](docs/第三方依赖与素材.md) · [内部版本历史](docs/内部开发记录.md)

项目联系邮箱为 [J13109005605@gmail.com](mailto:J13109005605@gmail.com)。

项目贡献者：[1902424694-boop](https://github.com/1902424694-boop) · [Ariza49](https://github.com/Ariza49)。
