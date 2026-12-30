# Excel 岩土试验曲线模板

**[下载完整模板包 v1.1.0](https://github.com/fffiveyou/excel-test-curves-gallery/releases/download/v1.1.0/excel-test-curves-v1.1.0.zip)** · [版本与校验值](https://github.com/fffiveyou/excel-test-curves-gallery/releases/tag/v1.1.0) · [使用说明](使用说明.md) · [开发约定](AGENTS.md)

在 Excel 中画三轴和直剪曲线，或把多组试件放在同一量程下比较。模板自带可编辑的 XY 散点图，**不用启用宏，基础绘图也无需 Python**。

[![三轴试验工作表，左侧黄色区域输入数据，下方显示峰值，右侧绘制三条偏应力曲线](worksheet.png)](worksheet.png)

上图由 Excel 导出 v1.1.0 的“三轴试验”工作表。全部示例使用模拟数据，仅供绘图练习。

## 先试改一个数

1. 解压 ZIP，打开 `geotech-curves.xlsx`，另存一份副本。
2. 在 **三轴试验** 表把 `C15` 从 **216** 改成 **240**，按回车。
3. 查看蓝线在轴向应变 4% 处的点，核对 `C22` 是否变为 **240 kPa**。按 `Ctrl+Z` 撤销练习。

## 选哪份工作簿

| 要完成的任务 | 工作簿 | 第一步 |
| --- | --- | --- |
| 用自己的数据绘制三轴或直剪曲线 | [geotech-curves.xlsx](geotech-curves.xlsx) | [替换黄色输入区](使用说明.md#替换三轴和直剪数据) |
| 看懂为什么横轴间距会失真 | [axis-spacing.xlsx](axis-spacing.xlsx) | [比较折线图和散点图](使用说明.md#核对横轴间距) |
| 对比六个试件、共 18 条曲线 | [simulated-specimens.xlsx](simulated-specimens.xlsx) | [统一量程并核对峰值](使用说明.md#统一量程并核对峰值) |

## 为什么要统一量程

[![左侧分图各自缩放，右侧把 S01 和 S06 的模拟曲线放进同一坐标系比较](shared-scale.png)](shared-scale.png)

左边两幅图的峰值都接近图顶。放到右边同一坐标系，能看出 S01 在 7.0% 达到 **575.7 kPa**，S06 在 9.5% 达到 **815.3 kPa**，两者相差 **239.6 kPa**。统一量程保留了每条曲线原来的 25 个数据点。

[三轴与直剪示例](geotech-curves.png) · [六图拼版](six-specimens.png) · [可选的 Python 批量绘图](使用说明.md#批量检查与绘图) · [常见问题](使用说明.md#常见问题)

Editable Excel charts for triaxial and direct shear tests. All examples use simulated data. Python is optional for batch checks and plotting.

## 需要按自己的版式出图？

基础模板可免费下载。需要定制时，可在闲鱼按图量选择付费服务。

- [多张同格式工作表批量绘图](https://www.goofish.com/item?id=1107236810497)　适合多个试件统一坐标、图例和配色。
- [单图精修与多图拼版](https://www.goofish.com/item?id=1106277559937)　适合按目标版心宽度调整字号、线宽与分图编号。

咨询时可以这样描述需求，方便确认工作量和交付时间。

> 我从 GitHub 的 Excel 模板页过来。有 6 张表，每图 3 条曲线，希望排成 3 行 2 列，宽 170 mm，需要可编辑源文件和 PDF，期望周五前交付。

首次沟通只需说明表格结构、单位和版式。请勿在公开 Issue 中上传未发表数据、客户资料或个人信息。
