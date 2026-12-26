# Excel 岩土试验曲线模板 | Geotechnical Test Curves

**[免费下载完整模板包 ZIP](https://github.com/fffiveyou/excel-test-curves-gallery/releases/download/v1.0.0/excel-test-curves-v1.0.0.zip)**　[查看版本与校验值](https://github.com/fffiveyou/excel-test-curves-gallery/releases/tag/v1.0.0)　[六图拼版示例](./six-specimens.png)

用 Excel 画三轴和直剪曲线，比较不同试件的峰值。解压后先打开 `geotech-curves.xlsx`，改一个数就能看到曲线和最大值一起更新。无需宏或 Python。

Editable Excel XY charts for triaxial and direct shear tests, with an optional Python example for six stress–strain plots. All data are simulated.

![左图分别取 600 和 900 kPa 为纵轴上限，右图共用 900 kPa 上限。两条模拟曲线的峰值相差 239.6 kPa。](./shared-scale.png)

左边两幅图中，峰值都接近图顶。右图保留了两组曲线各自的 25 个数据点，把两条曲线放在同一坐标系中。S01 在轴向应变 7.0% 时达到 **575.7 kPa**，S06 在 9.5% 时达到 **815.3 kPa**。实心点标记各自的峰值。

## 选一份工作簿

| 你想做什么 | 打开哪个文件 | 先试这一步 |
| --- | --- | --- |
| 用自己的数据画曲线 | [三轴与直剪模板](./geotech-curves.xlsx) | 在“三轴试验”把 C15 从 216 改成 240，检查 C22 和蓝线，再撤销 |
| 比较 6 个试件的 18 条曲线 | [多表模拟数据](./simulated-specimens.xlsx) | 在“试件S06”核对 D 列峰值和末值 |
| 排查横轴间距失真 | [折线图与 XY 散点图](./axis-spacing.xlsx) | 修改 B8:B12，比较同一组点在两张图中的位置 |

## 三轴与直剪曲线怎么换数据？

![三轴试验按围压分组，直剪试验按法向应力分组。两图分别以轴向应变和剪切位移为横轴，均为模拟数据。](./geotech-curves.png)

1. 另存一份工作簿。两张表的黄色区域 `B8:E20` 各有 13 行，先清空示例，再按列粘贴数值。三组曲线共用 B 列横坐标。
2. 三轴表的 B 列用百分数值，1.5% 填 **1.5**。直剪表的 B 列用毫米。C 至 E 列分别填各组偏应力或剪应力，单位均为 kPa。把 C7:E7 改成实际压力标签。
3. 核对图例和第 22 行的最大值。超过 13 行时，需同时扩展图表的 X、Y 数据范围和最大值公式。若各组横坐标不同，应为每条曲线单独指定 X 列。

样例数据仅用于绘图练习。最大值取自已填入的数值，不能直接作为工程设计参数。

## 多张工作表如何统一量程？

![六幅模拟应力应变曲线使用同一量程，便于横向比较。](./six-specimens.png)

1. 打开任意一张表，选中 A1 至 D26，插入带直线和标记的 XY 散点图。A 列为轴向应变，B、C、D 列为三组偏应力。
2. 对六张图统一设置横轴 0 到 12、纵轴 0 到 920。A 列把 9.5% 写成数值 9.5，轴标题标注 % 即可。换用其他数据前，先检查单位和极值。
3. 切换到 `试件S06`，在空白单元格输入下列公式。D 列最后一个点比最高点低 6.2 kPa。

| 核对项 | Excel 公式 | 本例结果 |
| --- | --- | ---: |
| 改性组 B 的峰值 | `=MAX(D2:D26)` | 815.3 kPa |
| 首次达到峰值时的轴向应变 | `=INDEX(A2:A26,MATCH(MAX(D2:D26),D2:D26,0))` | 9.5% |
| 末值 | `=D26` | 809.1 kPa |

## 为什么同一组点能画出两种形状？

打开横轴间距练习表。五个模拟点都满足 **Y = 2X**。折线图把 X 当作分类标签，0 到 1 与 5 到 10 在图上等宽。右侧 XY 散点图按数值安排位置，后者的水平距离是前者的 5 倍，五个点排成直线。

把黄色区域 `B8:B12` 改为 0、2、4、6、8，再看两幅图。这时相邻 X 的差都等于 2。把第三个数改成 3，观察哪幅图仍然是一条直线。

## Python 批量检查与绘图

使用 [当前源码 ZIP](https://github.com/fffiveyou/excel-test-curves-gallery/archive/refs/heads/main.zip) 中的 [绘图脚本](./plot_specimens.py)。上方 v1.0.0 模板包保留旧脚本。进入解压目录，先用 Python 3 和 `openpyxl` 核对数据，绘图时另需 `matplotlib`。

```sh
python plot_specimens.py --check-only --summary peaks.csv
python plot_specimens.py
python plot_specimens.py --input my-tests.xlsx --output my-tests.png --summary my-tests.csv
```

第一条命令导出可用 Excel 打开的 18 行汇总，包含各组点数、峰值、首次达到峰值的轴向应变和末值。第二条命令生成 `comparison.png`。第三条用于自己的工作簿。已有图片和 CSV 会保留，请给新结果换名。脚本不修改输入文件。

- 复制 `simulated-specimens.xlsx`，保留六张表的名称、顺序与首行表头。各表可以有不同的行数，每表至少两行，三组曲线共用 A 列。
- 仅适用于单调加载示例。A 列按递增顺序填 0 到 12 的百分数值，例如 1.5% 输入 **1.5**，使用常规数字格式。B 至 D 列填 0 到 920 kPa 的偏应力。超出量程时先核对单位，保留原始值。
- 只粘贴数值，不保留公式。中间空行、缺值、重复应变或量程错误会指出表名和位置。循环加载和卸载数据需另行处理，不能通过排序改变试验历程。
- 原始示例标为模拟数据，其他文件只标为用户工作簿。格式校验通过不代表试验或工程参数已经验证。

运行 `python -m unittest test_plot_specimens` 可离线检查样例结果、异常输入和已有文件保护。

## 需要按自己的版式出图？

基础模板可免费下载。需要定制时，可在闲鱼按图量选择付费服务。

- [多张同格式工作表批量绘图](https://www.goofish.com/item?id=1107236810497)　适合多个试件统一坐标、图例和配色。
- [单图精修与多图拼版](https://www.goofish.com/item?id=1106277559937)　适合按目标版心宽度调整字号、线宽与分图编号。

咨询时可以这样描述需求，方便确认工作量和交付时间。

> 我从 GitHub 的 Excel 模板页过来。有 6 张表，每图 3 条曲线，希望排成 3 行 2 列，宽 170 mm，需要可编辑源文件和 PDF，期望周五前交付。

首次沟通只需说明表格结构、单位和版式。请勿在公开 Issue 中上传未发表数据、客户资料或个人信息。
