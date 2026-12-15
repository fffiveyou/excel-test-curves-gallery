# 六张 Excel 表，怎样画出可以直接比较的试验曲线？

[下载模拟工作簿](./simulated-specimens.xlsx?raw=true) · [查看六图对照原图](./six-specimens.png) · [运行 Python 示例](#python) · [横轴间距练习表](./axis-spacing.xlsx?raw=true)

同样是橙色曲线，S01 的峰值为 **575.7 kPa**，S06 为 **815.3 kPa**。如果每张图都把纵轴上限自动放在各自峰值附近，两条线看起来会差不多高。把六张图放在同一尺度下，就能读出两者相差 **239.6 kPa**。

![六幅应力应变曲线共用坐标，S01 至 S06 依次排列。全部为模拟数据。](./six-specimens.png)

本例由模拟数据绘制，仅用于练习排版与复核。工作簿中没有客户文件或真实试验结果。

## 在 Excel 里复核

1. 打开任意一张表，选中 A1 至 D26，插入带直线和标记的 XY 散点图。A 列为轴向应变，B、C、D 列为三组偏应力。
2. 对六张图统一设置横轴 0 到 12、纵轴 0 到 920。A 列把 9.5% 写成数值 9.5，轴标题标注 % 即可。换用其他数据前，先检查单位和极值。
3. 切换到 `试件S06`，在空白单元格输入下列公式。D 列最后一个点比最高点低 6.2 kPa。

| 核对项 | Excel 公式 | 本例结果 |
| --- | --- | ---: |
| 改性组 B 的峰值 | `=MAX(D2:D26)` | 815.3 kPa |
| 首次达到峰值时的轴向应变 | `=INDEX(A2:A26,MATCH(MAX(D2:D26),D2:D26,0))` | 9.5% |
| 末值 | `=D26` | 809.1 kPa |

## 为什么同一组点能画出两种形状？

[下载可编辑的两图练习表](./axis-spacing.xlsx?raw=true)。五个模拟点都满足 **Y = 2X**。折线图把 X 当作分类标签，0 到 1 与 5 到 10 在图上等宽。右侧 XY 散点图按数值安排位置，后者的水平距离是前者的 5 倍，五个点排成直线。

把黄色区域 `B8:B12` 改为 0、2、4、6、8，再看两幅图。这时相邻 X 的差都等于 2。把第三个数改成 3，观察哪幅图仍然是一条直线。

## Python

将工作簿放在当前目录，在已安装 `openpyxl` 和 `matplotlib` 的 Python 环境中运行下方代码。它会输出一张共用坐标的英文对照图，按表打印改性组 B 的峰值、对应应变和末值。若已有同名图片，程序会停止，避免覆盖。示例只针对这份模拟表的结构和量程。

```python
from pathlib import Path
import math
from openpyxl import load_workbook
import matplotlib.pyplot as plt

with Path("simulated-specimens.xlsx").open("rb") as src:
    book = load_workbook(src)
if len(book.worksheets) != 6:
    raise ValueError("Expected six sheets")
fig, axes = plt.subplots(3, 2, figsize=(9, 8), sharex=True, sharey=True)
styles = [("Control", "#2056AC", "o"), ("Mix A", "#00836E", "s"),
          ("Mix B", "#CB6013", "^")]
for ax, sheet in zip(axes.flat, book.worksheets):
    rows = [tuple(c.value for c in r) for r in sheet.rows][1:]
    if len(rows) != 25 or any(len(r) != 4 or not all(
            type(v) in (int, float) and math.isfinite(v) for v in r) for r in rows):
        raise ValueError(sheet.title)
    x, *curves = zip(*rows)
    if not (0 <= min(x) <= max(x) <= 12 and
            all(0 <= min(y) <= max(y) <= 920 for y in curves)):
        raise ValueError("Check units and bounds: " + sheet.title)
    for y, (label, color, marker) in zip(curves, styles):
        ax.plot(x, y, color=color, label=label, marker=marker, markevery=4,
                markersize=4, markerfacecolor="white", linewidth=1.7)
    ax.set(xlim=(0, 12), ylim=(0, 920), xticks=(0, 4, 8, 12),
           yticks=(0, 300, 600, 900), title=sheet.title[-3:])
    ax.grid(axis="y", alpha=0.25)
    peak = max(curves[2])
    print(sheet.title, peak, x[curves[2].index(peak)], curves[2][-1])
axes[0, 0].legend(ncol=3, loc="lower center", bbox_to_anchor=(1.1, 1.18))
fig.text(0.5, 0.025, "Axial strain (%)", ha="center")
fig.text(0.012, 0.5, "Deviator stress (kPa)", rotation=90, va="center")
fig.text(0.98, 0.97, "SIMULATED DATA", ha="right", color="#536975")
fig.subplots_adjust(left=0.09, right=0.98, top=0.89, bottom=0.09, hspace=0.32)
with Path("comparison.png").open("xb") as out:
    fig.savefig(out, format="png", dpi=180)
plt.close(fig)
```

## 需要按自己的表格排版？

可以在闲鱼查看[同版多表绘图](https://www.goofish.com/item?id=1107236810497)或[单图与拼版](https://www.goofish.com/item?id=1106277559937)的付费服务。说明工作表数量、每图曲线数、单位、交付格式和期望时间即可。请勿在公开 Issue 上传未发表的数据或个人信息。
