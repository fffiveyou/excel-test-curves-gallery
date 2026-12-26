"""Check six stress–strain sheets, tabulate peaks and optionally render a shared-scale figure."""
import argparse
import csv
import hashlib
import io
import math
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

ROOT = Path(__file__).resolve().parent
SAMPLE = ROOT / "simulated-specimens.xlsx"
SAMPLE_SHA256 = "ccfa25267865defaeec114323a7e8d885934b7f244cd18a142c4b68407884855"
HEADERS = ("轴向应变 (%)", "对照组", "改性组 A", "改性组 B")
STYLES = [("Control", "#2056AC", "o"), ("Mix A", "#00836E", "s"),
          ("Mix B", "#CB6013", "^")]


def read_sheets(path):
    raw = path.read_bytes()
    sample = hashlib.sha256(raw).hexdigest() == SAMPLE_SHA256
    book = load_workbook(io.BytesIO(raw), data_only=False, keep_links=False)
    sheets = []
    if len(book.worksheets) != 6:
        raise ValueError("应有 6 张工作表，实际为 {} 张".format(len(book.worksheets)))
    for number, sheet in enumerate(book.worksheets, 1):
        title = sheet.title
        if title != "试件S{:02d}".format(number):
            raise ValueError("第 {} 张表应为 试件S{:02d}，请核对名称和顺序".format(number, number))
        rows = iter(sheet.iter_rows())
        header = next(rows, ())
        if tuple(cell.value for cell in header[:4]) != HEADERS:
            raise ValueError(title + " A1:D1 表头与模板不一致，请核对单位和组别")
        data = []
        check_extra(title, header)
        blank = None
        for line, row in enumerate(rows, 2):
            check_extra(title, row)
            if all(cell.value is None for cell in row[:4]):
                if blank is None:
                    blank = line
                continue
            if blank is not None:
                raise ValueError("{} 第 {} 行为空，不能跨过缺失数据连线".format(title, blank))
            values = [cell.value for cell in row[:4]]
            for col, value in enumerate(values):
                where = "{} {}{}".format(title, "ABCD"[col], line)
                if type(value) not in (int, float) or not math.isfinite(value):
                    raise ValueError(where + " 请填入有限数值，不能留空或使用公式")
                if col == 0 and "%" in (row[0].number_format or ""):
                    raise ValueError(where + " 请使用常规数字格式，百分数值 1.5% 应输入 1.5")
                limit = 920 if col else 12
                if not 0 <= value <= limit:
                    raise ValueError("{} 超出 0–{}，请核对单位和量程".format(where, limit))
            if data and values[0] <= data[-1][0]:
                raise ValueError("{} A{} 轴向应变须严格递增，请检查重复或倒序".format(title, line))
            data.append(values)
        if len(data) < 2:
            raise ValueError(title + " 至少需要两行有效数据")
        sheets.append((title, tuple(zip(*data))))
    return sheets, sample


def check_extra(title, row):
    for cell in row[4:]:
        if cell.value is not None:
            raise ValueError("{} {} 超出 A:D 四列，避免漏画请移除额外数据".format(title, cell.coordinate))


def peaks(sheets):
    for title, (x, *curves) in sheets:
        for label, values in zip(HEADERS[1:], curves):
            peak = max(values)
            yield title, label, len(x), peak, x[values.index(peak)], values[-1]


def render(sheets, sample):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    fig, axes = plt.subplots(3, 2, figsize=(9, 8), sharex=True, sharey=True)
    try:
        for ax, (title, (x, *curves)) in zip(axes.flat, sheets):
            for y, (label, color, marker) in zip(curves, STYLES):
                ax.plot(x, y, color=color, label=label, marker=marker, markevery=max(1, len(x) // 6),
                        markersize=4, markerfacecolor="white", linewidth=1.7)
            ax.set(xlim=(0, 12), ylim=(0, 920), xticks=(0, 4, 8, 12),
                   yticks=(0, 300, 600, 900), title=title[-3:])
            ax.grid(axis="y", alpha=0.25)
        axes[0, 0].legend(ncol=3, loc="lower center", bbox_to_anchor=(1.1, 1.18))
        fig.text(0.5, 0.025, "Axial strain (%)", ha="center")
        fig.text(0.012, 0.5, "Deviator stress (kPa)", rotation=90, va="center")
        fig.text(0.98, 0.97, "SIMULATED DATA" if sample else "USER WORKBOOK",
                 ha="right", color="#536975")
        fig.subplots_adjust(left=0.09, right=0.98, top=0.89, bottom=0.09, hspace=0.32)
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=180)
        return buf.getvalue()
    finally:
        plt.close(fig)


def main(argv=None):
    cli = argparse.ArgumentParser(description="校验六张试件表并绘制同尺度曲线")
    cli.add_argument("--input", type=Path, default=SAMPLE, help="沿用模板表名和表头的工作簿")
    mode = cli.add_mutually_exclusive_group()
    mode.add_argument("--check-only", action="store_true", help="跳过绘图，可搭配 --summary")
    mode.add_argument("--output", type=Path, help="新建 PNG，默认在工作簿旁生成 comparison.png")
    cli.add_argument("--summary", type=Path, help="可选，导出 18 条曲线的 CSV 汇总")
    args = cli.parse_args(argv)
    output = None if args.check_only else args.output or args.input.parent / "comparison.png"
    for path, suffix in ((output, ".png"), (args.summary, ".csv")):
        if path is None:
            continue
        if path.suffix.lower() != suffix:
            cli.error("文件扩展名应为 " + suffix)
        if path.exists():
            cli.error("文件已存在，请换一个文件名，未覆盖 " + str(path))
        if not path.parent.is_dir():
            cli.error("输出目录不存在 " + str(path.parent))
    try:
        sheets, sample = read_sheets(args.input)
        rows = list(peaks(sheets))
        if output:
            png = render(sheets, sample)
            with output.open("xb") as dest:
                dest.write(png)
        if args.summary:
            with args.summary.open("x", encoding="utf-8-sig", newline="") as dest:
                table = csv.writer(dest)
                table.writerow(["工作表", "组别", "点数", "峰值 (kPa)", "首次峰值应变 (%)", "末值 (kPa)", "来源"])
                for row in rows:
                    table.writerow((*row, "内置模拟数据" if sample else "用户工作簿"))
    except (OSError, ValueError, BadZipFile, InvalidFileException, KeyError) as error:
        cli.error(str(error))
    except ImportError as error:
        cli.error("绘图需要 matplotlib，可先用 --check-only 核验数据。 " + str(error))
    for title, label, _, peak, strain, last in rows:
        if label == HEADERS[-1]:
            print(title, peak, strain, last)
    print("已校验 6 张表、18 条曲线。", "内置模拟数据" if sample else "用户工作簿")


if __name__ == "__main__":
    main()
