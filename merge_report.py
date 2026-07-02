"""ExcelMergeKit - 多 Sheet Excel 聚合与汇总（第一版骨架）"""

from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parent
SAMPLE_DIR = ROOT / "sample_data"
OUTPUT_DIR = ROOT / "output"


def load_all_sheets(data_dir: Path) -> pd.DataFrame:
    """读取目录下所有 xlsx 的全部 Sheet，合并为一张表。"""
    frames: list[pd.DataFrame] = []

    for file_path in sorted(data_dir.glob("*.xlsx")):
        sheets = pd.read_excel(file_path, sheet_name=None)
        for sheet_name, df in sheets.items():
            cleaned = df.copy()
            cleaned.columns = cleaned.columns.str.strip()
            cleaned = cleaned.dropna(how="all")
            cleaned["来源文件"] = file_path.name
            cleaned["来源Sheet"] = sheet_name
            frames.append(cleaned)

    if not frames:
        raise FileNotFoundError(f"未在 {data_dir} 找到任何 .xlsx 文件")

    return pd.concat(frames, ignore_index=True)


def summarize(df: pd.DataFrame) -> pd.DataFrame:
    """按项目 + 物料分组，统计记录条数与数量合计。"""
    required = {"项目编号", "物料编码", "数量"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"缺少必要列: {', '.join(sorted(missing))}")

    work = df.copy()
    work["数量"] = pd.to_numeric(work["数量"], errors="coerce").fillna(0)

    summary = (
        work.groupby(["项目编号", "物料编码"], as_index=False)
        .agg(记录数=("数量", "size"), 数量合计=("数量", "sum"))
        .sort_values(["项目编号", "物料编码"])
    )
    return summary


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    raw = load_all_sheets(SAMPLE_DIR)
    summary = summarize(raw)

    output_path = OUTPUT_DIR / "summary.xlsx"
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        raw.to_excel(writer, sheet_name="明细合并", index=False)
        summary.to_excel(writer, sheet_name="分组汇总", index=False)

    print(f"已处理 {len(raw)} 行明细，输出: {output_path}")


if __name__ == "__main__":
    main()
