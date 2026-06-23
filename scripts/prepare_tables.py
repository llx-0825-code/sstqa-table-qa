"""预处理表格脚本：扫描原始表格并生成统一 JSON。"""

from __future__ import annotations

import sys
from pathlib import Path

# 将 src 加入路径
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from table_qa.config import PROCESSED_DIR, SSTQA_DIR, ensure_dirs  # noqa: E402
from table_qa.data_loader import scan_table_files  # noqa: E402
from table_qa.table_parser import parse_table  # noqa: E402
from table_qa.table_store import TableStore  # noqa: E402


def main() -> None:
    ensure_dirs()

    # 扫描表格文件
    files = scan_table_files(SSTQA_DIR)
    if not files:
        # 也扫描 data 目录下其他位置
        files = scan_table_files(SSTQA_DIR.parent)

    if not files:
        print(f"[WARN] 在 {SSTQA_DIR} 中未找到表格文件")
        print("请将 SSTQA-zh 数据集放入 data/SSTQA-zh/ 目录")
        return

    print(f"找到 {len(files)} 个表格文件")

    store = TableStore()
    total_tables = 0

    for f in files:
        try:
            tables = parse_table(f)
            for t in tables:
                store.add(t)
                total_tables += 1
                print(f"  解析: {t['table_id']} ({len(t['rows'])} 行)")
        except Exception as e:
            print(f"  [ERROR] 解析失败 {f}: {e}")

    # 保存
    store.save_to_dir(PROCESSED_DIR)
    print(f"\n完成！共解析 {total_tables} 个表格")
    print(f"已保存到 {PROCESSED_DIR}")


if __name__ == "__main__":
    main()
