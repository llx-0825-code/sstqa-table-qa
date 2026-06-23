"""命令行接口模块。"""

from __future__ import annotations

import argparse
import sys

from .config import is_llm_enabled


def main() -> None:
    parser = argparse.ArgumentParser(description="SSTQA-zh 表格数据智能查询系统")
    sub = parser.add_subparsers(dest="command")

    sub.add_parser("prepare", help="预处理表格")
    run_parser = sub.add_parser("predict", help="运行预测")
    run_parser.add_argument("--split", default="test", help="数据集分割")
    run_parser.add_argument("--no-llm", action="store_true", help="禁用 LLM")
    sub.add_parser("eval", help="运行评测")

    args = parser.parse_args()

    if args.command == "prepare":
        from scripts.prepare_tables import main as prepare_main
        prepare_main()
    elif args.command == "predict":
        from scripts.run_predict import main as predict_main
        predict_main(split=args.split, use_llm=not args.no_llm)
    elif args.command == "eval":
        from scripts.run_eval import main as eval_main
        eval_main()
    else:
        parser.print_help()
        sys.exit(1)


if __name__ == "__main__":
    main()
