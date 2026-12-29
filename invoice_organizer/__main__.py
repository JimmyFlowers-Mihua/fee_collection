"""支持 Windows 桌面入口以及使用同一流程的批处理入口。"""

import argparse
import json
from pathlib import Path
import sys

from .project import run

# 单文件运行时，项目输出放到 exe 所在目录，避免写入打包器的临时解包目录。
ROOT = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parents[1]


def main():
    parser = argparse.ArgumentParser(description="发票整理与差旅报销")
    parser.add_argument("--source", type=Path, help="票据所在目录")
    parser.add_argument("--output", type=Path, default=ROOT / "outputs", help="报销项目保存根目录")
    parser.add_argument("--config", type=Path, help="本次出差和复核参数 JSON")
    parser.add_argument("--recycle-duplicates", action="store_true", help="成功发布后回收源目录中的完全相同副本")
    args = parser.parse_args()
    if not args.source and not args.config:
        from .desktop import launch
        launch(ROOT)
        return
    if not args.source or not args.config:
        parser.error("批处理需要同时提供 --source 和 --config")
    try:
        params = json.loads(args.config.read_text(encoding="utf-8-sig"))
        target, entries, recycled = run(args.source, args.output, params, recycle=args.recycle_duplicates)
    except (OSError, RuntimeError, ValueError, KeyError, TypeError) as exc:
        parser.exit(1, f"整理失败：{exc}\n")
    print(target)
    print(f"来件 {len(entries)}；归档 {sum(bool(e.archived) for e in entries)}；"
          f"重复 {sum(bool(e.duplicate_of) for e in entries)}")
    for item in recycled:
        if item.get("error"):
            print(f"源文件回收未完成：{item.get('file', '')} {item['error']}")


if __name__ == "__main__":
    main()
