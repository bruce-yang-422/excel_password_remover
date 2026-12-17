#!/usr/bin/env python3
"""Excel 密碼移除工具 v3.0.1（Python／Windows 版）。"""

import sys
from pathlib import Path

from password_remover.batch import run_batch


def main() -> int:
    if getattr(sys, "frozen", False):
        data_root = Path(sys.executable).resolve().parent
        tools_root = Path(sys._MEIPASS)
    else:
        tools_root = Path(__file__).resolve().parent
        data_root = tools_root.parent

    try:
        run_batch(data_root, tools_root / "UnRAR.exe")
    except Exception as exc:
        print(f"[FAIL] 批次處理中斷：{exc}")
        return 1

    print("[OK] 執行完畢")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
