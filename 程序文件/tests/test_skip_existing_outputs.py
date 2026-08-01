from __future__ import annotations

import os
import subprocess
import sys
import unittest
from pathlib import Path


PROGRAM_DIR = Path(__file__).resolve().parents[1]
PROJECT_DIR = PROGRAM_DIR.parent
SCRIPT = PROGRAM_DIR / "生成风电光伏功率预测准确率统计.py"
OUTPUT_FILE = PROJECT_DIR / "生成文件" / "风电:光伏功率预测准确率统计（2026年5月）.xlsx"
LOG_FILE = PROJECT_DIR / "生成文件" / "处理日志.txt"


class SkipExistingOutputsTest(unittest.TestCase):
    def test_existing_month_output_is_not_overwritten(self) -> None:
        if not OUTPUT_FILE.exists():
            self.skipTest(f"跳过本地回归测试，未找到已有输出文件：{OUTPUT_FILE}")
        original_stat = OUTPUT_FILE.stat()
        fixed_time = 1_700_000_000
        try:
            os.utime(OUTPUT_FILE, (fixed_time, fixed_time))

            result = subprocess.run(
                [sys.executable, str(SCRIPT)],
                cwd=PROGRAM_DIR,
                text=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                check=False,
            )

            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertEqual(OUTPUT_FILE.stat().st_mtime, fixed_time)
            self.assertIn("已跳过", LOG_FILE.read_text(encoding="utf-8"))
        finally:
            os.utime(OUTPUT_FILE, (original_stat.st_atime, original_stat.st_mtime))


if __name__ == "__main__":
    unittest.main()
