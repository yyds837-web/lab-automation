"""一键运行 lab-automation 全部单元测试（兼容含连字符的 Skill 目录名）。"""

from __future__ import annotations

import unittest
from pathlib import Path

PLUGIN_ROOT = Path(__file__).resolve().parent.parent


def discover_test_dirs(plugin_root: Path) -> list[Path]:
    """收集插件根下所有包含 test_*.py 的目录。"""
    dirs: list[Path] = []
    tests_dir = plugin_root / "tests"
    if tests_dir.is_dir():
        dirs.append(tests_dir)
    skills_dir = plugin_root / "skills"
    if skills_dir.is_dir():
        for skill_dir in sorted(skills_dir.iterdir(), key=lambda p: p.name):
            scripts_dir = skill_dir / "scripts"
            if scripts_dir.is_dir() and any(scripts_dir.glob("test_*.py")):
                dirs.append(scripts_dir)
    return dirs


def main() -> int:
    loader = unittest.TestLoader()
    suite = unittest.TestSuite()
    for test_dir in discover_test_dirs(PLUGIN_ROOT):
        discovered = loader.discover(
            start_dir=str(test_dir),
            top_level_dir=str(test_dir),
            pattern="test_*.py",
        )
        suite.addTests(discovered)

    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    return 0 if result.wasSuccessful() else 1


if __name__ == "__main__":
    raise SystemExit(main())
