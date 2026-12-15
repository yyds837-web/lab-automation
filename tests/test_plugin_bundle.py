"""lab-automation 插件整体清单、目录规范与开源脱敏自检测试。"""

from __future__ import annotations

import json
import re
import unittest
from pathlib import Path

PLUGIN_ROOT = Path(__file__).resolve().parent.parent
EXPECTED_SKILLS = ("auto-data-report", "pdf-organizer")
ALLOWED_PLUGIN_FIELDS = frozenset(
    {
        "name",
        "displayName",
        "version",
        "description",
        "logo",
        "suggestedPrompts",
        "author",
        "homepage",
        "repository",
        "disabled",
    }
)
KEBAB_CASE = re.compile(r"^[a-z0-9]+(?:-[a-z0-9]+)*$")
FORBIDDEN_PRIVATE_TOKENS = ("grouting", "注浆", "反重力", "automation/scripts/")


def _parse_frontmatter(skill_md: Path) -> dict[str, str]:
    lines = skill_md.read_text(encoding="utf-8-sig").splitlines()
    if not lines or lines[0].strip() != "---":
        return {}
    end_idx = next((i for i in range(1, len(lines)) if lines[i].strip() == "---"), None)
    if end_idx is None:
        return {}

    fields: dict[str, str] = {}
    current_key: str | None = None
    block: list[str] = []

    def _flush() -> None:
        nonlocal current_key, block
        if current_key is not None:
            fields[current_key] = " ".join(x.strip() for x in block if x.strip())
        current_key = None
        block = []

    for raw in lines[1:end_idx]:
        if current_key is not None and (raw.startswith(" ") or raw.startswith("\t")):
            block.append(raw)
            continue
        if current_key is not None:
            _flush()
        if ":" not in raw or raw.strip().startswith("#"):
            continue
        k, v = raw.split(":", 1)
        k, v = k.strip(), v.strip()
        if v in (">", ">-", "|", "|-"):
            current_key = k
            block = []
        else:
            fields[k] = v.strip("'\"")
    _flush()
    return fields


class TestLabAutomationBundle(unittest.TestCase):
    def test_plugin_manifest_and_assets_are_valid(self) -> None:
        manifest_path = PLUGIN_ROOT / "plugin.json"
        self.assertTrue(manifest_path.is_file(), "缺少 plugin.json")

        manifest = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
        self.assertEqual(manifest.get("name"), "lab-automation")
        self.assertEqual(manifest.get("repository"), "https://github.com/yyds837-web/lab-automation")
        self.assertTrue(manifest.get("description", "").strip())

        unknown = set(manifest.keys()) - ALLOWED_PLUGIN_FIELDS
        self.assertEqual(unknown, set(), f"plugin.json 包含未受支持的顶层字段: {unknown}")

        logo_rel = manifest.get("logo", "")
        self.assertEqual(logo_rel, "assets/logo.svg")
        logo_path = PLUGIN_ROOT / logo_rel
        self.assertTrue(logo_path.is_file(), "logo.svg 文件不存在")
        self.assertIn("<svg", logo_path.read_text(encoding="utf-8"))

        prompts = manifest.get("suggestedPrompts", [])
        self.assertEqual(len(prompts), 3)
        self.assertTrue(all(isinstance(p, str) and p.strip() for p in prompts))

    def test_docs_license_gitignore_and_rules_are_compliant(self) -> None:
        for req in ("README.md", "LICENSE", ".gitignore"):
            self.assertTrue((PLUGIN_ROOT / req).is_file(), f"缺少 {req}")

        rules_md = PLUGIN_ROOT / "rules" / "AGENTS.md"
        self.assertTrue(rules_md.is_file(), "缺少 rules/AGENTS.md")
        rules_text = rules_md.read_text(encoding="utf-8")
        self.assertTrue(rules_text.strip())
        # 按 Antigravity 插件规范，rules/AGENTS.md 必须为纯 Markdown，不含 frontmatter
        self.assertFalse(rules_text.lstrip().startswith("---"))

    def test_bundled_skills_frontmatter_and_scripts_exist(self) -> None:
        skills_root = PLUGIN_ROOT / "skills"
        found = tuple(sorted(p.name for p in skills_root.iterdir() if p.is_dir()))
        self.assertEqual(found, EXPECTED_SKILLS)

        for skill_name in EXPECTED_SKILLS:
            skill_md = skills_root / skill_name / "SKILL.md"
            self.assertTrue(skill_md.is_file(), f"缺少 {skill_md}")
            fm = _parse_frontmatter(skill_md)
            self.assertEqual(fm.get("name"), skill_name)
            self.assertTrue(KEBAB_CASE.match(skill_name))
            self.assertTrue(fm.get("description", "").strip())
            self.assertTrue((skills_root / skill_name / "scripts").is_dir())

    def test_no_private_workspace_leaks_in_plugin_bundle(self) -> None:
        skip_dirs = {".venv", "__pycache__"}
        for file_path in PLUGIN_ROOT.rglob("*"):
            rel_parts = file_path.relative_to(PLUGIN_ROOT).parts
            if any(part in skip_dirs or part.startswith(".") for part in rel_parts[:-1]):
                continue
            if not file_path.is_file():
                continue
            if file_path.suffix.lower() not in {".py", ".md", ".json", ".svg"}:
                continue
            if file_path.name == "test_plugin_bundle.py":
                continue
            text = file_path.read_text(encoding="utf-8")
            for token in FORBIDDEN_PRIVATE_TOKENS:
                self.assertNotIn(
                    token,
                    text,
                    f"检测到私有或旧工作区硬编码字符串 `{token}` 出现在 {file_path}",
                )


if __name__ == "__main__":
    unittest.main()
