"""Build hook to embed plugin.json, README.md, assets/, and skills/ into wheel builds without duplicating files in Git."""
from __future__ import annotations

import shutil
from pathlib import Path

from setuptools import setup
from setuptools.command.build_py import build_py as _build_py

ROOT = Path(__file__).resolve().parent


class BuildPyWithPluginAssets(_build_py):
    def run(self) -> None:
        super().run()
        bundle_root = Path(self.build_lib) / "scholar_deck" / "_bundle"
        bundle_root.mkdir(parents=True, exist_ok=True)
        for rel in ("plugin.json", "README.md"):
            src = ROOT / rel
            if src.is_file():
                shutil.copy2(src, bundle_root / rel)
        for sub in ("assets", "skills"):
            src_dir = ROOT / sub
            if src_dir.is_dir():
                shutil.copytree(src_dir, bundle_root / sub, dirs_exist_ok=True)


setup(cmdclass={"build_py": BuildPyWithPluginAssets})
