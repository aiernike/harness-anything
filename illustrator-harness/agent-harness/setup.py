# -*- coding: utf-8 -*-
"""cli-anything-illustrator — 通过 COM 自动化操控 Adobe Illustrator。

说明：原仓库这份 setup.py 是从 PowerPoint 包复制来的，引用了不存在的
`cli_anything/powerpoint/README.md`，且包名写成 cli-anything-powerpoint，
导致 `pip install .` 在读取 long_description 时就 FileNotFoundError。
这里按实际目录结构修正：源码目录是 `illustrator/`，但 CLI 内部以
`cli_anything.illustrator.*` 导入，因此用 package_dir 做映射。
"""

from setuptools import setup

setup(
    name="cli-anything-illustrator",
    version="1.0.0",
    description=(
        "CLI harness for controlling Adobe Illustrator — create documents, "
        "draw shapes and text, and export AI/SVG/PNG/JPEG/PDF."
    ),
    author="cli-anything contributors",
    python_requires=">=3.10",
    packages=[
        "cli_anything",
        "cli_anything.illustrator",
        "cli_anything.illustrator.core",
        "cli_anything.illustrator.utils",
        "cli_anything.illustrator.tests",
    ],
    package_dir={
        "cli_anything": ".",
        "cli_anything.illustrator": "illustrator",
        "cli_anything.illustrator.core": "illustrator/core",
        "cli_anything.illustrator.utils": "illustrator/utils",
        "cli_anything.illustrator.tests": "illustrator/tests",
    },
    install_requires=[
        "click>=8.0",
        "pywin32>=305",
    ],
    entry_points={
        "console_scripts": [
            "cli-anything-illustrator=cli_anything.illustrator.illustrator_cli:cli",
        ],
    },
    classifiers=[
        "Development Status :: 4 - Beta",
        "Environment :: Console",
        "Operating System :: Microsoft :: Windows",
        "Programming Language :: Python :: 3.10",
        "Topic :: Multimedia :: Graphics",
    ],
)
