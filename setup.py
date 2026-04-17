#!/usr/bin/env python3
"""
xlsx2csv - Python包配置
"""

from setuptools import setup, find_packages
import os

# 读取README.md内容
with open("README.md", "r", encoding="utf-8") as fh:
    long_description = fh.read()

# 读取requirements.txt
with open("requirements.txt", "r", encoding="utf-8") as fh:
    requirements = [line.strip() for line in fh if line.strip() and not line.startswith("#")]

setup(
    name="xlsx2csv-tool",
    version="1.0.0",
    author="Python智能助手团队",
    author_email="noreply@example.com",
    description="将Excel文件转换为CSV格式的命令行工具",
    long_description=long_description,
    long_description_content_type="text/markdown",
    url="https://github.com/yourusername/xlsx2csv",
    packages=find_packages(),
    classifiers=[
        "Development Status :: 4 - Beta",
        "Intended Audience :: Developers",
        "Intended Audience :: End Users/Desktop",
        "Topic :: Software Development :: Build Tools",
        "Topic :: Office/Business :: Financial :: Spreadsheet",
        "Topic :: Text Processing :: Filters",
        "License :: OSI Approved :: MIT License",
        "Programming Language :: Python :: 3",
        "Programming Language :: Python :: 3.8",
        "Programming Language :: Python :: 3.9",
        "Programming Language :: Python :: 3.10",
        "Programming Language :: Python :: 3.11",
        "Operating System :: OS Independent",
    ],
    python_requires=">=3.8",
    install_requires=requirements,
    entry_points={
        "console_scripts": [
            "xlsx2csv=xlsx2csv:main",
        ],
    },
    include_package_data=True,
    keywords="excel, csv, conversion, command-line, data-processing",
    project_urls={
        "Bug Reports": "https://github.com/yourusername/xlsx2csv/issues",
        "Source": "https://github.com/yourusername/xlsx2csv",
    },
)