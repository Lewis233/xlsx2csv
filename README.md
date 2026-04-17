# xlsx2csv - Excel转CSV命令行工具

![Python Version](https://img.shields.io/badge/python-3.8%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)
![Status](https://img.shields.io/badge/status-stable-brightgreen)

一个简单高效的命令行工具，用于将 Excel 文件（.xlsx）转换为 CSV 格式。

## ✨ 功能特性

- ✅ **单文件转换** - 支持单个 Excel 文件转换
- ✅ **批量转换** - 支持目录批量转换
- ✅ **多工作表支持** - 可指定工作表名称
- ✅ **编码支持** - 支持多种输出编码（UTF-8, GBK 等）
- ✅ **错误处理** - 完善的错误处理和日志记录
- ✅ **数据类型保持** - 数值、文本、日期等格式保持不变
- ✅ **进度显示** - 实时显示转换进度
- ✅ **数据摘要** - 转换后显示数据统计信息

## 📦 安装

### 从源代码安装

```bash
# 克隆仓库
git clone https://github.com/yourusername/xlsx2csv.git
cd xlsx2csv

# 安装依赖
pip install -r requirements.txt

# 安装工具
pip install -e .
```

### 使用 pip 安装

```bash
pip install xlsx2csv-tool
```

## 🚀 快速开始

### 基本使用

```bash
# 转换单个文件（自动生成同名.csv文件）
xlsx2csv input.xlsx

# 指定输出文件路径
xlsx2csv input.xlsx output.csv

# 指定工作表名称
xlsx2csv input.xlsx -s "Sheet1" output.csv

# 批量转换目录
xlsx2csv -d input_dir output_dir
```

### 更多选项

```bash
# 使用GBK编码输出
xlsx2csv input.xlsx -e gbk output.csv

# 包含索引列
xlsx2csv input.xlsx --index output.csv

# 显示详细日志
xlsx2csv input.xlsx -v output.csv

# 查看帮助
xlsx2csv --help
```

## 📝 使用示例

### 示例1：单文件转换

```bash
xlsx2csv 员工信息.xlsx 员工信息.csv
```

输出：
```
============================================================
xlsx2csv - Excel文件转CSV格式工具
版本: 1.0.0
时间: 2024-01-01 10:30:00
============================================================
单文件转换模式：
  输入文件: 员工信息.xlsx
  输出文件: 员工信息.csv
正在读取: 员工信息.xlsx
  读取到 50 行，5 列数据
转换完成: 员工信息.csv
  文件大小: 1234 字节

============================================================
转换成功！
============================================================
```

### 示例2：批量转换

```bash
xlsx2csv -d ./excel_files ./csv_output -s "DataSheet"
```

输出：
```
============================================================
xlsx2csv - Excel文件转CSV格式工具
版本: 1.0.0
时间: 2024-01-01 10:35:00
============================================================
批量转换模式：
  输入目录: ./excel_files
  输出目录: ./csv_output
  工作表: DataSheet
在 ./excel_files 中找到 3 个Excel文件

[1/3] 处理: sales_data.xlsx
正在读取: sales_data.xlsx
  使用工作表: DataSheet
  读取到 1000 行，8 列数据
转换完成: ./csv_output/sales_data.csv

[2/3] 处理: users.xlsx
...

[3/3] 处理: products.xlsx
...

============================================================
批量转换完成！
============================================================
总文件数: 3
成功: 3
失败: 0
```

## 🏗️ 项目结构

```
xlsx2csv/
├── xlsx2csv.py          # 主程序
├── setup.py            # 包配置
├── requirements.txt    # 依赖列表
├── README.md          # 说明文档
├── LICENSE            # 开源许可证
├── tests/             # 测试文件
│   ├── test_converter.py
│   └── test_data/
├── examples/          # 示例文件
│   ├── sample.xlsx
│   └── sample.csv
└── .github/workflows/ # GitHub Actions配置
    └── ci.yml
```

## 🧪 测试

运行单元测试：

```bash
# 安装测试依赖
pip install pytest

# 运行测试
pytest tests/
```

## 🤝 贡献

欢迎贡献代码！请遵循以下步骤：

1. Fork 本项目
2. 创建功能分支 (`git checkout -b feature/AmazingFeature`)
3. 提交更改 (`git commit -m 'Add some AmazingFeature'`)
4. 推送到分支 (`git push origin feature/AmazingFeature`)
5. 开启一个 Pull Request

### 开发指南

- 使用 `black` 格式化代码
- 使用 `flake8` 检查代码规范
- 使用 `mypy` 进行类型检查
- 添加适当的测试用例

## 📄 许可证

本项目采用 MIT 许可证 - 查看 [LICENSE](LICENSE) 文件了解详情。

## 📞 支持

- 提交 Issue: [GitHub Issues](https://github.com/yourusername/xlsx2csv/issues)
- 功能请求: 创建新的 Issue 并标记为 enhancement

## 🚧 路线图

- [ ] 支持更多 Excel 格式 (.xls)
- [ ] 添加 Web 界面
- [ ] 支持数据库直接导出
- [ ] 添加 Docker 镜像
- [ ] 集成到 CI/CD 流水线

---

*由 Python智能助手团队 创建于 2024年*