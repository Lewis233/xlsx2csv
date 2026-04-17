#!/usr/bin/env python3
"""
xlsx2csv - 将Excel文件转换为CSV格式的命令行工具
"""

import pandas as pd
import sys
import os
import argparse
from pathlib import Path
from typing import Optional, List, Dict, Any
import logging
from datetime import datetime

# 设置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler(sys.stdout)
    ]
)
logger = logging.getLogger(__name__)


class XlsxToCsvConverter:
    """Excel转CSV转换器"""
    
    def __init__(self):
        self.supported_extensions = {'.xlsx', '.xls'}
    
    def convert_file(
        self,
        input_path: Path,
        output_path: Optional[Path] = None,
        sheet_name: Optional[str] = None,
        encoding: str = 'utf-8-sig',
        index: bool = False
    ) -> bool:
        """
        转换单个Excel文件
        
        Args:
            input_path: 输入文件路径
            output_path: 输出文件路径（可选）
            sheet_name: 工作表名称（可选）
            encoding: CSV文件编码
            index: 是否包含索引列
        
        Returns:
            bool: 转换是否成功
        """
        try:
            # 验证输入文件
            if not self._validate_input_file(input_path):
                return False
            
            # 读取Excel文件
            logger.info(f"正在读取: {input_path}")
            df = self._read_excel(input_path, sheet_name)
            if df is None:
                return False
            
            logger.info(f"  读取到 {len(df)} 行，{len(df.columns)} 列数据")
            
            # 确定输出文件路径
            if output_path is None:
                output_path = input_path.with_suffix('.csv')
            
            # 确保输出目录存在
            output_path.parent.mkdir(parents=True, exist_ok=True)
            
            # 保存为CSV
            self._save_to_csv(df, output_path, encoding, index)
            
            logger.info(f"转换完成: {output_path}")
            logger.info(f"  文件大小: {output_path.stat().st_size} 字节")
            
            # 显示数据摘要
            self._show_data_summary(df)
            
            return True
            
        except Exception as e:
            logger.error(f"转换失败: {e}")
            return False
    
    def convert_directory(
        self,
        input_dir: Path,
        output_dir: Path,
        sheet_name: Optional[str] = None,
        encoding: str = 'utf-8-sig',
        index: bool = False
    ) -> Dict[str, Any]:
        """
        批量转换目录中的Excel文件
        
        Args:
            input_dir: 输入目录
            output_dir: 输出目录
            sheet_name: 工作表名称（可选）
            encoding: CSV文件编码
            index: 是否包含索引列
        
        Returns:
            Dict: 转换结果统计
        """
        if not input_dir.exists():
            logger.error(f"输入目录不存在: {input_dir}")
            return {"success": False, "error": "输入目录不存在"}
        
        # 创建输出目录
        output_dir.mkdir(parents=True, exist_ok=True)
        
        # 查找所有Excel文件
        excel_files = []
        for ext in self.supported_extensions:
            excel_files.extend(input_dir.glob(f"*{ext}"))
        
        logger.info(f"在 {input_dir} 中找到 {len(excel_files)} 个Excel文件")
        
        results = {
            "total": len(excel_files),
            "success": 0,
            "failed": 0,
            "success_files": [],
            "failed_files": []
        }
        
        for i, excel_file in enumerate(excel_files, 1):
            logger.info(f"\n[{i}/{len(excel_files)}] 处理: {excel_file.name}")
            
            # 确定输出文件路径
            output_file = output_dir / f"{excel_file.stem}.csv"
            
            if self.convert_file(excel_file, output_file, sheet_name, encoding, index):
                results["success"] += 1
                results["success_files"].append(str(output_file))
            else:
                results["failed"] += 1
                results["failed_files"].append(str(excel_file))
        
        return results
    
    def _validate_input_file(self, file_path: Path) -> bool:
        """验证输入文件"""
        if not file_path.exists():
            logger.error(f"文件不存在: {file_path}")
            return False
        
        if file_path.suffix.lower() not in self.supported_extensions:
            logger.error(f"不支持的文件格式: {file_path.suffix}，支持格式: {self.supported_extensions}")
            return False
        
        return True
    
    def _read_excel(self, file_path: Path, sheet_name: Optional[str]) -> Optional[pd.DataFrame]:
        """读取Excel文件"""
        try:
            if sheet_name:
                df = pd.read_excel(file_path, sheet_name=sheet_name, engine='openpyxl')
                logger.info(f"  使用工作表: {sheet_name}")
            else:
                df = pd.read_excel(file_path, engine='openpyxl')
            
            return df
        except Exception as e:
            logger.error(f"读取Excel文件失败: {e}")
            return None
    
    def _save_to_csv(self, df: pd.DataFrame, output_path: Path, encoding: str, index: bool):
        """保存为CSV文件"""
        try:
            df.to_csv(output_path, index=index, encoding=encoding)
        except Exception as e:
            logger.error(f"保存CSV文件失败: {e}")
            raise
    
    def _show_data_summary(self, df: pd.DataFrame):
        """显示数据摘要"""
        print("\n" + "=" * 50)
        print("数据摘要:")
        print("=" * 50)
        print(f"行数: {len(df)}")
        print(f"列数: {len(df.columns)}")
        print(f"列名: {', '.join(df.columns)}")
        print(f"数据类型:")
        for col in df.columns:
            dtype = str(df[col].dtype)
            non_null = df[col].notna().sum()
            print(f"  {col}: {dtype} ({non_null}个非空值)")
        print("\n前5行数据:")
        print(df.head())
        print("=" * 50)


def main():
    """主函数：解析命令行参数并执行转换"""
    parser = argparse.ArgumentParser(
        description='xlsx2csv - Excel转CSV命令行工具',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例：
  # 单文件转换
  xlsx2csv input.xlsx output.csv
  xlsx2csv input.xlsx -s Sheet1 output.csv
  xlsx2csv input.xlsx  # 自动生成同名.csv文件
  
  # 批量转换
  xlsx2csv -d input_dir output_dir
  xlsx2csv -d input_dir output_dir -s Sheet1
  
  # 其他选项
  xlsx2csv input.xlsx -e gbk output.csv  # 使用GBK编码
  xlsx2csv input.xlsx --index output.csv # 包含索引列
        """
    )
    
    # 单文件转换参数
    parser.add_argument('input', nargs='?', help='输入文件或目录路径')
    parser.add_argument('output', nargs='?', help='输出文件或目录路径')
    
    # 可选参数
    parser.add_argument('-s', '--sheet', dest='sheet_name',
                       help='工作表名称（默认第一个工作表）')
    parser.add_argument('-d', '--directory', dest='directory_mode',
                       action='store_true',
                       help='批量转换目录模式')
    parser.add_argument('-e', '--encoding', dest='encoding',
                       default='utf-8-sig',
                       help='输出CSV文件编码（默认: utf-8-sig）')
    parser.add_argument('--index', dest='include_index',
                       action='store_true',
                       help='包含索引列')
    parser.add_argument('-v', '--verbose', dest='verbose',
                       action='store_true',
                       help='显示详细日志')
    
    args = parser.parse_args()
    
    # 设置日志级别
    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)
    
    # 显示程序信息
    print("=" * 60)
    print("xlsx2csv - Excel文件转CSV格式工具")
    print("版本: 1.0.0")
    print(f"时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)
    
    converter = XlsxToCsvConverter()
    
    if args.directory_mode:
        # 批量转换模式
        if not args.input or not args.output:
            logger.error("批量转换模式需要输入目录和输出目录")
            parser.print_help()
            sys.exit(1)
        
        logger.info(f"批量转换模式：")
        logger.info(f"  输入目录: {args.input}")
        logger.info(f"  输出目录: {args.output}")
        if args.sheet_name:
            logger.info(f"  工作表: {args.sheet_name}")
        logger.info(f"  编码: {args.encoding}")
        
        results = converter.convert_directory(
            Path(args.input),
            Path(args.output),
            args.sheet_name,
            args.encoding,
            args.include_index
        )
        
        print("\n" + "=" * 60)
        print("批量转换完成！")
        print("=" * 60)
        print(f"总文件数: {results['total']}")
        print(f"成功: {results['success']}")
        print(f"失败: {results['failed']}")
        
        if results['failed'] > 0:
            print(f"\n失败的文件:")
            for f in results['failed_files'][:5]:  # 只显示前5个失败文件
                print(f"  - {f}")
            if len(results['failed_files']) > 5:
                print(f"  ... 还有 {len(results['failed_files']) - 5} 个失败文件")
    
    else:
        # 单文件转换模式
        if not args.input:
            logger.error("需要输入文件路径")
            parser.print_help()
            sys.exit(1)
        
        logger.info(f"单文件转换模式：")
        logger.info(f"  输入文件: {args.input}")
        if args.output:
            logger.info(f"  输出文件: {args.output}")
        if args.sheet_name:
            logger.info(f"  工作表: {args.sheet_name}")
        logger.info(f"  编码: {args.encoding}")
        
        success = converter.convert_file(
            Path(args.input),
            Path(args.output) if args.output else None,
            args.sheet_name,
            args.encoding,
            args.include_index
        )
        
        if not success:
            logger.error("转换失败！")
            sys.exit(1)
        
        print("\n" + "=" * 60)
        print("转换成功！")
        print("=" * 60)


if __name__ == "__main__":
    main()


# 单元测试占位符
def test_conversion():
    """单元测试函数"""
    import tempfile
    import pandas as pd
    from pathlib import Path
    
    converter = XlsxToCsvConverter()
    
    # 创建测试Excel文件
    test_data = {
        'Test1': ['A', 'B', 'C'],
        'Test2': [1, 2, 3]
    }
    df = pd.DataFrame(test_data)
    
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)
        xlsx_file = tmpdir_path / 'test.xlsx'
        csv_file = tmpdir_path / 'test.csv'
        
        # 保存测试Excel
        df.to_excel(xlsx_file, index=False)
        
        # 测试转换
        result = converter.convert_file(xlsx_file, csv_file)
        
        # 验证转换结果
        if result and csv_file.exists():
            df_csv = pd.read_csv(csv_file)
            assert len(df_csv) == 3
            assert list(df_csv.columns) == ['Test1', 'Test2']
            print("测试通过！")
        else:
            print("测试失败！")