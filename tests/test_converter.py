#!/usr/bin/env python3
"""
xlsx2csv 单元测试
"""

import pytest
import pandas as pd
import tempfile
from pathlib import Path
import sys
import os

# 添加项目路径
sys.path.insert(0, str(Path(__file__).parent.parent))

from xlsx2csv import XlsxToCsvConverter


class TestXlsxToCsvConverter:
    """XlsxToCsvConverter测试类"""
    
    def setup_method(self):
        """每个测试方法前的设置"""
        self.converter = XlsxToCsvConverter()
        self.temp_dir = tempfile.mkdtemp()
    
    def teardown_method(self):
        """每个测试方法后的清理"""
        # 清理临时目录
        import shutil
        if os.path.exists(self.temp_dir):
            shutil.rmtree(self.temp_dir)
    
    def test_validate_input_file(self):
        """测试输入文件验证"""
        temp_dir = Path(self.temp_dir)
        
        # 创建测试文件
        test_file = temp_dir / "test.xlsx"
        test_file.touch()
        
        # 测试文件存在
        assert self.converter._validate_input_file(test_file) == True
        
        # 测试文件不存在
        non_existent = temp_dir / "nonexistent.xlsx"
        assert self.converter._validate_input_file(non_existent) == False
        
        # 测试不支持的文件格式
        wrong_ext = temp_dir / "test.txt"
        wrong_ext.touch()
        assert self.converter._validate_input_file(wrong_ext) == False
    
    def test_read_excel_success(self):
        """测试成功读取Excel文件"""
        temp_dir = Path(self.temp_dir)
        
        # 创建测试Excel文件
        test_data = {
            'Column1': ['A', 'B', 'C'],
            'Column2': [1, 2, 3]
        }
        df = pd.DataFrame(test_data)
        
        test_file = temp_dir / "test.xlsx"
        df.to_excel(test_file, index=False)
        
        # 测试读取
        result = self.converter._read_excel(test_file, None)
        
        assert result is not None
        assert len(result) == 3
        assert list(result.columns) == ['Column1', 'Column2']
    
    def test_read_excel_with_sheet_name(self):
        """测试按工作表名称读取Excel"""
        temp_dir = Path(self.temp_dir)
        
        # 创建有多工作表的Excel文件
        with pd.ExcelWriter(temp_dir / "multi_sheet.xlsx", engine='openpyxl') as writer:
            df1 = pd.DataFrame({'A': [1, 2, 3]})
            df2 = pd.DataFrame({'B': [4, 5, 6]})
            df1.to_excel(writer, sheet_name='Sheet1', index=False)
            df2.to_excel(writer, sheet_name='Sheet2', index=False)
        
        # 测试读取指定工作表
        result = self.converter._read_excel(temp_dir / "multi_sheet.xlsx", 'Sheet2')
        
        assert result is not None
        assert 'B' in result.columns
        assert len(result) == 3
    
    def test_save_to_csv(self):
        """测试保存CSV文件"""
        temp_dir = Path(self.temp_dir)
        
        # 创建测试数据
        test_data = {
            'Name': ['Alice', 'Bob', 'Charlie'],
            'Score': [85.5, 92.0, 78.5]
        }
        df = pd.DataFrame(test_data)
        
        output_file = temp_dir / "output.csv"
        
        # 测试保存
        self.converter._save_to_csv(df, output_file, 'utf-8-sig', False)
        
        # 验证文件存在
        assert output_file.exists()
        
        # 验证文件内容
        df_read = pd.read_csv(output_file)
        assert len(df_read) == 3
        assert 'Name' in df_read.columns
        assert 'Score' in df_read.columns
    
    def test_convert_file_success(self):
        """测试成功转换单个文件"""
        temp_dir = Path(self.temp_dir)
        
        # 创建测试Excel文件
        test_data = {
            'ID': [1, 2, 3],
            'Name': ['Test1', 'Test2', 'Test3']
        }
        df = pd.DataFrame(test_data)
        
        input_file = temp_dir / "input.xlsx"
        output_file = temp_dir / "output.csv"
        
        df.to_excel(input_file, index=False)
        
        # 执行转换
        result = self.converter.convert_file(input_file, output_file)
        
        # 验证结果
        assert result == True
        assert output_file.exists()
        
        # 验证CSV内容
        df_csv = pd.read_csv(output_file)
        assert len(df_csv) == 3
        assert list(df_csv.columns) == ['ID', 'Name']
    
    def test_convert_file_auto_output_name(self):
        """测试自动生成输出文件名"""
        temp_dir = Path(self.temp_dir)
        
        # 创建测试Excel文件
        test_data = {'Test': [1, 2, 3]}
        df = pd.DataFrame(test_data)
        
        input_file = temp_dir / "data.xlsx"
        df.to_excel(input_file, index=False)
        
        # 执行转换（不指定输出路径）
        result = self.converter.convert_file(input_file)
        
        # 验证结果
        assert result == True
        
        # 验证自动生成的CSV文件
        expected_file = temp_dir / "data.csv"
        assert expected_file.exists()
    
    def test_convert_directory(self):
        """测试批量转换目录"""
        temp_dir = Path(self.temp_dir)
        input_dir = temp_dir / "input"
        output_dir = temp_dir / "output"
        
        input_dir.mkdir()
        
        # 创建多个测试Excel文件
        for i in range(3):
            df = pd.DataFrame({'Data': [i * 10, i * 20, i * 30]})
            df.to_excel(input_dir / f"file_{i}.xlsx", index=False)
        
        # 执行批量转换
        results = self.converter.convert_directory(input_dir, output_dir)
        
        # 验证结果
        assert results['total'] == 3
        assert results['success'] == 3
        assert results['failed'] == 0
        assert len(results['success_files']) == 3
        
        # 验证输出文件
        for i in range(3):
            output_file = output_dir / f"file_{i}.csv"
            assert output_file.exists()
    
    def test_converter_invalid_file(self):
        """测试无效文件处理"""
        temp_dir = Path(self.temp_dir)
        
        # 创建无效文件（空的xlsx文件）
        invalid_file = temp_dir / "invalid.xlsx"
        invalid_file.write_bytes(b'invalid content')
        
        output_file = temp_dir / "output.csv"
        
        # 执行转换（应该失败）
        result = self.converter.convert_file(invalid_file, output_file)
        
        # 验证结果
        assert result == False
        assert not output_file.exists()


def test_integration():
    """集成测试：完整的命令行工作流"""
    import subprocess
    import tempfile
    import pandas as pd
    
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)
        
        # 创建测试Excel文件
        test_data = {
            '测试列1': ['值1', '值2', '值3'],
            '测试列2': [100, 200, 300]
        }
        df = pd.DataFrame(test_data)
        
        input_file = tmpdir_path / "测试文件.xlsx"
        output_file = tmpdir_path / "测试文件.csv"
        
        df.to_excel(input_file, index=False)
        
        # 运行命令行工具
        script_path = Path(__file__).parent.parent / "xlsx2csv.py"
        
        result = subprocess.run(
            [sys.executable, str(script_path), str(input_file), str(output_file)],
            capture_output=True,
            text=True,
            encoding='utf-8'
        )
        
        # 验证命令行执行
        assert result.returncode == 0
        assert "转换成功" in result.stdout
        assert output_file.exists()
        
        # 验证文件内容
        df_csv = pd.read_csv(output_file)
        assert len(df_csv) == 3
        assert '测试列1' in df_csv.columns
        assert '测试列2' in df_csv.columns


if __name__ == "__main__":
    pytest.main([__file__, "-v"])