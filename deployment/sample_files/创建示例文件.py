#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
创建示例Excel文件
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime, date
import json
import os

def create_sample_source_file():
    """创建示例源文件"""
    wb = Workbook()
    ws = wb.active
    ws.title = "员工信息"
    
    # 设置标题行
    headers = ["员工编号", "姓名", "部门", "职位", "入职日期", "工资", "联系电话", "邮箱"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
    
    # 添加示例数据
    sample_data = [
        ["E001", "张三", "技术部", "软件工程师", date(2023, 1, 15), 8000, "13800138001", "zhangsan@company.com"],
        ["E002", "李四", "销售部", "销售经理", date(2022, 6, 10), 9500, "13800138002", "lisi@company.com"],
        ["E003", "王五", "人事部", "人事专员", date(2023, 3, 20), 6500, "13800138003", "wangwu@company.com"],
        ["E004", "赵六", "财务部", "会计师", date(2022, 9, 5), 7500, "13800138004", "zhaoliu@company.com"],
        ["E005", "钱七", "技术部", "测试工程师", date(2023, 5, 8), 7000, "13800138005", "qianqi@company.com"],
        ["E006", "", "市场部", "市场专员", date(2023, 2, 12), "", "13800138006", ""],  # 包含空值
        ["E007", "孙八", "技术部", "产品经理", date(2022, 11, 30), 10000, "13800138007", "sunba@company.com"],
        ["E008", "周九", "   ", "运营专员", date(2023, 4, 18), 6800, "", "zhoujiu@company.com"],  # 包含空白字符
    ]
    
    for row, data in enumerate(sample_data, 2):
        for col, value in enumerate(data, 1):
            ws.cell(row=row, column=col, value=value)
    
    # 添加公式示例
    ws["I1"] = "年薪"
    ws["I1"].font = Font(bold=True)
    ws["I1"].fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    
    for row in range(2, 10):
        if ws[f"F{row}"].value:  # 如果工资不为空
            ws[f"I{row}"] = f"=F{row}*12"
    
    # 调整列宽
    column_widths = [12, 10, 12, 15, 12, 10, 15, 25, 10]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width
    
    wb.save("test_source.xlsx")
    print("✅ 创建示例源文件: test_source.xlsx")

def create_sample_destination_file():
    """创建示例目标文件"""
    wb = Workbook()
    ws = wb.active
    ws.title = "员工汇总"
    
    # 设置标题行
    headers = ["序号", "员工姓名", "所属部门", "联系方式", "备注"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
    
    # 添加一些预设数据
    ws["A2"] = 1
    ws["B2"] = "示例员工"
    ws["C2"] = "示例部门"
    ws["D2"] = "示例联系方式"
    ws["E2"] = "这是示例数据"
    
    # 调整列宽
    column_widths = [8, 15, 15, 20, 30]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width
    
    wb.save("test_destination.xlsx")
    print("✅ 创建示例目标文件: test_destination.xlsx")

def create_sample_mapping_config():
    """创建示例映射配置"""
    mapping_config = {
        "mapping_1": {
            "source_file": "test_source.xlsx",
            "source_sheet": "员工信息",
            "source_cell": "B2",
            "dest_file": "test_destination.xlsx",
            "dest_sheet": "员工汇总",
            "dest_cell": "B3",
            "description": "复制员工姓名"
        },
        "mapping_2": {
            "source_file": "test_source.xlsx",
            "source_sheet": "员工信息",
            "source_cell": "C2",
            "dest_file": "test_destination.xlsx",
            "dest_sheet": "员工汇总",
            "dest_cell": "C3",
            "description": "复制部门信息"
        },
        "mapping_3": {
            "source_file": "test_source.xlsx",
            "source_sheet": "员工信息",
            "source_cell": "G2",
            "dest_file": "test_destination.xlsx",
            "dest_sheet": "员工汇总",
            "dest_cell": "D3",
            "description": "复制联系电话"
        }
    }
    
    with open("test_mappings.json", "w", encoding="utf-8") as f:
        json.dump(mapping_config, f, ensure_ascii=False, indent=2)
    
    print("✅ 创建示例映射配置: test_mappings.json")

def create_readme():
    """创建示例文件说明"""
    readme_content = """# 示例文件说明

## 文件列表

### 1. test_source.xlsx - 示例源文件
- **用途**: 包含要复制的员工数据
- **内容**: 员工编号、姓名、部门、职位等信息
- **特点**: 
  - 包含完整的员工信息
  - 有空值和格式不一致的数据（用于测试数据验证功能）
  - 包含Excel公式（年薪计算）

### 2. test_destination.xlsx - 示例目标文件
- **用途**: 数据复制的目标位置
- **内容**: 员工汇总表模板
- **特点**: 
  - 简化的字段结构
  - 预设的表头格式
  - 包含一行示例数据

### 3. test_mappings.json - 示例映射配置
- **用途**: 预定义的映射关系配置
- **内容**: 从源文件到目标文件的映射规则
- **特点**: 
  - 包含3个映射关系
  - 演示不同类型的数据映射
  - 可直接加载使用

## 使用方法

### 快速开始
1. 启动Excel数据复制工具
2. 切换到"交互式映射"选项卡
3. 选择 `test_source.xlsx` 作为源文件
4. 选择 `test_destination.xlsx` 作为目标文件
5. 点击"加载映射"，选择 `test_mappings.json`
6. 点击"执行映射"开始复制数据

### 练习建议
1. **基础练习**: 使用预设的映射配置
2. **进阶练习**: 创建新的映射关系
3. **质量验证**: 使用数据质量验证功能
4. **批量处理**: 复制多个源文件到同一目标

## 数据说明

### 源文件数据特点
- **完整数据**: 张三、李四、王五等员工的完整信息
- **空值数据**: 第6行员工姓名和工资为空
- **格式问题**: 第8行部门字段包含空白字符
- **公式数据**: I列包含年薪计算公式

### 预期结果
执行映射后，目标文件应该包含：
- 员工姓名: 张三
- 所属部门: 技术部  
- 联系方式: 13800138001

## 故障排除

### 常见问题
1. **文件打开失败**: 确保Excel文件没有被其他程序占用
2. **映射加载失败**: 检查JSON文件格式是否正确
3. **数据复制不完整**: 验证源单元格是否包含数据

### 获取帮助
- 查看完整用户手册
- 使用软件内置的数据验证功能
- 检查操作日志获取详细信息

---

*这些示例文件帮助您快速了解软件功能，建议在处理实际数据前先用这些文件练习。*
"""
    
    with open("README.md", "w", encoding="utf-8") as f:
        f.write(readme_content)
    
    print("✅ 创建示例文件说明: README.md")

def main():
    """主函数"""
    print("正在创建示例文件...")
    print()
    
    try:
        create_sample_source_file()
        create_sample_destination_file()
        create_sample_mapping_config()
        create_readme()
        
        print()
        print("🎉 所有示例文件创建完成！")
        print()
        print("文件列表:")
        print("- test_source.xlsx (示例源文件)")
        print("- test_destination.xlsx (示例目标文件)")
        print("- test_mappings.json (示例映射配置)")
        print("- README.md (使用说明)")
        print()
        print("现在您可以使用这些文件来练习软件操作了！")
        
    except Exception as e:
        print(f"❌ 创建示例文件时出错: {str(e)}")
        return False
    
    return True

if __name__ == "__main__":
    main()
    input("按任意键退出...")
