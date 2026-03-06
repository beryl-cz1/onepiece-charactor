import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

def extract_and_highlight_numbers(file_path, sheet_name):
    """
    在原Excel文件中标记大于100的数字
    
    参数：
    file_path: Excel文件路径
    sheet_name: 工作表名称
    
    直接在原文件上修改，包含大于100数字的单元格会被标红
    """
    
    # 使用openpyxl加载工作簿
    wb = load_workbook(file_path)
    
    # 检查工作表是否存在
    if sheet_name not in wb.sheetnames:
        print(f"错误：工作表 '{sheet_name}' 不存在")
        print(f"可用工作表：{wb.sheetnames}")
        return
    
    ws = wb[sheet_name]
    
    # 创建红色字体样式
    red_font = Font(color="FF0000")  # 红色
    highlight_fill = PatternFill(start_color='FFFF00',  # 黄色背景
                                 end_color='FFFF00',
                                 fill_type='solid')
    
    large_numbers_count = 0
    
    print("开始查找并标记大于100的数字...")
    print("-" * 50)
    
    # 遍历所有单元格
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and isinstance(cell.value, str):
                cell_text = str(cell.value).strip()
                if not cell_text:
                    continue
                
                # 存储原始文本和标记后的文本
                new_text_parts = []
                found_large = False
                
                # 分割逗号（中文或英文）
                items = re.split(r'[，,]', cell_text)
                
                for item in items:
                    item = item.strip()
                    if not item:
                        continue
                    
                    # 处理数字范围（如 551-552）
                    if '-' in item:
                        range_parts = item.split('-')
                        if len(range_parts) == 2:
                            try:
                                start = int(range_parts[0].strip())
                                end = int(range_parts[1].strip())
                                
                                # 检查范围中是否有大于100的数字
                                range_has_large = any(num > 100 for num in range(start, end + 1))
                                
                                if range_has_large:
                                    # 标记整个范围
                                    new_text_parts.append(f'【{item}】')
                                    found_large = True
                                    
                                    # 统计个数
                                    large_in_range = [num for num in range(start, end + 1) if num > 100]
                                    large_numbers_count += len(large_in_range)
                                    
                                    print(f"  发现范围 {item} 中包含大于100的数字: {large_in_range}")
                                else:
                                    new_text_parts.append(item)
                                    
                            except ValueError:
                                new_text_parts.append(item)
                        else:
                            new_text_parts.append(item)
                    
                    # 处理单个数字
                    else:
                        try:
                            num = int(item)
                            if num > 100:
                                # 标记单个数字
                                new_text_parts.append(f'【{item}】')
                                found_large = True
                                large_numbers_count += 1
                                print(f"  发现单个大于100的数字: {item}")
                            else:
                                new_text_parts.append(item)
                        except ValueError:
                            new_text_parts.append(item)
                
                # 如果有大于100的数字，更新单元格
                if found_large:
                    # 重建文本
                    new_text = '，'.join(new_text_parts)
                    
                    # 修改单元格
                    cell.value = new_text
                    
                    # 设置红色字体（整个单元格）
                    cell.font = red_font
                    # 同时添加黄色背景高亮
                    cell.fill = highlight_fill
                    
                    print(f"第{cell.row}行第{cell.column_letter}列：")
                    print(f"  原始：{cell_text}")
                    print(f"  标记后：{new_text}")
    
    print("-" * 50)
    print(f"总共标记了 {large_numbers_count} 个大于100的数字")
    
    # 保存到原文件（直接覆盖）
    wb.save(file_path)
    print(f"修改已保存到原文件：{file_path}")

# 更加直观的版本：只添加标记符号，不改变字体颜色
def mark_large_numbers_simple(file_path, sheet_name):
    """
    简单版本：只添加标记，不改变格式
    """
    
    wb = load_workbook(file_path)
    
    if sheet_name not in wb.sheetnames:
        print(f"错误：工作表 '{sheet_name}' 不存在")
        print(f"可用工作表：{wb.sheetnames}")
        return
    
    ws = wb[sheet_name]
    
    # 创建红色字体和黄色背景
    red_font = Font(color="FF0000", bold=True)
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    
    large_numbers_count = 0
    modified_cells = 0
    
    print("开始查找大于100的数字并标红...")
    print("-" * 50)
    
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and isinstance(cell.value, str):
                cell_text = str(cell.value).strip()
                
                # 提取所有数字进行检查
                numbers_found = []
                
                # 查找所有数字（包括范围中的数字）
                # 先按逗号分割
                items = re.split(r'[，,]', cell_text)
                
                for item in items:
                    item = item.strip()
                    if '-' in item:
                        # 处理范围
                        range_match = re.match(r'(\d+)-(\d+)', item)
                        if range_match:
                            start = int(range_match.group(1))
                            end = int(range_match.group(2))
                            # 检查范围中是否有大于100的
                            if end > 100:
                                numbers_found.extend([num for num in range(start, end + 1) if num > 100])
                    else:
                        # 处理单个数字
                        num_match = re.match(r'(\d+)', item)
                        if num_match:
                            num = int(num_match.group(1))
                            if num > 100:
                                numbers_found.append(num)
                
                # 如果有大于100的数字
                if numbers_found:
                    modified_cells += 1
                    large_numbers_count += len(numbers_found)
                    
                    print(f"第{cell.row}行第{cell.column_letter}列：")
                    print(f"  内容：{cell_text}")
                    print(f"  大于100的数字：{numbers_found}")
                    
                    # 直接标红整个单元格
                    # cell.font = red_font
                    cell.fill = yellow_fill
    
    print("-" * 50)
    print(f"在 {modified_cells} 个单元格中找到了 {large_numbers_count} 个大于100的数字")
    print(f"这些单元格已被标红并高亮显示")
    
    # 保存到原文件
    wb.save(file_path)
    print(f"修改已保存到：{file_path}")

# 主程序
if __name__ == "__main__":
    # 配置参数
    excel_file = "人物出场话数-总.xlsx"  # 你的Excel文件名
    sheet_name = "参考"        # 工作表名
    
    try:
        print(f"正在处理文件：{excel_file}")
        print(f"工作表：{sheet_name}")
        
        # 使用简单版本（推荐）
        mark_large_numbers_simple(excel_file, sheet_name)
        
        print(f"\n处理完成！请打开 '{excel_file}' 查看结果")
        print("所有包含大于100数字的单元格已被标红和高亮显示")
        
    except FileNotFoundError:
        print(f"错误：找不到文件 '{excel_file}'")
        print("请确保：")
        print("1. Excel文件在当前目录下")
        print("2. 文件名正确")
        print("3. 文件没有被其他程序打开")
        
    except Exception as e:
        print(f"发生错误：{type(e).__name__}: {e}")
        import traceback
        traceback.print_exc()