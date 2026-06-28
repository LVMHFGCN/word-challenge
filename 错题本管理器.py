import json
import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def load_mistakes_from_json(json_path):
    """从 JSON 文件读取错题本"""
    with open(json_path, 'r', encoding='utf-8') as f:
        return json.load(f)

def save_mistakes_to_excel(mistakes, excel_path):
    """将错题本保存为 Excel 文件（可手动编辑）"""
    wb = Workbook()
    ws = wb.active
    ws.title = "错题本"
    ws.sheet_view.showGridLines = False
    
    # 标题
    ws.merge_cells('A1:I1')
    ws['A1'] = "初中2000词 - 错题本"
    ws['A1'].font = Font(name='Arial', size=18, bold=True, color='333333')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 35
    
    ws.merge_cells('A2:I2')
    ws['A2'] = "支持手动编辑：修改后保存，重新运行脚本可读取更新"
    ws['A2'].font = Font(name='Arial', size=11, color='666666')
    ws['A2'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 25
    
    # 表头
    headers = ['序号', '单词', '音标', '词性', '中文释义', '所属主题', '你的答案', '练习日期', '错误次数']
    header_fill = PatternFill(start_color='333333', end_color='333333', fill_type='solid')
    header_font = Font(name='Arial', size=11, bold=True, color='FFFFFF')
    thin_border = Border(
        left=Side(style='thin', color='D0D0D0'),
        right=Side(style='thin', color='D0D0D0'),
        top=Side(style='thin', color='D0D0D0'),
        bottom=Side(style='thin', color='D0D0D0')
    )
    
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border
    ws.row_dimensions[4].height = 25
    
    # 列宽
    widths = [8, 18, 22, 10, 35, 15, 18, 22, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64+i)].width = w
    
    # 数据
    light_fill = PatternFill(start_color='F5F5F5', end_color='F5F5F5', fill_type='solid')
    for row_idx, m in enumerate(mistakes, start=5):
        row_data = [
            row_idx - 4,
            m.get('word', ''),
            m.get('phonetic', ''),
            m.get('pos', ''),
            m.get('meaning', ''),
            m.get('theme', ''),
            m.get('yourAnswer', ''),
            m.get('date', ''),
            m.get('count', 1)
        ]
        for col, val in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col, value=val)
            cell.font = Font(name='Arial', size=10, color='333333')
            cell.alignment = Alignment(horizontal='center' if col in [1,9] else 'left', vertical='center')
            cell.border = thin_border
            if (row_idx - 5) % 2 == 0:
                cell.fill = light_fill
    
    wb.save(excel_path)
    print(f"已保存 Excel: {excel_path} (共 {len(mistakes)} 条错题)")

def load_mistakes_from_excel(excel_path):
    """从 Excel 文件读取错题本（可手动编辑后重新读取）"""
    if not os.path.exists(excel_path):
        return []
    wb = load_workbook(excel_path)
    ws = wb.active
    
    mistakes = []
    # 从第5行开始读取（第1-4行是标题+说明+空行+表头）
    for row in ws.iter_rows(min_row=5, values_only=True):
        if not row[1]:  # 单词列为空
            continue
        mistakes.append({
            'word': str(row[1]).strip(),
            'phonetic': str(row[2] or ''),
            'pos': str(row[3] or ''),
            'meaning': str(row[4] or ''),
            'theme': str(row[5] or ''),
            'yourAnswer': str(row[6] or ''),
            'date': str(row[7] or ''),
            'count': int(row[8]) if row[8] and str(row[8]).isdigit() else 1,
            'mastered': False
        })
    return mistakes

def convert_json_to_excel(json_path, excel_path):
    """JSON -> Excel"""
    mistakes = load_mistakes_from_json(json_path)
    save_mistakes_to_excel(mistakes, excel_path)
    print(f"转换完成：{json_path} -> {excel_path}")

def convert_excel_to_json(excel_path, json_path):
    """Excel -> JSON（手动编辑后重新导出）"""
    mistakes = load_mistakes_from_excel(excel_path)
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(mistakes, f, ensure_ascii=False, indent=2)
    print(f"转换完成：{excel_path} -> {json_path}")

def merge_mistakes(existing, new_items):
    """合并两个错题列表，按 word 去重，count 取较大值"""
    word_map = {m['word']: m for m in existing}
    for item in new_items:
        word = item['word']
        if word in word_map:
            word_map[word]['count'] = max(word_map[word].get('count', 1), item.get('count', 1))
            word_map[word]['date'] = item.get('date', word_map[word].get('date', ''))
            word_map[word]['yourAnswer'] = item.get('yourAnswer', word_map[word].get('yourAnswer', ''))
        else:
            word_map[word] = item
    return list(word_map.values())

def main():
    """命令行交互式管理器"""
    import sys
    
    print("=" * 50)
    print("  初中2000词 - 错题本管理器")
    print("=" * 50)
    print()
    print("功能：")
    print("  1. JSON 转 Excel（可手动编辑 Excel）")
    print("  2. Excel 转 JSON（编辑后重新导出）")
    print("  3. 合并多个 Excel 错题本")
    print("  4. 查看 Excel 错题本统计")
    print()
    
    if len(sys.argv) < 2:
        print("用法：")
        print("  python mistake_manager.py json2excel input.json output.xlsx")
        print("  python mistake_manager.py excel2json input.xlsx output.json")
        print("  python mistake_manager.py merge out.xlsx a.xlsx b.xlsx ...")
        print("  python mistake_manager.py stats input.xlsx")
        return
    
    cmd = sys.argv[1]
    
    if cmd == 'json2excel' and len(sys.argv) >= 4:
        convert_json_to_excel(sys.argv[2], sys.argv[3])
    elif cmd == 'excel2json' and len(sys.argv) >= 4:
        convert_excel_to_json(sys.argv[2], sys.argv[3])
    elif cmd == 'merge' and len(sys.argv) >= 4:
        # 合并多个 Excel 文件
        all_mistakes = []
        for f in sys.argv[3:]:
            all_mistakes = merge_mistakes(all_mistakes, load_mistakes_from_excel(f))
        save_mistakes_to_excel(all_mistakes, sys.argv[2])
    elif cmd == 'stats' and len(sys.argv) >= 3:
        m = load_mistakes_from_excel(sys.argv[2])
        print(f"总错题数: {len(m)}")
        themes = {}
        for item in m:
            t = item.get('theme', '未知')
            themes[t] = themes.get(t, 0) + 1
        print("按主题分布:")
        for t, c in sorted(themes.items(), key=lambda x: -x[1]):
            print(f"  {t}: {c} 条")
    else:
        print("未知命令或参数不足")
        print("用法见上文")

if __name__ == '__main__':
    main()
