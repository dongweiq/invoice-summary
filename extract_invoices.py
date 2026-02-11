#!/usr/bin/env python3
"""
发票汇总工具 - Invoice Summary Tool
从压缩包中提取发票信息并生成 Excel 汇总表

依赖: pip install pdfplumber openpyxl
用法: python extract_invoices.py <发票目录> [选项]

选项:
  --output, -o    输出目录 (默认: <发票目录>/报销材料)
  --year, -y      只保留指定年份的发票 (如: 2026)
  --min-date      最小日期 (如: 2026-01-01)
  --max-date      最大日期 (如: 2026-12-31)
  --no-train-date 火车票使用开票日期而非出行日期
"""

import os
import re
import sys
import argparse
import shutil
import zipfile
import xml.etree.ElementTree as ET
from collections import OrderedDict
from datetime import datetime

try:
    import pdfplumber
    from openpyxl import Workbook
    from openpyxl.styles import Font
except ImportError:
    print("错误: 请先安装依赖库")
    print("  pip install pdfplumber openpyxl")
    sys.exit(1)


def extract_zips(source_dir, temp_dir):
    """解压所有压缩包到临时目录"""
    os.makedirs(temp_dir, exist_ok=True)
    
    # 第一轮解压
    for f in os.listdir(source_dir):
        if f.endswith('.zip'):
            try:
                with zipfile.ZipFile(os.path.join(source_dir, f), 'r') as z:
                    z.extractall(temp_dir)
            except Exception as e:
                # 尝试处理编码问题
                try:
                    with zipfile.ZipFile(os.path.join(source_dir, f), 'r') as z:
                        for info in z.infolist():
                            data = z.read(info.filename)
                            # 尝试修复文件名编码
                            try:
                                fname = info.filename.encode('cp437').decode('gbk')
                            except:
                                fname = info.filename
                            
                            # 提取发票号
                            if fname.endswith('.xml'):
                                text = data.decode('utf-8', errors='ignore')
                                m = re.search(r'<EIid>(\d+)</EIid>', text)
                                if m:
                                    inv_num = m.group(1)
                                    with open(os.path.join(temp_dir, f"{inv_num}.xml"), 'wb') as out:
                                        out.write(data)
                            elif fname.endswith('.pdf'):
                                # 从XML获取发票号后再处理PDF
                                pass
                except:
                    print(f"  警告: 无法解压 {f}")
    
    # 第二轮解压嵌套的zip
    for f in os.listdir(temp_dir):
        if f.endswith('.zip'):
            try:
                with zipfile.ZipFile(os.path.join(temp_dir, f), 'r') as z:
                    z.extractall(temp_dir)
                os.remove(os.path.join(temp_dir, f))
            except:
                pass
    
    # 复制源目录中的单独PDF
    for f in os.listdir(source_dir):
        if f.endswith('.pdf'):
            src = os.path.join(source_dir, f)
            dst = os.path.join(temp_dir, f)
            if not os.path.exists(dst):
                shutil.copy2(src, dst)


def parse_xml(path):
    """从XML文件提取发票信息"""
    try:
        tree = ET.parse(path)
        root = tree.getroot()
        inv = root.findtext('.//InvoiceNumber') or root.findtext('.//EIid')
        amt = float(root.findtext('.//TotalTax-includedAmount') or 0)
        seller = root.findtext('.//SellerName') or ''
        date = root.findtext('.//IssueTime') or ''
        item = root.findtext('.//ItemName') or ''
        
        return {
            'inv': inv,
            'amt': amt,
            'seller': seller,
            'date': date,
            'item': item,
            'type': '地铁/公交' if '交通' in seller or '地铁' in seller else '其他',
        }
    except:
        return None


def parse_pdf(path, use_travel_date=True):
    """从PDF文件提取发票信息"""
    try:
        with pdfplumber.open(path) as pdf:
            if not pdf.pages:
                return None
            text = pdf.pages[0].extract_text() or ""
        
        # 发票号码
        basename = os.path.basename(path).replace('.pdf', '')
        inv = basename if re.match(r'^\d{17,}$', basename) else None
        if not inv:
            m = re.search(r'发票号码[：:]\s*(\d+)', text)
            if m:
                inv = m.group(1)
            else:
                # 尝试从文本中找20位以上数字
                m = re.search(r'(\d{20,})', text)
                if m:
                    inv = m.group(1)
        
        # 判断发票类型
        is_train = '铁路' in text or '12306' in text or '电子客票' in text
        
        # 金额
        amt = 0
        # 火车票: ￥金额 换行 票价:
        m = re.search(r'[￥¥](\d+\.\d{2})\s*\n票价', text)
        if m:
            amt = float(m.group(1))
        else:
            # 票价: ￥金额
            m = re.search(r'票价[：:]\s*[￥¥]?(\d+\.\d{2})', text)
            if m:
                amt = float(m.group(1))
            else:
                # 通用: 第一个￥金额
                m = re.search(r'[￥¥](\d+\.\d{2})', text)
                if m:
                    amt = float(m.group(1))
        
        # 日期
        date = ""
        if is_train and use_travel_date:
            # 火车票出行日期: 2026年01月12日 19:36开
            m = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日\s+\d{1,2}:\d{2}开', text)
            if m:
                date = f"{m.group(1)}-{m.group(2).zfill(2)}-{m.group(3).zfill(2)}"
        
        if not date:
            # 开票日期
            m = re.search(r'开票日期[：:]\s*(\d{4})年(\d{1,2})月(\d{1,2})日', text)
            if m:
                date = f"{m.group(1)}-{m.group(2).zfill(2)}-{m.group(3).zfill(2)}"
        
        # 路线/销方
        seller = ""
        if is_train:
            # 匹配: 北京西 D921 保定东
            m = re.search(r'^([\u4e00-\u9fa5]+)\s+([A-Z]?\d{2,5})\s+([\u4e00-\u9fa5]+)$', text, re.MULTILINE)
            if m:
                seller = f"{m.group(1)}→{m.group(3)}"
            if not seller:
                seller = "中国铁路"
        
        # 项目名称
        item = ""
        m = re.search(r'\*([^*]+)\*([^\n*¥￥]{2,20})', text)
        if m:
            item = f"*{m.group(1)}*{m.group(2).strip()}"
        
        if inv:
            return {
                'inv': inv,
                'amt': amt,
                'seller': seller,
                'date': date,
                'item': item or ('火车票' if is_train else ''),
                'type': '火车票' if is_train else '其他',
            }
    except Exception as e:
        print(f"  警告: 解析PDF失败 {path}: {e}")
    return None


def filter_by_date(invoices, year=None, min_date=None, max_date=None):
    """按日期过滤发票"""
    filtered = OrderedDict()
    removed = []
    
    for inv, d in invoices.items():
        date_str = d.get('date', '')
        keep = True
        
        if date_str:
            if year and not date_str.startswith(str(year)):
                keep = False
            
            if min_date and date_str < min_date:
                keep = False
            
            if max_date and date_str > max_date:
                keep = False
        
        if keep:
            filtered[inv] = d
        else:
            removed.append((inv, date_str, d['amt'], d['type']))
    
    return filtered, removed


def generate_excel(invoices, output_path):
    """生成Excel汇总表"""
    wb = Workbook()
    ws = wb.active
    ws.title = "发票汇总"
    
    headers = ['序号', '发票号码', '类型', '日期', '金额', '路线/销方', '项目']
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True)
    
    # 按日期排序
    sorted_inv = sorted(invoices.items(), key=lambda x: x[1].get('date', ''))
    
    total = 0
    for idx, (inv, d) in enumerate(sorted_inv, 1):
        ws.append([
            idx,
            inv,
            d.get('type', ''),
            d.get('date', ''),
            d['amt'],
            d.get('seller', ''),
            d.get('item', ''),
        ])
        total += d['amt']
    
    # 合计行
    ws.append(['', '', '', '合计', total, '', ''])
    ws.cell(row=ws.max_row, column=4).font = Font(bold=True)
    ws.cell(row=ws.max_row, column=5).font = Font(bold=True)
    
    # 列宽
    widths = {'A': 5, 'B': 26, 'C': 10, 'D': 12, 'E': 10, 'F': 22, 'G': 20}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    
    wb.save(output_path)
    return total


def main():
    parser = argparse.ArgumentParser(description='发票汇总工具')
    parser.add_argument('source_dir', help='发票所在目录')
    parser.add_argument('-o', '--output', help='输出目录')
    parser.add_argument('-y', '--year', type=int, help='只保留指定年份')
    parser.add_argument('--min-date', help='最小日期 (YYYY-MM-DD)')
    parser.add_argument('--max-date', help='最大日期 (YYYY-MM-DD)')
    parser.add_argument('--no-train-date', action='store_true', 
                        help='火车票使用开票日期而非出行日期')
    
    args = parser.parse_args()
    
    source_dir = os.path.abspath(args.source_dir)
    output_dir = args.output or os.path.join(source_dir, '报销材料')
    temp_dir = os.path.join(source_dir, '.temp_extract')
    
    print(f"📂 源目录: {source_dir}")
    print(f"📁 输出目录: {output_dir}")
    
    # 清理并创建目录
    if os.path.exists(output_dir):
        shutil.rmtree(output_dir)
    os.makedirs(output_dir)
    
    if os.path.exists(temp_dir):
        shutil.rmtree(temp_dir)
    
    # 解压文件
    print("\n🗜️  解压压缩包...")
    extract_zips(source_dir, temp_dir)
    
    # 提取发票信息
    print("📄 提取发票信息...")
    invoices = OrderedDict()
    use_travel_date = not args.no_train_date
    
    # 先处理XML（更准确）
    for f in os.listdir(temp_dir):
        if f.endswith('.xml'):
            r = parse_xml(os.path.join(temp_dir, f))
            if r and r['inv']:
                invoices[r['inv']] = r
    
    # 再处理PDF
    for f in sorted(os.listdir(temp_dir)):
        if f.endswith('.pdf') and f != 'trip.pdf':
            r = parse_pdf(os.path.join(temp_dir, f), use_travel_date)
            if r and r['inv']:
                inv = r['inv']
                if inv not in invoices:
                    invoices[inv] = r
                else:
                    # 火车票用PDF的出行日期
                    if r['type'] == '火车票':
                        if r['date']:
                            invoices[inv]['date'] = r['date']
                        if r['seller']:
                            invoices[inv]['seller'] = r['seller']
                        invoices[inv]['type'] = '火车票'
                    # 取较大金额
                    if r['amt'] > invoices[inv]['amt']:
                        invoices[inv]['amt'] = r['amt']
    
    print(f"   找到 {len(invoices)} 张发票")
    
    # 日期过滤
    if args.year or args.min_date or args.max_date:
        invoices, removed = filter_by_date(
            invoices, 
            year=args.year, 
            min_date=args.min_date, 
            max_date=args.max_date
        )
        if removed:
            removed_total = sum(r[2] for r in removed)
            print(f"\n🗑️  排除 {len(removed)} 张不符合日期条件的发票 (¥{removed_total:.2f})")
    
    # 复制PDF到输出目录
    print("\n📋 复制PDF文件...")
    for inv in invoices:
        src = os.path.join(temp_dir, f"{inv}.pdf")
        dst = os.path.join(output_dir, f"{inv}.pdf")
        if os.path.exists(src):
            shutil.copy2(src, dst)
    
    # 生成Excel
    excel_path = os.path.join(output_dir, "发票汇总.xlsx")
    total = generate_excel(invoices, excel_path)
    
    # 清理临时目录
    shutil.rmtree(temp_dir)
    
    # 统计
    pdf_count = len([f for f in os.listdir(output_dir) if f.endswith('.pdf')])
    
    print(f"\n✅ 完成!")
    print(f"🧾 发票数量: {len(invoices)} 张")
    print(f"📄 PDF文件: {pdf_count} 个")
    print(f"💰 总金额: ¥{total:.2f}")
    print(f"📊 汇总表: {excel_path}")


if __name__ == '__main__':
    main()
