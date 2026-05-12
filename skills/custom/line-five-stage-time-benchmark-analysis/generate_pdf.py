#!/usr/bin/env python3
"""
生成线路五环节时限对标分析结果摘要 PDF
使用 reportlab 库，支持完美中文字体
"""

import os
import sys
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


def find_chinese_font():
    """查找系统中的中文字体"""
    font_paths = [
        # macOS 系统字体
        '/System/Library/Fonts/Supplemental/Arial Unicode.ttf',
        '/Library/Fonts/Arial Unicode.ttf',
        # Windows 字体
        'C:\\Windows\\Fonts\\simhei.ttf',
        'C:\\Windows\\Fonts\\msyh.ttc',
        'C:\\Windows\\Fonts\\simsun.ttc',
    ]
    
    for font_path in font_paths:
        if os.path.exists(font_path):
            return font_path
    return None


def generate_pdf(route_name, output_path, data):
    """生成 PDF 报告
    
    Args:
        route_name: 线路名称 (如 "滨州市-大同市")
        output_path: 输出 PDF 路径
        data: 包含分析数据的字典
    """
    # 查找并注册中文字体
    font_path = find_chinese_font()
    if not font_path:
        raise Exception("未找到中文字体文件")
    
    # 注册字体
    pdfmetrics.registerFont(TTFont('ChineseFont', font_path))
    
    # 创建文档
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        rightMargin=0.75*inch,
        leftMargin=0.75*inch,
        topMargin=0.75*inch,
        bottomMargin=0.75*inch
    )
    
    story = []
    styles = getSampleStyleSheet()
    
    # 自定义样式
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Title'],
        fontName='ChineseFont',
        fontSize=18,
        alignment=1,
        spaceAfter=20
    )
    
    subtitle_style = ParagraphStyle(
        'CustomSubtitle',
        parent=styles['Heading2'],
        fontName='ChineseFont',
        fontSize=14,
        spaceAfter=12
    )
    
    normal_style = ParagraphStyle(
        'CustomNormal',
        parent=styles['Normal'],
        fontName='ChineseFont',
        fontSize=11,
        spaceAfter=6
    )
    
    # 格式化城市名称
    parts = route_name.replace('市', '').split('-')
    route_display = '—'.join(parts) if len(parts) > 1 else route_name
    
    # 标题
    story.append(Paragraph('线路五环节时限对标分析结果', title_style))
    story.append(Spacer(1, 12))
    
    # 线路信息
    story.append(Paragraph(f'<u>线路：{route_display}</u>', subtitle_style))
    story.append(Spacer(1, 12))
    
    # 一、总时限对比
    story.append(Paragraph('一、总时限对比', subtitle_style))
    story.append(Paragraph(f'特快总时限：{data["total_time"]:.1f} 小时', normal_style))
    story.append(Paragraph(f'竞品总时限：{data["competitor_total_time"]:.1f} 小时', normal_style))
    
    diff_text = f'时间差：{abs(data["time_diff"]):.1f} 小时'
    if data["time_diff"] < 0:
        diff_text += '（特快快）'
    else:
        diff_text += '（竞品快）'
    story.append(Paragraph(diff_text, normal_style))
    story.append(Spacer(1, 12))
    
    # 二、五环节时限详细对比
    story.append(Paragraph('二、五环节时限详细对比', subtitle_style))
    
    stages = ['收寄', '出口', '中转', '进口', '投递']
    for stage in stages:
        my_time = data["five_stages"][stage]
        competitor_time = data["competitor_stages"][stage]
        diff = my_time - competitor_time
        is_better = diff < 0
        
        story.append(Paragraph(f'{stage}环节：', normal_style))
        story.append(Paragraph(f'  特快：{my_time:.1f} 小时', normal_style))
        story.append(Paragraph(f'  竞品：{competitor_time:.1f} 小时', normal_style))
        status_text = '特快领先' if is_better else '竞品领先'
        story.append(Paragraph(f'  差值：{diff:.1f} 小时（{status_text}）', normal_style))
        story.append(Spacer(1, 6))
    
    # 三、关键环节
    story.append(Paragraph('三、关键环节', subtitle_style))
    story.append(Paragraph(f'与竞品差值最大的环节：{data["max_diff_stage"]}环节', normal_style))
    story.append(Paragraph(f'差值：{data["max_diff"]:.1f} 小时', normal_style))
    story.append(Spacer(1, 12))
    
    # 四、分析总结
    story.append(Paragraph('四、分析总结', subtitle_style))
    summary_text = f'{route_display}线路整体表现'
    summary_text += '优异' if data["time_diff"] < 0 else '一般'
    summary_text += f'，总时限{"领先" if data["time_diff"] < 0 else "落后"}竞品{abs(data["time_diff"]):.1f}小时。'
    summary_text += f'{data["max_diff_stage"]}环节是核心竞争优势，领先幅度达{data["max_diff"]:.1f}小时。'
    summary_text += '建议在保持优势环节的同时，重点关注劣势环节的优化。'
    story.append(Paragraph(summary_text, normal_style))
    
    # 构建文档
    doc.build(story)
    print(f'PDF 已成功生成：{output_path}')


if __name__ == '__main__':
    # 测试用例
    test_data = {
        'total_time': 51.4,
        'competitor_total_time': 43.4,
        'time_diff': 8.0,
        'five_stages': {
            '收寄': 3.0,
            '出口': 13.5,
            '中转': 9.0,
            '进口': 22.1,
            '投递': 3.9
        },
        'competitor_stages': {
            '收寄': 3.0,
            '出口': 9.4,
            '中转': 9.7,
            '进口': 17.9,
            '投递': 3.4
        },
        'max_diff_stage': '进口',
        'max_diff': 4.2
    }
    
    output_file = '/Users/qiweideng/deer-flow/skills/custom/line-five-stage-time-benchmark-analysis/输出结果/test_output.pdf'
    generate_pdf('滨州市-大同市', output_file, test_data)
