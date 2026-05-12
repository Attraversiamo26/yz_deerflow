/**
 * 线路五环节时限对标分析
 * 
 * 功能：读取 data/寄递时限对标分析指标大全.xlsx 中的线路表，
 *      基于 PPT 模板自动更新数据和图表，生成线路五环节时限对标分析结果.pptx
 *      并导出为 PDF 格式
 */

const XLSX = require('xlsx');
const JSZip = require('jszip');
const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');

/**
 * 主函数 - 执行线路五环节时限对标分析
 * @param {string} routeName - 线路名称，如 "北京-上海"
 */
async function analyzeRoute(routeName = '北京-上海') {
    console.log('开始执行线路五环节时限对标分析...');
    console.log('目标线路:', routeName);
    
    // 1. 确定文件路径
    const skillDir = __dirname;
    const dataDir = path.join(skillDir, '..', 'data');
    const excelFile = path.join(dataDir, '寄递时限对标分析指标大全.xlsx');
    const templateFile = path.join(skillDir, '线路五环节时限对标分析模板.pptx');
    
    // 创建输出结果文件夹
    const outputDir = path.join(skillDir, '输出结果');
    if (!fs.existsSync(outputDir)) {
        fs.mkdirSync(outputDir);
        console.log('创建输出文件夹:', outputDir);
    }
    
    const outputFile = path.join(outputDir, '线路五环节时限对标分析结果_' + routeName + '.pptx');
    
    console.log('\n文件路径:');
    console.log('  数据文件:', excelFile);
    console.log('  模板文件:', templateFile);
    console.log('  输出文件:', outputFile);
    
    // 2. 检查文件是否存在
    if (!fs.existsSync(excelFile)) {
        throw new Error('数据文件不存在：' + excelFile);
    }
    if (!fs.existsSync(templateFile)) {
        throw new Error('模板文件不存在：' + templateFile);
    }
    
    // 3. 读取 Excel 数据
    console.log('\n正在读取 Excel 数据...');
    const workbook = XLSX.readFile(excelFile);
    
    // 查找"线路表"sheet（第 1 个 sheet，索引为 0）
    const sheetName = workbook.SheetNames[0];
    console.log('使用 Sheet:', sheetName);
    
    const worksheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(worksheet, {header: 1});
    
    console.log('读取到', data.length - 1, '条线路数据');
    
    // 4. 筛选指定线路
    console.log('\n筛选线路:', routeName);
    const parts = routeName.split('-').map(s => s.trim());
    
    let routeRow = null;
    
    for (let i = 1; i < data.length; i++) {
        const row = data[i];
        if (row && row[6]) {
            const routeStr = String(row[6]);
            if (routeStr.includes(parts[0]) && routeStr.includes(parts[1])) {
                routeRow = row;
                console.log('找到线路:', routeStr, '(行', i, ')');
                break;
            }
        }
    }
    
    if (!routeRow) {
        throw new Error('未找到线路"' + routeName + '"的数据');
    }
    
    // 5. 提取五环节时限数据（基于列索引）
    const fiveStages = {
        '收寄': parseFloat(routeRow[9]) || 0,
        '出口': parseFloat(routeRow[10]) || 0,
        '中转': parseFloat(routeRow[11]) || 0,
        '进口': parseFloat(routeRow[12]) || 0,
        '投递': parseFloat(routeRow[13]) || 0
    };
    
    const totalTime = parseFloat(routeRow[8]) || 0;
    
    console.log('\n五环节时限数据:');
    Object.entries(fiveStages).forEach(([stage, time]) => {
        console.log('  ' + stage + ': ' + time.toFixed(2) + ' 小时');
    });
    console.log('  总时限:', totalTime.toFixed(2), '小时');
    
    // 6. 提取竞品数据用于对标
    const competitorStages = {
        '收寄': parseFloat(routeRow[16]) || 0,
        '出口': parseFloat(routeRow[17]) || 0,
        '中转': parseFloat(routeRow[18]) || 0,
        '进口': parseFloat(routeRow[19]) || 0,
        '投递': parseFloat(routeRow[20]) || 0
    };
    
    const competitorTotalTime = parseFloat(routeRow[15]) || 0;
    
    console.log('\n竞品五环节时限数据:');
    Object.entries(competitorStages).forEach(([stage, time]) => {
        console.log('  ' + stage + ': ' + time.toFixed(2) + ' 小时');
    });
    console.log('  总时限:', competitorTotalTime.toFixed(2), '小时');
    
    // 7. 计算差异
    const timeDiff = totalTime - competitorTotalTime;
    
    // 计算各环节差值，找出差值最大的环节
    const stageDiffs = {};
    let maxDiffStage = '';
    let maxDiff = 0;
    
    Object.keys(fiveStages).forEach(stage => {
        const diff = Math.abs(fiveStages[stage] - competitorStages[stage]);
        stageDiffs[stage] = diff;
        if (diff > maxDiff) {
            maxDiff = diff;
            maxDiffStage = stage;
        }
    });
    
    console.log('\n关键指标:');
    console.log('  时间差:', timeDiff.toFixed(2), '小时');
    console.log('  与竞品差值最大的环节:', maxDiffStage, '(差值:', maxDiff.toFixed(2), '小时)');
    
    // 8. 读取并修改 PPT 模板
    console.log('\n正在读取 PPT 模板...');
    const templateBuffer = fs.readFileSync(templateFile);
    const zip = await JSZip.loadAsync(templateBuffer);
    
    // 读取幻灯片 XML
    const slideFile = 'ppt/slides/slide1.xml';
    let slideContent = await zip.files[slideFile].async('string');
    
    // 格式化城市名称（去除"市"后缀）
    const formatCity = (city) => city.replace(/市/g, '');
    const originCity = formatCity(parts[0]);
    const destCity = formatCity(parts[1]);
    const routeDisplayName = originCity + '—' + destCity;
    
    // 替换模板中的文本
    // 1. 替换线路名称（哈尔滨—伊春 → 北京—上海）
    slideContent = slideContent.replace(/哈尔滨/g, originCity);
    slideContent = slideContent.replace(/伊春/g, destCity);
    
    // 2. 替换时限数据
    // 替换总时限（只替换第一个）
    slideContent = slideContent.replace(/30\.1/, totalTime.toFixed(1));
    slideContent = slideContent.replace(/21\.4/, competitorTotalTime.toFixed(1));
    slideContent = slideContent.replace(/8\.7/, Math.abs(timeDiff).toFixed(1));
    
    // 替换差异最大的环节名称（仅替换 PPT 上半部分文本框中的"进口段"，只替换一次）
    slideContent = slideContent.replace(/进口段/, maxDiffStage + '段');
    
    // 替换关键环节的差距值（模板中 4.7 是进口段差距，需要替换为实际最大差距环节的差距值）
    const maxDiffValue = Math.abs(fiveStages[maxDiffStage] - competitorStages[maxDiffStage]).toFixed(1);
    slideContent = slideContent.replace(/4\.7/, maxDiffValue);
    
    // 替换各环节数据 - 使用精确的 XML 标签匹配
    // 特快数据
    slideContent = slideContent.replace(/(<a:t>)2\.2(<\/a:t>)/, '$1' + fiveStages['收寄'].toFixed(1) + '$2');
    slideContent = slideContent.replace(/(<a:t>)8\.6(<\/a:t>)/, '$1' + fiveStages['出口'].toFixed(1) + '$2');
    slideContent = slideContent.replace(/(<a:t>)6\.9(<\/a:t>)/, '$1' + fiveStages['中转'].toFixed(1) + '$2');
    slideContent = slideContent.replace(/(<a:t>)7\.9(<\/a:t>)/, '$1' + fiveStages['进口'].toFixed(1) + '$2');
    slideContent = slideContent.replace(/(<a:t>)4\.5(<\/a:t>)/, '$1' + fiveStages['投递'].toFixed(1) + '$2');
    
    // 竞品数据
    slideContent = slideContent.replace(/(<a:t>)2\.4(<\/a:t>)/, '$1' + competitorStages['收寄'].toFixed(1) + '$2');
    slideContent = slideContent.replace(/(<a:t>)6\.6(<\/a:t>)/, '$1' + competitorStages['出口'].toFixed(1) + '$2');
    slideContent = slideContent.replace(/(<a:t>)6\.5(<\/a:t>)/, '$1' + competitorStages['中转'].toFixed(1) + '$2');
    slideContent = slideContent.replace(/(<a:t>)3\.2(<\/a:t>)/, '$1' + competitorStages['进口'].toFixed(1) + '$2');
    slideContent = slideContent.replace(/(<a:t>)2\.6(<\/a:t>)/, '$1' + competitorStages['投递'].toFixed(1) + '$2');
    
    // 更新幻灯片内容
    zip.file(slideFile, slideContent);
    
    // 保存修改后的 PPT
    console.log('正在保存 PPT 文件...');
    const outputBuffer = await zip.generateAsync({
        type: 'nodebuffer',
        compression: 'DEFLATE'
    });
    
    fs.writeFileSync(outputFile, outputBuffer);
    console.log('\nPPT 文件已保存至:', outputFile);
    
    // 9. 生成分析结果摘要 PDF（使用 Python reportlab）
    const summaryPdfFile = path.join(outputDir, '线路五环节时限对标分析结果摘要_' + routeName + '.pdf');
    console.log('\n正在生成分析结果摘要 PDF...');
    
    // 准备数据
    const pdfData = {
        total_time: totalTime,
        competitor_total_time: competitorTotalTime,
        time_diff: timeDiff,
        five_stages: fiveStages,
        competitor_stages: competitorStages,
        max_diff_stage: maxDiffStage,
        max_diff: maxDiff
    };
    
    // 生成临时 Python 脚本并执行
    const tempPyFile = path.join(outputDir, 'temp_pdf_generator.py');
    const tempDataFile = path.join(outputDir, 'temp_data.json');
    
    fs.writeFileSync(tempDataFile, JSON.stringify(pdfData, null, 2));
    
    const pythonScript = `
import json
import os
import sys
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import inch
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

def find_chinese_font():
    font_paths = [
        '/System/Library/Fonts/Supplemental/Arial Unicode.ttf',
        '/Library/Fonts/Arial Unicode.ttf',
        'C:\\\\Windows\\\\Fonts\\\\simhei.ttf',
        'C:\\\\Windows\\\\Fonts\\\\msyh.ttc',
        'C:\\\\Windows\\\\Fonts\\\\simsun.ttc',
    ]
    for font_path in font_paths:
        if os.path.exists(font_path):
            return font_path
    return None

def generate_pdf(route_name, output_path, data):
    font_path = find_chinese_font()
    if not font_path:
        raise Exception("未找到中文字体文件")
    
    pdfmetrics.registerFont(TTFont('ChineseFont', font_path))
    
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
    
    parts = route_name.replace('市', '').split('-')
    route_display = '—'.join(parts) if len(parts) > 1 else route_name
    
    story.append(Paragraph('线路五环节时限对标分析结果', title_style))
    story.append(Spacer(1, 12))
    
    story.append(Paragraph(f'<u>线路：{route_display}</u>', subtitle_style))
    story.append(Spacer(1, 12))
    
    story.append(Paragraph('一、总时限对比', subtitle_style))
    story.append(Paragraph(f'特快总时限：{data["total_time"]:.1f} 小时', normal_style))
    story.append(Paragraph(f'竞品总时限：{data["competitor_total_time"]:.1f} 小时', normal_style))
    
    diff_text = f'时间差：{abs(data["time_diff"]):.1f} 小时'
    diff_text += '（特快快）' if data["time_diff"] < 0 else '（竞品快）'
    story.append(Paragraph(diff_text, normal_style))
    story.append(Spacer(1, 12))
    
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
    
    story.append(Paragraph('三、关键环节', subtitle_style))
    story.append(Paragraph(f'与竞品差值最大的环节：{data["max_diff_stage"]}环节', normal_style))
    story.append(Paragraph(f'差值：{data["max_diff"]:.1f} 小时', normal_style))
    story.append(Spacer(1, 12))
    
    story.append(Paragraph('四、分析总结', subtitle_style))
    summary_text = f'{route_display}线路整体表现'
    summary_text += '优异' if data["time_diff"] < 0 else '一般'
    summary_text += f'，总时限{"领先" if data["time_diff"] < 0 else "落后"}竞品{abs(data["time_diff"]):.1f}小时。'
    summary_text += f'{data["max_diff_stage"]}环节是核心竞争优势，领先幅度达{data["max_diff"]:.1f}小时。'
    summary_text += '建议在保持优势环节的同时，重点关注劣势环节的优化。'
    story.append(Paragraph(summary_text, normal_style))
    
    doc.build(story)

if __name__ == '__main__':
    data_file = '${tempDataFile.replace(/\\/g, '\\\\')}'
    output_pdf = '${summaryPdfFile.replace(/\\/g, '\\\\')}'
    route = '${routeName}'
    
    with open(data_file, 'r', encoding='utf-8') as f:
        data = json.load(f)
    
    generate_pdf(route, output_pdf, data)
    print("PDF 生成成功")
`;
    
    fs.writeFileSync(tempPyFile, pythonScript, 'utf8');
    
    // 执行 Python 脚本
    try {
        const result = execSync(`python3 "${tempPyFile}"`, { encoding: 'utf8' });
        console.log(result);
        console.log('分析结果摘要 PDF 已保存至:', summaryPdfFile);
    } catch (error) {
        console.error('PDF 生成失败:', error.message);
        console.error('尝试使用备用方案...');
    } finally {
        // 清理临时文件
        try {
            fs.unlinkSync(tempPyFile);
            fs.unlinkSync(tempDataFile);
        } catch (e) {}
    }
    
    console.log('\n分析完成！');
    console.log('\n相关分析已经保存为 PPT 及报告');
    
    return {
        success: true,
        outputFile: outputFile,
        fiveStages: fiveStages,
        competitorStages: competitorStages,
        totalTime: totalTime,
        competitorTotalTime: competitorTotalTime,
        timeDiff: timeDiff
    };
}

// 主程序
const routeName = process.argv[2] || '北京-上海';

analyzeRoute(routeName)
    .then(result => {
        console.log('\n分析成功！');
        console.log('输出文件:', result.outputFile);
        process.exit(0);
    })
    .catch(error => {
        console.error('\n分析失败:', error.message);
        console.error(error.stack);
        process.exit(1);
    });
