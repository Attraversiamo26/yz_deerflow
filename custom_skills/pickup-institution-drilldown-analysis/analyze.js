const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');
const PDFDocument = require('pdfkit');

// 配置参数
const institutionName = process.argv[2];
const routeName = process.argv[3];

if (!institutionName) {
    console.error('请提供机构名称，例如：node analyze.js "博兴二部" "滨州市大同市"');
    process.exit(1);
}

if (!routeName) {
    console.error('请提供线路名称，例如：node analyze.js "博兴二部" "滨州市大同市"');
    console.log('\n提示：分析收寄机构时需要同时指定机构名称和线路名称');
    process.exit(1);
}

// 处理线路名称格式：将"滨州市到大同市"、"滨州市 - 大同市"转换为"滨州市大同市"
function processRouteName(route) {
    // 移除"到"、"-"、" "等分隔符和空格
    return route.replace(/[到\-\s]/g, '');
}

const processedRouteName = processRouteName(routeName);

async function analyze() {
    console.log('开始执行收寄机构下钻分析...');
    console.log('目标机构:', institutionName);
    console.log('输入线路:', routeName);
    console.log('处理后的线路:', processedRouteName);
    
    // 文件路径配置
    const dataFile = path.join(__dirname, '../data/寄递时限对标分析指标大全.xlsx');
    const outputDir = path.join(__dirname, '输出结果');
    
    // 确保输出目录存在
    if (!fs.existsSync(outputDir)) {
        fs.mkdirSync(outputDir, { recursive: true });
    }
    
    // 1. 读取 Excel 数据
    console.log('\n正在读取 Excel 数据...');
    const workbook = xlsx.readFile(dataFile);
    
    // 读取收寄机构 48 小时表（最后一个 sheet）
    const sheetNames = workbook.SheetNames;
    const sheetName = sheetNames[sheetNames.length - 1]; // 使用最后一个 sheet
    const sheet = workbook.Sheets[sheetName];
    const data = xlsx.utils.sheet_to_json(sheet, { header: 1 });
    
    console.log(`使用 Sheet: ${sheetName}, 读取到 ${data.length - 1} 条机构数据`);
    
    // 2. 筛选指定机构的数据
    console.log('\n筛选机构:', institutionName);
    console.log('筛选线路:', processedRouteName);
    // 机构名称在第 4 列，环节标识在第 9 列（收寄/离开），线路名在第 8 列
    console.log('\n开始筛选收寄数据...');
    const pickupData = data.slice(1).find(row => {
        const name = row[4] || '';
        const stage = row[9] || '';
        const route = row[8] || '';
        const match = (name === institutionName || name.includes(institutionName)) && 
               stage === '收寄' && 
               (route.includes(processedRouteName) || route === processedRouteName);
        if (name.includes(institutionName)) {
            console.log('  检查收寄:', name, '|', stage, '|', route, '=>', match ? '匹配' : '不匹配');
        }
        return match;
    });
    
    console.log('\n开始筛选离开数据...');
    const leaveData = data.slice(1).find(row => {
        const name = row[4] || '';
        const stage = row[9] || '';
        const route = row[8] || '';
        const match = (name === institutionName || name.includes(institutionName)) && 
               stage === '离开' && 
               (route.includes(processedRouteName) || route === processedRouteName);
        if (name.includes(institutionName)) {
            console.log('  检查离开:', name, '|', stage, '|', route, '=>', match ? '匹配' : '不匹配');
        }
        return match;
    });
    
    if (!pickupData && !leaveData) {
        console.error(`未找到机构 ${institutionName} 的数据`);
        console.log('\n可用机构列表:');
        const institutions = [...new Set(data.slice(1).map(row => row[4]).filter(r => r))];
        institutions.forEach(name => console.log(`  - ${name}`));
        return;
    }
    
    console.log(`找到机构数据：${pickupData ? pickupData[4] : leaveData[4]}`);
    console.log(`收寄数据：${pickupData ? '有' : '无'}, 离开数据：${leaveData ? '有' : '无'}`);
    
    // 3. 提取收寄和离开时间分布数据
    // 数据结构：[9] 收寄分拣离开标识，[10-33] 是 0-23 小时占比，[10-57] 是 0-47 小时占比
    const pickupDistribution = [];
    const leaveDistribution = [];
    
    // 提取收寄时间分布（0-23 小时，共 24 个数据点）
    if (pickupData) {
        console.log('\n提取收寄时间分布（0-23 小时）...');
        for (let i = 0; i < 24; i++) {
            pickupDistribution.push(pickupData[10 + i] || 0);
        }
    } else {
        for (let i = 0; i < 24; i++) {
            pickupDistribution.push(0);
        }
    }
    
    // 提取离开时间分布（0-47 小时，共 48 个数据点）
    if (leaveData) {
        console.log('提取离开时间分布（0-47 小时）...');
        for (let i = 0; i < 48; i++) {
            leaveDistribution.push(leaveData[10 + i] || 0);
        }
    } else {
        for (let i = 0; i < 48; i++) {
            leaveDistribution.push(0);
        }
    }
    
    // 4. 找出波峰
    // 波峰定义：连续时刻有业务量为一个波段，其中最高的那个是波峰
    function findPeaks(distribution) {
        const peaks = [];
        let i = 0;
        
        while (i < distribution.length) {
            // 跳过 0 值，找到波段的起点
            while (i < distribution.length && distribution[i] === 0) {
                i++;
            }
            
            if (i >= distribution.length) break;
            
            // 找到一个波段的起点
            let segmentMax = { hour: i, value: distribution[i] };
            
            // 遍历这个连续波段，找到最大值
            while (i < distribution.length && distribution[i] > 0) {
                if (distribution[i] > segmentMax.value) {
                    segmentMax = { hour: i, value: distribution[i] };
                }
                i++;
            }
            
            // 将这个波段的最大值加入峰值列表
            peaks.push(segmentMax);
        }
        
        return peaks;
    }
    
    const pickupPeaks = findPeaks(pickupDistribution);
    const leavePeaks = findPeaks(leaveDistribution);
    
    console.log('\n收寄时间分布峰值:');
    if (pickupPeaks.length > 0) {
        pickupPeaks.forEach(peak => {
            console.log(`  ${peak.hour} 时：占比 ${(peak.value * 100).toFixed(2)}%`);
        });
    } else {
        console.log('  无明显峰值');
    }
    
    console.log('\n离开时间分布峰值:');
    if (leavePeaks.length > 0) {
        leavePeaks.forEach(peak => {
            console.log(`  ${peak.hour} 时：占比 ${(peak.value * 100).toFixed(2)}%`);
        });
    } else {
        console.log('  无明显峰值');
    }
    
    // 5. 生成分析结果 PDF
    const outputFile = path.join(outputDir, `收寄机构下钻分析结果_${institutionName}.pdf`);
    console.log('\n正在生成分析结果 PDF...');
    
    const doc = new PDFDocument({
        size: 'A4',
        margins: {
            top: 50,
            bottom: 50,
            left: 50,
            right: 50
        }
    });
    
    try {
        doc.font('C:\\Windows\\Fonts\\simhei.ttf');
    } catch (e) {
        console.log('无法加载中文字体，使用备用方案...');
        doc.font('Helvetica');
    }
    
    const pdfStream = fs.createWriteStream(outputFile);
    doc.pipe(pdfStream);
    
    // 标题
    doc.fontSize(18).text('收寄机构下钻分析结果', { align: 'center' });
    doc.moveDown(0.5);
    
    // 机构信息
    doc.fontSize(14).text(`机构名称：${institutionName}`, { underline: true });
    doc.moveDown(0.5);
    
    // 一、收寄时间分布
    doc.fontSize(12).text('一、收寄时间分布（0-23 小时）');
    doc.moveDown(0.3);
    
    // 绘制收寄时间分布柱状图
    const barWidth = 15;
    const maxBarHeight = 150;
    const maxValue = Math.max(...pickupDistribution, ...leaveDistribution);
    const scale = maxBarHeight / maxValue;
    
    const chartStartX = 60;
    const chartStartY = doc.y;
    
    // 收寄柱状图
    pickupDistribution.forEach((value, index) => {
        if (value > 0) {
            doc.fillColor('#4488FF');
            doc.rect(chartStartX + index * barWidth, chartStartY - value * scale, barWidth - 1, value * scale).fill();
        }
    });
    
    doc.fillColor('#000000');
    doc.fontSize(8).text('收寄时间分布', { align: 'center' });
    doc.moveDown(2);
    
    // 标注峰值
    doc.fontSize(10).text('收寄时间峰值:', { color: '#0066CC' });
    if (pickupPeaks.length > 0) {
        pickupPeaks.forEach((peak, index) => {
            doc.text(`  ${index + 1}. ${peak.hour} 时：占比 ${(peak.value * 100).toFixed(2)}%`);
        });
    } else {
        doc.text('  无明显峰值');
    }
    doc.moveDown(0.5);
    
    // 二、离开时间分布
    doc.fontSize(12).text('二、离开时间分布（0-47 小时）');
    doc.moveDown(0.3);
    
    // 离开柱状图（0-47 小时，需要压缩显示）
    const leaveBarWidth = 8; // 更窄的柱状图以容纳 48 个数据点
    const leaveChartStartY = doc.y;
    
    leaveDistribution.forEach((value, index) => {
        if (value > 0) {
            doc.fillColor('#FF6666');
            doc.rect(chartStartX + index * leaveBarWidth, leaveChartStartY - value * scale, leaveBarWidth - 1, value * scale).fill();
        }
    });
    
    doc.fillColor('#000000');
    doc.fontSize(8).text('离开时间分布', { align: 'center' });
    doc.moveDown(2);
    
    // 标注峰值
    doc.fontSize(10).text('离开时间峰值:', { color: '#CC0000' });
    if (leavePeaks.length > 0) {
        leavePeaks.forEach((peak, index) => {
            doc.text(`  ${index + 1}. ${peak.hour} 时：占比 ${(peak.value * 100).toFixed(2)}%`);
        });
    } else {
        doc.text('  无明显峰值');
    }
    doc.moveDown(1);
    
    // 三、峰值分析
    doc.fontSize(12).text('三、峰值分析');
    doc.moveDown(0.3);
    
    doc.fontSize(11).text('收寄时间峰值:');
    if (pickupPeaks.length > 0) {
        pickupPeaks.forEach((peak, index) => {
            doc.text(`  ${index + 1}. ${peak.hour} 时，占比 ${(peak.value * 100).toFixed(2)}%`);
        });
    } else {
        doc.text('  无明显峰值');
    }
    
    doc.moveDown(0.5);
    doc.text('离开时间峰值:');
    if (leavePeaks.length > 0) {
        leavePeaks.forEach((peak, index) => {
            doc.text(`  ${index + 1}. ${peak.hour} 时，占比 ${(peak.value * 100).toFixed(2)}%`);
        });
    } else {
        doc.text('  无明显峰值');
    }
    doc.moveDown(0.5);
    
    // 分析峰值分布特征
    let analysis = '';
    if (pickupPeaks.length === 1) {
        analysis = '收寄时间呈现单峰分布，业务量集中在一个时段，便于资源集中配置。';
    } else if (pickupPeaks.length > 1) {
        analysis = `收寄时间呈现多峰分布（${pickupPeaks.length}个峰值），业务量分散在多个时段，需均衡资源配置。`;
    } else {
        analysis = '收寄时间分布较为平缓，无明显峰值，业务量分布均匀。';
    }
    
    doc.fontSize(11).text(analysis, { align: 'justify' });
    doc.moveDown(0.5);
    
    // 四、分析总结
    doc.fontSize(12).text('四、分析总结');
    doc.moveDown(0.3);
    
    let summary = `${institutionName}机构收寄时间分布`;
    if (pickupPeaks.length > 0) {
        const maxPeak = pickupPeaks.reduce((max, curr) => curr.value > max.value ? curr : max, pickupPeaks[0]);
        summary += `在${maxPeak.hour}时达到最高峰值，占比 ${(maxPeak.value * 100).toFixed(2)}%。`;
        if (pickupPeaks.length > 1) {
            summary += `共有${pickupPeaks.length}个业务高峰时段。`;
        }
    } else {
        summary += '分布较为均匀，无明显高峰时段。';
    }
    
    doc.fontSize(11).text(summary, { align: 'justify' });
    
    doc.end();
    
    // 等待 PDF 写入完成
    await new Promise((resolve) => {
        pdfStream.on('finish', () => {
            console.log('分析结果 PDF 已保存至:', outputFile);
            resolve();
        });
    });
    
    console.log('\n分析完成！');
    console.log('\n相关分析已经保存为 PDF 报告');
}

// 执行分析
analyze().catch(err => {
    console.error('分析失败:', err);
    process.exit(1);
});
