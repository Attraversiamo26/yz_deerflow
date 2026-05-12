const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');
const PDFDocument = require('pdfkit');

// 配置参数
const institutionName = process.argv[2];
const routeName = process.argv[3];

if (!institutionName || !routeName) {
    console.error('请提供机构名称和线路名称，例如：node analyze.js "博兴二部" "滨州市大同市"');
    process.exit(1);
}

// 处理线路名称格式
function processRouteName(route) {
    return route.replace(/[到\-\s]/g, '');
}

const processedRouteName = processRouteName(routeName);

async function analyze() {
    console.log('开始执行出口机构下钻分析...');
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
    
    // 查找进口、出口处理及投递 48 小时 sheet
    const sheetNames = workbook.SheetNames;
    const targetSheetName = sheetNames.find(name => name.includes('进口、出口'));
    
    if (!targetSheetName) {
        console.error('未找到进口、出口处理及投递 48 小时 sheet');
        console.log('可用 Sheet:', sheetNames);
        return;
    }
    
    const sheet = workbook.Sheets[targetSheetName];
    const data = xlsx.utils.sheet_to_json(sheet, { header: 1 });
    
    console.log(`使用 Sheet: ${targetSheetName}, 读取到 ${data.length - 1} 条数据`);
    
    // 2. 筛选数据
    console.log('\n筛选条件:');
    console.log(`  机构名称：${institutionName}`);
    console.log(`  线路名称：${processedRouteName}`);
    console.log(`  环节标识：出口`);
    
    // 数据结构：[4] 机构名称，[8] 线路名，[9] 环节标识，[10] 到达分拣离开标识
    // 筛选出口数据
    const exportData = data.slice(1).filter(row => {
        const instName = String(row[4] || '');
        const route = String(row[8] || '');
        const step = String(row[9] || '');
        return instName === institutionName && 
               (route === processedRouteName || route.includes(processedRouteName)) && 
               step === '出口';
    });
    
    console.log(`筛选到 ${exportData.length} 条出口数据`);
    
    if (exportData.length === 0) {
        console.error(`未找到机构 ${institutionName} 在线路 ${processedRouteName} 的出口数据`);
        return;
    }
    
    // 3. 分离到达和离开数据
    const arrivalData = exportData.find(row => String(row[10] || '') === '到达');
    const leaveData = exportData.find(row => String(row[10] || '') === '离开');
    
    console.log('\n数据筛选结果:');
    console.log(`  到达数据：${arrivalData ? '有' : '无'}`);
    console.log(`  离开数据：${leaveData ? '有' : '无'}`);
    
    if (!arrivalData && !leaveData) {
        console.error('未找到到达或离开数据');
        return;
    }
    
    // 4. 提取时间分布
    let arrivalDistribution = [];
    let leaveDistribution = [];
    
    // 提取到达时间分布（0-23 小时，共 24 个数据点）
    if (arrivalData) {
        console.log('\n提取到达时间分布（0-23 小时）...');
        for (let i = 0; i < 24; i++) {
            arrivalDistribution.push(arrivalData[11 + i] || 0);
        }
    }
    
    // 提取离开时间分布（0-47 小时，共 48 个数据点）
    if (leaveData) {
        console.log('提取离开时间分布（0-47 小时）...');
        for (let i = 0; i < 48; i++) {
            leaveDistribution.push(leaveData[11 + i] || 0);
        }
    }
    
    // 5. 找出波峰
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
    
    const arrivalPeaks = findPeaks(arrivalDistribution);
    const leavePeaks = findPeaks(leaveDistribution);
    
    console.log('\n到达时间分布峰值:');
    if (arrivalPeaks.length > 0) {
        arrivalPeaks.forEach(m => {
            console.log(`  ${m.hour}时：占比 ${(m.value * 100).toFixed(2)}%`);
        });
    } else {
        console.log('  无明显峰值');
    }
    
    console.log('\n离开时间分布峰值:');
    if (leavePeaks.length > 0) {
        leavePeaks.forEach(m => {
            console.log(`  ${m.hour}时：占比 ${(m.value * 100).toFixed(2)}%`);
        });
    } else {
        console.log('  无明显峰值');
    }
    
    // 6. 生成分析结果 PDF
    const outputFile = path.join(outputDir, `出口机构下钻分析结果_${institutionName}.pdf`);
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
    doc.fontSize(18).text('出口机构下钻分析结果', { align: 'center' });
    doc.moveDown(0.5);
    
    // 基本信息
    doc.fontSize(14).text(`机构名称：${institutionName}`, { underline: true });
    doc.text(`线路名称：${routeName}`, { align: 'left' });
    doc.moveDown(0.5);
    
    // 一、数据筛选结果
    doc.fontSize(12).text('一、数据筛选结果');
    doc.moveDown(0.3);
    
    doc.fontSize(11).text(`环节标识：出口`, { align: 'left' });
    doc.text(`到达数据：${arrivalData ? '有' : '无'}`, { align: 'left' });
    doc.text(`离开数据：${leaveData ? '有' : '无'}`, { align: 'left' });
    doc.moveDown(1);
    
    // 二、到达时间分布分析
    doc.fontSize(12).text('二、到达时间分布分析（0-23 小时）');
    doc.moveDown(0.3);
    
    if (arrivalPeaks.length > 0) {
        doc.fontSize(11).text(`峰值数量：${arrivalPeaks.length}个`, { align: 'left' });
        doc.text('峰值时点及占比:', { align: 'left' });
        arrivalPeaks.forEach((m, index) => {
            doc.text(`  ${index + 1}. ${m.hour}时：占比 ${(m.value * 100).toFixed(2)}%`, { align: 'left' });
        });
    } else {
        doc.fontSize(11).text('无明显峰值', { align: 'left' });
    }
    doc.moveDown(1);
    
    // 三、离开时间分布分析
    doc.fontSize(12).text('三、离开时间分布分析（0-47 小时）');
    doc.moveDown(0.3);
    
    if (leavePeaks.length > 0) {
        doc.fontSize(11).text(`峰值数量：${leavePeaks.length}个`, { align: 'left' });
        doc.text('峰值时点及占比:', { align: 'left' });
        leavePeaks.forEach((m, index) => {
            doc.text(`  ${index + 1}. ${m.hour}时：占比 ${(m.value * 100).toFixed(2)}%`, { align: 'left' });
        });
    } else {
        doc.fontSize(11).text('无明显峰值', { align: 'left' });
    }
    doc.moveDown(1);
    
    // 四、到达离开对比分析
    doc.fontSize(12).text('四、到达离开对比分析');
    doc.moveDown(0.3);
    
    if (arrivalPeaks.length > 0 && leavePeaks.length > 0) {
        const arrivalPeak = arrivalPeaks.reduce((max, m) => m.value > max.value ? m : max, arrivalPeaks[0]);
        const leavePeak = leavePeaks.reduce((max, m) => m.value > max.value ? m : max, leavePeaks[0]);
        
        doc.fontSize(11).text(`到达主高峰：${arrivalPeak.hour}时，占比 ${(arrivalPeak.value * 100).toFixed(2)}%`, { align: 'left' });
        doc.text(`离开主高峰：${leavePeak.hour}时，占比 ${(leavePeak.value * 100).toFixed(2)}%`, { align: 'left' });
        
        const timeDiff = leavePeak.hour - arrivalPeak.hour;
        if (timeDiff > 0) {
            doc.text(`处理时长：约 ${timeDiff} 小时（从到达高峰到离开高峰）`, { align: 'left' });
        } else {
            doc.text(`到达和离开高峰时点相同或接近`, { align: 'left' });
        }
    } else if (arrivalPeaks.length > 0) {
        const arrivalPeak = arrivalPeaks.reduce((max, m) => m.value > max.value ? m : max, arrivalPeaks[0]);
        doc.fontSize(11).text(`到达主高峰：${arrivalPeak.hour}时，占比 ${(arrivalPeak.value * 100).toFixed(2)}%`, { align: 'left' });
        doc.text('离开数据无峰值', { align: 'left' });
    } else if (leavePeaks.length > 0) {
        const leavePeak = leavePeaks.reduce((max, m) => m.value > max.value ? m : max, leavePeaks[0]);
        doc.fontSize(11).text(`离开主高峰：${leavePeak.hour}时，占比 ${(leavePeak.value * 100).toFixed(2)}%`, { align: 'left' });
        doc.text('到达数据无峰值', { align: 'left' });
    }
    doc.moveDown(1);
    
    // 五、分析总结
    doc.fontSize(12).text('五、分析总结');
    doc.moveDown(0.3);
    
    let summary = `${institutionName}（${routeName}）出口环节`;
    
    if (arrivalPeaks.length > 0 && leavePeaks.length > 0) {
        const arrivalPeak = arrivalPeaks.reduce((max, m) => m.value > max.value ? m : max, arrivalPeaks[0]);
        const leavePeak = leavePeaks.reduce((max, m) => m.value > max.value ? m : max, leavePeaks[0]);
        
        summary += `到达时间分布有 ${arrivalPeaks.length} 个峰值，主高峰在 ${arrivalPeak.hour} 时（${(arrivalPeak.value * 100).toFixed(2)}%）；`;
        summary += `离开时间分布有 ${leavePeaks.length} 个峰值，主高峰在 ${leavePeak.hour} 时（${(leavePeak.value * 100).toFixed(2)}%）。`;
        
        const timeDiff = leavePeak.hour - arrivalPeak.hour;
        if (timeDiff > 0) {
            summary += `从到达高峰到离开高峰约 ${timeDiff} 小时，处理效率良好。`;
        }
    } else if (arrivalPeaks.length > 0) {
        summary += `到达时间分布有 ${arrivalPeaks.length} 个峰值，但离开数据无明显峰值。`;
    } else if (leavePeaks.length > 0) {
        summary += `离开时间分布有 ${leavePeaks.length} 个峰值，但到达数据无明显峰值。`;
    } else {
        summary += '到达和离开时间分布均无明显峰值。';
    }
    
    doc.fontSize(11).text(summary, { align: 'justify' });
    doc.moveDown(1);
    
    // 结束
    doc.fontSize(10).text('分析完成', { align: 'center' });
    
    doc.end();
    
    pdfStream.on('finish', () => {
        console.log(`分析结果 PDF 已保存至：${outputFile}`);
        console.log('\n分析完成！');
        console.log('相关分析已经保存为 PDF 报告');
    });
}

analyze().catch(err => {
    console.error('分析过程中出现错误:', err);
    process.exit(1);
});
