const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');

// 配置参数
const routeName = process.argv[2];
const topN = parseInt(process.argv[3]) || 5;

if (!routeName) {
    console.error('请提供线路名称，例如：node analyze.js "北京 - 上海"');
    process.exit(1);
}

async function analyze() {
    console.log('开始执行中转环节下钻分析...');
    console.log('目标线路:', routeName);
    
    // 处理线路名称：将"滨州市到大同市"或"滨州市 - 大同市"转换为"滨州市大同市"
    const processedRouteName = routeName.replace(/[到\-\s]/g, '');
    console.log('处理后的线路名:', processedRouteName);
    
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
    
    // 读取线路表
    const sheetName = '线路表';
    const sheet = workbook.Sheets[sheetName];
    const data = xlsx.utils.sheet_to_json(sheet, { header: 1 });
    
    console.log(`使用 Sheet: ${sheetName}, 读取到 ${data.length - 1} 条线路数据`);
    
    // 2. 筛选指定线路的数据（模糊匹配）
    console.log('\n筛选线路:', processedRouteName);
    
    const routeData = data.slice(1).filter(row => {
        const route = (row[6] || '').replace(/[到\-\s]/g, ''); // 线路名称在第 7 列（索引 6）
        return route.includes(processedRouteName) || route === processedRouteName;
    });
    
    if (routeData.length === 0) {
        console.error(`未找到线路 ${processedRouteName} 的中转数据`);
        console.log('\n可用线路示例:');
        const uniqueRoutes = [...new Set(data.slice(1).map(row => row[6]).filter(r => r))];
        uniqueRoutes.slice(0, 10).forEach(r => console.log(`  - ${r}`));
        return;
    }
    
    console.log(`找到线路：${routeData[0][6]} (第${data.indexOf(routeData[0]) + 1}行)`);
    
    // 3. 输出中转环节分析
    console.log('\n=== 中转环节分析 ===');
    
    const route = routeData[0];
    
    // 中转时限列索引（根据表头结构）
    // 特快 - 中转时限在第 12 列（索引 11）
    // 竞品 - 中转时限在第 19 列（索引 18）
    const tekuaiTransitTimeIndex = 11;
    const jingpinTransitTimeIndex = 18;
    
    console.log('\n中转环节时限数据:');
    const tekuaiTransitTime = route[tekuaiTransitTimeIndex] || 0;
    const jingpinTransitTime = route[jingpinTransitTimeIndex] || 0;
    const diff = tekuaiTransitTime - jingpinTransitTime;
    
    console.log(`  特快中转时限：${tekuaiTransitTime.toFixed(2)} 小时`);
    console.log(`  竞品中转时限：${jingpinTransitTime.toFixed(2)} 小时`);
    console.log(`  差值：${diff >= 0 ? '+' : ''}${diff.toFixed(2)} 小时${diff > 0 ? ' (比特快慢)' : diff < 0 ? ' (比特快快)' : ''}`);
    
    // 中转城市数列索引（需要查找）
    let tekuaiTransitCityCount = 0;
    let jingpinTransitCityCount = 0;
    const headers = data[0];
    headers.forEach((header, index) => {
        if (header && header.includes('特快') && header.includes('中转城市数')) {
            tekuaiTransitCityCount = route[index] || 0;
        }
        if (header && header.includes('竞品') && header.includes('中转城市数')) {
            jingpinTransitCityCount = route[index] || 0;
        }
    });
    
    console.log('\n中转环节特征:');
    console.log(`  特快中转城市数：${tekuaiTransitCityCount} 个`);
    console.log(`  竞品中转城市数：${jingpinTransitCityCount} 个`);
    console.log(`  中转城市数差值：${tekuaiTransitCityCount - jingpinTransitCityCount} 个`);
    
    console.log('\n分析完成！');
}

// 执行分析
analyze().catch(err => {
    console.error('分析失败:', err);
    process.exit(1);
});
