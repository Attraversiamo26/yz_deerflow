const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');

// 配置参数
const routeName = process.argv[2];
const topN = parseInt(process.argv[3]) || 5;

if (!routeName) {
    console.error('请提供线路名称，例如：node analyze.js "北京-上海"');
    process.exit(1);
}

async function analyze() {
    console.log('开始执行收寄环节下钻分析...');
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
    
    // 读取收寄机构表
    const sheetName = '收寄机构表';
    const sheet = workbook.Sheets[sheetName];
    const data = xlsx.utils.sheet_to_json(sheet, { header: 1 });
    
    console.log(`使用 Sheet: ${sheetName}, 读取到 ${data.length - 1} 条机构数据`);
    
    // 2. 筛选指定线路的数据（模糊匹配）
    console.log('\n筛选线路:', processedRouteName);
    const routeData = data.slice(1).filter(row => {
        const route = row[6] || ''; // 线路名在第 7 列（索引 6）
        return route.includes(processedRouteName) || route === processedRouteName;
    });
    
    if (routeData.length === 0) {
        console.error(`未找到线路 ${processedRouteName} 的收寄机构数据`);
        console.log('\n可用线路示例:');
        const uniqueRoutes = [...new Set(data.slice(1).map(row => row[6]).filter(r => r))];
        uniqueRoutes.slice(0, 10).forEach(r => console.log(`  - ${r}`));
        return;
    }
    
    console.log(`找到 ${routeData.length} 个机构数据`);
    
    // 3. 按收寄时间排序（从长到短）
    routeData.sort((a, b) => (b[11] || 0) - (a[11] || 0)); // 收寄时间在第 12 列（索引 11）
    
    // 4. 取出 Top N 机构
    const topInstitutions = routeData.slice(0, topN);
    
    console.log(`\n收寄时间最长的 ${topN} 个机构:`);
    topInstitutions.forEach((inst, index) => {
        console.log(`  ${index + 1}. ${inst[8]}: ${(inst[11] || 0).toFixed(2)} 小时`);
    });
    
    // 5. 输出分析总结
    console.log('\n=== 分析总结 ===');
    
    // 计算平均收寄时间和最大收寄时间机构
    const avgTime = topInstitutions.reduce((sum, inst) => sum + (inst[11] || 0), 0) / topInstitutions.length;
    const maxTimeInst = topInstitutions.reduce((max, inst) => (inst[11] || 0) > (max[11] || 0) ? inst : max, topInstitutions[0]);
    
    console.log(`\n${routeName}线路收寄环节 Top ${topN} 个机构平均收寄时间为${avgTime.toFixed(2)}小时。`);
    console.log(`其中，${maxTimeInst[8]}收寄时间最长，达到${(maxTimeInst[11] || 0).toFixed(2)}小时。`);
    
    // 分析原因
    const reasons = topInstitutions.filter(inst => inst[15]).map(inst => inst[15]);
    if (reasons.length > 0) {
        console.log(`主要影响因素包括：${reasons.slice(0, 3).join('、')}。`);
    }
    
    console.log('\n分析完成！');
    
    // 询问是否要对出口处理时间最长的机构开展下钻分析
    const topInstitutionName = maxTimeInst[8];
    console.log(`\n💡 提示：是否要对出口处理时间最长的机构"${topInstitutionName}"开展出口环节下钻分析？`);
    console.log(`如果需要，请运行以下命令：`);
    console.log(`  node "c:\\Users\\TJY\\Desktop\\对标 skill\\.trae\\skills\\export-link-drilldown-analysis\\analyze.js" "${routeName}"`);
    console.log(`或者直接说："分析 ${topInstitutionName} 的出口环节"`);
}

// 执行分析
analyze().catch(err => {
    console.error('分析失败:', err);
    process.exit(1);
});
