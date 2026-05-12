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
    console.log('开始执行进口环节下钻分析...');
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
    
    // 读取进口机构表
    const sheetName = '进口机构表';
    const sheet = workbook.Sheets[sheetName];
    const data = xlsx.utils.sheet_to_json(sheet, { header: 1 });
    
    console.log(`使用 Sheet: ${sheetName}, 读取到 ${data.length - 1} 条机构数据`);
    
    // 2. 筛选指定线路的数据（模糊匹配）
    console.log('\n筛选线路:', processedRouteName);
    
    // 从处理后的线路名中提取起点和终点
    // 假设线路名格式为"XX 市 XX 市"，前 3 个字是起点，后面是终点
    const originCity = processedRouteName.substring(0, 3); // 滨州市
    const destCity = processedRouteName.substring(3); // 晋城市
    
    console.log('起点城市:', originCity);
    console.log('终点城市:', destCity);
    
    const routeData = data.slice(1).filter(row => {
        const origin = (row[1] || '').replace(/[到\-\s]/g, ''); // 收寄市在第 2 列
        const dest = (row[3] || '').replace(/[到\-\s]/g, ''); // 投递市在第 4 列
        return (origin.includes(originCity) || origin === originCity) && 
               (dest.includes(destCity) || dest === destCity);
    });
    
    if (routeData.length === 0) {
        console.error(`未找到线路 ${processedRouteName} 的进口机构数据`);
        console.log('\n可用线路示例:');
        const uniqueRoutes = [...new Set(data.slice(1).map(row => row[3]).filter(r => r))];
        uniqueRoutes.slice(0, 10).forEach(r => console.log(`  - ${r}`));
        return;
    }
    
    console.log(`找到 ${routeData.length} 个机构数据`);
    
    // 3. 按进口处理时限排序（从长到短）
    routeData.sort((a, b) => (b[10] || 0) - (a[10] || 0)); // 进口处理时限在第 11 列（索引 10）
    
    // 4. 取出 Top N 机构
    const topInstitutions = routeData.slice(0, topN);
    
    console.log(`\n进口处理时限最长的 ${topN} 个机构:`);
    topInstitutions.forEach((inst, index) => {
        console.log(`  ${index + 1}. ${inst[8]}: ${(inst[10] || 0).toFixed(2)} 小时`);
    });
    
    // 5. 输出分析总结
    console.log('\n=== 分析总结 ===');
    
    // 计算平均处理时间和最大处理时间机构
    const avgTime = topInstitutions.reduce((sum, inst) => sum + (inst[10] || 0), 0) / topInstitutions.length;
    const maxTimeInst = topInstitutions.reduce((max, inst) => (inst[10] || 0) > (max[10] || 0) ? inst : max, topInstitutions[0]);
    
    console.log(`\n${routeName}线路进口环节 Top ${topN} 个机构平均进口处理时间为${avgTime.toFixed(2)}小时。`);
    console.log(`其中，${maxTimeInst[8]}进口处理时间最长，达到${(maxTimeInst[10] || 0).toFixed(2)}小时。`);
    
    // 分析慢的原因
    console.log('\n慢的原因分析:');
    topInstitutions.forEach((inst, index) => {
        const instName = inst[8] || '未知';
        const handleTime = inst[10] || 0; // 进口处理时限
        const unloadTime = inst[11] || 0; // 进口卸车时限
        const sortTime = inst[12] || 0; // 进口分拣时限
        const reason = inst[14] || '无'; // 进口机构原因
        
        console.log(`\n${index + 1}. ${instName}:`);
        console.log(`   进口处理时限：${handleTime.toFixed(2)} 小时`);
        console.log(`   进口卸车时限：${unloadTime.toFixed(2)} 小时 (${(unloadTime/handleTime*100).toFixed(1)}%)`);
        console.log(`   进口分拣时限：${sortTime.toFixed(2)} 小时 (${(sortTime/handleTime*100).toFixed(1)}%)`);
        console.log(`   原因分析：${reason}`);
    });
    
    console.log('\n分析完成！');
}

// 执行分析
analyze().catch(err => {
    console.error('分析失败:', err);
    process.exit(1);
});
