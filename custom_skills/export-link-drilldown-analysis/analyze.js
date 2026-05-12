const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');

// 配置参数
const routeName = process.argv[2];
const topN = parseInt(process.argv[3]) || 5;

if (!routeName) {
    console.error('请提供线路名称，例如：node analyze.js "滨州市到大同市"');
    process.exit(1);
}

async function analyze() {
    console.log('开始执行出口环节下钻分析...');
    console.log('目标线路:', routeName);
    
    // 处理线路名称：提取起点和终点城市
    // 支持格式："滨州市到大同市"、"滨州市 - 大同市"、"滨州市大同市"
    let cities = [];
    if (routeName.includes('到')) {
        cities = routeName.split('到');
    } else if (routeName.includes('-')) {
        cities = routeName.split('-');
    } else {
        // 尝试匹配"XX 市 XX 市"格式
        const match = routeName.match(/(.+ 市)(.+)/);
        if (match) {
            cities = [match[1], match[2]];
        }
    }
    
    const startCity = cities[0] || '';
    const endCity = cities[1] || '';
    
    console.log('起点城市:', startCity);
    console.log('终点城市:', endCity);
    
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
    
    // 查找出口机构表
    const sheetNames = workbook.SheetNames;
    const targetSheetName = sheetNames.find(name => name.includes('出口机构'));
    
    if (!targetSheetName) {
        console.error('未找到出口机构表 sheet');
        return;
    }
    
    const sheet = workbook.Sheets[targetSheetName];
    const data = xlsx.utils.sheet_to_json(sheet, { header: 1 });
    
    console.log(`使用 Sheet: ${targetSheetName}`);
    console.log(`表头：`, data[0]);
    console.log(`读取到 ${data.length - 1} 条机构数据`);
    
    // 2. 筛选数据：根据收寄市和投递市匹配
    console.log('\n筛选条件:');
    console.log(`  收寄市：${startCity}`);
    console.log(`  投递市：${endCity}`);
    
    // 数据结构：[0] 收寄省，[1] 收寄市，[2] 投递省，[3] 投递市，[4] 统计年份，
    // [5] 统计月份，[6] 轨迹名，[7] 出口排名，[8] 出口机构名称，[9] 出口机构编码，
    // [10] 出口处理时限，[11] 出口分拣时限，[12] 出口带发运时限，[13] 出口样本量，[14] 出口机构原因
    
    const routeData = data.slice(1).filter(row => {
        const pickupCity = row[1] || '';
        const deliveryCity = row[3] || '';
        return pickupCity.includes(startCity) && deliveryCity.includes(endCity);
    });
    
    if (routeData.length === 0) {
        console.error(`未找到收寄市为 ${startCity}、投递市为 ${endCity} 的出口机构数据`);
        console.log('\n可用的收寄市 - 投递市组合示例:');
        const uniqueRoutes = [...new Set(data.slice(1).map(row => `${row[1]}-${row[3]}`).filter(r => r))];
        uniqueRoutes.slice(0, 10).forEach(r => console.log(`  - ${r}`));
        return;
    }
    
    console.log(`找到 ${routeData.length} 个机构数据`);
    
    // 3. 按出口处理时限排序（从长到短）
    routeData.sort((a, b) => (b[10] || 0) - (a[10] || 0));
    
    // 4. 取出 Top N 机构
    const topInstitutions = routeData.slice(0, topN);
    
    console.log(`\n出口处理时限最长的 ${topN} 个机构:`);
    topInstitutions.forEach((inst, index) => {
        const instName = inst[8] || '未知';
        const handleTime = inst[10] || 0;
        console.log(`  ${index + 1}. ${instName}: ${handleTime.toFixed(2)} 小时`);
    });
    
    // 5. 输出分析总结
    console.log('\n=== 分析总结 ===');
    
    // 计算平均处理时间和最大处理时间机构
    const avgTime = topInstitutions.reduce((sum, inst) => sum + (inst[10] || 0), 0) / topInstitutions.length;
    const maxTimeInst = topInstitutions.reduce((max, inst) => (inst[10] || 0) > (max[10] || 0) ? inst : max, topInstitutions[0]);
    
    console.log(`\n${routeName}线路出口环节 Top ${topN} 个机构平均出口处理时间为${avgTime.toFixed(2)}小时。`);
    console.log(`其中，${maxTimeInst[8]}出口处理时间最长，达到${(maxTimeInst[10] || 0).toFixed(2)}小时。`);
    
    // 分析慢的原因
    console.log('\n慢的原因分析:');
    topInstitutions.forEach((inst, index) => {
        const instName = inst[8] || '未知';
        const handleTime = inst[10] || 0; // 出口处理时限
        const sortTime = inst[11] || 0; // 出口分拣时限
        const transportTime = inst[12] || 0; // 出口带发运时限
        const reason = inst[14] || '无'; // 出口机构原因
        
        console.log(`\n${index + 1}. ${instName}:`);
        console.log(`   出口处理时限：${handleTime.toFixed(2)} 小时`);
        console.log(`   出口分拣时限：${sortTime.toFixed(2)} 小时 (${(sortTime/handleTime*100).toFixed(1)}%)`);
        console.log(`   出口带发运时限：${transportTime.toFixed(2)} 小时 (${(transportTime/handleTime*100).toFixed(1)}%)`);
        console.log(`   原因分析：${reason}`);
    });
    
    console.log('\n分析完成！');
}

// 执行分析
analyze().catch(err => {
    console.error('分析失败:', err);
    process.exit(1);
});
