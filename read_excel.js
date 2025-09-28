const fs = require('fs');
const XLSX = require('xlsx');

// 文件名
const fileName = '功能清单（2025策划）.xlsx';

console.log('='.repeat(60));
console.log('读取Excel文件:', fileName);
console.log('='.repeat(60));

try {
    // 检查文件是否存在
    if (!fs.existsSync(fileName)) {
        console.log('❌ 文件不存在:', fileName);
        process.exit(1);
    }

    // 获取文件信息
    const stats = fs.statSync(fileName);
    console.log('\n📁 文件信息:');
    console.log('- 文件名:', fileName);
    console.log('- 文件大小:', (stats.size / 1024).toFixed(2), 'KB');
    console.log('- 最后修改时间:', stats.mtime.toLocaleString('zh-CN'));

    // 读取Excel文件
    console.log('\n📖 正在读取Excel文件...');
    const workbook = XLSX.readFile(fileName);
    
    // 获取所有工作表名称
    const sheetNames = workbook.SheetNames;
    console.log('\n📋 工作表列表:');
    sheetNames.forEach((name, index) => {
        console.log(`${index + 1}. ${name}`);
    });

    // 读取每个工作表的内容
    sheetNames.forEach((sheetName, index) => {
        console.log('\n' + '='.repeat(50));
        console.log(`📊 工作表 ${index + 1}: ${sheetName}`);
        console.log('='.repeat(50));
        
        const worksheet = workbook.Sheets[sheetName];
        
        // 获取工作表范围
        const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1:A1');
        console.log(`📐 数据范围: ${worksheet['!ref'] || '空'}`);
        console.log(`📏 行数: ${range.e.r - range.s.r + 1}, 列数: ${range.e.c - range.s.c + 1}`);
        
        // 转换为JSON格式
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { 
            header: 1,  // 使用数组格式
            defval: ''  // 空单元格默认值
        });
        
        if (jsonData.length === 0) {
            console.log('⚠️  工作表为空');
            return;
        }
        
        // 显示数据
        console.log('\n📄 数据内容:');
        jsonData.forEach((row, rowIndex) => {
            if (row.some(cell => cell !== '')) { // 只显示非空行
                const rowNum = (rowIndex + 1).toString().padStart(3, ' ');
                const rowContent = row.map((cell, colIndex) => {
                    const cellValue = cell === null || cell === undefined ? '' : String(cell);
                    return cellValue.length > 30 ? cellValue.substring(0, 27) + '...' : cellValue;
                }).join(' | ');
                console.log(`${rowNum}: ${rowContent}`);
            }
        });
        
        // 如果数据太多，只显示前20行
        if (jsonData.length > 20) {
            console.log(`\n... (共 ${jsonData.length} 行，仅显示前20行)`);
        }
        
        // 转换为对象格式（第一行作为表头）
        if (jsonData.length > 1) {
            console.log('\n📋 结构化数据 (前5条记录):');
            const objData = XLSX.utils.sheet_to_json(worksheet);
            objData.slice(0, 5).forEach((record, index) => {
                console.log(`\n记录 ${index + 1}:`);
                Object.entries(record).forEach(([key, value]) => {
                    const displayValue = String(value).length > 50 ? String(value).substring(0, 47) + '...' : value;
                    console.log(`  ${key}: ${displayValue}`);
                });
            });
            
            if (objData.length > 5) {
                console.log(`\n... (共 ${objData.length} 条记录，仅显示前5条)`);
            }
        }
    });

    console.log('\n' + '='.repeat(60));
    console.log('✅ Excel文件读取完成!');
    console.log('='.repeat(60));

} catch (error) {
    console.error('❌ 读取Excel文件时发生错误:', error.message);
    process.exit(1);
}