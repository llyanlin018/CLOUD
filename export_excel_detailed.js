const fs = require('fs');
const XLSX = require('xlsx');

const fileName = '功能清单（2025策划）.xlsx';

try {
    console.log('正在读取Excel文件:', fileName);
    const workbook = XLSX.readFile(fileName);
    const sheetNames = workbook.SheetNames;
    
    console.log('\n发现工作表:', sheetNames.join(', '));
    
    // 为每个工作表创建详细输出
    sheetNames.forEach((sheetName, index) => {
        console.log('\n' + '='.repeat(80));
        console.log(`工作表 ${index + 1}: ${sheetName}`);
        console.log('='.repeat(80));
        
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
        
        if (jsonData.length === 0) {
            console.log('工作表为空');
            return;
        }
        
        // 输出所有行
        jsonData.forEach((row, rowIndex) => {
            if (row.some(cell => cell !== '')) {
                const rowNum = (rowIndex + 1).toString().padStart(3, ' ');
                console.log(`行${rowNum}:`);
                row.forEach((cell, colIndex) => {
                    if (cell !== '') {
                        const colLetter = String.fromCharCode(65 + colIndex); // A, B, C...
                        console.log(`  ${colLetter}: ${cell}`);
                    }
                });
                console.log('');
            }
        });
        
        // 如果有表头，也输出结构化数据
        if (jsonData.length > 1) {
            console.log('\n' + '-'.repeat(60));
            console.log('结构化数据:');
            console.log('-'.repeat(60));
            
            const objData = XLSX.utils.sheet_to_json(worksheet);
            objData.forEach((record, index) => {
                console.log(`\n记录 ${index + 1}:`);
                Object.entries(record).forEach(([key, value]) => {
                    console.log(`  ${key}: ${value}`);
                });
            });
        }
    });
    
    console.log('\n' + '='.repeat(80));
    console.log('Excel文件读取完成!');
    console.log('='.repeat(80));
    
} catch (error) {
    console.error('读取Excel文件时发生错误:', error.message);
}