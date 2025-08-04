const ExcelJS = require('exceljs');
const path = require('path');
const express = require('express');
const app = express(); // 初始化 express 实例

// 配置模板引擎为EJS
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));  // 模板文件目录

// 配置静态资源目录（对应原static）
app.use(express.static(path.join(__dirname, 'public')));

// 读取Excel文件数据（替代extract_sheet_data函数）
async function extractSheetData(filePath, sheetName = 'Sheet1')
{
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath); // 读取Excel文件
    const worksheet = workbook.getWorksheet(sheetName); // 获取指定工作表

    if (!worksheet) {
        throw new Error(`工作表 "${sheetName}" 不存在`);
    }

    const sheetDataList = [];
    let columnNames = []; // 存储表头（列名）

    // 遍历工作表行（从第1行开始）
    for (let row of worksheet.getRows(1, worksheet.rowCount))
    {
        // 处理表头（第1行）
        if (row.number === 1) {
            columnNames = row.values.slice(1); // 第1列索引为1（跳过0）
            continue;
        }

        // 检查是否为空行（所有单元格都为空）
        const isEmptyRow = row.values.slice(1).every(cell => cell === null || cell === undefined);
        if (isEmptyRow) break;

        // 检查第一列是否为空（关键列）
        const firstCellValue = row.values[1];
        if (firstCellValue === null || firstCellValue === undefined) break;

        // 构建行数据对象
        const sheetData = {};
        columnNames.forEach((colName, index) => {
            const cellValue = row.values[index + 1]; // 单元格索引从1开始
            if (cellValue !== null && cellValue !== undefined) {
            sheetData[colName] = cellValue;
            }
        });

        sheetDataList.push(sheetData);
    }
    return sheetDataList;
}

// 路由（替代原@app.route('/')）


app.get('/', async (req, res) => 
{
    try 
    {
        // 读取Excel数据（使用新的异步函数）
        const sheet_data_list_1 = await extractSheetData(path.join(__dirname, 'excel/业务表单.xlsx'), '表一');
        // 准备传递给模板的数据（保持不变）
        const showListTemp = 
        [
            { "网页名": "瑞众保险苏州数据大屏", "大屏标题": "瑞众保险苏州分公司 2025年度大数据汇总(营销渠道)", "天气": "多云转小雨" },
            { "标题": "数据总览", "数值": [18368, 3342, 137], "内容": ["年保费(万元)", "月保费(万元)", "日保费(万元)"] },
            { "标题": "实时保单数据", "列": ["网点名称", "部门", "年限", "年缴(万元)", "标保(万元)", "时间"], "保单": sheet_data_list_1 },
            { "标题": "月度营收统计(万元)", "内表标题": ["8月", "7月", "6月"] },
            { "标题": "年度各类险种营收对比" },
            { "标题": "总体市场保费分析" },
            { 
                "标题": "人力资源部指标数据",
                "表一": ["指标一", "标准人力", "绩优人力", "新人有效人力"],
                "表二": ["指标二", "参训新人晋星率", "晋星班参训率", "晋级班参训率"],
                "表三": ["指标三", "有效活动率", "上岗入营率", "培训出勤率"]
            },
            { "标题": "一年内新人有效人力季度占比图" }
        ];
        res.render('show_index', { show_list_temp: showListTemp });
    } catch (error) {
        console.error('读取Excel失败：', error);
        res.status(500).send('服务器错误：无法读取数据');
    }
});

// 启动服务器
const port = process.env.PORT || 8000;
app.listen(port, () => {
  console.log(`服务器运行在 http://localhost:${port}`);
});