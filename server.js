/**
 * Excel数据处理工具 - 主服务器文件
 * 提供Web界面和API服务
 */

const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs-extra');
const XLSX = require('xlsx');
const ExcelJS = require('exceljs');

// 引入自定义模块
const FileNameParser = require('./modules/fileNameParser');
const ExcelDataExtractor = require('./modules/excelDataExtractor');
const DataProcessor = require('./modules/dataProcessor');
const LANGUAGE_MAPPING = require('./modules/languageMapping');

const app = express();
const PORT = process.env.PORT || 3000;

// 配置文件上传
const storage = multer.diskStorage({
    destination: function (req, file, cb) {
        // 确保uploads目录存在
        const uploadDir = path.join(__dirname, 'uploads');
        fs.ensureDirSync(uploadDir);
        cb(null, uploadDir);
    },
    filename: function (req, file, cb) {
        // 保持原文件名，添加时间戳防止冲突
        const timestamp = Date.now();
        const ext = path.extname(file.originalname);
        const name = path.basename(file.originalname, ext);
        cb(null, `${name}_${timestamp}${ext}`);
    }
});

const upload = multer({
    storage: storage,
    fileFilter: function (req, file, cb) {
        // 只允许Excel文件
        const allowedTypes = ['.xlsx', '.xls'];
        const ext = path.extname(file.originalname).toLowerCase();

        if (allowedTypes.includes(ext)) {
            cb(null, true);
        } else {
            cb(new Error('只允许上传Excel文件 (.xlsx, .xls)'), false);
        }
    },
    limits: {
        fileSize: 50 * 1024 * 1024 // 50MB限制
    }
});

// 中间件配置
app.use(express.static('public'));
app.use(express.json());
app.use(express.urlencoded({ extended: true }));

// 全局变量存储处理状态
let processingStatus = {
    isProcessing: false,
    currentStep: '',
    progress: 0,
    results: null,
    error: null
};

// 路由：主页
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// 路由：文件上传和处理
app.post('/upload', upload.fields([
    { name: 'summeryFile', maxCount: 1 },
    { name: 'scoreCardFiles', maxCount: 50 },  // 允许最多50个score_card文件
    { name: 'trackerFile', maxCount: 1 }      // tracker文件
]), async (req, res) => {
    try {
        // 检查是否正在处理中
        if (processingStatus.isProcessing) {
            return res.status(400).json({
                success: false,
                error: '正在处理中，请等待当前任务完成'
            });
        }

        // 验证必需的文件和参数
        if (!req.files.summeryFile || !req.files.scoreCardFiles || !req.files.trackerFile) {
            return res.status(400).json({
                success: false,
                error: '请确保上传了所有必需的文件：summery.xlsx、score_card 文件和tracker.xlsx'
            });
        }

        if (!req.body.targetSheetName || req.body.targetSheetName.trim() === '') {
            return res.status(400).json({
                success: false,
                error: '请指定目标工作表名称'
            });
        }

        // 开始处理
        processingStatus.isProcessing = true;
        processingStatus.currentStep = '开始处理文件...';
        processingStatus.progress = 0;
        processingStatus.error = null;

        // 异步处理文件
        processFiles(req.files, req.body.targetSheetName.trim()).catch(error => {
            console.error('文件处理错误:', error);
            processingStatus.isProcessing = false;
            processingStatus.error = error.message;
        });

        res.json({
            success: true,
            message: '文件上传成功，开始处理...',
            taskId: Date.now() // 可用于查询进度
        });

    } catch (error) {
        console.error('上传错误:', error);
        processingStatus.isProcessing = false;
        processingStatus.error = error.message;

        res.status(500).json({
            success: false,
            error: error.message
        });
    }
});

// 路由：查询处理进度
app.get('/status', (req, res) => {
    res.json(processingStatus);
});

// 路由：重置处理状态
app.post('/reset', (req, res) => {
    processingStatus = {
        isProcessing: false,
        currentStep: '',
        progress: 0,
        results: null,
        error: null
    };

    res.json({
        success: true,
        message: '状态已重置'
    });
});

// 路由：获取uploads目录文件列表
app.get('/files', (req, res) => {
    try {
        const uploadDir = path.join(__dirname, 'uploads');

        if (!fs.existsSync(uploadDir)) {
            return res.json({
                success: true,
                files: [],
                count: 0
            });
        }

        const files = fs.readdirSync(uploadDir)
            .filter(file => {
                const filePath = path.join(uploadDir, file);
                return fs.statSync(filePath).isFile();
            })
            .map(file => {
                const filePath = path.join(uploadDir, file);
                const stats = fs.statSync(filePath);
                return {
                    name: file,
                    size: stats.size,
                    created: stats.birthtime.toISOString(),
                    modified: stats.mtime.toISOString()
                };
            })
            .sort((a, b) => new Date(b.modified) - new Date(a.modified)); // 按修改时间降序

        res.json({
            success: true,
            files: files,
            count: files.length
        });

    } catch (error) {
        console.error('获取文件列表错误:', error);
        res.status(500).json({
            success: false,
            error: '获取文件列表失败'
        });
    }
});

// 路由：清空uploads目录
app.post('/files/clear', (req, res) => {
    try {
        // 检查是否正在处理中
        if (processingStatus.isProcessing) {
            return res.status(400).json({
                success: false,
                error: '正在处理文件中，无法清空目录'
            });
        }

        const uploadDir = path.join(__dirname, 'uploads');

        if (!fs.existsSync(uploadDir)) {
            return res.json({
                success: true,
                message: '目录为空，无需清空',
                deletedCount: 0
            });
        }

        const files = fs.readdirSync(uploadDir);
        let deletedCount = 0;

        files.forEach(file => {
            const filePath = path.join(uploadDir, file);
            if (fs.statSync(filePath).isFile()) {
                fs.unlinkSync(filePath);
                deletedCount++;
            }
        });

        res.json({
            success: true,
            message: `成功删除 ${deletedCount} 个文件`,
            deletedCount: deletedCount
        });

    } catch (error) {
        console.error('清空目录错误:', error);
        res.status(500).json({
            success: false,
            error: '清空目录失败'
        });
    }
});

// 路由：下载处理结果
app.get('/download/:filename', (req, res) => {
    const filename = req.params.filename;
    const filePath = path.join(__dirname, 'uploads', filename);

    if (fs.existsSync(filePath)) {
        res.download(filePath, filename, (err) => {
            if (err) {
                console.error('下载错误:', err);
                res.status(500).json({
                    success: false,
                    error: '文件下载失败'
                });
            }
        });
    } else {
        res.status(404).json({
            success: false,
            error: '文件不存在'
        });
    }
});

/**
 * 异步处理文件的主函数
 * @param {Object} files - 上传的文件对象
 * @param {string} targetSheetName - 目标工作表名称
 */
async function processFiles(files, targetSheetName) {
    try {
        const fileNameParser = new FileNameParser();
        const excelExtractor = new ExcelDataExtractor();
        const dataProcessor = new DataProcessor();

        // 步骤1: 使用内置语言映射数据
        processingStatus.currentStep = '加载语言映射数据...';
        processingStatus.progress = 10;

        // 将内置的语言映射对象转换为Map格式
        const languageMappingMap = new Map(Object.entries(LANGUAGE_MAPPING));
        dataProcessor.setLanguageMapping(languageMappingMap);

        console.log(`✓ 已加载内置语言映射数据，共 ${languageMappingMap.size} 个映射`);

        // 步骤2: 读取summery文件
        processingStatus.currentStep = '读取summery文件...';
        processingStatus.progress = 20;

        const summeryPath = files.summeryFile[0].path;
        await excelExtractor.readExcelFile(summeryPath);

        // 获取所有LOB的Sheet数据
        const summeryData = {};
        const sheetNames = excelExtractor.getSheetNames();

        for (const sheetName of sheetNames) {
            const sheetResult = await excelExtractor.extractSummeryData(summeryPath, sheetName);
            if (sheetResult.success) {
                summeryData[sheetName] = sheetResult;
            }
        }

        dataProcessor.setSummeryData(summeryData);

        // 步骤3: 处理score_card文件
        processingStatus.currentStep = '处理score_card文件...';
        processingStatus.progress = 40;

        const scoreCardFiles = files.scoreCardFiles;
        const processedData = [];

        for (let i = 0; i < scoreCardFiles.length; i++) {
            const file = scoreCardFiles[i];
            const fileName = file.originalname;

            processingStatus.currentStep = `处理文件 ${i + 1}/${scoreCardFiles.length}: ${fileName}`;
            processingStatus.progress = 40 + ((i / scoreCardFiles.length) * 40);

            try {
                // 步骤3.1: 验证文件存在
                if (!fs.existsSync(file.path)) {
                    throw new Error(`文件不存在或无法访问: ${fileName}\n详情: 上传的文件可能已被清理或路径不正确`);
                }

                // 步骤3.2: 解析文件名
                console.log(`开始解析文件名: ${fileName}`);
                const parseResult = fileNameParser.parseScoreCardFileName(fileName);
                if (!parseResult.success) {
                    throw new Error(`文件名解析失败: ${fileName}\n详情: ${parseResult.error}\n请检查文件名是否符合格式: Amazon_LELI_{year}_{month_or_quarter}_{lob}_{pe_name}_A-LQA_{language_code}.xlsx`);
                }
                console.log(`✓ 文件名解析成功，提取到PE名称: ${parseResult.data.peName}, LOB: ${parseResult.data.lob}`);

                // 步骤3.3: 提取Excel数据
                console.log(`开始提取Excel数据: ${fileName}`);
                const extractResult = await excelExtractor.extractScoreCardData(
                    file.path,
                    parseResult.data.peName
                );

                if (!extractResult.success) {
                    throw new Error(`Excel数据提取失败: ${fileName}\n详情: ${extractResult.error}\n可能的原因：\n1. Excel文件损坏或格式不正确\n2. 找不到对应的Summary工作表\n3. 工作表中缺少必需的数据单元格`);
                }
                console.log(`✓ Excel数据提取成功: ${fileName}`);

                // 处理数据
                processedData.push({
                    fileData: parseResult.data,
                    extractedData: extractResult.data
                });

            } catch (error) {
                // 处理任何文件失败时立即停止整个过程
                const detailedError = `处理文件失败，已停止所有后续文件处理\n\n失败文件: ${fileName}\n文件位置: 第 ${i + 1} 个，共 ${scoreCardFiles.length} 个文件\n\n错误详情:\n${error.message}\n\n建议:\n1. 检查文件格式和内容是否正确\n2. 确认文件没有被其他程序占用\n3. 验证文件名是否符合命名规范\n4. 检查Excel文件中的工作表和数据结构`;

                console.error('处理失败，停止后续文件处理:', error);
                throw new Error(detailedError);
            }
        }

        // 步骤4: 批量数据处理
        processingStatus.currentStep = '合并和计算数据...';
        processingStatus.progress = 85;

        const batchResult = dataProcessor.processBatch(processedData);

        // 步骤5: 追加数据到tracker文件
        processingStatus.currentStep = '验证tracker文件并追加数据...';
        processingStatus.progress = 90;

        const outputData = batchResult.success.map(item => item.row);

        // 准备输出数据（去除调试信息）
        const cleanData = outputData.map(row => {
            const { debug, ...cleanRow } = row;
            return cleanRow;
        });

        // 使用ExcelJS处理tracker文件，完美保持格式
        const trackerPath = files.trackerFile[0].path;
        let originalRowCount = 0;

        try {
            // 首先验证目标sheet是否存在，并读取原有数据行数
            const tempWorkbook = XLSX.readFile(trackerPath);
            if (!tempWorkbook.SheetNames.includes(targetSheetName)) {
                const availableSheets = tempWorkbook.SheetNames.join(', ');
                throw new Error(`目标工作表 "${targetSheetName}" 在tracker文件中不存在\\n\\n可用的工作表: [${availableSheets}]\\n\\n请检查：\\n1. 工作表名称是否正确（区分大小写）\\n2. 确保tracker文件包含指定的工作表\\n3. 工作表名称不能包含特殊字符`);
            }

            const tempWorksheet = tempWorkbook.Sheets[targetSheetName];
            const originalData = XLSX.utils.sheet_to_json(tempWorksheet);
            originalRowCount = originalData.length; // 获取追加前的原有行数

            console.log(`✓ 读取tracker文件工作表 "${targetSheetName}"，原有数据行数: ${originalRowCount}`);

            // 现在使用ExcelJS追加新数据，保持完整格式
            await appendDataToExcelWithFormat(trackerPath, targetSheetName, cleanData);

            console.log(`✓ 使用ExcelJS成功追加数据到工作表 "${targetSheetName}"，新增: ${cleanData.length} 行`);

        } catch (error) {
            console.error('tracker文件处理失败:', error.message);
            throw error;
        }

        // 保存更新后的tracker文件 (ExcelJS已经在appendDataToExcelWithFormat中处理了保存)
        const timestamp = Date.now();
        const outputFileName = `tracker_updated_${timestamp}.xlsx`;
        const outputPath = path.join(__dirname, 'uploads', outputFileName);

        // 复制更新后的文件到输出路径
        fs.copyFileSync(trackerPath, outputPath);
        console.log(`✓ 已保存更新后的tracker文件: ${outputFileName}`);

        // 生成处理报告
        const report = dataProcessor.generateProcessingReport(batchResult);

        // 完成处理
        processingStatus.isProcessing = false;
        processingStatus.currentStep = '数据追加完成';
        processingStatus.progress = 100;
        processingStatus.results = {
            outputFileName: outputFileName,
            processedCount: batchResult.successCount,
            totalCount: batchResult.total,
            addedRows: cleanData.length,
            existingRows: originalRowCount,
            totalRows: originalRowCount + cleanData.length,
            targetSheetName: targetSheetName,
            report: report
        };

    } catch (error) {
        console.error('处理过程中发生错误:', error);
        processingStatus.isProcessing = false;
        processingStatus.error = error.message;
        processingStatus.progress = 0;
    }
}

// 错误处理中间件
app.use((error, req, res, next) => {
    console.error('服务器错误:', error);

    if (error instanceof multer.MulterError) {
        if (error.code === 'LIMIT_FILE_SIZE') {
            return res.status(400).json({
                success: false,
                error: '文件大小超过限制（最大50MB）'
            });
        }
    }

    res.status(500).json({
        success: false,
        error: error.message || '服务器内部错误'
    });
});

// 启动服务器
app.listen(PORT, () => {
    console.log(`\n=================================`);
    console.log(`Excel数据处理工具已启动`);
    console.log(`访问地址: http://localhost:${PORT}`);
    console.log(`=================================\n`);
});

// 优雅关闭处理
process.on('SIGTERM', () => {
    console.log('收到SIGTERM信号，正在优雅关闭服务器...');
    app.close(() => {
        console.log('服务器已关闭');
        process.exit(0);
    });
});

process.on('SIGINT', () => {
    console.log('\n收到SIGINT信号，正在优雅关闭服务器...');
    process.exit(0);
});

/**
 * 使用ExcelJS在原有Excel文件基础上追加数据，完美保持格式
 * @param {string} filePath - Excel文件路径
 * @param {string} sheetName - 工作表名称
 * @param {Array} dataToAppend - 要追加的数据数组
 */
async function appendDataToExcelWithFormat(filePath, sheetName, dataToAppend) {
    try {
        // 创建ExcelJS工作簿实例
        const workbook = new ExcelJS.Workbook();

        // 读取现有的Excel文件
        await workbook.xlsx.readFile(filePath);

        // 获取指定的工作表
        const worksheet = workbook.getWorksheet(sheetName);
        if (!worksheet) {
            const availableSheets = workbook.worksheets.map(ws => ws.name).join(', ');
            throw new Error(`工作表 "${sheetName}" 不存在。可用工作表: [${availableSheets}]`);
        }

        console.log(`✓ 使用ExcelJS读取工作表 "${sheetName}"，当前行数: ${worksheet.rowCount}`);

        // 如果没有数据需要追加，直接返回
        if (!dataToAppend || dataToAppend.length === 0) {
            console.log('✓ 没有数据需要追加');
            return;
        }

        console.log(`🔍 准备追加 ${dataToAppend.length} 条数据`);
        console.log(`🔍 第一条数据示例:`, JSON.stringify(dataToAppend[0], null, 2));

        // 获取表头信息（假设第一行是表头）
        const headerRow = worksheet.getRow(1);
        const headers = [];
        console.log(`🔍 开始读取表头 (第1行):`);

        headerRow.eachCell((cell, colNumber) => {
            console.log(`  列 ${colNumber}: "${cell.value}" (类型: ${typeof cell.value})`);
            if (cell.value) {
                headers[colNumber - 1] = cell.value.toString();
            }
        });

        console.log(`✓ 检测到表头数组:`, headers);
        console.log(`✓ 有效表头: [${headers.filter(h => h).join(', ')}]`);

        // 创建字段映射表 - 将数据字段(列字母)映射到Excel列名
        // 根据实际Excel表头: [LoB, Batch, Scorecard, Language, 2021 Legend, After Abitration, Status, Rebuttal, Internal QA, Translator1, Translator 2, Translator3, Reviewer, Total Wordcount minus ICE, Notes, Issue with the reviewer, After Abitration 2021 LQM]
        const fieldMapping = {
            'A': 'LoB',                              // 第1列
            'B': 'Batch',                            // 第2列
            'C': 'Scorecard',                        // 第3列
            'D': 'Language',                         // 第4列
            'E': '2021 Legend',                      // 第5列
            'I': 'Internal QA',                      // 第9列
            'O': 'Notes',                            // 第15列 (Notes字段)
            'J': 'Translator1',                      // 第10列
            'K': 'Translator 2',                     // 第11列
            'L': 'Translator3',                      // 第12列
            'M': 'Reviewer',                         // 第13列
            'N': 'Total Wordcount minus ICE'         // 第14列
        };

        // 检查字段匹配情况
        const dataFields = Object.keys(dataToAppend[0]);
        console.log(`🔍 数据字段: [${dataFields.join(', ')}]`);
        console.log(`🔍 字段映射表:`, fieldMapping);

        // 清理headers数组，去除空值和trim空格
        const cleanHeaders = headers.filter(h => h).map(h => h.toString().trim());
        console.log(`🔍 清理后的表头: [${cleanHeaders.join(', ')}]`);

        // 检查映射后的字段匹配情况
        const mappedFields = [];
        const unmappedFields = [];

        dataFields.forEach(field => {
            const mappedFieldName = fieldMapping[field] || field; // 如果没有映射就使用原字段名
            const trimmedMappedName = mappedFieldName.toString().trim();

            // 检查是否在清理后的表头中存在
            const headerIndex = cleanHeaders.findIndex(h => h === trimmedMappedName);

            if (headerIndex !== -1) {
                mappedFields.push(`${field} → ${trimmedMappedName} (列${headerIndex + 1})`);
            } else {
                // 尝试模糊匹配
                const fuzzyMatch = cleanHeaders.find(h =>
                    h.toLowerCase().includes(trimmedMappedName.toLowerCase()) ||
                    trimmedMappedName.toLowerCase().includes(h.toLowerCase())
                );

                if (fuzzyMatch) {
                    console.log(`🔍 模糊匹配成功: ${field} → ${trimmedMappedName} ≈ ${fuzzyMatch}`);
                    // 更新映射
                    fieldMapping[field] = fuzzyMatch;
                    mappedFields.push(`${field} → ${fuzzyMatch} (模糊匹配)`);
                } else {
                    unmappedFields.push(`${field} (→ ${trimmedMappedName})`);
                    console.log(`🔍 匹配失败详情: 字段"${field}" → 映射"${trimmedMappedName}" 在表头中未找到`);
                }
            }
        });

        console.log(`✓ 成功映射的字段 (${mappedFields.length}): [${mappedFields.join(', ')}]`);
        if (unmappedFields.length > 0) {
            console.log(`⚠️ 无法映射的字段 (${unmappedFields.length}): [${unmappedFields.join(', ')}]`);
        }

        // 检查映射结果 - 如果没有成功映射任何字段，报告详细错误
        if (mappedFields.length === 0) {
            const mappingDetails = dataFields.map(field => {
                const mapped = fieldMapping[field];
                return `  数据字段 "${field}" → Excel列名 "${mapped || field}" → 在表头中${headers.includes(mapped || field) ? '✓存在' : '✗不存在'}`;
            }).join('\n');

            console.log(`❌ 字段映射失败详情:\n${mappingDetails}`);
        }

        // 查找样式模板行（使用最后一行有数据的行）
        let templateRowNumber = worksheet.rowCount;
        while (templateRowNumber > 1) {
            const row = worksheet.getRow(templateRowNumber);
            let hasData = false;
            row.eachCell(cell => {
                if (cell.value !== null && cell.value !== undefined && cell.value !== '') {
                    hasData = true;
                }
            });
            if (hasData) break;
            templateRowNumber--;
        }

        console.log(`✓ 使用第 ${templateRowNumber} 行作为样式模板`);

        // 获取模板行用于样式复制
        const templateRow = worksheet.getRow(templateRowNumber);

        // 逐行追加新数据
        const startRowNumber = worksheet.rowCount + 1;  // 保存初始行号，避免动态变化
        console.log(`🔍 开始逐行写入数据 (从第 ${startRowNumber} 行开始):`);

        dataToAppend.forEach((rowData, index) => {
            const newRowNumber = startRowNumber + index;  // 使用固定的起始行号
            const newRow = worksheet.getRow(newRowNumber);

            console.log(`🔍 处理第 ${index + 1} 行数据，写入到Excel第 ${newRowNumber} 行:`);

            // 复制模板行的行高
            if (templateRow.height) {
                newRow.height = templateRow.height;
            }

            let cellsWritten = 0;
            let cellsWithData = 0;

            // 按表头顺序填充数据和复制样式
            headers.forEach((header, colIndex) => {
                if (!header) return;

                const colNumber = colIndex + 1;
                const newCell = newRow.getCell(colNumber);
                const templateCell = templateRow.getCell(colNumber);

                // 设置数据值 - 使用字段映射查找对应的数据
                let cellValue = null;
                let dataField = null;

                // 查找映射关系：从Excel列名找回对应的数据字段
                for (const [originalField, mappedField] of Object.entries(fieldMapping)) {
                    if (mappedField.trim() === header.trim()) {
                        dataField = originalField;
                        cellValue = rowData[originalField];
                        break;
                    }
                }

                // 如果没有找到映射，直接使用header名称尝试
                if (dataField === null) {
                    dataField = header;
                    cellValue = rowData[header];
                }

                console.log(`    列 ${colNumber} (${header}): 数据字段="${dataField}" 值="${cellValue}" → 单元格 ${newRow.getCell(colNumber).address}`);

                if (cellValue !== null && cellValue !== undefined && cellValue !== '') {
                    // 特殊处理百分比数据 (E列和I列)
                    if ((header === '2021 Legend' || header === 'Internal QA') && typeof cellValue === 'number') {
                        // 检查是否为异常的百分比值 (>1 说明可能已经被乘以了100)
                        if (cellValue > 1) {
                            // 将其转换为正确的小数形式 (如 97 -> 0.97)
                            newCell.value = cellValue / 100;
                            console.log(`      ✓ 百分比数据修正: "${cellValue}" → "${cellValue / 100}" (${header}列)`);
                        } else {
                            newCell.value = cellValue;
                            console.log(`      ✓ 正常百分比数据: "${cellValue}" (${header}列)`);
                        }
                    } else {
                        newCell.value = cellValue;
                        console.log(`      ✓ 写入值: "${cellValue}"`);
                    }
                    cellsWithData++;
                } else {
                    newCell.value = null;
                    console.log(`      - 设为空值 (原因: ${cellValue === null ? 'null' : cellValue === undefined ? 'undefined' : '空字符串'})`);
                }

                cellsWritten++;

                // 复制模板单元格的完整样式
                if (templateCell) {
                    // 复制字体样式
                    if (templateCell.font) {
                        newCell.font = { ...templateCell.font };
                    }

                    // 复制对齐方式
                    if (templateCell.alignment) {
                        newCell.alignment = { ...templateCell.alignment };
                    }

                    // 复制边框
                    if (templateCell.border) {
                        newCell.border = { ...templateCell.border };
                    }

                    // 复制填充（背景色）
                    if (templateCell.fill) {
                        newCell.fill = { ...templateCell.fill };
                    }

                    // 复制数字格式
                    if (templateCell.numFmt) {
                        newCell.numFmt = templateCell.numFmt;
                    }

                    // 复制数据保护
                    if (templateCell.protection) {
                        newCell.protection = { ...templateCell.protection };
                    }
                }
            });

            console.log(`  ✓ 第 ${index + 1} 行完成: 写入 ${cellsWritten} 个单元格，其中 ${cellsWithData} 个有数据`);
        });

        // 保存文件，覆盖原文件
        console.log(`🔍 准备保存文件: ${filePath}`);
        console.log(`🔍 当前工作表行数: ${worksheet.rowCount}`);

        await workbook.xlsx.writeFile(filePath);

        console.log(`✓ ExcelJS成功保存文件，完美保持所有格式 (新增 ${dataToAppend.length} 行数据)`);

        // 验证文件写入结果
        console.log(`🔍 验证写入结果 - 重新读取文件进行确认:`);
        const verifyWorkbook = new ExcelJS.Workbook();
        await verifyWorkbook.xlsx.readFile(filePath);
        const verifyWorksheet = verifyWorkbook.getWorksheet(sheetName);
        console.log(`✓ 验证完成 - 文件现在有 ${verifyWorksheet.rowCount} 行`);

    } catch (error) {
        console.error('ExcelJS处理失败:', error.message);
        throw new Error(`使用ExcelJS追加数据失败: ${error.message}`);
    }
}

module.exports = app;