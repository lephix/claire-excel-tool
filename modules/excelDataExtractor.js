/**
 * Excel数据提取模块
 * 处理Excel文件读取、合并单元格处理、特定位置数据提取
 */

const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

class ExcelDataExtractor {
    constructor() {
        this.workbook = null;
    }

    /**
     * 读取Excel文件
     * @param {string} filePath - Excel文件路径
     * @returns {Promise<boolean>} 是否成功读取
     */
    async readExcelFile(filePath) {
        try {
            if (!fs.existsSync(filePath)) {
                throw new Error(`文件不存在: ${filePath}`);
            }

            this.workbook = XLSX.readFile(filePath);
            return true;
        } catch (error) {
            console.error('读取Excel文件失败:', error.message);
            throw new Error(`读取Excel文件失败: ${error.message}`);
        }
    }

    /**
     * 获取工作表列表
     * @returns {Array<string>} 工作表名称列表
     */
    getSheetNames() {
        if (!this.workbook) {
            throw new Error('请先读取Excel文件');
        }
        return this.workbook.SheetNames;
    }

    /**
     * 检查工作表是否存在
     * @param {string} sheetName - 工作表名称
     * @returns {boolean} 是否存在
     */
    hasSheet(sheetName) {
        return this.getSheetNames().includes(sheetName);
    }

    /**
     * 查找匹配的工作表（支持模糊匹配）
     * @param {string} pattern - 匹配模式
     * @returns {string|null} 找到的工作表名称，没找到返回null
     */
    findSheet(pattern) {
        const sheetNames = this.getSheetNames();

        // 首先尝试精确匹配
        if (sheetNames.includes(pattern)) {
            return pattern;
        }

        // 尝试包含匹配
        const matchedSheet = sheetNames.find(name =>
            name.toLowerCase().includes(pattern.toLowerCase())
        );

        return matchedSheet || null;
    }

    /**
     * 从指定位置读取单元格值（处理合并单元格）
     * @param {string} sheetName - 工作表名称
     * @param {string} cellAddress - 单元格地址（如'B9'）
     * @returns {any} 单元格值
     */
    getCellValue(sheetName, cellAddress) {
        if (!this.workbook) {
            throw new Error('请先读取Excel文件');
        }

        const worksheet = this.workbook.Sheets[sheetName];
        if (!worksheet) {
            throw new Error(`工作表不存在: ${sheetName}`);
        }

        // 首先尝试直接读取单元格
        const cell = worksheet[cellAddress];
        if (cell && cell.v !== undefined) {
            return cell.v;
        }

        // 如果直接读取为空，检查是否在合并单元格中
        if (worksheet['!merges']) {
            const mergedValue = this.getMergedCellValue(worksheet, cellAddress);
            if (mergedValue !== null) {
                return mergedValue;
            }
        }

        return null;
    }

    /**
     * 处理合并单元格的值读取
     * @param {Object} worksheet - 工作表对象
     * @param {string} cellAddress - 目标单元格地址
     * @returns {any} 合并单元格的值
     */
    getMergedCellValue(worksheet, cellAddress) {
        const merges = worksheet['!merges'] || [];
        const targetCell = XLSX.utils.decode_cell(cellAddress);

        // 查找包含目标单元格的合并区域
        for (const merge of merges) {
            if (targetCell.r >= merge.s.r && targetCell.r <= merge.e.r &&
                targetCell.c >= merge.s.c && targetCell.c <= merge.e.c) {

                // 合并单元格的值通常存储在左上角单元格
                const masterCellAddress = XLSX.utils.encode_cell(merge.s);
                const masterCell = worksheet[masterCellAddress];

                if (masterCell && masterCell.v !== undefined) {
                    return masterCell.v;
                }
            }
        }

        return null;
    }

    /**
     * 按行列索引读取单元格值
     * @param {string} sheetName - 工作表名称
     * @param {number} row - 行号（从1开始）
     * @param {number} col - 列号（从1开始，A=1, B=2, ...）
     * @returns {any} 单元格值
     */
    getCellValueByRowCol(sheetName, row, col) {
        const cellAddress = XLSX.utils.encode_cell({ r: row - 1, c: col - 1 });
        return this.getCellValue(sheetName, cellAddress);
    }

    /**
     * 从score_card文件中提取指定数据
     * @param {string} filePath - score_card文件路径
     * @param {string} peName - PE名称（用于构造Sheet名）
     * @returns {Promise<Object>} 提取的数据
     */
    async extractScoreCardData(filePath, peName) {
        try {
            // 步骤1: 读取Excel文件
            console.log(`  → 正在读取Excel文件: ${path.basename(filePath)}`);
            try {
                await this.readExcelFile(filePath);
                console.log(`  ✓ Excel文件读取成功`);
            } catch (readError) {
                throw new Error(`Excel文件读取失败\n详情: ${readError.message}\n可能原因:\n1. 文件损坏或格式不正确\n2. 文件正被其他程序占用\n3. 文件不是有效的Excel格式`);
            }

            // 步骤2: 获取所有工作表名称
            const availableSheets = this.getSheetNames();
            console.log(`  → 文件中的工作表: [${availableSheets.join(', ')}]`);

            // 步骤3: 构造并查找目标Sheet
            const targetSheetName = `Summary_${peName}`;
            console.log(`  → 查找目标工作表: ${targetSheetName}`);

            // 查找匹配的Sheet
            let actualSheetName = this.findSheet(targetSheetName);
            if (!actualSheetName) {
                // 如果找不到，尝试其他常见格式
                const alternativeNames = [
                    `Summary ${peName}`,
                    `Summary-${peName}`,
                    `summary_${peName}`,
                    `Summary_${peName.replace(/\s+/g, '')}`,
                    `Summary${peName}`,
                    `SUMMARY_${peName}`
                ];

                console.log(`  → 尝试其他格式: [${alternativeNames.join(', ')}]`);
                for (const altName of alternativeNames) {
                    actualSheetName = this.findSheet(altName);
                    if (actualSheetName) {
                        console.log(`  ✓ 找到匹配的工作表: ${actualSheetName}`);
                        break;
                    }
                }
            } else {
                console.log(`  ✓ 找到精确匹配的工作表: ${actualSheetName}`);
            }

            if (!actualSheetName) {
                throw new Error(`工作表查找失败\n目标工作表: ${targetSheetName}\n文件中的工作表: [${availableSheets.join(', ')}]\n尝试过的格式: [${targetSheetName}, Summary ${peName}, Summary-${peName}, summary_${peName}, Summary_${peName.replace(/\s+/g, '')}, Summary${peName}, SUMMARY_${peName}]\n\n可能原因:\n1. PE名称不正确 (当前: ${peName})\n2. 工作表命名格式与预期不符\n3. 工作表不存在或被删除`);
            }

            // 步骤4: 提取指定位置的数据
            console.log(`  → 开始提取数据单元格...`);
            const data = {
                sheetName: actualSheetName,
                filePath: path.basename(filePath)
            };

            // 提取E列数据 (9行B列)
            console.log(`  → 读取E列数据 (第9行B列)`);
            try {
                data.eColumn = this.getCellValueByRowCol(actualSheetName, 9, 2); // B列=2
                console.log(`  ✓ E列数据: ${data.eColumn}`);
            } catch (error) {
                throw new Error(`E列数据读取失败 (第9行B列)\n详情: ${error.message}\n位置: 工作表"${actualSheetName}"的第9行B列\n可能原因:\n1. 单元格为空或不存在\n2. 工作表结构与预期不符\n3. 合并单元格处理异常`);
            }

            // 提取I列分子数据 (6行I列)
            console.log(`  → 读取I列分子数据 (第6行I列)`);
            try {
                data.iColumnNumerator = this.getCellValueByRowCol(actualSheetName, 6, 9); // I列=9
                console.log(`  ✓ I列分子: ${data.iColumnNumerator}`);
            } catch (error) {
                throw new Error(`I列分子数据读取失败 (第6行I列)\n详情: ${error.message}\n位置: 工作表"${actualSheetName}"的第6行I列\n可能原因:\n1. 单元格为空或不存在\n2. 合并单元格范围异常\n3. 数据格式不正确`);
            }

            // 提取I列分母数据 (5行I列)
            console.log(`  → 读取I列分母数据 (第5行I列)`);
            try {
                data.iColumnDenominator = this.getCellValueByRowCol(actualSheetName, 5, 9); // I列=9
                console.log(`  ✓ I列分母: ${data.iColumnDenominator}`);
            } catch (error) {
                throw new Error(`I列分母数据读取失败 (第5行I列)\n详情: ${error.message}\n位置: 工作表"${actualSheetName}"的第5行I列\n可能原因:\n1. 单元格为空或不存在\n2. 合并单元格范围异常\n3. 数据格式不正确`);
            }

            // 提取O列数据 (19行B列)
            console.log(`  → 读取O列数据 (第19行B列)`);
            try {
                data.oColumn = this.getCellValueByRowCol(actualSheetName, 19, 2); // B列=2
                console.log(`  ✓ O列数据: ${data.oColumn}`);
            } catch (error) {
                throw new Error(`O列数据读取失败 (第19行B列)\n详情: ${error.message}\n位置: 工作表"${actualSheetName}"的第19行B列\n可能原因:\n1. 单元格为空或不存在\n2. 合并单元格处理异常\n3. 文本格式问题`);
            }

            // 步骤5: 计算I列的百分比值（浮点型，2位小数）
            console.log(`  → 计算I列百分比...`);
            if (data.iColumnNumerator !== null && data.iColumnDenominator !== null &&
                data.iColumnDenominator !== 0) {
                data.iColumnCalculated = parseFloat(
                    (data.iColumnNumerator / data.iColumnDenominator).toFixed(2)
                );
                console.log(`  ✓ I列计算结果: ${data.iColumnCalculated} (${data.iColumnNumerator}/${data.iColumnDenominator})`);
            } else {
                const reason = data.iColumnNumerator === null ? '分子为空' :
                              data.iColumnDenominator === null ? '分母为空' :
                              data.iColumnDenominator === 0 ? '分母为零' : '未知原因';

                console.log(`  ⚠ I列计算失败: ${reason}`);
                data.iColumnCalculated = null;

                // 如果分母为零，这是一个严重错误
                if (data.iColumnDenominator === 0) {
                    throw new Error(`I列计算失败：分母为零\n分子值: ${data.iColumnNumerator}\n分母值: ${data.iColumnDenominator}\n位置: 工作表"${actualSheetName}"的第5行I列\n\n这通常表示数据源有问题，请检查Excel文件中的数据`);
                }
            }

            return {
                success: true,
                data: data
            };

        } catch (error) {
            return {
                success: false,
                error: error.message,
                filePath: filePath
            };
        }
    }

    /**
     * 读取summery.xlsx文件中指定LOB的Sheet数据
     * @param {string} filePath - summery.xlsx文件路径
     * @param {string} lobName - LOB名称
     * @returns {Promise<Object>} Sheet中的所有数据
     */
    async extractSummeryData(filePath, lobName) {
        try {
            await this.readExcelFile(filePath);

            // 获取所有可用的工作表
            const availableSheets = this.getSheetNames();
            console.log(`summery.xlsx中的工作表: [${availableSheets.join(', ')}]`);

            // 查找LOB对应的Sheet
            let targetSheet = this.findSheet(lobName);
            if (!targetSheet) {
                throw new Error(`summery.xlsx中未找到LOB对应的工作表\n查找目标: ${lobName}\n可用工作表: [${availableSheets.join(', ')}]\n\n可能原因:\n1. LOB名称不正确\n2. summery.xlsx文件结构与预期不符\n3. 工作表名称大小写不匹配`);
            }

            console.log(`✓ 找到summery工作表: ${targetSheet}`);

            const worksheet = this.workbook.Sheets[targetSheet];

            // 将Sheet转换为JSON格式
            const jsonData = XLSX.utils.sheet_to_json(worksheet, {
                header: 1,  // 使用数组格式而不是对象
                defval: ''  // 空单元格的默认值
            });

            // 如果有数据，假设第一行是标题行
            if (jsonData.length < 2) {
                throw new Error(`Sheet ${targetSheet} 中没有足够的数据`);
            }

            const headers = jsonData[0];
            const rows = jsonData.slice(1);

            // 转换为对象数组格式
            const data = rows.map(row => {
                const obj = {};
                headers.forEach((header, index) => {
                    obj[header] = row[index] || '';
                });
                return obj;
            });

            return {
                success: true,
                data: data,
                headers: headers,
                sheetName: targetSheet
            };

        } catch (error) {
            return {
                success: false,
                error: error.message,
                filePath: filePath
            };
        }
    }

    /**
     * 读取language_mapping.xlsx文件
     * @param {string} filePath - language_mapping.xlsx文件路径
     * @returns {Promise<Object>} 语言映射数据
     */
    async extractLanguageMappingData(filePath) {
        try {
            console.log(`正在读取语言映射文件: ${path.basename(filePath)}`);
            await this.readExcelFile(filePath);

            // 获取工作表信息
            const availableSheets = this.getSheetNames();
            console.log(`语言映射文件中的工作表: [${availableSheets.join(', ')}]`);

            if (availableSheets.length === 0) {
                throw new Error(`language_mapping.xlsx文件中没有工作表\n文件可能损坏或为空`);
            }

            // 通常使用第一个Sheet
            const sheetName = availableSheets[0];
            console.log(`使用工作表: ${sheetName}`);
            const worksheet = this.workbook.Sheets[sheetName];

            // 读取A列和B列的数据
            let jsonData;
            try {
                jsonData = XLSX.utils.sheet_to_json(worksheet, {
                    header: ['language_pair', 'language_code'],
                    range: 1  // 跳过标题行
                });
                console.log(`✓ 读取到 ${jsonData.length} 行数据`);
            } catch (error) {
                throw new Error(`language_mapping.xlsx数据读取失败\n详情: ${error.message}\n可能原因:\n1. 文件格式不正确\n2. A列或B列数据缺失\n3. 工作表结构与预期不符`);
            }

            if (jsonData.length === 0) {
                throw new Error(`language_mapping.xlsx文件为空\n工作表"${sheetName}"中没有有效数据\n请确认:\n1. A列包含语言对数据\n2. B列包含语言代码数据\n3. 文件至少有一行数据（除标题行）`);
            }

            // 创建映射Map
            const mapping = new Map();
            let validMappings = 0;
            let emptyRows = 0;

            jsonData.forEach((row, index) => {
                if (row.language_pair && row.language_code) {
                    mapping.set(row.language_pair, row.language_code);
                    validMappings++;
                } else {
                    emptyRows++;
                    console.log(`⚠ 第${index + 2}行数据不完整: language_pair="${row.language_pair || ''}", language_code="${row.language_code || ''}"`);
                }
            });

            console.log(`✓ 有效语言映射: ${validMappings} 个`);
            if (emptyRows > 0) {
                console.log(`⚠ 跳过空行: ${emptyRows} 个`);
            }

            if (validMappings === 0) {
                throw new Error(`language_mapping.xlsx中没有有效的映射数据\n总行数: ${jsonData.length}\n空行数: ${emptyRows}\n\n请确认文件格式:\nA列: language_pair (语言对)\nB列: language_code (语言代码)\n\n两列都必须有值才能创建有效映射`);
            }

            return {
                success: true,
                data: jsonData,
                mapping: mapping,
                sheetName: sheetName
            };

        } catch (error) {
            return {
                success: false,
                error: error.message,
                filePath: filePath
            };
        }
    }

    /**
     * 释放资源
     */
    dispose() {
        this.workbook = null;
    }
}

module.exports = ExcelDataExtractor;