/**
 * 数据处理模块
 * 处理数据匹配、计算、分组聚合和排序逻辑
 */

class DataProcessor {
    constructor() {
        this.languageMapping = new Map();
        this.summeryData = {};
    }

    /**
     * 设置语言映射数据
     * @param {Map} mapping - 语言对到语言代码的映射
     */
    setLanguageMapping(mapping) {
        this.languageMapping = mapping;
    }

    /**
     * 设置summery数据
     * @param {Object} data - 按LOB分组的summery数据
     */
    setSummeryData(data) {
        this.summeryData = data;
    }

    /**
     * 将language_pair映射为language_code
     * @param {string} languagePair - 语言对
     * @returns {string} 对应的语言代码
     */
    mapLanguagePairToCode(languagePair) {
        return this.languageMapping.get(languagePair) || languagePair;
    }

    /**
     * 在summery数据中查找匹配的行
     * @param {string} lob - LOB名称
     * @param {string} monthOrQuarter - 月份或季度
     * @param {string} languageCode - 语言代码
     * @returns {Array} 匹配的行数据
     */
    findMatchingRows(lob, monthOrQuarter, languageCode) {
        // 获取指定LOB的数据
        const lobData = this.summeryData[lob];
        if (!lobData || !lobData.data) {
            return [];
        }

        // 根据字段名进行匹配（可能的字段名变体）
        const possibleBatchFields = ['lqs_batch', 'LQS Batch', 'batch', 'month_or_quarter', 'period'];
        const possibleLanguageFields = ['language_pair', 'Language Pair', 'language', 'lang_pair'];

        return lobData.data.filter(row => {
            // 匹配lqs_batch字段
            let batchMatch = false;
            for (const field of possibleBatchFields) {
                if (row[field] && row[field].toString() === monthOrQuarter) {
                    batchMatch = true;
                    break;
                }
            }

            // 匹配language_pair字段
            let languageMatch = false;
            for (const field of possibleLanguageFields) {
                if (row[field]) {
                    const mappedCode = this.mapLanguagePairToCode(row[field]);
                    if (mappedCode === languageCode) {
                        languageMatch = true;
                        break;
                    }
                }
            }

            return batchMatch && languageMatch;
        });
    }

    /**
     * 按translator分组并计算total_ice总和
     * @param {Array} rows - 匹配的行数据
     * @returns {Object} 分组统计结果
     */
    groupByTranslator(rows) {
        const groups = {};
        let globalSum = 0;

        rows.forEach(row => {
            // 处理可能的字段名变体
            const translator = row.translator || row.Translator || '';
            const totalIce = parseFloat(row.total_ice || row['Total-ICE-100%'] || row['total_ice'] || row['Total ICE'] || 0) || 0;

            if (!groups[translator]) {
                groups[translator] = {
                    translator: translator,
                    totalIce: 0,
                    reviewer: row.reviewer || row.Reviewer || '', // 获取reviewer信息
                    rows: []
                };
            }

            groups[translator].totalIce += totalIce;
            groups[translator].rows.push(row);
            globalSum += totalIce;
        });

        return {
            groups: groups,
            globalSum: globalSum
        };
    }

    /**
     * 对translator按total_ice总和从高到低排序
     * @param {Object} groups - 分组数据
     * @returns {Array} 排序后的translator数组
     */
    sortTranslatorsByTotalIce(groups) {
        return Object.values(groups)
            .sort((a, b) => b.totalIce - a.totalIce)
            .slice(0, 3); // 最多3个translator
    }

    /**
     * 获取reviewer信息
     * @param {Object} groups - 分组数据
     * @returns {string} reviewer名称（只会有0或1个）
     */
    getReviewer(groups) {
        const reviewers = new Set();
        Object.values(groups).forEach(group => {
            if (group.reviewer && group.reviewer.trim() !== '') {
                reviewers.add(group.reviewer.trim());
            }
        });

        // 根据需求，只会有0或1个reviewer
        return reviewers.size > 0 ? Array.from(reviewers)[0] : '';
    }

    /**
     * 处理单个score_card文件的完整数据
     * @param {Object} scoreCardData - score_card文件解析数据
     * @param {Object} extractedData - 从Excel中提取的数据
     * @returns {Object} 处理后的完整行数据
     */
    processScoreCardRow(scoreCardData, extractedData) {
        try {
            console.log(`  → 开始数据匹配和计算...`);
            console.log(`  → 匹配条件: LOB="${scoreCardData.lob}", 月份="${scoreCardData.monthOrQuarter}", 语言代码="${scoreCardData.languageCode}"`);

            // 查找匹配的summery数据
            const matchingRows = this.findMatchingRows(
                scoreCardData.lob,
                scoreCardData.monthOrQuarter,
                scoreCardData.languageCode
            );

            if (matchingRows.length === 0) {
                // 提供详细的匹配失败信息
                const availableLOBs = Object.keys(this.summeryData);
                let debugInfo = `summery数据匹配失败\n\n匹配条件:\n- LOB: ${scoreCardData.lob}\n- 月份/季度: ${scoreCardData.monthOrQuarter}\n- 语言代码: ${scoreCardData.languageCode}\n\n`;

                debugInfo += `可用的LOB: [${availableLOBs.join(', ')}]\n\n`;

                // 检查LOB是否存在
                if (!this.summeryData[scoreCardData.lob]) {
                    debugInfo += `❌ LOB "${scoreCardData.lob}" 在summery.xlsx中不存在\n`;
                } else {
                    debugInfo += `✓ LOB "${scoreCardData.lob}" 存在\n`;

                    const lobData = this.summeryData[scoreCardData.lob].data || [];
                    debugInfo += `该LOB中有 ${lobData.length} 行数据\n\n`;

                    if (lobData.length > 0) {
                        // 显示该LOB中的可用字段
                        const sampleRow = lobData[0];
                        const availableFields = Object.keys(sampleRow);
                        debugInfo += `可用字段: [${availableFields.join(', ')}]\n\n`;

                        // 详细数据统计分析
                        debugInfo += `🔍 数据匹配分析 (总共 ${lobData.length} 行数据):\n\n`;

                        // 检查LQS Batch字段的数据情况
                        const possibleBatchFields = ['lqs_batch', 'LQS Batch', 'batch', 'month_or_quarter', 'period'];
                        const matchingBatches = new Set();
                        let batchFieldFound = null;
                        let batchNonEmptyCount = 0;

                        possibleBatchFields.forEach(field => {
                            let fieldCount = 0;
                            lobData.forEach(row => {
                                if (row[field] !== undefined && row[field] !== null && row[field].toString().trim() !== '') {
                                    fieldCount++;
                                    matchingBatches.add(row[field]);
                                    if (!batchFieldFound) batchFieldFound = field;
                                }
                            });
                            if (fieldCount > 0) {
                                debugInfo += `📋 字段"${field}": 找到 ${fieldCount} 行非空数据\n`;
                                batchNonEmptyCount = Math.max(batchNonEmptyCount, fieldCount);
                            }
                        });

                        // 检查Language Pair字段的数据情况
                        const possibleLanguageFields = ['language_pair', 'Language Pair', 'language', 'lang_pair'];
                        const matchingLanguages = new Set();
                        let languageFieldFound = null;
                        let languageNonEmptyCount = 0;

                        possibleLanguageFields.forEach(field => {
                            let fieldCount = 0;
                            lobData.forEach(row => {
                                if (row[field] !== undefined && row[field] !== null && row[field].toString().trim() !== '') {
                                    fieldCount++;
                                    const mappedCode = this.mapLanguagePairToCode(row[field]);
                                    matchingLanguages.add(`${row[field]} → ${mappedCode}`);
                                    if (!languageFieldFound) languageFieldFound = field;
                                }
                            });
                            if (fieldCount > 0) {
                                debugInfo += `🌐 字段"${field}": 找到 ${fieldCount} 行非空数据\n`;
                                languageNonEmptyCount = Math.max(languageNonEmptyCount, fieldCount);
                            }
                        });

                        debugInfo += `\n📊 数据统计:\n`;
                        debugInfo += `- 月份/季度非空行数: ${batchNonEmptyCount}/${lobData.length}\n`;
                        debugInfo += `- 语言代码非空行数: ${languageNonEmptyCount}/${lobData.length}\n`;
                        debugInfo += `- 使用的月份字段: ${batchFieldFound || '未找到'}\n`;
                        debugInfo += `- 使用的语言字段: ${languageFieldFound || '未找到'}\n\n`;

                        // 显示前10行的实际数据内容
                        debugInfo += `📄 前10行数据示例:\n`;
                        for (let i = 0; i < Math.min(10, lobData.length); i++) {
                            const row = lobData[i];
                            const batchVal = row['LQS Batch'] || row['lqs_batch'] || '(空)';
                            const langVal = row['Language Pair'] || row['language_pair'] || '(空)';
                            debugInfo += `第${i + 1}行: LQS Batch="${batchVal}", Language Pair="${langVal}"\n`;
                        }
                        debugInfo += `\n`;

                        // 显示匹配条件和结果
                        debugInfo += `🎯 匹配条件:\n`;
                        debugInfo += `- 需要月份/季度: "${scoreCardData.monthOrQuarter}"\n`;
                        debugInfo += `- 需要语言代码: "${scoreCardData.languageCode}"\n\n`;

                        debugInfo += `📋 实际找到的月份/季度值: [${Array.from(matchingBatches).slice(0, 20).join(', ')}${matchingBatches.size > 20 ? '...(省略)' : ''}]\n`;
                        debugInfo += `🌐 实际找到的语言映射: [${Array.from(matchingLanguages).slice(0, 10).join(', ')}${matchingLanguages.size > 10 ? '...(省略)' : ''}]\n\n`;

                        // 匹配结果分析
                        const hasMatchingBatch = Array.from(matchingBatches).some(batch => batch.toString() === scoreCardData.monthOrQuarter);
                        const hasMatchingLanguage = Array.from(matchingLanguages).some(lang => lang.includes(' → ' + scoreCardData.languageCode));

                        debugInfo += `🔍 匹配结果分析:\n`;
                        debugInfo += `${hasMatchingBatch ? '✅' : '❌'} 月份/季度匹配: ${hasMatchingBatch ? '找到匹配' : '未找到匹配'}\n`;
                        debugInfo += `${hasMatchingLanguage ? '✅' : '❌'} 语言代码匹配: ${hasMatchingLanguage ? '找到匹配' : '未找到匹配'}\n\n`;
                    }
                }

                throw new Error(debugInfo);
            }

            console.log(`  ✓ 找到 ${matchingRows.length} 行匹配数据`);

            // 按translator分组
            const groupResult = this.groupByTranslator(matchingRows);
            const sortedTranslators = this.sortTranslatorsByTotalIce(groupResult.groups);
            const reviewer = this.getReviewer(groupResult.groups);

            console.log(`  ✓ 分组结果: ${Object.keys(groupResult.groups).length} 个translator, 总计 ${groupResult.globalSum} total_ice`);
            console.log(`  ✓ 排序后的translator: [${sortedTranslators.map(t => `${t.translator}(${t.totalIce})`).join(', ')}]`);

            // 构造结果行
            const resultRow = {
                // a. A列从score_card文件名内提取{lob}
                A: scoreCardData.lob,

                // b. B列从score_card文件名内提取{month_or_quarter}
                B: scoreCardData.monthOrQuarter,  // 使用转换后的值（如 "Dec" 而不是 "12"）

                // c. C列是score_card完整文件名
                C: scoreCardData.fileName,

                // d. D列是score_card文件名内提取{language_code}
                D: scoreCardData.languageCode,

                // e. E列从score_card文件内的Summary_{pe_name}中的9行B列获得
                E: extractedData.eColumn,

                // f. I列计算结果（6行I列除以5行I列，浮点型2位小数）
                I: extractedData.iColumnCalculated,

                // g. O列从19行B列获得文本内容
                O: extractedData.oColumn,

                // h. J、K、L列：按total_ice从高到低排序的translator（最多3个）
                J: sortedTranslators[0] ? sortedTranslators[0].translator : '',
                K: sortedTranslators[1] ? sortedTranslators[1].translator : '',
                L: sortedTranslators[2] ? sortedTranslators[2].translator : '',

                // M列：reviewer（只会有0或1个）
                M: reviewer,

                // N列：total_ice全局总和
                N: groupResult.globalSum,

                // 调试信息
                debug: {
                    scoreCardData: scoreCardData,
                    extractedData: extractedData,
                    matchingRowsCount: matchingRows.length,
                    translatorsCount: sortedTranslators.length,
                    hasReviewer: reviewer !== ''
                }
            };

            return {
                success: true,
                data: resultRow
            };

        } catch (error) {
            return {
                success: false,
                error: error.message,
                scoreCardData: scoreCardData
            };
        }
    }

    /**
     * 批量处理多个score_card文件 - 失败即停止
     * @param {Array} scoreCardList - score_card文件数据列表
     * @returns {Array} 处理结果列表
     */
    processBatch(scoreCardList) {
        const results = [];

        for (let index = 0; index < scoreCardList.length; index++) {
            const item = scoreCardList[index];
            console.log(`\n处理第 ${index + 1}/${scoreCardList.length} 个文件: ${item.fileData.fileName}`);

            try {
                const result = this.processScoreCardRow(item.fileData, item.extractedData);

                if (result.success) {
                    results.push({
                        index: index,
                        row: result.data
                    });
                    console.log(`✓ 文件 ${item.fileData.fileName} 处理成功`);
                } else {
                    // 数据处理失败，立即停止
                    const errorMessage = `数据处理失败，已停止所有后续文件处理\n\n失败文件: ${item.fileData.fileName}\n文件位置: 第 ${index + 1} 个，共 ${scoreCardList.length} 个文件\n\n数据处理错误:\n${result.error}\n\n已成功处理的文件数: ${results.length}`;

                    console.error(`✗ 数据处理失败，停止批量处理: ${item.fileData.fileName}`);
                    throw new Error(errorMessage);
                }

            } catch (error) {
                // 任何异常都立即停止处理
                const errorMessage = `数据处理异常，已停止所有后续文件处理\n\n失败文件: ${item.fileData ? item.fileData.fileName : 'unknown'}\n文件位置: 第 ${index + 1} 个，共 ${scoreCardList.length} 个文件\n\n异常详情:\n${error.message}\n\n已成功处理的文件数: ${results.length}`;

                console.error(`✗ 数据处理异常，停止批量处理:`, error);
                throw new Error(errorMessage);
            }
        }

        console.log(`\n✓ 所有 ${scoreCardList.length} 个文件处理完成`);

        return {
            success: results,
            errors: [], // 在失败即停止模式下，没有部分错误
            total: scoreCardList.length,
            successCount: results.length,
            errorCount: 0
        };
    }

    /**
     * 验证数据完整性
     * @param {Object} rowData - 行数据
     * @returns {Object} 验证结果
     */
    validateRowData(rowData) {
        const requiredFields = ['A', 'B', 'C', 'D'];
        const missingFields = [];

        requiredFields.forEach(field => {
            if (!rowData[field] || rowData[field].toString().trim() === '') {
                missingFields.push(field);
            }
        });

        const isValid = missingFields.length === 0;

        return {
            isValid: isValid,
            missingFields: missingFields,
            warnings: this.generateWarnings(rowData)
        };
    }

    /**
     * 生成数据警告信息
     * @param {Object} rowData - 行数据
     * @returns {Array} 警告列表
     */
    generateWarnings(rowData) {
        const warnings = [];

        // 检查计算字段
        if (rowData.I === null || rowData.I === undefined) {
            warnings.push('I列计算结果为空，可能是源数据问题');
        }

        // 检查translator数量
        const translatorCount = [rowData.J, rowData.K, rowData.L]
            .filter(t => t && t.trim() !== '').length;
        if (translatorCount === 0) {
            warnings.push('未找到任何translator数据');
        }

        // 检查total_ice总和
        if (!rowData.N || rowData.N <= 0) {
            warnings.push('total_ice总和为0或空');
        }

        return warnings;
    }

    /**
     * 生成处理报告
     * @param {Object} batchResult - 批处理结果
     * @returns {Object} 处理报告
     */
    generateProcessingReport(batchResult) {
        const report = {
            summary: {
                totalFiles: batchResult.total,
                successCount: batchResult.successCount,
                errorCount: batchResult.errorCount,
                successRate: ((batchResult.successCount / batchResult.total) * 100).toFixed(2) + '%'
            },
            errors: batchResult.errors,
            warnings: []
        };

        // 收集数据质量警告
        batchResult.success.forEach(item => {
            const validation = this.validateRowData(item.row);
            if (validation.warnings.length > 0) {
                report.warnings.push({
                    fileName: item.row.C,
                    warnings: validation.warnings
                });
            }
        });

        return report;
    }
}

module.exports = DataProcessor;