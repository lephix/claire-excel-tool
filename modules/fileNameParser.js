/**
 * 文件名解析模块
 * 解析score_card文件名格式：Amazon_LELI_{year}_{month_or_quarter}_{lob}_{pe_name}_A-LQA_{language_code}.xlsx
 */

class FileNameParser {
    constructor() {
        // 月份数字到英文简写的映射
        this.monthMap = {
            '01': 'Jan', '02': 'Feb', '03': 'Mar', '04': 'Apr',
            '05': 'May', '06': 'Jun', '07': 'Jul', '08': 'Aug',
            '09': 'Sep', '10': 'Oct', '11': 'Nov', '12': 'Dec',
            '1': 'Jan', '2': 'Feb', '3': 'Mar', '4': 'Apr',
            '5': 'May', '6': 'Jun', '7': 'Jul', '8': 'Aug',
            '9': 'Sep'
        };
    }

    /**
     * 解析score_card文件名
     * @param {string} fileName - 文件名（不包含路径）
     * @returns {Object} 解析结果
     */
    parseScoreCardFileName(fileName) {
        try {
            // 移除文件扩展名
            const nameWithoutExt = fileName.replace('.xlsx', '');

            // 按下划线分割文件名
            const parts = nameWithoutExt.split('_');

            // 验证基本格式：Amazon_LELI_{year}_{month_or_quarter}_{lob}_{pe_name}_A-LQA_{language_code}
            if (parts.length < 7 || parts[0] !== 'Amazon' || parts[1] !== 'LELI') {
                throw new Error(`文件名格式不正确: ${fileName}`);
            }

            // 提取各个部分
            const year = parts[2];
            const monthOrQuarter = parts[3];
            const lob = parts[4];

            // 处理pe_name，可能包含多个下划线分割的部分
            let peNameParts = [];
            let aLqaIndex = -1;

            // 找到A-LQA的位置
            for (let i = 5; i < parts.length; i++) {
                if (parts[i] === 'A-LQA') {
                    aLqaIndex = i;
                    break;
                }
            }

            if (aLqaIndex === -1) {
                throw new Error(`文件名中未找到A-LQA标识: ${fileName}`);
            }

            // pe_name是从第5个部分到A-LQA之前的所有部分
            peNameParts = parts.slice(5, aLqaIndex);
            const peName = peNameParts.join('_');

            // language_code是A-LQA之后的部分
            const languageCode = parts[aLqaIndex + 1];

            // 验证提取的数据
            if (!year || !monthOrQuarter || !lob || !peName || !languageCode) {
                throw new Error(`文件名解析不完整: ${fileName}`);
            }

            // 处理pe_name：去除空格
            const processedPeName = peName.replace(/\s+/g, '');

            // 处理month_or_quarter：如果是数字月份，转换为英文简写
            const processedMonthOrQuarter = this.processMonthOrQuarter(monthOrQuarter);

            return {
                success: true,
                data: {
                    year: year,
                    monthOrQuarter: processedMonthOrQuarter,
                    originalMonthOrQuarter: monthOrQuarter,
                    lob: lob,
                    peName: processedPeName,
                    originalPeName: peName,
                    languageCode: languageCode,
                    fileName: fileName
                }
            };

        } catch (error) {
            return {
                success: false,
                error: error.message,
                fileName: fileName
            };
        }
    }

    /**
     * 处理月份或季度
     * 如果是数字月份，转换为英文简写，首字母大写
     * @param {string} monthOrQuarter - 月份或季度字符串
     * @returns {string} 处理后的月份或季度
     */
    processMonthOrQuarter(monthOrQuarter) {
        // 检查是否为数字月份
        const monthNum = monthOrQuarter.toString();
        if (this.monthMap[monthNum]) {
            return this.monthMap[monthNum];
        }

        // 如果不是数字月份，直接返回（可能是季度如Q1, Q2等）
        return monthOrQuarter;
    }

    /**
     * 验证文件是否为score_card格式
     * @param {string} fileName - 文件名
     * @returns {boolean} 是否为有效的score_card文件
     */
    isValidScoreCardFile(fileName) {
        // 检查文件扩展名
        if (!fileName.toLowerCase().endsWith('.xlsx')) {
            return false;
        }

        // 检查基本格式
        const nameWithoutExt = fileName.replace('.xlsx', '');
        const parts = nameWithoutExt.split('_');

        // 基本验证：至少要有Amazon_LELI开头
        return parts.length >= 7 && parts[0] === 'Amazon' && parts[1] === 'LELI';
    }

    /**
     * 批量解析多个文件名
     * @param {Array<string>} fileNames - 文件名数组
     * @returns {Object} 解析结果统计
     */
    parseMultipleFiles(fileNames) {
        const results = {
            success: [],
            failed: [],
            total: fileNames.length
        };

        fileNames.forEach(fileName => {
            if (this.isValidScoreCardFile(fileName)) {
                const parseResult = this.parseScoreCardFileName(fileName);
                if (parseResult.success) {
                    results.success.push(parseResult.data);
                } else {
                    results.failed.push({
                        fileName: fileName,
                        error: parseResult.error
                    });
                }
            } else {
                results.failed.push({
                    fileName: fileName,
                    error: '不是有效的score_card文件格式'
                });
            }
        });

        return results;
    }
}

module.exports = FileNameParser;