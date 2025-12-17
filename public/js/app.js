/**
 * Excel数据处理工具 - 前端交互逻辑
 */

class ExcelProcessor {
    constructor() {
        this.isProcessing = false;
        this.statusCheckInterval = null;
        this.init();
    }

    init() {
        this.bindEvents();
        this.updateFileStatus();
        this.restoreTargetSheetName();
        this.loadFileList(); // 初始化文件列表
    }

    bindEvents() {
        // 文件选择事件
        document.getElementById('summeryFile').addEventListener('change', () => {
            this.updateFileStatus();
        });

        // language mapping文件已内置，无需监听

        document.getElementById('scoreCardFiles').addEventListener('change', () => {
            this.updateFileStatus();
        });

        document.getElementById('trackerFile').addEventListener('change', () => {
            this.updateFileStatus();
        });

        // 目标sheet名称输入事件
        document.getElementById('targetSheetName').addEventListener('input', (e) => {
            this.updateProcessButton();
            this.saveTargetSheetName(e.target.value);
        });

        // 表单提交事件
        document.getElementById('uploadForm').addEventListener('submit', (e) => {
            this.handleSubmit(e);
        });

        // 重置按钮事件
        document.getElementById('resetButton').addEventListener('click', () => {
            this.resetForm();
        });

        // 重试按钮事件
        document.getElementById('retryButton').addEventListener('click', () => {
            this.resetForm();
        });

        // 下载按钮事件
        document.getElementById('downloadButton').addEventListener('click', () => {
            this.downloadResult();
        });

        // 语言映射浮窗事件
        document.getElementById('languageInfoButton').addEventListener('click', () => {
            this.showLanguageModal();
        });

        document.getElementById('languageModalClose').addEventListener('click', () => {
            this.hideLanguageModal();
        });

        document.getElementById('languageModalOverlay').addEventListener('click', (e) => {
            if (e.target === document.getElementById('languageModalOverlay')) {
                this.hideLanguageModal();
            }
        });

        // 文件管理事件
        document.getElementById('refreshFilesBtn').addEventListener('click', () => {
            this.loadFileList();
        });

        document.getElementById('clearFilesBtn').addEventListener('click', () => {
            this.clearAllFiles();
        });
    }

    updateFileStatus() {
        // 更新summery文件状态
        const summeryFile = document.getElementById('summeryFile');
        const summeryStatus = document.getElementById('summeryStatus');
        if (summeryFile.files.length > 0) {
            summeryStatus.textContent = `已选择: ${summeryFile.files[0].name}`;
            summeryStatus.className = 'file-status selected';
        } else {
            summeryStatus.textContent = '未选择文件';
            summeryStatus.className = 'file-status';
        }

        // language mapping文件已内置，无需状态更新

        // 更新score card文件状态
        const scoreCardFiles = document.getElementById('scoreCardFiles');
        const scoreCardStatus = document.getElementById('scoreCardStatus');
        if (scoreCardFiles.files.length > 0) {
            scoreCardStatus.textContent = `已选择: ${scoreCardFiles.files.length} 个文件`;
            scoreCardStatus.className = 'file-status selected';
        } else {
            scoreCardStatus.textContent = '未选择文件';
            scoreCardStatus.className = 'file-status';
        }

        // 更新tracker文件状态
        const trackerFile = document.getElementById('trackerFile');
        const trackerStatus = document.getElementById('trackerStatus');
        if (trackerFile.files.length > 0) {
            trackerStatus.textContent = `已选择: ${trackerFile.files[0].name}`;
            trackerStatus.className = 'file-status selected';
        } else {
            trackerStatus.textContent = '未选择文件';
            trackerStatus.className = 'file-status';
        }

        // 更新开始处理按钮状态
        this.updateProcessButton();
    }

    updateProcessButton() {
        const summeryFile = document.getElementById('summeryFile');
        const scoreCardFiles = document.getElementById('scoreCardFiles');
        const trackerFile = document.getElementById('trackerFile');
        const targetSheetName = document.getElementById('targetSheetName');
        const processButton = document.getElementById('processButton');

        const allFilesSelected = summeryFile.files.length > 0 &&
                               scoreCardFiles.files.length > 0 &&
                               trackerFile.files.length > 0 &&
                               targetSheetName.value.trim() !== '';

        processButton.disabled = !allFilesSelected || this.isProcessing;
    }

    async handleSubmit(e) {
        e.preventDefault();

        if (this.isProcessing) {
            return;
        }

        try {
            // 验证文件
            if (!this.validateFiles()) {
                return;
            }

            // 开始处理
            this.startProcessing();

            // 上传文件
            const formData = new FormData();
            formData.append('summeryFile', document.getElementById('summeryFile').files[0]);
            formData.append('trackerFile', document.getElementById('trackerFile').files[0]);
            formData.append('targetSheetName', document.getElementById('targetSheetName').value.trim());

            const scoreCardFiles = document.getElementById('scoreCardFiles').files;
            for (let i = 0; i < scoreCardFiles.length; i++) {
                formData.append('scoreCardFiles', scoreCardFiles[i]);
            }

            const response = await fetch('/upload', {
                method: 'POST',
                body: formData
            });

            const result = await response.json();

            if (!response.ok) {
                throw new Error(result.error || '上传失败');
            }

            if (result.success) {
                // 刷新文件列表以显示上传的文件
                this.loadFileList();
                // 开始监控处理进度
                this.startStatusCheck();
            } else {
                throw new Error(result.error || '处理启动失败');
            }

        } catch (error) {
            console.error('处理错误:', error);
            this.showError(error.message);
            this.stopProcessing();
        }
    }

    validateFiles() {
        const summeryFile = document.getElementById('summeryFile').files[0];
        const scoreCardFiles = document.getElementById('scoreCardFiles').files;
        const trackerFile = document.getElementById('trackerFile').files[0];
        const targetSheetName = document.getElementById('targetSheetName').value.trim();

        if (!summeryFile) {
            this.showError('请选择summery.xlsx文件');
            return false;
        }

        if (scoreCardFiles.length === 0) {
            this.showError('请选择至少一个score_card文件');
            return false;
        }

        if (!trackerFile) {
            this.showError('请选择tracker.xlsx文件');
            return false;
        }

        if (!targetSheetName) {
            this.showError('请输入目标工作表名称');
            return false;
        }

        // 验证文件类型
        const validTypes = ['.xlsx', '.xls'];
        const files = [summeryFile, trackerFile, ...scoreCardFiles];

        for (const file of files) {
            const ext = file.name.toLowerCase().slice(file.name.lastIndexOf('.'));
            if (!validTypes.includes(ext)) {
                this.showError(`文件 ${file.name} 不是有效的Excel文件`);
                return false;
            }
        }

        // 验证文件大小（50MB限制）
        const maxSize = 50 * 1024 * 1024;
        for (const file of files) {
            if (file.size > maxSize) {
                this.showError(`文件 ${file.name} 超过大小限制（50MB）`);
                return false;
            }
        }

        return true;
    }

    startProcessing() {
        this.isProcessing = true;

        // 更新UI状态
        document.getElementById('processButton').disabled = true;
        document.getElementById('buttonText').textContent = '处理中...';
        document.getElementById('loadingSpinner').style.display = 'inline-block';
        document.getElementById('resetButton').style.display = 'inline-block';

        // 显示进度区域
        document.getElementById('progressSection').style.display = 'block';
        document.getElementById('resultsSection').style.display = 'none';
        document.getElementById('errorSection').style.display = 'none';

        // 滚动到进度区域
        document.getElementById('progressSection').scrollIntoView({
            behavior: 'smooth',
            block: 'start'
        });
    }

    stopProcessing() {
        this.isProcessing = false;

        // 停止状态检查
        if (this.statusCheckInterval) {
            clearInterval(this.statusCheckInterval);
            this.statusCheckInterval = null;
        }

        // 更新UI状态
        document.getElementById('processButton').disabled = false;
        document.getElementById('buttonText').textContent = '开始处理';
        document.getElementById('loadingSpinner').style.display = 'none';
        this.updateProcessButton();
    }

    startStatusCheck() {
        // 立即检查一次状态
        this.checkStatus();

        // 每2秒检查一次状态
        this.statusCheckInterval = setInterval(() => {
            this.checkStatus();
        }, 2000);
    }

    async checkStatus() {
        try {
            const response = await fetch('/status');
            const status = await response.json();

            this.updateProgress(status);

            if (!status.isProcessing) {
                // 处理完成或出错
                this.stopProcessing();

                if (status.error) {
                    this.showError(status.error);
                } else if (status.results) {
                    this.showResults(status.results);
                }
            }

        } catch (error) {
            console.error('状态查询错误:', error);
        }
    }

    updateProgress(status) {
        const progressFill = document.getElementById('progressFill');
        const progressText = document.getElementById('progressText');
        const currentStep = document.getElementById('currentStep');

        progressFill.style.width = `${status.progress}%`;
        progressText.textContent = `${status.progress}%`;
        currentStep.textContent = status.currentStep || '处理中...';
    }

    showResults(results) {
        // 隐藏进度区域，显示结果区域
        document.getElementById('progressSection').style.display = 'none';
        document.getElementById('resultsSection').style.display = 'block';
        document.getElementById('errorSection').style.display = 'none';

        // 设置结果区域为成功样式
        const resultsSection = document.getElementById('resultsSection');
        resultsSection.className = 'results-section success-section';

        // 生成结果摘要
        const summaryHTML = this.generateResultSummary(results);
        document.getElementById('resultSummary').innerHTML = summaryHTML;

        // 设置下载按钮
        if (results.outputFileName) {
            document.getElementById('downloadSection').style.display = 'block';
            document.getElementById('downloadButton').dataset.filename = results.outputFileName;
        }

        // 滚动到结果区域
        resultsSection.scrollIntoView({
            behavior: 'smooth',
            block: 'start'
        });

        // 刷新文件列表以显示新生成的文件
        this.loadFileList();
    }

    generateResultSummary(results) {
        let html = '<div class="result-item">';
        html += '<span class="result-label">处理状态:</span>';
        html += '<span class="result-value success">处理完成</span>';
        html += '</div>';

        html += '<div class="result-item">';
        html += '<span class="result-label">总文件数:</span>';
        html += `<span class="result-value">${results.totalCount}</span>`;
        html += '</div>';

        html += '<div class="result-item">';
        html += '<span class="result-label">成功处理:</span>';
        html += `<span class="result-value success">${results.processedCount}</span>`;
        html += '</div>';

        // 显示目标工作表信息
        if (results.targetSheetName) {
            html += '<div class="result-item">';
            html += '<span class="result-label">目标工作表:</span>';
            html += `<span class="result-value">${results.targetSheetName}</span>`;
            html += '</div>';
        }

        // 显示数据追加信息
        if (results.addedRows !== undefined) {
            html += '<div class="result-item">';
            html += '<span class="result-label">新增行数:</span>';
            html += `<span class="result-value success">${results.addedRows}</span>`;
            html += '</div>';

            html += '<div class="result-item">';
            html += '<span class="result-label">原有行数:</span>';
            html += `<span class="result-value">${results.existingRows}</span>`;
            html += '</div>';

            html += '<div class="result-item">';
            html += '<span class="result-label">总行数:</span>';
            html += `<span class="result-value success">${results.totalRows}</span>`;
            html += '</div>';
        }

        const errorCount = results.totalCount - results.processedCount;
        if (errorCount > 0) {
            html += '<div class="result-item">';
            html += '<span class="result-label">处理失败:</span>';
            html += `<span class="result-value error">${errorCount}</span>`;
            html += '</div>';
        }

        // 显示处理报告
        if (results.report) {
            html += '<div class="result-item">';
            html += '<span class="result-label">成功率:</span>';
            html += `<span class="result-value">${results.report.summary.successRate}</span>`;
            html += '</div>';

            // 显示警告信息
            if (results.report.warnings && results.report.warnings.length > 0) {
                html += '<div style="margin-top: 20px;">';
                html += '<h3 style="color: #f57c00; margin-bottom: 10px;">数据质量警告</h3>';

                results.report.warnings.forEach(warning => {
                    html += '<div class="warning-item">';
                    html += `<h4>${warning.fileName}</h4>`;
                    html += '<ul>';
                    warning.warnings.forEach(w => {
                        html += `<li>${w}</li>`;
                    });
                    html += '</ul></div>';
                });
                html += '</div>';
            }

            // 显示错误详情
            if (results.report.errors && results.report.errors.length > 0) {
                html += '<div style="margin-top: 20px;">';
                html += '<h3 style="color: #d32f2f; margin-bottom: 10px;">错误详情</h3>';

                results.report.errors.forEach(error => {
                    html += '<div class="warning-item" style="background-color: #ffebee; border-color: #f44336;">';
                    html += `<h4 style="color: #d32f2f;">${error.fileName}</h4>`;
                    html += `<p style="color: #d32f2f;">${error.error}</p>`;
                    html += '</div>';
                });
                html += '</div>';
            }
        }

        return html;
    }

    showError(message) {
        // 隐藏其他区域，显示错误区域
        document.getElementById('progressSection').style.display = 'none';
        document.getElementById('resultsSection').style.display = 'none';
        document.getElementById('errorSection').style.display = 'block';

        // 处理多行错误信息
        const formattedMessage = this.formatErrorMessage(message);

        // 设置错误内容
        const errorContent = document.getElementById('errorContent');
        errorContent.innerHTML = `
            <h3>🚫 处理失败</h3>
            <div class="error-details">
                ${formattedMessage}
            </div>
        `;

        // 滚动到错误区域
        document.getElementById('errorSection').scrollIntoView({
            behavior: 'smooth',
            block: 'start'
        });
    }

    formatErrorMessage(message) {
        // 将错误信息按行分割并格式化
        const lines = message.split('\n');
        let formattedHtml = '';

        lines.forEach(line => {
            const trimmedLine = line.trim();

            if (trimmedLine === '') {
                formattedHtml += '<br>';
                return;
            }

            // 检测特殊格式
            if (trimmedLine.startsWith('详情:') || trimmedLine.startsWith('错误详情:')) {
                formattedHtml += `<div class="error-section-title">📋 ${this.escapeHtml(trimmedLine)}</div>`;
            } else if (trimmedLine.startsWith('可能原因:') || trimmedLine.startsWith('建议:')) {
                formattedHtml += `<div class="error-section-title">💡 ${this.escapeHtml(trimmedLine)}</div>`;
            } else if (trimmedLine.startsWith('匹配条件:')) {
                formattedHtml += `<div class="error-section-title">🔍 ${this.escapeHtml(trimmedLine)}</div>`;
            } else if (trimmedLine.match(/^\d+\./)) {
                // 编号列表
                formattedHtml += `<div class="error-list-item">${this.escapeHtml(trimmedLine)}</div>`;
            } else if (trimmedLine.startsWith('- ')) {
                // 项目符号列表
                formattedHtml += `<div class="error-bullet-item">${this.escapeHtml(trimmedLine)}</div>`;
            } else if (trimmedLine.includes(':') && trimmedLine.split(':').length === 2) {
                // 键值对格式（如 "LOB: RCM"）
                const [key, value] = trimmedLine.split(':');
                if (key.trim() && value.trim()) {
                    formattedHtml += `<div class="error-key-value"><span class="key">${this.escapeHtml(key.trim())}:</span> <span class="value">${this.escapeHtml(value.trim())}</span></div>`;
                } else {
                    formattedHtml += `<div class="error-text">${this.escapeHtml(trimmedLine)}</div>`;
                }
            } else if (trimmedLine.startsWith('✓') || trimmedLine.startsWith('❌')) {
                // 状态信息
                formattedHtml += `<div class="error-status">${this.escapeHtml(trimmedLine)}</div>`;
            } else if (trimmedLine.startsWith('[') && trimmedLine.endsWith(']')) {
                // 数组格式
                formattedHtml += `<div class="error-array">${this.escapeHtml(trimmedLine)}</div>`;
            } else {
                // 普通文本
                formattedHtml += `<div class="error-text">${this.escapeHtml(trimmedLine)}</div>`;
            }
        });

        return formattedHtml;
    }

    escapeHtml(text) {
        const div = document.createElement('div');
        div.textContent = text;
        return div.innerHTML;
    }

    async downloadResult() {
        const filename = document.getElementById('downloadButton').dataset.filename;

        if (!filename) {
            this.showError('没有可下载的文件');
            return;
        }

        try {
            // 创建下载链接
            const downloadUrl = `/download/${filename}`;

            // 创建临时链接并点击下载
            const link = document.createElement('a');
            link.href = downloadUrl;
            link.download = 'tracker_updated.xlsx';
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);

        } catch (error) {
            console.error('下载错误:', error);
            this.showError('文件下载失败');
        }
    }

    async resetForm() {
        try {
            // 重置服务器状态
            const response = await fetch('/reset', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                }
            });

            if (response.ok) {
                // 重置UI状态
                this.stopProcessing();

                // 清空文件选择
                document.getElementById('summeryFile').value = '';
                document.getElementById('scoreCardFiles').value = '';
                document.getElementById('trackerFile').value = '';
                document.getElementById('targetSheetName').value = '';

                // 清空localStorage中保存的工作表名称
                localStorage.removeItem('targetSheetName');

                // 更新文件状态显示
                this.updateFileStatus();

                // 隐藏所有结果区域
                document.getElementById('progressSection').style.display = 'none';
                document.getElementById('resultsSection').style.display = 'none';
                document.getElementById('errorSection').style.display = 'none';
                document.getElementById('resetButton').style.display = 'none';

                // 滚动回顶部
                document.getElementById('uploadForm').scrollIntoView({
                    behavior: 'smooth',
                    block: 'start'
                });
            }

        } catch (error) {
            console.error('重置错误:', error);
        }
    }

    showLanguageModal() {
        const modal = document.getElementById('languageModalOverlay');
        const mappingsContainer = document.getElementById('languageMappings');

        // 从server.js获取语言映射数据
        const languageMappings = {
            "EN>SV": "sv-SE",
            "EN>TH": "th-TH",
            "EN>VI": "vi-VN",
            "EN>TE": "te-IN",
            "EN>TR": "tr-TR",
            "EN>ZH TW": "zh-TW",
            "EN>AR": "ar-AE",
            "EN>DA": "da-DK",
            "EN>DE": "de-DE",
            "EN>ES MX": "es-MX",
            "EN>FR": "fr-FR",
            "EN>FR CA": "fr-CA",
            "EN>HE": "he-IL",
            "EN>HI": "hi-IN",
            "EN>IT": "it-IT",
            "EN>JP": "ja-JP",
            "EN>KO": "ko-KR",
            "EN>NL": "nl-NL",
            "EN>NL BE": "nl-BE",
            "EN>PL": "pl-PL",
            "EN>PT BR": "pt-BR",
            "EN>TA": "ta-IN",
            "EN>PT PT": "pt-PT",
            "EN>BN": "bn-IN",
            "EN>CN": "zh-CN",
            "EN>FR BE": "fr-BE",
            "EN>KN": "kn-IN",
            "EN>MR": "mr-IN",
            "EN>GU": "gu-IN",
            "EN>ML": "ml-IN",
            "EN>ES": "es-ES",
            "EN>EN AU": "en-AU",
            "EN>EN IN": "en-IN",
            "EN>EN UK": "en-GB",
            "EN>EN ZA": "en-ZA",
            "EN>EN CA": "en-CA",
            "EN>EN IE": "en-IE",
            "EN>EN SG": "en-SG"
        };

        // 清空并生成语言映射列表
        mappingsContainer.innerHTML = '';

        Object.entries(languageMappings).forEach(([pair, code]) => {
            const item = document.createElement('div');
            item.className = 'language-mapping-item';
            item.innerHTML = `
                <span class="language-pair">${pair}</span>
                <span class="arrow">→</span>
                <span class="language-code">${code}</span>
            `;
            mappingsContainer.appendChild(item);
        });

        // 显示浮窗
        modal.style.display = 'flex';
        setTimeout(() => {
            modal.classList.add('show');
        }, 10);

        // ESC键关闭
        document.addEventListener('keydown', this.handleEscapeKey);
    }

    hideLanguageModal() {
        const modal = document.getElementById('languageModalOverlay');
        modal.classList.remove('show');

        setTimeout(() => {
            modal.style.display = 'none';
        }, 300);

        // 移除ESC键监听
        document.removeEventListener('keydown', this.handleEscapeKey);
    }

    handleEscapeKey = (e) => {
        if (e.key === 'Escape') {
            this.hideLanguageModal();
        }
    }

    restoreTargetSheetName() {
        try {
            const savedSheetName = localStorage.getItem('targetSheetName');
            if (savedSheetName) {
                document.getElementById('targetSheetName').value = savedSheetName;
                // 触发输入事件以更新按钮状态
                this.updateProcessButton();
            }
        } catch (error) {
            console.warn('无法从localStorage读取目标工作表名称:', error);
        }
    }

    saveTargetSheetName(sheetName) {
        try {
            if (sheetName && sheetName.trim() !== '') {
                localStorage.setItem('targetSheetName', sheetName.trim());
            } else {
                localStorage.removeItem('targetSheetName');
            }
        } catch (error) {
            console.warn('无法保存目标工作表名称到localStorage:', error);
        }
    }

    // 文件管理相关方法
    async loadFileList() {
        const fileListLoading = document.getElementById('fileListLoading');
        const fileList = document.getElementById('fileList');
        const fileListEmpty = document.getElementById('fileListEmpty');
        const fileCountText = document.getElementById('fileCountText');
        const clearBtn = document.getElementById('clearFilesBtn');

        // 显示加载状态
        fileListLoading.style.display = 'flex';
        fileList.style.display = 'none';
        fileListEmpty.style.display = 'none';

        try {
            const response = await fetch('/files');
            const data = await response.json();

            if (data.success) {
                const files = data.files;

                // 更新文件数量信息
                fileCountText.textContent = `共 ${files.length} 个文件`;

                // 更新清空按钮状态
                clearBtn.disabled = files.length === 0 || this.isProcessing;

                if (files.length === 0) {
                    // 显示空状态
                    fileListLoading.style.display = 'none';
                    fileListEmpty.style.display = 'block';
                } else {
                    // 显示文件列表
                    this.renderFileList(files);
                    fileListLoading.style.display = 'none';
                    fileList.style.display = 'block';
                }
            } else {
                throw new Error(data.error || '获取文件列表失败');
            }
        } catch (error) {
            console.error('加载文件列表错误:', error);
            fileListLoading.style.display = 'none';
            fileListEmpty.style.display = 'block';
            fileCountText.textContent = '加载失败';

            // 可以在这里显示错误信息
            const emptyContainer = document.getElementById('fileListEmpty');
            emptyContainer.innerHTML = `
                <p>❌ 加载文件列表失败</p>
                <p class="empty-hint">${error.message}</p>
            `;
        }
    }

    renderFileList(files) {
        const fileList = document.getElementById('fileList');

        fileList.innerHTML = files.map(file => {
            const fileSize = this.formatFileSize(file.size);
            const fileDate = this.formatDate(file.modified);

            return `
                <div class="file-item">
                    <div class="file-info">
                        <div class="file-name">${this.escapeHtml(file.name)}</div>
                        <div class="file-details">
                            <span class="file-size">${fileSize}</span>
                            <span class="file-date">修改于 ${fileDate}</span>
                        </div>
                    </div>
                </div>
            `;
        }).join('');
    }

    async clearAllFiles() {
        // 检查是否正在处理中
        if (this.isProcessing) {
            alert('正在处理文件中，无法清空目录');
            return;
        }

        // 确认操作
        if (!confirm('确定要清空所有文件吗？此操作不可撤销。')) {
            return;
        }

        const clearBtn = document.getElementById('clearFilesBtn');
        const originalText = clearBtn.innerHTML;

        try {
            // 显示加载状态
            clearBtn.disabled = true;
            clearBtn.innerHTML = '🔄 清空中...';

            const response = await fetch('/files/clear', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                }
            });

            const data = await response.json();

            if (data.success) {
                alert(data.message);
                // 重新加载文件列表
                await this.loadFileList();
            } else {
                throw new Error(data.error || '清空目录失败');
            }
        } catch (error) {
            console.error('清空目录错误:', error);
            alert('清空目录失败: ' + error.message);
        } finally {
            // 恢复按钮状态
            clearBtn.disabled = false;
            clearBtn.innerHTML = originalText;
        }
    }

    // 工具方法
    formatFileSize(bytes) {
        if (bytes === 0) return '0 B';

        const k = 1024;
        const sizes = ['B', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));

        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }

    formatDate(dateString) {
        const date = new Date(dateString);
        const now = new Date();
        const diff = now - date;
        const days = Math.floor(diff / (1000 * 60 * 60 * 24));

        if (days === 0) {
            return date.toLocaleTimeString('zh-CN', {
                hour: '2-digit',
                minute: '2-digit'
            });
        } else if (days === 1) {
            return '昨天';
        } else if (days < 7) {
            return `${days}天前`;
        } else {
            return date.toLocaleDateString('zh-CN');
        }
    }

    escapeHtml(text) {
        const div = document.createElement('div');
        div.textContent = text;
        return div.innerHTML;
    }
}

// 页面加载完成后初始化
document.addEventListener('DOMContentLoaded', () => {
    new ExcelProcessor();
});

// 全局错误处理
window.addEventListener('error', (e) => {
    console.error('全局错误:', e.error);
});

window.addEventListener('unhandledrejection', (e) => {
    console.error('未处理的Promise拒绝:', e.reason);
});