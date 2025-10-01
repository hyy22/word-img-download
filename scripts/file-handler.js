// 文件处理模块
class FileHandler {
    constructor() {
        this.maxFileSize = 50 * 1024 * 1024; // 50MB
        this.allowedTypes = ['application/vnd.openxmlformats-officedocument.wordprocessingml.document'];
        this.allowedExtensions = ['.docx'];
    }

    /**
     * 验证文件格式和大小
     * @param {File} file - 要验证的文件
     * @returns {Object} 验证结果
     */
    validateFile(file) {
        const result = {
            valid: true,
            error: null
        };

        // 检查文件是否存在
        if (!file) {
            result.valid = false;
            result.error = '请选择一个文件';
            return result;
        }

        // 检查文件扩展名
        const fileName = file.name.toLowerCase();
        const hasValidExtension = this.allowedExtensions.some(ext => fileName.endsWith(ext));
        
        if (!hasValidExtension) {
            result.valid = false;
            result.error = '请选择Word文档(.docx格式)';
            return result;
        }

        // 检查MIME类型
        if (!this.allowedTypes.includes(file.type)) {
            result.valid = false;
            result.error = '文件格式不正确，请选择.docx格式的Word文档';
            return result;
        }

        // 检查文件大小
        if (file.size > this.maxFileSize) {
            const maxSizeMB = Math.round(this.maxFileSize / (1024 * 1024));
            result.valid = false;
            result.error = `文件大小超过限制(${maxSizeMB}MB)，当前文件大小: ${this.formatFileSize(file.size)}`;
            return result;
        }

        // 检查文件是否为空
        if (file.size === 0) {
            result.valid = false;
            result.error = '文件为空，请选择有效的Word文档';
            return result;
        }

        return result;
    }

    /**
     * 格式化文件大小显示
     * @param {number} bytes - 字节数
     * @returns {string} 格式化后的文件大小
     */
    formatFileSize(bytes) {
        if (bytes === 0) return '0 Bytes';

        const k = 1024;
        const sizes = ['Bytes', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));

        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }

    /**
     * 读取文件为ArrayBuffer
     * @param {File} file - 要读取的文件
     * @returns {Promise<ArrayBuffer>} 文件内容
     */
    readFileAsArrayBuffer(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            
            reader.onload = (event) => {
                resolve(event.target.result);
            };
            
            reader.onerror = () => {
                reject(new Error('文件读取失败'));
            };
            
            reader.onabort = () => {
                reject(new Error('文件读取被中断'));
            };
            
            reader.readAsArrayBuffer(file);
        });
    }

    /**
     * 检查浏览器API支持
     * @returns {Object} 支持情况
     */
    checkBrowserSupport() {
        const support = {
            fileAPI: !!(window.File && window.FileReader && window.FileList && window.Blob),
            jszip: typeof JSZip !== 'undefined',
            fileSaver: typeof saveAs !== 'undefined',
            arrayBuffer: typeof ArrayBuffer !== 'undefined',
            objectURL: !!(window.URL && window.URL.createObjectURL)
        };

        const allSupported = Object.values(support).every(supported => supported);

        return {
            ...support,
            allSupported,
            missingFeatures: Object.keys(support).filter(key => !support[key])
        };
    }

    /**
     * 获取文件信息
     * @param {File} file - 文件对象
     * @returns {Object} 文件信息
     */
    getFileInfo(file) {
        return {
            name: file.name,
            size: file.size,
            type: file.type,
            lastModified: new Date(file.lastModified),
            formattedSize: this.formatFileSize(file.size)
        };
    }

    /**
     * 创建文件预览URL
     * @param {Blob} blob - 文件blob
     * @returns {string} 预览URL
     */
    createPreviewURL(blob) {
        return URL.createObjectURL(blob);
    }

    /**
     * 释放预览URL
     * @param {string} url - 要释放的URL
     */
    revokePreviewURL(url) {
        if (url && url.startsWith('blob:')) {
            URL.revokeObjectURL(url);
        }
    }

    /**
     * 生成安全的文件名
     * @param {string} originalName - 原始文件名
     * @param {number} index - 文件索引（用于去重）
     * @returns {string} 安全的文件名
     */
    generateSafeFileName(originalName, index = 0) {
        // 移除特殊字符
        let safeName = originalName.replace(/[<>:"/\\|?*]/g, '_');
        
        // 限制文件名长度
        const maxLength = 100;
        if (safeName.length > maxLength) {
            const extension = safeName.substring(safeName.lastIndexOf('.'));
            const nameWithoutExt = safeName.substring(0, safeName.lastIndexOf('.'));
            safeName = nameWithoutExt.substring(0, maxLength - extension.length) + extension;
        }

        // 如果有重复，添加序号
        if (index > 0) {
            const extension = safeName.substring(safeName.lastIndexOf('.'));
            const nameWithoutExt = safeName.substring(0, safeName.lastIndexOf('.'));
            safeName = `${nameWithoutExt}(${index})${extension}`;
        }

        return safeName;
    }

    /**
     * 批量验证文件
     * @param {FileList} files - 文件列表
     * @returns {Object} 验证结果
     */
    validateFiles(files) {
        const results = {
            valid: [],
            invalid: [],
            totalSize: 0
        };

        Array.from(files).forEach((file, index) => {
            const validation = this.validateFile(file);
            if (validation.valid) {
                results.valid.push({
                    file,
                    info: this.getFileInfo(file)
                });
                results.totalSize += file.size;
            } else {
                results.invalid.push({
                    file,
                    error: validation.error,
                    info: this.getFileInfo(file)
                });
            }
        });

        return results;
    }
}

// 导出实例
window.fileHandler = new FileHandler();