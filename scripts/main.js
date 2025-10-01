// 主应用逻辑
class WordImageExtractor {
    constructor() {
        this.currentFile = null;
        this.extractedImages = [];
        this.state = 'IDLE'; // IDLE, UPLOADING, PROCESSING, COMPLETED, ERROR
        
        this.initializeElements();
        this.bindEvents();
        this.checkBrowserSupport();
    }

    /**
     * 初始化DOM元素引用
     */
    initializeElements() {
        // 上传相关元素
        this.dropZone = document.getElementById('dropZone');
        this.fileInput = document.getElementById('fileInput');
        this.selectFileBtn = document.getElementById('selectFileBtn');
        
        // 状态显示元素
        this.statusSection = document.getElementById('statusSection');
        this.progressContainer = document.getElementById('progressContainer');
        this.progressBar = document.getElementById('progressBar');
        this.progressText = document.getElementById('progressText');
        this.progressPercent = document.getElementById('progressPercent');
        this.statusMessage = document.getElementById('statusMessage');
        
        // 预览相关元素
        this.previewSection = document.getElementById('previewSection');
        this.imageGrid = document.getElementById('imageGrid');
        this.imageCount = document.getElementById('imageCount');
        
        // 控制按钮
        this.controlSection = document.getElementById('controlSection');
        this.downloadBtn = document.getElementById('downloadBtn');
        this.resetBtn = document.getElementById('resetBtn');
        
        // 错误显示
        this.errorSection = document.getElementById('errorSection');
        this.errorMessage = document.getElementById('errorMessage');
    }

    /**
     * 绑定事件监听器
     */
    bindEvents() {
        // 文件选择按钮
        this.selectFileBtn.addEventListener('click', (e) => {
            e.stopPropagation(); // 阻止事件冒泡
            this.fileInput.click();
        });

        // 文件输入变化
        this.fileInput.addEventListener('change', (e) => {
            if (e.target.files.length > 0) {
                this.handleFileSelect(e.target.files[0]);
            }
        });

        // 拖拽区域点击事件（仅在空白区域点击时触发）
        this.dropZone.addEventListener('click', (e) => {
            // 只有当点击目标是dropZone本身或其直接子元素（非按钮）时才触发
            if (e.target === this.dropZone || 
                (e.target.closest('#dropZone') && !e.target.closest('#selectFileBtn'))) {
                this.fileInput.click();
            }
        });

        this.dropZone.addEventListener('dragover', (e) => {
            e.preventDefault();
            this.dropZone.classList.add('drag-over');
        });

        this.dropZone.addEventListener('dragleave', (e) => {
            e.preventDefault();
            this.dropZone.classList.remove('drag-over');
        });

        this.dropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            this.dropZone.classList.remove('drag-over');
            
            const files = e.dataTransfer.files;
            if (files.length > 0) {
                this.handleFileSelect(files[0]);
            }
        });

        // 控制按钮事件
        this.downloadBtn.addEventListener('click', () => {
            this.downloadImages();
        });

        this.resetBtn.addEventListener('click', () => {
            this.reset();
        });

        // 防止页面默认拖拽行为
        document.addEventListener('dragover', (e) => e.preventDefault());
        document.addEventListener('drop', (e) => e.preventDefault());
    }

    /**
     * 检查浏览器支持
     */
    checkBrowserSupport() {
        const support = fileHandler.checkBrowserSupport();
        
        if (!support.allSupported) {
            this.showError(`浏览器不支持必要功能: ${support.missingFeatures.join(', ')}`);
            this.disableInterface();
        }
    }

    /**
     * 禁用界面
     */
    disableInterface() {
        this.dropZone.style.opacity = '0.5';
        this.dropZone.style.pointerEvents = 'none';
        this.selectFileBtn.disabled = true;
    }

    /**
     * 处理文件选择
     * @param {File} file - 选择的文件
     */
    async handleFileSelect(file) {
        // 验证文件
        const validation = fileHandler.validateFile(file);
        if (!validation.valid) {
            this.showError(validation.error);
            return;
        }

        this.currentFile = file;
        this.setState('UPLOADING');
        
        try {
            // 显示上传状态
            this.showStatus();
            this.updateProgress(0, '正在读取文件...');
            
            // 读取文件
            const fileData = await fileHandler.readFileAsArrayBuffer(file);
            
            this.setState('PROCESSING');
            this.updateProgress(10, '正在解析文档...');
            
            // 验证docx结构
            const isValidDocx = await zipUtils.validateDocxStructure(fileData);
            if (!isValidDocx) {
                throw new Error('文件不是有效的Word文档格式');
            }
            
            // 提取图片
            this.extractedImages = await zipUtils.parseWordDocument(
                fileData, 
                (progress, message) => {
                    this.updateProgress(progress, message);
                }
            );
            
            // 创建预览
            await this.createImagePreviews();
            
            this.setState('COMPLETED');
            this.showPreview();
            
        } catch (error) {
            console.error('处理失败:', error);
            this.setState('ERROR');
            this.showError(error.message);
        }
    }

    /**
     * 创建图片预览
     */
    async createImagePreviews() {
        this.imageGrid.innerHTML = '';
        
        for (let i = 0; i < this.extractedImages.length; i++) {
            const image = this.extractedImages[i];
            
            try {
                // 验证blob有效性
                if (!image.blob || image.blob.size === 0) {
                    console.warn(`跳过无效的图片: ${image.name}`);
                    continue;
                }
                
                // 创建预览URL
                image.url = fileHandler.createPreviewURL(image.blob);
                
                // 验证URL有效性
                if (!image.url || !image.url.startsWith('blob:')) {
                    console.warn(`无法为图片创建预览URL: ${image.name}`);
                    continue;
                }
                
                // 创建图片卡片
                const card = this.createImageCard(image, i);
                this.imageGrid.appendChild(card);
                
                // 添加淡入动画
                setTimeout(() => {
                    card.classList.add('fade-in');
                }, i * 100);
                
            } catch (error) {
                console.error(`处理图片预览失败: ${image.name}`, error);
                continue;
            }
        }
        
        // 更新图片计数
        const validImageCount = this.extractedImages.filter(img => img.url).length;
        this.imageCount.textContent = validImageCount;
        
        if (validImageCount === 0) {
            this.showError('所有图片都无法正常预览，请检查文档格式');
        }
    }

    /**
     * 创建图片卡片
     * @param {Object} image - 图片信息
     * @param {number} index - 索引
     * @returns {HTMLElement} 图片卡片元素
     */
    createImageCard(image, index) {
        const card = document.createElement('div');
        card.className = 'image-card';
        
        card.innerHTML = `
            <img 
                src="${image.url}" 
                alt="${image.name}"
                loading="lazy"
                onerror="this.handleImageError(this, 'data:image/svg+xml;base64,PHN2ZyB3aWR0aD0iMjAwIiBoZWlnaHQ9IjIwMCIgdmlld0JveD0iMCAwIDIwMCAyMDAiIGZpbGw9Im5vbmUiIHhtbG5zPSJodHRwOi8vd3d3LnczLm9yZy8yMDAwL3N2ZyI+CjxyZWN0IHdpZHRoPSIyMDAiIGhlaWdodD0iMjAwIiBmaWxsPSIjRjNGNEY2Ii8+CjxwYXRoIGQ9Ik0xMDAgNzBDOTQuNDc3MiA3MCA5MCA3NC40NzcyIDkwIDgwVjEyMEM5MCAEMjUuNTIyOCA5NC40NzcyIDEzMCAxMDAgMTMwUzExMCAxMjUuNTIyOCAxMTAgMTIwVjgwQzExMCA3NC40NzcyIDEwNS41MjI4IDcwIDEwMCA3MFoiIGZpbGw9IiM5Q0E0QUYiLz4KPC9zdmc+')"
                onload="this.classList.add('loaded')"
            />
            <div class="image-info">
                <div class="image-filename" title="${image.name}">${image.name}</div>
                <div class="image-details">
                    <span>${image.formattedSize}</span>
                    <span>${this.getImageFormat(image.type)}</span>
                </div>
            </div>
        `;
        
        // 添加图片错误处理函数
        const img = card.querySelector('img');
        img.handleImageError = (imgElement, placeholder) => {
            console.warn(`图片加载失败: ${image.name}`);
            imgElement.src = placeholder;
            imgElement.alt = '图片加载失败';
            imgElement.title = `图片加载失败: ${image.name}`;
            imgElement.classList.add('error');
        };
        
        // 添加点击事件（可选：放大查看）
        card.addEventListener('click', () => {
            this.showImageModal(image);
        });
        
        return card;
    }

    /**
     * 获取图片格式显示名称
     * @param {string} mimeType - MIME类型
     * @returns {string} 格式名称
     */
    getImageFormat(mimeType) {
        const formatMap = {
            'image/jpeg': 'JPEG',
            'image/png': 'PNG',
            'image/gif': 'GIF',
            'image/bmp': 'BMP',
            'image/tiff': 'TIFF',
            'image/svg+xml': 'SVG',
            'image/webp': 'WebP'
        };
        
        return formatMap[mimeType] || 'Unknown';
    }

    /**
     * 显示图片模态框（可选功能）
     * @param {Object} image - 图片信息
     */
    showImageModal(image) {
        // 创建模态框
        const modal = document.createElement('div');
        modal.className = 'fixed inset-0 bg-black bg-opacity-75 flex items-center justify-center z-50 p-4';
        modal.innerHTML = `
            <div class="max-w-4xl max-h-full bg-white rounded-lg overflow-hidden">
                <div class="p-4 border-b flex justify-between items-center">
                    <h3 class="text-lg font-semibold">${image.name}</h3>
                    <button id="closeModal" class="text-gray-500 hover:text-gray-700">
                        <svg class="w-6 h-6" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                            <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M6 18L18 6M6 6l12 12"/>
                        </svg>
                    </button>
                </div>
                <div class="p-4">
                    <img src="${image.url}" alt="${image.name}" class="max-w-full max-h-96 mx-auto">
                    <div class="mt-4 text-sm text-gray-600 text-center">
                        <p>大小: ${image.formattedSize} | 格式: ${this.getImageFormat(image.type)}</p>
                    </div>
                </div>
            </div>
        `;
        
        document.body.appendChild(modal);
        
        // 绑定关闭事件
        const closeModal = () => {
            document.body.removeChild(modal);
        };
        
        modal.querySelector('#closeModal').addEventListener('click', closeModal);
        modal.addEventListener('click', (e) => {
            if (e.target === modal) closeModal();
        });
        
        // ESC键关闭
        const handleEsc = (e) => {
            if (e.key === 'Escape') {
                closeModal();
                document.removeEventListener('keydown', handleEsc);
            }
        };
        document.addEventListener('keydown', handleEsc);
    }

    /**
     * 下载所有图片
     */
    async downloadImages() {
        if (this.extractedImages.length === 0) return;
        
        try {
            this.downloadBtn.disabled = true;
            this.downloadBtn.innerHTML = '<div class="loading-spinner inline-block mr-2"></div>正在打包...';
            
            // 生成ZIP文件名
            const originalName = this.currentFile.name.replace(/\.[^/.]+$/, '');
            const zipName = `${originalName}_images.zip`;
            
            // 创建ZIP并下载
            const zipBlob = await zipUtils.createImageZip(
                this.extractedImages,
                zipName,
                (progress, message) => {
                    const percent = Math.round(progress);
                    this.downloadBtn.innerHTML = `<div class="loading-spinner inline-block mr-2"></div>${message} (${percent}%)`;
                }
            );
            
            zipUtils.downloadZip(zipBlob, zipName);
            
            // 恢复按钮状态
            this.downloadBtn.disabled = false;
            this.downloadBtn.innerHTML = `
                <svg class="inline-block w-5 h-5 mr-2" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                    <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/>
                </svg>
                下载所有图片
            `;
            
        } catch (error) {
            console.error('下载失败:', error);
            this.showError('下载失败: ' + error.message);
            
            this.downloadBtn.disabled = false;
            this.downloadBtn.innerHTML = `
                <svg class="inline-block w-5 h-5 mr-2" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                    <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/>
                </svg>
                下载所有图片
            `;
        }
    }

    /**
     * 重置应用状态
     */
    reset() {
        // 清理预览URL
        this.extractedImages.forEach(image => {
            if (image.url) {
                fileHandler.revokePreviewURL(image.url);
            }
        });
        
        // 重置状态
        this.currentFile = null;
        this.extractedImages = [];
        this.setState('IDLE');
        
        // 重置界面
        this.hideAllSections();
        this.fileInput.value = '';
        this.imageGrid.innerHTML = '';
        
        // 重置按钮状态
        this.downloadBtn.disabled = false;
        this.downloadBtn.innerHTML = `
            <svg class="inline-block w-5 h-5 mr-2" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/>
            </svg>
            下载所有图片
        `;
    }

    /**
     * 设置应用状态
     * @param {string} newState - 新状态
     */
    setState(newState) {
        this.state = newState;
    }

    /**
     * 更新进度
     * @param {number} percent - 进度百分比
     * @param {string} message - 进度消息
     */
    updateProgress(percent, message) {
        this.progressBar.style.width = `${percent}%`;
        this.progressPercent.textContent = `${Math.round(percent)}%`;
        this.progressText.textContent = message;
    }

    /**
     * 显示状态区域
     */
    showStatus() {
        this.hideAllSections();
        this.statusSection.classList.remove('hidden');
        this.progressContainer.classList.remove('hidden');
        this.statusMessage.innerHTML = '';
    }

    /**
     * 显示预览区域
     */
    showPreview() {
        this.hideAllSections();
        this.previewSection.classList.remove('hidden');
        this.controlSection.classList.remove('hidden');
    }

    /**
     * 显示错误信息
     * @param {string} message - 错误消息
     */
    showError(message) {
        this.hideAllSections();
        this.errorSection.classList.remove('hidden');
        this.errorMessage.textContent = message;
        
        // 添加抖动动画
        this.errorSection.classList.add('error-shake');
        setTimeout(() => {
            this.errorSection.classList.remove('error-shake');
        }, 500);
    }

    /**
     * 隐藏所有区域
     */
    hideAllSections() {
        this.statusSection.classList.add('hidden');
        this.previewSection.classList.add('hidden');
        this.controlSection.classList.add('hidden');
        this.errorSection.classList.add('hidden');
        this.progressContainer.classList.add('hidden');
    }
}

// 页面加载完成后初始化应用
document.addEventListener('DOMContentLoaded', () => {
    window.app = new WordImageExtractor();
});