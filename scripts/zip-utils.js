// ZIP处理工具模块
class ZipUtils {
    constructor() {
        this.supportedImageTypes = [
            'image/jpeg',
            'image/jpg', 
            'image/png',
            'image/gif',
            'image/bmp',
            'image/tiff',
            'image/svg+xml',
            'image/webp'
        ];
        
        this.imageExtensions = [
            '.jpg', '.jpeg', '.png', '.gif', 
            '.bmp', '.tiff', '.tif', '.svg', '.webp'
        ];
    }

    /**
     * 解析Word文档（.docx文件）
     * @param {ArrayBuffer} fileData - Word文档的二进制数据
     * @param {Function} progressCallback - 进度回调函数
     * @returns {Promise<Array>} 提取的图片数组
     */
    async parseWordDocument(fileData, progressCallback = null) {
        try {
            // 使用JSZip解析docx文件
            const zip = await JSZip.loadAsync(fileData);
            
            // 查找媒体文件夹
            const mediaFiles = [];
            const mediaFolderPath = 'word/media/';
            
            // 获取所有文件路径
            const allFiles = Object.keys(zip.files);
            const mediaFilePaths = allFiles.filter(path => 
                path.startsWith(mediaFolderPath) && !zip.files[path].dir
            );

            if (progressCallback) {
                progressCallback(20, '正在扫描文档结构...');
            }

            if (mediaFilePaths.length === 0) {
                throw new Error('文档中未发现图片资源');
            }

            // 过滤图片文件
            const imageFiles = mediaFilePaths.filter(path => {
                const fileName = path.toLowerCase();
                return this.imageExtensions.some(ext => fileName.endsWith(ext));
            });

            if (imageFiles.length === 0) {
                throw new Error('文档中未发现支持的图片格式');
            }

            if (progressCallback) {
                progressCallback(40, `发现 ${imageFiles.length} 张图片，正在提取...`);
            }

            // 提取图片数据
            const extractedImages = [];
            const totalImages = imageFiles.length;

            for (let i = 0; i < imageFiles.length; i++) {
                const filePath = imageFiles[i];
                const fileName = filePath.substring(mediaFolderPath.length);
                
                try {
                    // 获取文件数据
                    const fileData = await zip.files[filePath].async('blob');
                    
                    // 检测图片类型
                    const imageType = this.detectImageType(fileName, fileData);
                    
                    if (imageType) {
                        const imageInfo = {
                            name: fileName,
                            originalName: fileName,
                            safeName: fileHandler.generateSafeFileName(fileName),
                            blob: fileData,
                            size: fileData.size,
                            type: imageType,
                            url: null, // 将在预览时创建
                            formattedSize: fileHandler.formatFileSize(fileData.size)
                        };
                        
                        extractedImages.push(imageInfo);
                    }
                    
                    // 更新进度
                    if (progressCallback) {
                        const progress = 40 + Math.round((i + 1) / totalImages * 50);
                        progressCallback(progress, `正在提取图片: ${i + 1}/${totalImages}`);
                    }
                    
                } catch (error) {
                    console.warn(`跳过损坏的图片文件: ${fileName}`, error);
                    continue;
                }
            }

            if (extractedImages.length === 0) {
                throw new Error('未能成功提取任何图片');
            }

            // 去重处理
            const uniqueImages = this.removeDuplicateImages(extractedImages);

            if (progressCallback) {
                progressCallback(100, `成功提取 ${uniqueImages.length} 张图片`);
            }

            return uniqueImages;

        } catch (error) {
            console.error('解析Word文档失败:', error);
            throw new Error(`文档解析失败: ${error.message}`);
        }
    }

    /**
     * 检测图片类型
     * @param {string} fileName - 文件名
     * @param {Blob} blob - 文件数据
     * @returns {string|null} MIME类型
     */
    detectImageType(fileName, blob) {
        const extension = fileName.toLowerCase().substring(fileName.lastIndexOf('.'));
        
        // 基于文件扩展名判断类型
        const typeMap = {
            '.jpg': 'image/jpeg',
            '.jpeg': 'image/jpeg',
            '.png': 'image/png',
            '.gif': 'image/gif',
            '.bmp': 'image/bmp',
            '.tiff': 'image/tiff',
            '.tif': 'image/tiff',
            '.svg': 'image/svg+xml',
            '.webp': 'image/webp'
        };

        const detectedType = typeMap[extension];
        
        // 验证blob的类型（如果可用）
        if (blob.type && this.supportedImageTypes.includes(blob.type)) {
            return blob.type;
        }
        
        return detectedType || null;
    }

    /**
     * 移除重复图片
     * @param {Array} images - 图片数组
     * @returns {Array} 去重后的图片数组
     */
    removeDuplicateImages(images) {
        const seen = new Set();
        const uniqueImages = [];
        const nameCount = new Map();

        images.forEach(image => {
            // 基于文件大小和类型创建唯一标识
            const signature = `${image.size}-${image.type}`;
            
            if (!seen.has(signature)) {
                seen.add(signature);
                
                // 处理重名文件
                let finalName = image.name;
                if (nameCount.has(image.name)) {
                    const count = nameCount.get(image.name) + 1;
                    nameCount.set(image.name, count);
                    finalName = fileHandler.generateSafeFileName(image.name, count);
                } else {
                    nameCount.set(image.name, 0);
                }
                
                uniqueImages.push({
                    ...image,
                    safeName: finalName
                });
            }
        });

        return uniqueImages;
    }

    /**
     * 创建图片ZIP压缩包
     * @param {Array} images - 图片数组
     * @param {string} zipName - ZIP文件名
     * @param {Function} progressCallback - 进度回调
     * @returns {Promise<Blob>} ZIP文件的Blob对象
     */
    async createImageZip(images, zipName = 'extracted_images.zip', progressCallback = null) {
        try {
            const zip = new JSZip();
            const totalImages = images.length;

            if (progressCallback) {
                progressCallback(0, '准备创建压缩包...');
            }

            // 添加图片到ZIP
            for (let i = 0; i < images.length; i++) {
                const image = images[i];
                const fileName = image.safeName || image.name;
                
                // 获取图片数据
                const imageData = await this.blobToArrayBuffer(image.blob);
                zip.file(fileName, imageData);

                // 更新进度
                if (progressCallback) {
                    const progress = Math.round((i + 1) / totalImages * 80);
                    progressCallback(progress, `添加图片到压缩包: ${i + 1}/${totalImages}`);
                }
            }

            if (progressCallback) {
                progressCallback(90, '正在生成压缩包...');
            }

            // 生成ZIP文件
            const zipBlob = await zip.generateAsync({
                type: 'blob',
                compression: 'DEFLATE',
                compressionOptions: {
                    level: 6
                }
            });

            if (progressCallback) {
                progressCallback(100, '压缩包创建完成');
            }

            return zipBlob;

        } catch (error) {
            console.error('创建ZIP压缩包失败:', error);
            throw new Error(`压缩包创建失败: ${error.message}`);
        }
    }

    /**
     * 将Blob转换为ArrayBuffer
     * @param {Blob} blob - Blob对象
     * @returns {Promise<ArrayBuffer>} ArrayBuffer
     */
    blobToArrayBuffer(blob) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = () => resolve(reader.result);
            reader.onerror = () => reject(new Error('Blob转换失败'));
            reader.readAsArrayBuffer(blob);
        });
    }

    /**
     * 下载ZIP文件
     * @param {Blob} zipBlob - ZIP文件的Blob
     * @param {string} fileName - 文件名
     */
    downloadZip(zipBlob, fileName = 'extracted_images.zip') {
        try {
            // 确保文件名有正确的扩展名
            if (!fileName.toLowerCase().endsWith('.zip')) {
                fileName += '.zip';
            }

            // 使用FileSaver.js下载文件
            saveAs(zipBlob, fileName);
            
        } catch (error) {
            console.error('下载失败:', error);
            
            // 备用下载方法
            try {
                const url = URL.createObjectURL(zipBlob);
                const a = document.createElement('a');
                a.href = url;
                a.download = fileName;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            } catch (fallbackError) {
                throw new Error('文件下载失败，请检查浏览器设置');
            }
        }
    }

    /**
     * 验证ZIP文件结构
     * @param {ArrayBuffer} fileData - 文件数据
     * @returns {Promise<boolean>} 是否为有效的docx文件
     */
    async validateDocxStructure(fileData) {
        try {
            const zip = await JSZip.loadAsync(fileData);
            
            // 检查必要的文件是否存在
            const requiredFiles = [
                '[Content_Types].xml',
                '_rels/.rels',
                'word/document.xml'
            ];

            const existingFiles = Object.keys(zip.files);
            const hasRequiredFiles = requiredFiles.every(file => 
                existingFiles.includes(file)
            );

            return hasRequiredFiles;
            
        } catch (error) {
            return false;
        }
    }

    /**
     * 获取支持的图片格式信息
     * @returns {Object} 支持的格式信息
     */
    getSupportedFormats() {
        return {
            types: [...this.supportedImageTypes],
            extensions: [...this.imageExtensions],
            description: '支持 JPEG、PNG、GIF、BMP、TIFF、SVG、WebP 格式'
        };
    }
}

// 导出实例
window.zipUtils = new ZipUtils();