import os
import io
import sys
import zipfile
import tempfile
import time
import shutil
from datetime import datetime
from flask import Flask, request, send_file, render_template_string
from werkzeug.utils import secure_filename

# 导入我们的核心逻辑
from report_processor import generate_report

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 500 * 1024 * 1024  # 500MB

# 内置模板路径
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(BASE_DIR, 'templates')
FACTORY_TEMPLATE_PATH = os.path.join(TEMPLATES_DIR, '亚太事业部{工厂名}制造厂{年份}年{月份}月质量问题报告.pptx')
GROUP_TEMPLATE_PATH = os.path.join(TEMPLATES_DIR, '亚太事业部工作质量问题2026年xx月报告模板.pptx')
OVERSEAS_TEMPLATE_PATH = os.path.join(TEMPLATES_DIR, '海外质安部月度会议-亚太事业部({年份}年{月份}).pptx')

# HTML 模板
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>月度质量问题报告生成器</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: "Microsoft YaHei", sans-serif; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); min-height: 100vh; display: flex; justify-content: center; align-items: center; padding: 20px; }
        .container { background: white; border-radius: 20px; box-shadow: 0 20px 60px rgba(0,0,0,0.3); padding: 40px; max-width: 700px; width: 100%; }
        h1 { text-align: center; color: #333; margin-bottom: 30px; font-size: 24px; }
        .form-group { margin-bottom: 20px; }
        label { display: block; margin-bottom: 8px; color: #555; font-weight: 500; }
        input[type="text"], input[type="number"], select { width: 100%; padding: 12px 15px; border: 2px solid #e0e0e0; border-radius: 10px; font-size: 14px; transition: border-color 0.3s; }
        input:focus, select:focus { outline: none; border-color: #667eea; }
        input[type="file"] { width: 100%; padding: 10px; border: 2px dashed #e0e0e0; border-radius: 10px; cursor: pointer; }
        .folder-input { border: 2px dashed #667eea; background: #f8f9ff; }
        .factory-buttons { display: flex; flex-wrap: nowrap; gap: 8px; }
        .factory-buttons input[type="radio"] { display: none; }
        .factory-buttons label { flex: 1 1 0; min-width: 0; display: inline-flex; align-items: center; justify-content: center; margin: 0; padding: 9px 4px; border: 2px solid #e0e0e0; border-radius: 22px; cursor: pointer; font-size: 12px; font-weight: 500; color: #555; transition: all 0.2s; user-select: none; white-space: nowrap; }
        .factory-buttons label:hover { border-color: #667eea; }
        .factory-buttons input[type="radio"]:checked + label { border-color: #667eea; background: #667eea; color: white; font-weight: bold; }
        .date-group { display: grid; grid-template-columns: 1fr 1fr; gap: 15px; }
        .btn { width: 100%; padding: 15px; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; border: none; border-radius: 10px; font-size: 16px; font-weight: bold; cursor: pointer; transition: transform 0.2s; }
        .btn:hover { transform: translateY(-2px); }
        .btn:disabled { background: #ccc; cursor: not-allowed; transform: none; }
        .loading { display: none; text-align: center; margin-top: 20px; }
        .spinner { border: 4px solid #f3f3f3; border-top: 4px solid #667eea; border-radius: 50%; width: 40px; height: 40px; animation: spin 1s linear infinite; margin: 0 auto 10px; }
        @keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }
        .status { margin-top: 15px; padding: 10px; border-radius: 8px; display: none; text-align: center; }
        .status.success { background: #d4edda; color: #155724; display: block; }
        .status.error { background: #f8d7da; color: #721c24; display: block; }
        .status.info { background: #d1ecf1; color: #0c5460; display: block; }
        .log { margin-top: 20px; max-height: 300px; overflow-y: auto; background: #f8f9fa; padding: 15px; border-radius: 8px; font-family: monospace; font-size: 12px; display: none; border: 1px solid #e0e0e0; }
        .log.show { display: block; }
        .log-line { margin-bottom: 4px; color: #333; padding: 2px 0; border-bottom: 1px solid #eee; }
        .progress-container { display: none; margin-top: 20px; }
        .progress-container.show { display: block; }
        .progress-bar-container { width: 100%; height: 20px; background: #e0e0e0; border-radius: 10px; overflow: hidden; }
        .progress-bar { height: 100%; background: linear-gradient(90deg, #667eea, #764ba2); width: 0%; transition: width 0.3s; }
        .progress-text { text-align: center; margin-top: 8px; color: #555; font-size: 14px; }
        .file-count { color: #667eea; font-size: 13px; margin-top: 5px; }
        .hint { color: #555; font-size: 12px; line-height: 1.7; margin-top: 8px; padding: 10px 12px; background: #f8f9ff; border: 1px solid #e0e0e0; border-radius: 8px; }
        .upload-mode { margin-bottom: 15px; }
        .upload-mode label { display: inline-flex; align-items: center; gap: 8px; margin-right: 20px; cursor: pointer; }
        .upload-mode input[type="radio"] { width: auto; }
        .download-section { display: none; margin-top: 30px; }
        .download-section.show { display: block; }
        .download-buttons { display: flex; flex-direction: column; gap: 15px; margin-top: 20px; }
        .download-btn { width: 100%; padding: 15px; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; border: none; border-radius: 10px; font-size: 16px; font-weight: bold; cursor: pointer; text-decoration: none; transition: transform 0.2s; text-align: center; }
        .download-btn:hover { transform: translateY(-2px); }
        .download-btn:disabled { background: #ccc; cursor: not-allowed; transform: none; }
        .reset-btn { width: 100%; padding: 12px; background: #6c757d; color: white; border: none; border-radius: 10px; font-size: 14px; cursor: pointer; margin-top: 20px; }
        @media (max-width: 600px) {
            body { padding: 10px; align-items: flex-start; }
            .container { padding: 24px 18px; border-radius: 16px; }
            h1 { font-size: 20px; margin-bottom: 24px; }
            .factory-buttons { display: grid; grid-template-columns: repeat(2, 1fr); gap: 10px; }
            .factory-buttons label { width: 100%; padding: 11px 4px; font-size: 13px; white-space: normal; text-align: center; border-radius: 10px; }
            input[type="text"], input[type="number"], select { font-size: 16px; padding: 11px 12px; }
            .date-group { gap: 10px; }
            .upload-mode label { font-size: 14px; margin-right: 12px; }
            .download-btn { font-size: 15px; }
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>📊 月度质量问题报告生成器</h1>
        
        <form id="uploadForm">
            <div class="form-group date-group">
                <div>
                    <label for="year">年份</label>
                    <input type="number" id="year" name="year" min="2020" max="2030" required>
                </div>
                <div>
                    <label for="month">月份</label>
                    <input type="number" id="month" name="month" min="1" max="12" required>
                </div>
            </div>



            <div class="form-group">
                <div class="upload-mode">
                    <label>
                        <input type="radio" name="uploadMode" value="folder" checked>
                        选择文件夹（推荐）
                    </label>
                    <label>
                        <input type="radio" name="uploadMode" value="archive">
                        上传压缩包
                    </label>
                </div>
                
                <div id="folderUploadArea">
                    <label for="imagesFolder">请选择「月份文件夹」（例如 2026年\\10月）</label>
                    <input type="file" id="imagesFolder" webkitdirectory directory class="folder-input">
                    <div class="hint">
                        打开月份文件夹后，里面应当是各个工厂子文件夹，例如：<br>
                        &nbsp;&nbsp;10月\\东莞工厂\\01.制程问题\\<br>
                        &nbsp;&nbsp;10月\\东莞工厂\\02.成品问题\\<br>
                        &nbsp;&nbsp;10月\\东莞工厂\\03.原材料问题\\<br>
                        系统会自动识别每个工厂，分别生成制造厂报告，并额外汇总生成 1 份海外质安部报告；原材料问题会进工厂成品06.其他、集团原材料附照片页和海外第4页。
                    </div>
                    <div class="file-count" id="fileCount"></div>
                </div>

                <div id="archiveUploadArea" style="display: none;">
                    <label for="images">图片压缩包 (.zip) — 请压缩整个月份文件夹</label>
                    <input type="file" id="images" name="images" accept=".zip">
                    <div class="hint">
                        zip 内结构应为：10月\\东莞工厂\\01.制程问题\\...，不要只压缩某一个工厂的 01./02. 文件夹。
                    </div>
                </div>
            </div>

            <button type="submit" class="btn" id="generateBtn">生成报告</button>
        </form>

        <div class="loading" id="loading">
            <div class="spinner"></div>
            <p>正在生成报告，请稍候...</p>
        </div>

        <div class="progress-container" id="progressContainer">
            <div class="progress-bar-container">
                <div class="progress-bar" id="progressBar"></div>
            </div>
            <div class="progress-text" id="progressText">准备中...</div>
        </div>

        <div class="status" id="status"></div>
        <div class="log" id="log"></div>
        
        <div class="download-section" id="downloadSection">
            <h2 style="text-align: center; color: #333; margin-bottom: 20px;">✅ 报告生成成功！</h2>
            <p style="text-align: center; color: #666; margin-bottom: 20px;">请点击下方按钮保存对应报告</p>
            
            <div class="download-buttons" id="downloadButtons"></div>
            
            <button class="reset-btn" onclick="resetPage()">重新生成</button>
        </div>
    </div>

    <script>
        // 初始化日期
        const now = new Date();
        document.getElementById('year').value = now.getFullYear();
        document.getElementById('month').value = now.getMonth() + 1;

        let selectedFiles = [];

        // 月目录里的这些照片不参与报告生成，前端也不上传，避免白传几百张
        function shouldSkipImage(relativePath) {
            return relativePath.includes('合格照片');
        }

        function log(message) {
            const logDiv = document.getElementById('log');
            logDiv.classList.add('show');
            const line = document.createElement('div');
            line.className = 'log-line';
            line.textContent = `[${new Date().toLocaleTimeString()}] ${message}`;
            logDiv.appendChild(line);
            logDiv.scrollTop = logDiv.scrollHeight;
        }

        function showStatus(message, type) {
            const status = document.getElementById('status');
            status.textContent = message;
            status.className = 'status ' + type;
        }

        function updateProgress(percent, text) {
            document.getElementById('progressBar').style.width = percent + '%';
            document.getElementById('progressText').textContent = text;
        }

        // 上传模式切换
        document.querySelectorAll('input[name="uploadMode"]').forEach(radio => {
            radio.addEventListener('change', function() {
                if (this.value === 'folder') {
                    document.getElementById('folderUploadArea').style.display = 'block';
                    document.getElementById('archiveUploadArea').style.display = 'none';
                } else {
                    document.getElementById('folderUploadArea').style.display = 'none';
                    document.getElementById('archiveUploadArea').style.display = 'block';
                }
            });
        });

        // 选择文件夹
        document.getElementById('imagesFolder').addEventListener('change', function(e) {
            selectedFiles = Array.from(e.target.files);
            const imageFiles = selectedFiles.filter(f => 
                (f.type.startsWith('image/') || f.name.match(/\\.(jpg|jpeg|png|gif|webp|bmp)$/i)) &&
                !shouldSkipImage(f.webkitRelativePath || f.name)
            );
            const factorySet = new Set();
            imageFiles.forEach(f => {
                const parts = (f.webkitRelativePath || '').split('/');
                if (parts.length > 2 && !/^0[123][.]/.test(parts[1]) && parts[1] !== '合格照片') {
                    factorySet.add(parts[1]);
                }
            });
            let countText = `已选择 ${imageFiles.length} 张图片，共 ${selectedFiles.length} 个文件`;
            if (factorySet.size > 0) {
                countText += `；将自动生成 ${factorySet.size} 个工厂的报告`;
            }
            document.getElementById('fileCount').textContent = countText;
        });

        // 图片压缩函数
        async function compressImage(file, maxWidth = 800, quality = 0.85) {
            return new Promise((resolve, reject) => {
                const img = new Image();
                const reader = new FileReader();
                
                reader.onload = function(e) {
                    img.src = e.target.result;
                };
                
                img.onload = function() {
                    let width = img.width;
                    let height = img.height;
                    
                    // 调整尺寸
                    if (width > maxWidth || height > maxWidth) {
                        if (width > height) {
                            height = Math.round(height * (maxWidth / width));
                            width = maxWidth;
                        } else {
                            width = Math.round(width * (maxWidth / height));
                            height = maxWidth;
                        }
                    }
                    
                    const canvas = document.createElement('canvas');
                    canvas.width = width;
                    canvas.height = height;
                    
                    const ctx = canvas.getContext('2d');
                    ctx.drawImage(img, 0, 0, width, height);
                    
                    canvas.toBlob((blob) => {
                        resolve(blob);
                    }, 'image/jpeg', quality);
                };
                
                img.onerror = reject;
                reader.readAsDataURL(file);
            });
        }

        // 主处理函数
        document.getElementById('uploadForm').addEventListener('submit', async function(e) {
            e.preventDefault();
            
            const btn = document.getElementById('generateBtn');
            btn.disabled = true;
            document.getElementById('loading').style.display = 'none';
            document.getElementById('progressContainer').classList.add('show');
            document.getElementById('log').innerHTML = '';
            document.getElementById('status').className = 'status';
            
            let totalImageCount = 0;
            let archiveSize = 0;
            
            try {
                const uploadMode = document.querySelector('input[name="uploadMode"]:checked').value;
                const formData = new FormData();
                formData.append('year', document.getElementById('year').value);
                formData.append('month', document.getElementById('month').value);
                
                if (uploadMode === 'folder') {
                    log('开始处理文件夹...');
                    updateProgress(0, '准备压缩图片...');
                    
                    const imageFiles = selectedFiles.filter(f => 
                        (f.type.startsWith('image/') || f.name.match(/\\.(jpg|jpeg|png|gif|webp|bmp)$/i)) &&
                        !shouldSkipImage(f.webkitRelativePath || f.name)
                    );
                    
                    totalImageCount = imageFiles.length;
                    log(`找到 ${totalImageCount} 张图片`);
                    
                    // 压缩并添加到zip
                    const zip = new JSZip();
                    
                    for (let i = 0; i < imageFiles.length; i++) {
                        const file = imageFiles[i];
                        const progress = (i / imageFiles.length) * 45;  // 压缩占45%
                        updateProgress(progress, `压缩中 ${i + 1}/${imageFiles.length}`);
                        
                        try {
                            // 获取相对路径
                            let relativePath = file.webkitRelativePath || file.name;
                            // 移除第一个目录（如果存在）
                            const parts = relativePath.split('/');
                            if (parts.length > 1) {
                                relativePath = parts.slice(1).join('/');
                            }
                            
                            // 压缩图片
                            const compressedBlob = await compressImage(file);
                            // 改扩展名为jpg
                            const jpgPath = relativePath.replace(/\\.(png|gif|webp|bmp)$/i, '.jpg');
                            zip.file(jpgPath, compressedBlob);
                            
                            if ((i + 1) % 10 === 0 || (i + 1) === imageFiles.length) {
                                log(`压缩了 ${i + 1}/${imageFiles.length} 张图片`);
                            }
                        } catch (err) {
                            log(`压缩失败: ${file.name}, 直接添加`);
                            let relativePath = file.webkitRelativePath || file.name;
                            const parts = relativePath.split('/');
                            if (parts.length > 1) {
                                relativePath = parts.slice(1).join('/');
                            }
                            zip.file(relativePath, file);
                        }
                    }
                    
                    log(`✓ 图片压缩完成！共压缩 ${totalImageCount} 张`);
                    updateProgress(45, '打包压缩文件...');
                    log('正在打包...');
                    
                    const zipBlob = await zip.generateAsync({ type: 'blob' });
                    formData.append('images', zipBlob, 'images.zip');
                    archiveSize = zipBlob.size;
                    
                    log(`打包完成！文件大小: ${(archiveSize / (1024 * 1024)).toFixed(2)}MB`);
                    
                } else {
                    // 压缩包模式
                    const file = document.getElementById('images').files[0];
                    totalImageCount = '压缩包';
                    archiveSize = file.size;
                    formData.append('images', file);
                    log(`上传压缩包: ${file.name} (${(archiveSize / (1024 * 1024)).toFixed(2)}MB)`);
                }
                
                const totalMB = (archiveSize / (1024 * 1024)).toFixed(2);
                updateProgress(50, `上传中 0.00MB / ${totalMB}MB`);
                log('开始上传文件...');
                
                const xhr = new XMLHttpRequest();
                let uploadStartTime = Date.now();
                let currentSpeedStr = '';
                
                xhr.upload.addEventListener('progress', function(e) {
                    if (e.lengthComputable) {
                        const percentComplete = 50 + (e.loaded / e.total) * 40;
                        const loadedMB = (e.loaded / (1024 * 1024)).toFixed(2);
                        const totalMB = (e.total / (1024 * 1024)).toFixed(2);
                        
                        // 计算上传速度（从开始到现在的平均速度）
                        const now = Date.now();
                        const elapsedSec = (now - uploadStartTime) / 1000;
                        if (elapsedSec > 0 && e.loaded > 0) {
                            const speedKB = e.loaded / 1024 / elapsedSec;
                            const speedMB = speedKB / 1024;
                            
                            if (speedMB >= 1) {
                                currentSpeedStr = `${speedMB.toFixed(2)} MB/s`;
                            } else {
                                currentSpeedStr = `${speedKB.toFixed(2)} KB/s`;
                            }
                        }
                        
                        updateProgress(percentComplete, `上传中 ${loadedMB}MB / ${totalMB}MB${currentSpeedStr ? ` (${currentSpeedStr})` : ''}`);
                        
                        const uploadPercent = ((e.loaded / e.total) * 100).toFixed(0);
                        log(`上传进度: ${uploadPercent}%`);
                    }
                });
                
                let uploadEndTime = 0;
                let responseStartTime = 0;
                let downloadStartTime = 0;
                
                xhr.upload.addEventListener('loadstart', function() {
                    log('✓ 上传开始...');
                    uploadStartTime = Date.now();
                });
                
                xhr.upload.addEventListener('load', function() {
                    // 上传完成，计算总耗时和速度
                    uploadEndTime = Date.now();
                    const totalTimeSec = (uploadEndTime - uploadStartTime) / 1000;
                    const totalMB = (archiveSize / (1024 * 1024)).toFixed(2);
                    const totalKB = (archiveSize / 1024).toFixed(2);
                    
                    let finalSpeedStr = '';
                    if (totalTimeSec > 0) {
                        const speedKB = parseFloat(totalKB) / totalTimeSec;
                        const speedMB = speedKB / 1024;
                        
                        if (speedMB >= 1) {
                            finalSpeedStr = `${speedMB.toFixed(2)} MB/s`;
                        } else {
                            finalSpeedStr = `${speedKB.toFixed(2)} KB/s`;
                        }
                        
                        // 详细日志，方便验证
                        log(`文件大小: ${totalMB}MB (${totalKB}KB), 耗时: ${totalTimeSec.toFixed(2)}秒`);
                        log(`计算: ${parseFloat(totalKB)} KB / ${totalTimeSec.toFixed(2)}秒 = ${speedKB.toFixed(2)} KB/s`);
                    }
                    
                    log(`✓ 上传成功！耗时 ${totalTimeSec.toFixed(2)}秒，平均速度 ${finalSpeedStr}`);
                    updateProgress(90, '正在生成报告，请耐心等待...');
                    document.getElementById('progressContainer').classList.remove('show');
                    document.getElementById('loading').style.display = 'block';
                    log('正在生成报告，请耐心等待...');
                });
                
                xhr.addEventListener('loadstart', function() {
                    responseStartTime = Date.now();
                    // 服务器开始响应，计算服务器生成时间
                    const serverGenerationTimeSec = (responseStartTime - uploadEndTime) / 1000;
                    log(`✓ 服务器开始响应，生成报告耗时: ${serverGenerationTimeSec.toFixed(2)}秒`);
                });
                
                xhr.addEventListener('progress', function(e) {
                    if (e.lengthComputable && downloadStartTime === 0) {
                        downloadStartTime = Date.now();
                    }
                });
                
                xhr.addEventListener('load', async function() {
                    if (xhr.status === 200) {
                        log('✓ 生成成功！');
                        document.getElementById('loading').style.display = 'none';
                        showStatus('✓ 生成成功！', 'success');
                        
                        try {
                            const response = JSON.parse(xhr.responseText);
                            if (response.success) {
                                showDownloadSection(response);
                            }
                        } catch (e) {
                            log('解析响应失败: ' + e);
                            showStatus('解析响应失败', 'error');
                        }
                    } else {
                        let errorMessage = '服务器错误';
                        try {
                            errorMessage = xhr.responseText || errorMessage;
                        } catch (e) {
                            errorMessage = '服务器错误';
                        }
                        showStatus('错误: ' + errorMessage, 'error');
                        log('ERROR: ' + errorMessage);
                        console.error(errorMessage);
                        
                        document.getElementById('loading').style.display = 'none';
                        document.getElementById('progressContainer').classList.remove('show');
                        btn.disabled = false;
                    }
                });
                
                xhr.addEventListener('error', function() {
                    throw new Error('网络错误，请检查网络连接后重试');
                });
                
                xhr.addEventListener('abort', function() {
                    throw new Error('上传已取消');
                });
                
                xhr.timeout = 30 * 60 * 1000; // 30分钟超时
                xhr.addEventListener('timeout', function() {
                    throw new Error('上传超时，请检查文件大小或网络连接');
                });
                
                xhr.open('POST', '/generate');
                xhr.responseType = 'text';
                xhr.send(formData);
                
            } catch (e) {
                showStatus('错误: ' + e.message, 'error');
                log('ERROR: ' + e.message);
                console.error(e);
                
                document.getElementById('loading').style.display = 'none';
                document.getElementById('progressContainer').classList.remove('show');
                btn.disabled = false;
            }
        });
        
        function showDownloadSection(response) {
            // 隐藏表单
            document.getElementById('uploadForm').style.display = 'none';

            // 显示下载区域
            const downloadSection = document.getElementById('downloadSection');
            downloadSection.classList.add('show');

            const files = response.files;
            window.downloadFiles = files;
            window.cachedBlobs = {};

            const downloadButtons = document.getElementById('downloadButtons');
            downloadButtons.innerHTML = '';

            // 每个工厂一个制造厂报告按钮；按钮文字与下载文件名都来自后端
            const factories = response.factories || [];
            // 兼容旧后端响应：没有 factories 时退化为单工厂
            if (!factories.length && files.factory) {
                factories.push({
                    key: 'factory',
                    name: response.factory_cn || '新塘',
                    filename: files.factory.name
                });
            }

            const cacheJobs = [];
            factories.forEach((f) => {
                const btn = document.createElement('button');
                btn.className = 'download-btn';
                btn.id = 'downloadBtn-' + f.key;
                btn.textContent = '📊 保存' + f.name + '制造厂报告';
                btn.disabled = true;
                btn.style.opacity = '0.6';
                btn.onclick = () => saveFile(f.key);
                downloadButtons.appendChild(btn);
                if (files[f.key]) {
                    cacheJobs.push([files[f.key], f.key]);
                }
            });

            // 集团报告：暂时隐藏下载按钮，后端仍照常生成，只是不提供下载

            // 海外模板报告（封面年月按用户选择替换）
            const btn3 = document.createElement('button');
            btn3.className = 'download-btn';
            btn3.id = 'downloadBtn-overseas';
            btn3.textContent = '📊 保存海外质安部月度会议报告';
            btn3.disabled = true;
            btn3.style.opacity = '0.6';
            btn3.onclick = () => saveFile('overseas');
            downloadButtons.appendChild(btn3);
            if (files.overseas) {
                cacheJobs.push([files.overseas, 'overseas']);
            }

            // 开始自动缓存
            log('开始缓存报告文件...');
            let chain = Promise.resolve();
            cacheJobs.forEach(([fileInfo, type]) => {
                chain = chain.then(() => cacheFile(fileInfo, type));
            });
            chain.then(() => {
                log('✓ 所有报告缓存完成！');
            });
        }
        
        async function cacheFile(fileInfo, type) {
            log(`正在缓存 ${fileInfo.name}...`);
            
            const xhr = new XMLHttpRequest();
            xhr.open('GET', fileInfo.url);
            xhr.responseType = 'blob';
            
            let startTime = Date.now();
            let lastTime = startTime;
            let lastLoaded = 0;
            
            return new Promise((resolve) => {
                xhr.addEventListener('progress', function(e) {
                    if (e.lengthComputable) {
                        const percent = (e.loaded / e.total) * 100;
                        
                        const currentTime = Date.now();
                        const timeDiff = (currentTime - lastTime) / 1000;
                        
                        if (timeDiff > 0.5) {
                            const loadedMB = e.loaded / (1024 * 1024);
                            const totalMB = e.total / (1024 * 1024);
                            const loadedDiff = e.loaded - lastLoaded;
                            const speedKB = loadedDiff / timeDiff / 1024;
                            
                            let speedStr = '';
                            if (speedKB >= 1024) {
                                speedStr = `${(speedKB / 1024).toFixed(2)} MB/s`;
                            } else {
                                speedStr = `${speedKB.toFixed(2)} KB/s`;
                            }
                            
                            log(`  缓存进度: ${loadedMB.toFixed(2)} MB / ${totalMB.toFixed(2)} MB (${percent.toFixed(1)}%) - ${speedStr}`);
                            
                            lastTime = currentTime;
                            lastLoaded = e.loaded;
                        }
                    }
                });
                
                xhr.addEventListener('load', function() {
                    if (xhr.status === 200) {
                        const totalTime = (Date.now() - startTime) / 1000;
                        const totalMB = (xhr.response.size / (1024 * 1024)).toFixed(2);
                        const avgSpeedKB = (xhr.response.size / 1024) / totalTime;
                        
                        let avgSpeedStr = '';
                        if (avgSpeedKB >= 1024) {
                            avgSpeedStr = `${(avgSpeedKB / 1024).toFixed(2)} MB/s`;
                        } else {
                            avgSpeedStr = `${avgSpeedKB.toFixed(2)} KB/s`;
                        }
                        
                        log(`✓ ${fileInfo.name} 缓存完成！${totalMB} MB，耗时 ${totalTime.toFixed(2)} 秒，平均速度 ${avgSpeedStr}`);
                        
                        // 保存blob
                        window.cachedBlobs[type] = {
                            blob: xhr.response,
                            name: fileInfo.name
                        };
                        
                        // 启用按钮
                        const btn = document.getElementById(`downloadBtn-${type}`);
                        if (btn) {
                            btn.disabled = false;
                            btn.style.opacity = '1';
                        }
                        
                        resolve();
                    } else {
                        log(`✗ ${fileInfo.name} 缓存失败`);
                        resolve();
                    }
                });
                
                xhr.addEventListener('error', function() {
                    log(`✗ ${fileInfo.name} 缓存失败`);
                    resolve();
                });
                
                xhr.send();
            });
        }
        
        function saveFile(type) {
            const cached = window.cachedBlobs[type];
            if (!cached) {
                log('文件未缓存');
                return;
            }
            
            const url = window.URL.createObjectURL(cached.blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = cached.name;
            a.style.display = 'none';
            document.body.appendChild(a);
            a.click();
            window.URL.revokeObjectURL(url);
            document.body.removeChild(a);
            
            log(`✓ ${cached.name} 已保存`);
        }
        
        function resetPage() {
            // 重置页面
            document.getElementById('uploadForm').style.display = 'block';
            document.getElementById('downloadSection').classList.remove('show');
            document.getElementById('downloadProgress').innerHTML = '';
            document.getElementById('status').className = 'status';
            document.getElementById('log').classList.remove('show');
            document.getElementById('log').innerHTML = '';
            document.getElementById('uploadForm').reset();
            document.getElementById('fileCount').textContent = '';
            document.getElementById('generateBtn').disabled = false;
        }
    </script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js"></script>
</body>
</html>
"""

class CapturingStdout:
    """捕获 stdout 输出"""
    def __init__(self):
        self.buffer = []
        
    def write(self, text):
        self.buffer.append(text)
        try:
            if sys.__stdout__:
                sys.__stdout__.write(text)
        except (OSError, ValueError):
            # 后台运行时 stdout 可能已关闭，忽略即可，不影响功能
            pass
            
    def flush(self):
        pass
    
    def get_output(self):
        return ''.join(self.buffer)

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route('/generate', methods=['POST'])
def generate():
    try:
        factory = request.form.get('factory', 'xintang')
        year = request.form.get('year')
        month = request.form.get('month')
        images_file = request.files.get('images')
        
        if not all([year, month, images_file]):
            return "缺少必要参数", 400
        
        # 捕获输出
        old_stdout = sys.stdout
        capture = CapturingStdout()
        sys.stdout = capture
        
        with tempfile.TemporaryDirectory() as temp_dir:
            print("=" * 50)
            print("开始生成月报")
            print(f"工厂: {factory}, 年份: {year}, 月份: {month}")
            print("=" * 50)
            
            # 解压图片
            images_dir = os.path.join(temp_dir, 'images')
            os.makedirs(images_dir, exist_ok=True)
            
            # 保存压缩包到临时文件
            archive_path = os.path.join(temp_dir, 'archive')
            images_file.save(archive_path)
            
            # 根据扩展名解压
            if images_file.filename.lower().endswith('.zip'):
                with zipfile.ZipFile(archive_path, 'r') as zf:
                    zf.extractall(images_dir)
                print(f"ZIP 解压完成")
            else:
                print(f"不支持的压缩包格式: {images_file.filename}")
                raise ValueError("只支持 .zip 格式")
            
            # 检查解压后的目录 - 如果只有一个子目录，移动到正确位置
            extracted_items = os.listdir(images_dir)
            if len(extracted_items) == 1 and os.path.isdir(os.path.join(images_dir, extracted_items[0])):
                print(f"检测到解压后有单个顶级目录: {extracted_items[0]}")
                sub_dir = os.path.join(images_dir, extracted_items[0])
                
                # 检查是否在子目录中找到了正确的文件夹结构
                sub_items = os.listdir(sub_dir)
                if any(item.startswith(('01.', '02.', '03.')) for item in sub_items):
                    print("移动子目录内容到正确位置...")
                    for item in sub_items:
                        src_path = os.path.join(sub_dir, item)
                        dst_path = os.path.join(images_dir, item)
                        os.rename(src_path, dst_path)
                    
                    # 删除空的子目录
                    os.rmdir(sub_dir)
                    print(f"目录调整完成，当前目录内容: {os.listdir(images_dir)}")
            
            # 打印解压后的目录结构，方便调试
            print(f"图片目录内容: {os.listdir(images_dir)}")

            # 兼容 zip 顶层再包一层月目录（如 10月/东莞工厂/01.制程问题）
            def _has_factory_layer(path):
                for n in os.listdir(path):
                    sub = os.path.join(path, n)
                    if not os.path.isdir(sub):
                        continue
                    if any(os.path.isdir(os.path.join(sub, issue))
                           for issue in ('01.制程问题', '02.成品问题', '03.原材料问题')):
                        return True
                return False

            top_items = [n for n in os.listdir(images_dir)
                         if os.path.isdir(os.path.join(images_dir, n))]
            root_has_issues = any(os.path.isdir(os.path.join(images_dir, issue))
                                  for issue in ('01.制程问题', '02.成品问题', '03.原材料问题'))
            if (len(top_items) == 1 and not root_has_issues
                    and _has_factory_layer(os.path.join(images_dir, top_items[0]))):
                images_dir = os.path.join(images_dir, top_items[0])
                print(f"下钻到月目录层: {top_items[0]}")

            # 识别工厂层：月目录下每个含 01./02. 的子文件夹算一个工厂
            factory_dirs = []
            if root_has_issues or any(os.path.isdir(os.path.join(images_dir, issue))
                                      for issue in ('01.制程问题', '02.成品问题', '03.原材料问题')):
                factory_cn_default = {'xintang': '新塘', 'shitan1': '石滩一',
                                      'shitan2': '石滩二', 'dongguan': '东莞'}.get(factory, '新塘')
                factory_dirs = [(factory_cn_default, images_dir)]
                print(f"单工厂压缩包模式: {factory_cn_default}")
            else:
                for name in sorted(os.listdir(images_dir)):
                    d = os.path.join(images_dir, name)
                    if not os.path.isdir(d):
                        continue
                    if any(os.path.isdir(os.path.join(d, issue))
                           for issue in ('01.制程问题', '02.成品问题', '03.原材料问题')):
                        factory_dirs.append((name, d))
                print(f"检测到 {len(factory_dirs)} 个工厂: {[n for n, _ in factory_dirs]}")
                if not factory_dirs:
                    return "未在压缩包中找到工厂文件夹（需包含 01.制程问题 或 02.成品问题）", 400

            # 集团报告按指定顺序汇总：新塘 → 石滩 → 东莞 → 外协（同类按目录名）
            GROUP_FACTORY_ORDER = ['新塘', '石滩', '东莞', '外协']

            def _group_order_key(item):
                name = item[0]
                for idx, key in enumerate(GROUP_FACTORY_ORDER):
                    if key in name:
                        return (idx, name)
                return (len(GROUP_FACTORY_ORDER), name)

            group_dirs = sorted(factory_dirs, key=_group_order_key)
            print(f"集团报告工厂顺序: {[n for n, _ in group_dirs]}")

            # 生成制造厂模板：每个工厂一份
            print("\n" + "=" * 50)
            print(f"生成制造厂模板... 共 {len(factory_dirs)} 个工厂")
            print("=" * 50)

            if not os.path.exists(FACTORY_TEMPLATE_PATH):
                return f"工厂模板未找到: {FACTORY_TEMPLATE_PATH}，请先将模板放到templates目录", 500

            factory_outputs = []
            for factory_name, factory_dir in factory_dirs:
                prs_factory, generated, found, _, _ = generate_report(
                    FACTORY_TEMPLATE_PATH, factory_dir, year, month, "广州制造厂模板",
                    skip_compression=True, factory=factory_name
                )
                safe_name = str(factory_name).replace('/', '_').replace('\\', '_')
                filename_factory = f"亚太事业部{safe_name}制造厂{year}年{month}月质量问题报告.pptx"
                output_path_factory = os.path.join(temp_dir, filename_factory)
                prs_factory.save(output_path_factory)
                factory_outputs.append({
                    'name': safe_name,
                    'filename': filename_factory,
                    'path': output_path_factory,
                })
                print(f"工厂模板保存完成 [{factory_name}]! 生成: {generated} / {found}")

            # 生成集团模板：按工厂顺序汇总所有图片
            print("\n" + "=" * 50)
            print("生成集团模板...")
            print("=" * 50)

            if not os.path.exists(GROUP_TEMPLATE_PATH):
                return f"集团模板未找到: {GROUP_TEMPLATE_PATH}，请先将模板放到templates目录", 500

            prs_group, total_generated_group, total_found_group, _, _ = generate_report(
                GROUP_TEMPLATE_PATH, images_dir, year, month, "集团模板",
                skip_compression=True, image_dirs=[d for _, d in group_dirs]
            )

            filename_group = f"亚太事业部工作质量问题{year}年{month}月报告.pptx"
            output_path_group = os.path.join(temp_dir, filename_group)
            prs_group.save(output_path_group)
            print(f"集团模板保存完成! 生成: {total_generated_group} / {total_found_group}")

            # 生成海外模板：所有工厂汇总，每页标题带工厂名
            print("\n" + "=" * 50)
            print("生成海外模板...")
            print("=" * 50)

            if not os.path.exists(OVERSEAS_TEMPLATE_PATH):
                return f"海外模板未找到: {OVERSEAS_TEMPLATE_PATH}，请先将模板放到templates目录", 500

            prs_overseas, total_generated_overseas, total_found_overseas, _, _ = generate_report(
                OVERSEAS_TEMPLATE_PATH, images_dir, year, month, "海外模板",
                skip_compression=True, factory_groups=[(n, d) for n, d in group_dirs]
            )

            filename_overseas = f"海外质安部月度会议-亚太事业部({year}年{month}月).pptx"
            output_path_overseas = os.path.join(temp_dir, filename_overseas)
            prs_overseas.save(output_path_overseas)
            print(f"海外模板保存完成! 生成: {total_generated_overseas} / {total_found_overseas}")

            print("\n" + "=" * 50)
            print("所有模板生成完成!")
            print("=" * 50)

            sys.stdout = old_stdout

            # 创建临时目录来存放文件
            download_dir = tempfile.mkdtemp(prefix='monthly_report_')
            import shutil
            import uuid

            # 生成唯一的ID
            download_id = str(uuid.uuid4())

            # 复制文件
            for item in factory_outputs:
                shutil.copy(item['path'], os.path.join(download_dir, item['filename']))
            shutil.copy(output_path_group, os.path.join(download_dir, filename_group))
            shutil.copy(output_path_overseas, os.path.join(download_dir, filename_overseas))

            # 写入前先清理过期下载目录，避免长期运行占满磁盘
            cleanup_expired_downloads()

            files_map = {f'factory_{i}': item['filename']
                         for i, item in enumerate(factory_outputs)}
            files_map['factory'] = factory_outputs[0]['filename']  # 兼容旧链接
            files_map['group'] = filename_group
            files_map['overseas'] = filename_overseas

            # 保存到全局字典，并记录创建时间用于 TTL 判定
            DOWNLOAD_DIRS[download_id] = {
                'dir': download_dir,
                'created_at': time.time(),
                'files': files_map
            }

            # 返回JSON
            from flask import jsonify
            files_response = {
                f'factory_{i}': {
                    'name': item['filename'],
                    'url': f'/download/{download_id}/factory_{i}'
                }
                for i, item in enumerate(factory_outputs)
            }
            files_response['group'] = {
                'name': filename_group,
                'url': f'/download/{download_id}/group'
            }
            files_response['overseas'] = {
                'name': filename_overseas,
                'url': f'/download/{download_id}/overseas'
            }
            return jsonify({
                'success': True,
                'download_id': download_id,
                'factory_cn': factory_outputs[0]['name'],
                'factories': [
                    {'key': f'factory_{i}', 'name': item['name'], 'filename': item['filename']}
                    for i, item in enumerate(factory_outputs)
                ],
                'files': files_response
            })
    
    except Exception as e:
        sys.stdout = old_stdout
        import traceback
        print(f"错误: {str(e)}")
        traceback.print_exc()
        return f"错误: {str(e)}", 500

# 全局字典，存储临时下载目录
DOWNLOAD_DIRS = {}

# 下载文件保留时长（秒），默认 24 小时；可通过环境变量 DOWNLOAD_TTL_HOURS 调整
DOWNLOAD_TTL_SECONDS = int(os.environ.get('DOWNLOAD_TTL_HOURS', '24')) * 3600
DOWNLOAD_DIR_PREFIX = 'monthly_report_'


def _remove_download_dir(download_id):
    """删除某个下载任务的临时目录，并从字典中移除"""
    info = DOWNLOAD_DIRS.pop(download_id, None)
    if info:
        folder = info.get('dir', '')
        if folder and os.path.isdir(folder):
            try:
                shutil.rmtree(folder)
            except Exception as e:
                print(f"清理下载目录失败 {folder}: {e}")


def cleanup_expired_downloads():
    """清理超过 TTL 的下载目录，返回清理数量"""
    now = time.time()
    expired = [did for did, info in list(DOWNLOAD_DIRS.items())
               if now - info.get('created_at', now) > DOWNLOAD_TTL_SECONDS]
    for did in expired:
        _remove_download_dir(did)
    return len(expired)


def cleanup_orphan_dirs():
    """服务启动时清理上次运行遗留的孤儿下载目录（重启后旧下载链接已失效）"""
    tmp_root = tempfile.gettempdir()
    active_dirs = {info.get('dir') for info in DOWNLOAD_DIRS.values()}
    removed = 0
    try:
        for name in os.listdir(tmp_root):
            if name.startswith(DOWNLOAD_DIR_PREFIX):
                path = os.path.join(tmp_root, name)
                if os.path.isdir(path) and path not in active_dirs:
                    try:
                        shutil.rmtree(path)
                        removed += 1
                    except Exception:
                        pass
    except Exception:
        pass
    if removed:
        print(f"启动时清理 {removed} 个遗留下载目录")


cleanup_orphan_dirs()

@app.route('/download/<download_id>/<file_type>')
def download_file(download_id, file_type):
    if download_id not in DOWNLOAD_DIRS:
        return "下载链接已过期，请重新生成报告", 404

    # TTL 校验：超过保留时长的链接失效，并顺带删除磁盘目录
    now = time.time()
    if now - DOWNLOAD_DIRS[download_id].get('created_at', now) > DOWNLOAD_TTL_SECONDS:
        _remove_download_dir(download_id)
        return "下载链接已过期，请重新生成报告", 404
    
    download_info = DOWNLOAD_DIRS[download_id]
    if file_type not in download_info['files']:
        return "文件不存在", 404
    
    filename = download_info['files'][file_type]
    file_path = os.path.join(download_info['dir'], filename)
    
    if not os.path.exists(file_path):
        return "文件不存在", 404
    
    return send_file(
        file_path,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
    )

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
