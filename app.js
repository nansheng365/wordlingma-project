document.addEventListener('DOMContentLoaded', function () {
    // 获取DOM元素
    const selectMainBtn = document.getElementById('selectMainBtn');
    const mainFileInput = document.getElementById('mainFileInput');
    const referenceList = document.getElementById('referenceList');


    const appendContentBtn = document.getElementById('appendContentBtn'); // 添加追加内容按钮
    const loadingIndicator = document.getElementById('loadingIndicator');
    const statusMessage = document.getElementById('statusMessage');

    const filesJsonDisplay = document.getElementById('filesJsonDisplay');
    const filesJsonContent = document.getElementById('filesJsonContent');


    // 存储主文件和引用文件信息
    // 主文档文件对象，用于存储用户选择的主DOCX文件
    document.mainFile = null;
    // 引用文件对象，用于存储用户选择的引用DOCX文件
    document.references = null;
    // 合并文件数组，存储用户选择用于合并的DOCX文件列表
    document.mergeFiles = [];
    // 引用文件数组，存储从主文档中解析出的引用文件信息及存在状态
    document.referenceFiles = [];
    // 缺失的引用文件数组，存储服务器上不存在需要用户上传的引用文件
    document.missingReferenceFiles = [];
    // 用户选择的引用文件数组，存储用户手动选择用于上传的引用文件
    document.userSelectedReferenceFiles = [];

    // 主文档选择按钮点击事件
    selectMainBtn.addEventListener('click', function () {
        mainFileInput.click();
    });

    // 主文档选择变更事件
    mainFileInput.addEventListener('change', function (e) {
        if (this.files.length > 0) {
            document.mainFile = this.files[0];  // 将mainFile保存为document的属性
            // 更新主文档显示
            const fileExists = updateMainFileDisplay();

            // 读取主文档内容并查找wordFile引用 clearAndUpdateFilesJson现在在readMainFileContent调用，避免竞态条件
            if (fileExists) readMainFileContent(document.mainFile);

            // 通过以上执行，可以了解到服务器data目录里是否有mainFile文件，
            // 以及mainFile所包含的引用文件是否存在等信息，
            // 根据这些信息先清空files.json内容，再更新文件列表。
            //clearAndUpdateFilesJson();

            // 注意：loadFilesJson现在在clearAndUpdateFilesJson中调用，避免竞态条件
            // loadFilesJson();
        }
    });




    // 追加内容按钮点击事件
    appendContentBtn.addEventListener('click', appendContentToFile);
    

    // 清空并更新files.json文件
    function clearAndUpdateFilesJson() {
        // 创建一个空的files数据对象
        const filesData = {
            mainfile: document.mainFile.name,
            appendfiles: []
        };

        // 如果存在引用文件，将它们添加到appendfiles数组中
        if (document.referenceFiles && document.referenceFiles.length > 0) {
            document.referenceFiles.forEach(refFile => {
                // 只添加存在的文件
                if (refFile.exists) {
                    filesData.appendfiles.push(refFile.fileName);
                }
            });
        }

        // 发送请求到服务器更新files.json
        fetch('/api/update-files-json', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(filesData)
        })
            .then(response => {
                if (!response.ok) {
                    throw new Error('更新files.json失败');
                }
                return response.json();
            })
            .then(data => {
                console.log('files.json更新成功:', data);
                // 添加延迟以避免竞态条件，然后加载更新后的files.json

                loadFilesJson();

            })
            .catch(error => {
                console.error('更新files.json时出错:', error);
                // 即使更新失败，也尝试加载现有文件

                loadFilesJson();

            });
    }

    // 引用文件选择变更事件
    const userReferenceFilesInput = document.getElementById('userReferenceFilesInput');
    userReferenceFilesInput.addEventListener('change', function (e) {
        if (this.files.length > 0) {
            // 保存用户选择的文件
            document.userSelectedReferenceFiles = Array.from(this.files);

            // 显示用户选择的文件列表
            displayUserSelectedFiles();
        }
    });

    // 读取主文档内容并查找wordFile引用
    function readMainFileContent(file) {
        const reader = new FileReader();
        reader.onload = function (e) {
            try {
                const zip = new JSZip();
                zip.loadAsync(e.target.result).then(function (zip) {
                    // 获取文档内容
                    return zip.file("word/document.xml").async("string");
                }).then(function (content) {
                    //   console.log('DOCX文件内容:', content);
                    // 从XML中提取纯文本并查找wordFile引用
                    findWordFileReferencesInXML(content);
                }).catch(function (err) {
                    console.error('解析DOCX文件时出错:', err);
                    //      referenceDisplay.style.display = 'none';
                });
            } catch (e) {
                console.error('读取文件时出错:', e);
                //     referenceDisplay.style.display = 'none';
            }
        };
        reader.readAsArrayBuffer(file);
    }

    // 从XML中提取纯文本并查找wordFile引用
    function findWordFileReferencesInXML(xmlContent) {
        try {
            // 使用DOMParser解析XML
            const parser = new DOMParser();
            const xmlDoc = parser.parseFromString(xmlContent, "text/xml");

            // 提取所有文本内容并查找wordFile引用
            document.references = findWordFileReferences(xmlDoc);
            console.log('纯文本内容:', document.references);
            // 显示结果
            displayWordFileReferences(document.references);
        } catch (e) {
            console.error('解析XML内容时出错:', e);
            //   referenceDisplay.style.display = 'none';
        }
    }

    // 在XML中查找wordFile引用（处理被分割的情况）
    function findWordFileReferences(xmlDoc) {
        const references = [];
        // 查找所有段落元素
        const paragraphs = xmlDoc.getElementsByTagName('w:p');

        // 遍历每个段落
        for (let i = 0; i < paragraphs.length; i++) {
            const paragraph = paragraphs[i];
            // 获取段落中的所有文本
            let paragraphText = '';

            // 查找段落中所有的文本元素
            const textElements = paragraph.getElementsByTagName('w:t');
            for (let j = 0; j < textElements.length; j++) {
                paragraphText += textElements[j].textContent;
            }
            console.log('段落文本:', paragraphText);
            // 在段落文本中查找wordFile引用
            const wordFileMatches = paragraphText.match(/wordFile[:：]([^\s]+)/g);
            if (wordFileMatches) {
                wordFileMatches.forEach(match => {
                    const fileName = match.replace(/wordFile[:：]/, '').trim();
                    if (fileName) {
                        references.push(fileName);
                    }
                });
            }
        }

        return references;
    }

    // 检查是否存在对应的.docx文件（通过后端API）
    async function checkDocxFiles(references) {
        try {
            const response = await fetch('/api/check-files', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({ references: references })
            });

            if (response.ok) {
                const results = await response.json();
                return results;
            } else {
                console.error('检查文件时出错:', response.status);
                // 如果后端请求失败，返回默认结果
                return references.map(ref => ({
                    fileName: ref,
                    exists: false
                }));
            }
        } catch (error) {
            console.error('网络请求失败:', error);
            // 如果网络请求失败，返回默认结果
            return references.map(ref => ({
                fileName: ref,
                exists: false
            }));
        }
    }

    // 显示找到的wordFile引用和文件状态
    window.displayWordFileReferences = async function (references) {
        if (references.length > 0) {
            //   referenceDisplay.style.display = 'block';
            referenceList.innerHTML = '';

            // 检查文件是否存在
            const fileCheckResults = await checkDocxFiles(references);
            console.log('文件状态:', fileCheckResults);
            // 存储引用文件信息，供后续上传使用
            document.referenceFiles = fileCheckResults;

            fileCheckResults.forEach(result => {
                const div = document.createElement('div');
                div.innerHTML = `
                    <span>${result.fileName}</span>
                    <span style="margin-left: 10px; color: ${result.exists ? 'green' : 'red'}">
                        (${result.exists ? '已找到' : '未找到'})
                    </span>
                    ${!result.exists ? `<span style="padding: 2px 8px; font-size: 12px; margin-left: 10px; background-color:rgb(104, 184, 107);" >请点击"上传引用文件到data目录"手动选择文件</span>` : `<button class="btn" style="padding: 2px 8px; font-size: 12px; margin-left: 10px;" onclick="delFileByName('${result.fileName}')">在服务器上删除此文件</button>`}
                `;
                referenceList.appendChild(div);


            });

            //假如result.exists为真，则调用后台将fileName写入files.json
            clearAndUpdateFilesJson();

            // 检查是否所有引用文件都已经存在，如果存在则激活合并按钮
            // 统一使用document.referenceFiles中的状态属性进行判断
            const allReferencesExist = document.referenceFiles.every(file => file.exists);
            if (allReferencesExist) {
                document.getElementById('appendContentBtn').disabled = false;

            }

            // 只要有文件未找到，就显示上传引用文件按钮
            // 统一使用document.referenceFiles中的状态属性进行判断
            const missingFiles = document.referenceFiles.filter(file => !file.exists);
            if (missingFiles.length > 0) {
                // 添加上传引用文件按钮
                const uploadRefFilesBtn = document.createElement('button');
                uploadRefFilesBtn.className = 'btn';
                uploadRefFilesBtn.textContent = '上传引用文件到data目录';
                uploadRefFilesBtn.style.marginTop = '10px';
                uploadRefFilesBtn.style.marginLeft = '10px';
                uploadRefFilesBtn.onclick = selectAndUploadReferenceFiles;
                referenceList.appendChild(uploadRefFilesBtn);
            }
        } else {
            //  document.getElementById('referenceFileList').style.display = 'none';
            document.getElementById('referenceList').innerHTML = '';
            filesJsonDisplay.style.display = 'none';
            showInformation(document.getElementById('referenceFileList'), `主文档无引用文件,请另选文件`);

        }
    }

    // 全局函数：根据文件名添加文件到合并列表
    window.selectFileByName = function (fileName) {
        // 这里可以实现添加文件到合并列表的逻辑
        // 由于浏览器安全限制，我们不能直接访问文件系统选择文件
        // 实际应用中，可能需要用户手动选择或通过后端提供文件下载
        showCenteredAlert(`请点击"上传引用文件到data目录"手动选择文件: ${fileName}`);
    };




    // 更新主文档显示
    window.updateMainFileDisplay = async function () {
        const FileIformation = document.getElementById('FileIformation');
        FileIformation.innerHTML = '';
        // 检查文件是否在服务器data目录中已存在
        let fileExists = false;
        if (document.mainFile) {
            try {
                const response = await fetch('/api/check-file-exists', {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json'
                    },
                    body: JSON.stringify({ fileName: document.mainFile.name })
                });

                if (response.ok) {
                    const result = await response.json();
                    fileExists = result.exists;
                }
            } catch (error) {
                console.error('检查文件是否存在时出错:', error);
            }

            const div = document.createElement('div');
            div.className = 'file-item';
            div.innerHTML = `
                <span>${document.mainFile.name}</span>
                ${fileExists ? '<span style="color: green; margin-left: 10px;">(已在data目录中存在)</span>' : '<span style="color: red; margin-left: 10px;">(未上传，需上传才能后续操作)</span>'}
                <button class="btn upload-btn" onclick="uploadMainFileToDataDir()">上传到data目录</button>
            `;
            FileIformation.appendChild(div);

            if (fileExists) {
                document.getElementById('referenceFileList').style.display = 'block';
            } else {
                document.getElementById('referenceFileList').style.display = 'none';
            }
        }
        return fileExists;
    }





    // 显示用户选择的文件列表
    function displayUserSelectedFiles() {
        const fileList = document.getElementById('selectedUserFilesList');
        fileList.innerHTML = '';

        document.userSelectedReferenceFiles.forEach(file => {
            const div = document.createElement('div');
            div.className = 'file-item';
            div.innerHTML = `<span>${file.name}</span>`;
            fileList.appendChild(div);
        });
    }

    // 追加内容到文件的函数
    async function appendContentToFile() {
        try {
            showLoading(true);
            showStatus('正在处理文档...', 'info');

            // 调用后端API追加内容
            const response = await fetch('/docx-append-file', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    appendText: "你好 nans！ 这是追加的内容。"
                })
            });

            if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
            }

            // 获取处理后的文件
            const blob = await response.blob();
            const fileName = 'appended_document.docx';

            // 下载文件
            saveAs(blob, fileName);

            showStatus('文档处理完成并已下载', 'success');
        } catch (error) {
            console.error('追加内容时出错:', error);
            showStatus('处理文档时出错: ' + error.message, 'error');
        } finally {
            showLoading(false);
        }
    }

    // 加载并显示files.json内容
    window.loadFilesJson = function () {
        let retries = 3;

        function attemptFetch() {
            fetch('data/files.json')
                .then(response => {
                    if (!response.ok) {
                        throw new Error('无法访问 data/files.json 文件');
                    }
                    return response.json();
                })
                .then(data => {

                    // 格式化JSON数据显示
                    filesJsonDisplay.style.display = 'block';
                    //    const filesJsonContent = document.getElementById('filesJsonContent');

                    filesJsonContent.textContent = JSON.stringify(data, null, 2);
                })
                .catch(error => {
                    retries--;
                    if (retries > 0) {
                        console.warn(`加载 files.json 失败，${500}ms 后重试，剩余重试次数: ${retries}`);
                        setTimeout(attemptFetch, 500);
                    } else {
                        console.error('加载 files.json 失败:', error);

                        filesJsonDisplay.style.display = 'block';
                        //      const filesJsonContent = document.getElementById('filesJsonContent');

                        filesJsonContent.textContent = '无法加载 files.json: ' + error.message;
                    }
                });
        }

        attemptFetch();
    }


    // 显示/隐藏加载指示器
    function showLoading(show) {
        loadingIndicator.classList.toggle('active', show);
    }

    // 显示状态消息
    function showStatus(message, type) {
        statusMessage.textContent = message;
        statusMessage.className = 'status-message status-' + (type === 'error' ? 'error' : 'success');
    }


});
// 将函数定义为全局可访问的函数
// 显示信息消息的函数
function showInformation(parentNode, message) {
    const statusDiv = document.createElement('div');
    statusDiv.className = 'status-message';
    statusDiv.innerHTML = `<p style="color: green;">${message}</p>`;
    parentNode.appendChild(statusDiv);

    // 3秒后自动移除提示
    setTimeout(() => {
        if (statusDiv.parentNode) {
            statusDiv.parentNode.removeChild(statusDiv);
        }
    }, 5000);
}

// 自定义居中提示框
function showCenteredAlert(message) {
    // 创建模态框元素
    const modal = document.createElement('div');
    modal.id = 'customAlertModal';
    modal.style.cssText = `
        position: fixed;
        z-index: 10000;
        left: 0;
        top: 0;
        width: 100%;
        height: 100%;
        background-color: rgba(0, 0, 0, 0.4);
        display: flex;
        justify-content: center;
        align-items: center;
    `;

    // 创建对话框内容
    const modalContent = document.createElement('div');
    modalContent.style.cssText = `
        background-color: #fefefe;
        padding: 20px;
        border: 1px solid #888;
        width: 80%;
        max-width: 500px;
        border-radius: 5px;
        box-shadow: 0 4px 8px 0 rgba(0, 0, 0, 0.2), 0 6px 20px 0 rgba(0, 0, 0, 0.19);
        text-align: center;
        position: relative;
    `;

    // 添加消息文本
    const messageElement = document.createElement('p');
    messageElement.textContent = message;
    messageElement.style.marginTop = '0';

    // 添加确认按钮
    const button = document.createElement('button');
    button.textContent = '确定';
    button.className = 'btn';
    button.style.cssText = `
        margin-top: 20px;
        padding: 10px 20px;
    `;

    // 添加关闭功能
    button.onclick = function() {
        document.body.removeChild(modal);
    };

    modalContent.appendChild(messageElement);
    modalContent.appendChild(button);
    modal.appendChild(modalContent);
    document.body.appendChild(modal);
}

// 自定义居中确认框
function showCenteredConfirm(message) {
    return new Promise((resolve) => {
        // 创建模态框元素
        const modal = document.createElement('div');
        modal.id = 'customConfirmModal';
        modal.style.cssText = `
            position: fixed;
            z-index: 10000;
            left: 0;
            top: 0;
            width: 100%;
            height: 100%;
            background-color: rgba(0, 0, 0, 0.4);
            display: flex;
            justify-content: center;
            align-items: center;
        `;

        // 创建对话框内容
        const modalContent = document.createElement('div');
        modalContent.style.cssText = `
            background-color: #fefefe;
            padding: 20px;
            border: 1px solid #888;
            width: 80%;
            max-width: 500px;
            border-radius: 5px;
            box-shadow: 0 4px 8px 0 rgba(0, 0, 0, 0.2), 0 6px 20px 0 rgba(0, 0, 0, 0.19);
            text-align: center;
            position: relative;
        `;

        // 添加消息文本
        const messageElement = document.createElement('p');
        messageElement.textContent = message;
        messageElement.style.marginTop = '0';

        // 添加按钮容器
        const buttonContainer = document.createElement('div');
        buttonContainer.style.cssText = `
            margin-top: 20px;
        `;

        // 添加确认按钮
        const confirmButton = document.createElement('button');
        confirmButton.textContent = '确定';
        confirmButton.className = 'btn';
        confirmButton.style.cssText = `
            margin: 0 10px;
            padding: 10px 20px;
        `;

        // 添加取消按钮
        const cancelButton = document.createElement('button');
        cancelButton.textContent = '取消';
        cancelButton.className = 'btn btn-secondary';
        cancelButton.style.cssText = `
            margin: 0 10px;
            padding: 10px 20px;
        `;

        // 确认按钮事件处理
        confirmButton.onclick = function() {
            document.body.removeChild(modal);
            resolve(true);
        };

        // 取消按钮事件处理
        cancelButton.onclick = function() {
            document.body.removeChild(modal);
            resolve(false);
        };

        buttonContainer.appendChild(confirmButton);
        buttonContainer.appendChild(cancelButton);
        modalContent.appendChild(messageElement);
        modalContent.appendChild(buttonContainer);
        modal.appendChild(modalContent);
        document.body.appendChild(modal);
    });
}

// 添加上传主文档到data目录的功能
async function uploadMainFileToDataDir() {
    if (!document.mainFile) {
        showCenteredAlert('请先选择主文档');
        return;
    }

    try {
        // 首先将文件保存到服务器
        const arrayBuffer = await document.mainFile.arrayBuffer();

        const response = await fetch('/api/upload-main-file', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/octet-stream',
                'X-Filename': document.mainFile.name
            },
            body: arrayBuffer
        });

        if (response.ok) {
            const result = await response.json();
            console.log(result);
            //   showCenteredAlert('主文档上传成功');
            updateMainFileDisplay();
            // 显示文件引用
            displayWordFileReferences(document.references);

            // 显示上传成功提示
            showInformation(document.getElementById('mainFileList'), `文件 ${document.mainFile.name} 已成功上传到data目录，files.json已创建/初始化更新`);
            document.getElementById('referenceFileList').style.display = 'block';
            //////////

            /*
                        // 显示上传成功提示
                        const mainFileList = document.getElementById('mainFileList');
                        const statusDiv = document.createElement('div');
                        statusDiv.className = 'status-message';
                        statusDiv.innerHTML = `<p style="color: green;">文件 ${document.mainFile.name} 已成功上传到data目录，files.json已创建/更新</p>`;
                        mainFileList.appendChild(statusDiv);
            
                        // 3秒后自动移除提示
                        setTimeout(() => {
                            if (statusDiv.parentNode) {
                                statusDiv.parentNode.removeChild(statusDiv);
                            }
                        }, 3000);
                        */

        } else {
            const errorText = await response.text();
            showCenteredAlert('上传失败: ' + errorText);
        }
    } catch (error) {
        console.error('上传出错:', error);
        showCenteredAlert('上传过程中出现错误: ' + error.message);
    }
}

// 选择并上传引用文件
function selectAndUploadReferenceFiles() {
    if (!document.referenceFiles || document.referenceFiles.length === 0) {
        showCenteredAlert('没有引用文件需要上传');
        return;
    }

    // 过滤出服务器上不存在的文件
    const missingFiles = document.referenceFiles.filter(file => !file.exists);
    if (missingFiles.length === 0) {
        showCenteredAlert('所有引用文件在服务器上都已存在，无需上传');
        return;
    }

    // 保存缺失的文件列表
    document.missingReferenceFiles = missingFiles;

    // 显示模态对话框
    showReferenceFileDialog(missingFiles);

}

// 显示引用文件选择对话框
function showReferenceFileDialog(missingFiles) {
    const modal = document.getElementById('referenceFileDialog');
    const missingFilesList = document.getElementById('missingFilesList');

    // 清空之前的内容
    missingFilesList.innerHTML = '';

    // 显示缺失的文件列表
    missingFiles.forEach(file => {
        const div = document.createElement('div');
        div.className = 'missing-file-item';
        div.innerHTML = `
            <span>${file.fileName}</span>
            <span style="color: red;">(未找到)</span>
        `;
        missingFilesList.appendChild(div);
    });

    // 清空用户已选择的文件列表
    document.getElementById('selectedUserFilesList').innerHTML = '';
    document.userSelectedReferenceFiles = [];

    // 显示模态对话框
    modal.style.display = 'block';
}

// 关闭引用文件选择对话框
function closeReferenceFileDialog() {
    const modal = document.getElementById('referenceFileDialog');
    modal.style.display = 'none';
}

// 显示用户选择的文件列表
function displayUserSelectedFiles() {
    const selectedFilesList = document.getElementById('selectedUserFilesList');
    selectedFilesList.innerHTML = '<h4>已选择的文件：</h4>';

    document.userSelectedReferenceFiles.forEach(file => {
        const div = document.createElement('div');
        div.className = 'file-item';
        div.innerHTML = `
            <span>${file.name}</span>
        `;
        selectedFilesList.appendChild(div);
    });
}

// 确认并上传引用文件
async function confirmAndUploadReferenceFiles() {
    if (document.userSelectedReferenceFiles.length === 0) {
        showCenteredAlert('请先选择要上传的文件');
        return;
    }

    // 验证用户选择的文件是否匹配缺失的引用文件
    const validFiles = await validateSelectedFiles();
    if (!validFiles) {
        return;
    }

    try {
        // 创建FormData对象用于上传文件
        const formData = new FormData();

        // 将选中的文件添加到FormData
        document.userSelectedReferenceFiles.forEach(file => {
            formData.append('referenceFiles', file);
        });

        // 添加主文件名信息
        if (document.mainFile) {
            formData.append('mainFileName', document.mainFile.name);
        }

        // 添加缺失的文件名列表
        const missingFileNames = document.missingReferenceFiles.map(file => file.fileName);
        formData.append('missingFileNames', JSON.stringify(missingFileNames));

        // 发送请求到服务器，上传引用文件
        const response = await fetch('/api/upload-missing-reference-files', {
            method: 'POST',
            body: formData
        });

        if (response.ok) {
            const result = await response.json();
            //  showCenteredAlert(`引用文件上传成功！\n${result.message}`);

            // 关闭模态对话框
            closeReferenceFileDialog();

            // 更新引用文件列表中的状态显示
            console.log('document.references', document.references);
            displayWordFileReferences(document.references);
            /*
            const referenceItems = document.getElementById('referenceList').children;
            // 遍历所有引用文件项
            for (let i = 0; i < referenceItems.length; i++) {
                const item = referenceItems[i];
                // 查找文件名元素
                const fileNameSpan = item.querySelector('span:first-child');
                if (fileNameSpan) {
                    const fileName = fileNameSpan.textContent;
                    // 检查这个文件是否是刚刚上传的文件之一
                    if (document.userSelectedReferenceFiles.some(file => file.name === fileName)) {
                        // 更新document.referenceFiles中对应文件的存在状态
                        const referenceFile = document.referenceFiles.find(file => file.fileName === fileName);
                        if (referenceFile) {
                            referenceFile.exists = true;
                        }

                        // 更新状态显示为"已找到"
                        const statusSpan = item.querySelector('span:nth-child(2)');
                        if (statusSpan) {
                            statusSpan.textContent = '(已找到)';
                            statusSpan.style.color = 'green';
                        }
                        // 移除"添加"按钮（如果存在）
                        const addButton = item.querySelector('button');
                        if (addButton) {
                            item.removeChild(addButton);
                        }
                    }
                }
            }
*/
            // 检查是否所有引用文件都已上传，如果是则激活合并按钮
            // 统一使用document.referenceFiles中的状态属性进行判断
            const allReferencesExist = document.referenceFiles.every(file => file.exists);

            if (allReferencesExist) {
                // 激活合并文档按钮
                document.getElementById('appendContentBtn').disabled = false;

            }

            // 显示上传成功提示
            const referenceList = document.getElementById('referenceList');
            showInformation(referenceList, `<p style="color: green;">引用文件已成功上传到data目录，files.json已更新</p>`);
            /*
                        const referenceListElement = document.getElementById('referenceList');
                        const statusDiv = document.createElement('div');
                        statusDiv.className = 'status-message';
                        statusDiv.innerHTML = `<p style="color: green;">引用文件已成功上传到data目录，files.json已更新</p>`;
                        referenceListElement.appendChild(statusDiv);
            
                        // 3秒后自动移除提示
                        setTimeout(() => {
                            if (statusDiv.parentNode) {
                                statusDiv.parentNode.removeChild(statusDiv);
                            }
                        }, 3000);
            */

        } else {
            const errorText = await response.text();
            showCenteredAlert('上传失败: ' + errorText);
        }
    } catch (error) {
        console.error('上传引用文件出错:', error);
        showCenteredAlert('上传过程中出现错误: ' + error.message);
    }
}

// 验证用户选择的文件是否匹配缺失的引用文件
async function validateSelectedFiles() {
    const selectedFileNames = document.userSelectedReferenceFiles.map(file => file.name);
    const missingFileNames = document.missingReferenceFiles.map(file => file.fileName);

    // 检查是否所有选择的文件名都在缺失文件列表中
    const invalidFiles = selectedFileNames.filter(name => !missingFileNames.includes(name));
    if (invalidFiles.length > 0) {
        showCenteredAlert(`以下文件不在缺失文件列表中：${invalidFiles.join(', ')}\n请重新选择正确的文件。`);
        return false;
    }

    // 检查是否所有缺失的文件都有对应的选中文件
    const unselectedFiles = missingFileNames.filter(name => !selectedFileNames.includes(name));
    if (unselectedFiles.length > 0) {
        const confirmResult = await showCenteredConfirm(`以下文件仍未选择：${unselectedFiles.join(', ')}\n是否继续上传已选择的文件？`);
        if (!confirmResult) {
            return false;
        }
    }

    return true;
}


// 删除服务器上的指定文件
async function delFileByName(fileName) {
    try {
        const response = await fetch('/api/delete-file', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({ fileName: fileName })
        });

        if (response.ok) {
            const result = await response.json();
            //   showCenteredAlert(`文件 ${fileName} 删除成功！`);
            // 显示删除成功提示
            const referenceList = document.getElementById('referenceList');
            showInformation(referenceList, `文件 ${fileName} 删除成功！`);

            displayWordFileReferences(document.references);

            /*
                        // 重新加载files.json显示
                        loadFilesJson();
            
                        // 如果这是主文件，需要更新主文件显示
                        if (document.mainFile && document.mainFile.name === fileName) {
                            // 移除主文件显示
                            document.mainFile = null;
                            const FileIformation = document.getElementById('FileIformation');
                            FileIformation.innerHTML = '<div class="placeholder">未选择文件</div>';
                            // 禁用合并按钮
                            document.getElementById('appendContentBtn').disabled = true;
                        }
            
                        // 如果这是合并文件之一，从合并文件列表中移除
                        if (document.mergeFiles) {
                            document.mergeFiles = document.mergeFiles.filter(file => file.name !== fileName);
                            //  updateMergeFilesDisplay();
                        }
            
                        // 如果这是引用文件，更新引用文件状态
                        if (document.referenceFiles) {
                            const referenceFile = document.referenceFiles.find(file => file.fileName === fileName);
                            if (referenceFile) {
                                referenceFile.exists = false;
                                // 更新引用文件列表中的显示
                                const referenceItems = document.getElementById('referenceList').children;
                                for (let i = 0; i < referenceItems.length; i++) {
                                    const item = referenceItems[i];
                                    const fileNameSpan = item.querySelector('span:first-child');
                                    if (fileNameSpan && fileNameSpan.textContent === fileName) {
                                        const statusSpan = item.querySelector('span:nth-child(2)');
                                        if (statusSpan) {
                                            statusSpan.textContent = '(未找到)';
                                            statusSpan.style.color = 'red';
                                        }
                                        // 添加"添加"按钮（如果不存在）
                                        const addButton = item.querySelector('button');
                                        if (!addButton) {
                                            const newAddButton = document.createElement('button');
                                            newAddButton.className = 'btn';
                                            newAddButton.style.padding = '2px 8px';
                                            newAddButton.style.fontSize = '12px';
                                            newAddButton.style.marginLeft = '10px';
                                            newAddButton.textContent = '添加';
                                            newAddButton.onclick = () => selectFileByName(fileName);
                                            item.appendChild(newAddButton);
                                        }
                                        break;
                                    }
                                }
                            }
                        }
            */

        } else {
            const error = await response.text();
            showCenteredAlert(`删除文件失败: ${error}`);
        }
    } catch (error) {
        console.error('删除文件时出错:', error);
        showCenteredAlert(`删除文件时出错: ${error.message}`);
    }
}
