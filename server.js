const express = require('express');
const path = require('path');
const fs = require('fs').promises;
const JSZip = require('jszip');
const multer = require('multer');
const xml2js = require('xml2js');
const app = express();
const PORT = 3000;

// 配置multer用于处理文件上传
const storage = multer.memoryStorage(); // 将文件存储在内存中
const upload = multer({
    storage: storage,
    limits: {
        fileSize: 10 * 1024 * 1024, // 限制文件大小为10MB
    }
});

// 中间件
app.use(express.json());
app.use(express.static('.'));
app.use(express.urlencoded({ extended: true }));

// 添加处理原始二进制数据的中间件
app.use('/api/upload-main-file', express.raw({ type: 'application/octet-stream', limit: '50mb' }));

// 通用函数：创建文本段落
function createTextParagraph(text) {
    return {
        'w:p': [{
            '$': {
                'w14:paraId': '00000001',
                'w14:textId': '77777777',
                'w:rsidR': '00000000',
                'w:rsidRDefault': '00000000'
            },
            'w:pPr': [{
                'w:jc': [{
                    '$': { 'w:val': 'left' }
                }]
            }],
            'w:r': [{
                'w:rPr': [{
                    'w:rFonts': [{
                        '$': {
                            'w:ascii': 'Times New Roman',
                            'w:hAnsi': 'Times New Roman'
                        }
                    }],
                    'w:sz': [{
                        '$': { 'w:val': '21' }
                    }],
                    'w:szCs': [{
                        '$': { 'w:val': '21' }
                    }]
                }],
                'w:t': [{
                    '_': text,
                    '$': { 'xml:space': 'preserve' }
                }]
            }]
        }]
    };
}

// 通用函数：提取段落文本
function extractParagraphText(paragraph) {
    let text = '';
    if (paragraph['w:r']) {
        for (const run of paragraph['w:r']) {
            if (run['w:t']) {
                for (const t of run['w:t']) {
                    if (t['_']) {
                        text += t['_'];
                    } else if (typeof t === 'string') {
                        text += t;
                    }
                }
            }
        }
    }
    return text;
}

// 通用函数：在文档中插入文本
async function insertTextToDocument(mainFileBuffer, textContent, marker) {
    try {

        /*
        // 获取主目录下的data目录
        const mainDir = process.cwd();
        const dataDir = path.join(mainDir, 'data');
        const mainFilePath = path.join(dataDir, mainFileName);

        // 读取主文档内容
        const mainFileBuffer = await fs.readFile(mainFilePath);
*/
        // 使用JSZip处理DOCX文件（DOCX本质上是ZIP格式）
        const zip = new JSZip();
        const loadedZip = await zip.loadAsync(mainFileBuffer);

        // 读取document.xml文件
        const documentXmlPath = 'word/document.xml';
        const documentEntry = loadedZip.file(documentXmlPath);

        if (!documentEntry) {
            throw new Error('无法找到document.xml文件');
        }

        // 获取document.xml内容
        const documentXml = await documentEntry.async('string');

        // 使用xml2js解析XML内容
        const parser = new xml2js.Parser();
        const xmlDoc = await parser.parseStringPromise(documentXml);

        // 确保document和body元素存在
        if (!xmlDoc['w:document'] || !xmlDoc['w:document']['w:body']) {
            throw new Error('文档结构不正确');
        }

        const documentBody = xmlDoc['w:document']['w:body'][0];
        const paragraphs = documentBody['w:p'] || [];

        // 查找标记段落的索引
        let insertIndex = -1;

        // 遍历所有段落查找标记
        for (let i = 0; i < paragraphs.length; i++) {
            const paragraph = paragraphs[i];
            const paragraphText = extractParagraphText(paragraph);

            // 检查段落文本是否包含标记
            if (paragraphText.includes(marker)) {
                insertIndex = i;
                break;
            }
        }

        // 如果没有找到标记，则在文档末尾插入（原有逻辑）
        if (insertIndex === -1) {
            // 添加指定的文本内容
            const textParagraph = createTextParagraph(textContent);

            // 将文本段落添加到文档末尾
            documentBody['w:p'] = documentBody['w:p'] || [];
            documentBody['w:p'].push(textParagraph['w:p'][0]);
        } else {
            // 在标记位置后插入内容
            // 分割段落数组
            const beforeParagraphs = paragraphs.slice(0, insertIndex + 1); // 包含标记段落
            const afterParagraphs = paragraphs.slice(insertIndex + 1); // 标记段落之后的所有内容

            // 创建要插入的段落
            const insertParagraphs = [];

            // 添加指定的文本内容
            const textParagraph = createTextParagraph(textContent);

            insertParagraphs.push(textParagraph['w:p'][0]);

            // 重新组合段落：标记前的内容 + 插入的内容 + 标记后的内容
            documentBody['w:p'] = [...beforeParagraphs, ...insertParagraphs, ...afterParagraphs];
        }

        // 将修改后的XML转换回字符串
        const builder = new xml2js.Builder({
            headless: true, // 不添加XML声明，因为docx中已包含
            renderOpts: {
                'pretty': false // 不格式化输出，保持原始格式
            }
        });

        const modifiedXml = builder.buildObject(xmlDoc);

        // 更新zip中的document.xml文件
        loadedZip.file(documentXmlPath, modifiedXml);

        // 生成修改后的docx文件
        const modifiedDocxBuffer = await loadedZip.generateAsync({
            type: 'nodebuffer',
            compression: 'DEFLATE'
        });

        return modifiedDocxBuffer;
    } catch (error) {
        throw new Error('处理文件时出错: ' + error.message);
    }
}


// 通用函数：在文档中插入单个文件内容
async function insertSingleFileContent(mainFileBuffer, marker, appendFile) {
    try {
        // 创建ID映射表
        const idMapping = new Map();
        const docUniqueId = `doc_${Date.now()}_${Math.floor(Math.random() * 10000)}`;

        // 获取主目录下的data目录
        const mainDir = process.cwd();
        const dataDir = path.join(mainDir, 'data');
        /*       const mainFilePath = path.join(dataDir, mainFileName);
      
              // 读取主文档内容
              const mainFileBuffer = await fs.readFile(mainFilePath);
      */
        // 使用JSZip处理DOCX文件（DOCX本质上是ZIP格式）
        const zip = new JSZip();
        const loadedZip = await zip.loadAsync(mainFileBuffer);

        // 读取document.xml文件
        const documentXmlPath = 'word/document.xml';
        const documentEntry = loadedZip.file(documentXmlPath);

        if (!documentEntry) {
            throw new Error('无法找到document.xml文件');
        }

        // 获取document.xml内容
        const documentXml = await documentEntry.async('string');

        // 使用xml2js解析XML内容
        const parser = new xml2js.Parser();
        const xmlDoc = await parser.parseStringPromise(documentXml);

        // 确保document和body元素存在
        if (!xmlDoc['w:document'] || !xmlDoc['w:document']['w:body']) {
            throw new Error('文档结构不正确');
        }

        const documentBody = xmlDoc['w:document']['w:body'][0];
        const paragraphs = documentBody['w:p'] || [];

        // 查找标记段落的索引
        let insertIndex = -1;

        // 遍历所有段落查找标记
        for (let i = 0; i < paragraphs.length; i++) {
            const paragraph = paragraphs[i];
            const paragraphText = extractParagraphText(paragraph);

            // 检查段落文本是否包含标记
            if (paragraphText.includes(marker)) {
                //   console.log(`Found marker "${marker}" in paragraph ${i + 1}`);
                //   console.log(paragraphText);
                // 获取marker后的文字
                const markerText = paragraphText.split(marker)[1];
                //   console.log(`Marker text: ${markerText}`);
                // 提取appendFile文件名（去除扩展名）
                const appendFileNameWithoutExt = appendFile.replace(/\.[^/.]+$/, "");
                //  console.log(`Append file name without extension: ${appendFileNameWithoutExt}`);
                // 比对两个文件名是否相同
                if (markerText === appendFileNameWithoutExt) {
                    insertIndex = i;
                    break;
                }


            }
        }

        // 准备要插入的段落
        let insertParagraphs = [];

        // 处理要追加的文件
        try {
            console.log('正在处理追加文档:', appendFile);

            // 构建追加文档文件路径
            const appendFilePath = path.join(dataDir, appendFile);

            // 检查追加文档是否存在
            await fs.access(appendFilePath);

            // 读取追加文档内容
            const appendFileBuffer = await fs.readFile(appendFilePath);

            // 使用JSZip处理追加的DOCX文件
            const appendZip = new JSZip();
            const loadedAppendZip = await appendZip.loadAsync(appendFileBuffer);

            // 读取追加文档的document.xml文件
            const appendDocumentEntry = loadedAppendZip.file(documentXmlPath);

            if (appendDocumentEntry) {
                // 获取追加文档的document.xml内容
                const appendDocumentXml = await appendDocumentEntry.async('string');

                // 使用xml2js解析追加文档的XML内容
                const appendParser = new xml2js.Parser();
                const appendXmlDoc = await appendParser.parseStringPromise(appendDocumentXml);

                // 获取追加文档的段落内容
                if (appendXmlDoc['w:document'] &&
                    appendXmlDoc['w:document']['w:body'] &&
                    appendXmlDoc['w:document']['w:body'][0]['w:p']) {

                    const appendParagraphs = appendXmlDoc['w:document']['w:body'][0]['w:p'];

                    // 将追加文档的所有段落添加到插入段落中
                    insertParagraphs.push(...appendParagraphs);
                }
            }

/*
        const relsPath = 'word/_rels/document.xml.rels';

        const mainRelsEntry = loadedZip.file(relsPath);
        const mainRelsXml = await mainRelsEntry.async('string');
       let  mainRelsDoc = await new xml2js.Parser({ explicitArray: true }).parseStringPromise(mainRelsXml);
        console.log('mainRelsDoc::', mainRelsDoc.Relationships);
        console.log('mainRelsDocRelationship:', mainRelsDoc.Relationships.Relationship[0].$);
*/
            // 处理图片合并
            await handleImageMerge(loadedZip, loadedAppendZip, idMapping, docUniqueId);

            // 更新插入段落中的图片引用ID
            function updateImageReferences(node) {
                if (typeof node !== 'object' || node === null) return;

                // 处理所有关系属性（包括深层嵌套）
                if (node.$) {
                    // 处理r:embed（图片主要引用方式）
                    if (node.$['r:embed'] && idMapping.has(node.$['r:embed'])) {
                        node.$['r:embed'] = idMapping.get(node.$['r:embed']);
                    }
                    // 处理r:id（可能的嵌套引用）
                    if (node.$['r:id'] && idMapping.has(node.$['r:id'])) {
                        node.$['r:id'] = idMapping.get(node.$['r:id']);
                    }
                    // 处理r:link（图片链接引用）
                    if (node.$['r:link'] && idMapping.has(node.$['r:link'])) {
                        node.$['r:link'] = idMapping.get(node.$['r:link']);
                    }
                }

                // 递归处理所有子节点（包括数组和对象）
                Object.values(node).forEach(child => {
                    if (Array.isArray(child)) {
                        child.forEach(updateImageReferences);
                    } else if (typeof child === 'object' && child !== null) {
                        updateImageReferences(child);
                    }
                });
            }

            // 对所有插入的段落更新图片引用
            insertParagraphs.forEach(para => updateImageReferences(para));

            // 复制所有非目录文件到主文档中（除了关系文件，因为它们已经单独处理了）
            const allFiles = Object.keys(loadedAppendZip.files);
            for (const fileName of allFiles) {
                // 跳过目录和关系文件（图片文件已在handleImageMerge中处理）
                if (loadedAppendZip.files[fileName].dir ||
                    fileName === 'word/_rels/document.xml.rels') {
                    continue;
                }

                // 复制文件
                try {
                    const file = loadedAppendZip.file(fileName);
                    if (file) {
                        const fileContent = await file.async('nodebuffer');
                        loadedZip.file(fileName, fileContent);
                    }
                } catch (fileError) {
                    console.error(`处理文件 ${fileName} 时出错:`, fileError);
                }
            }

            // 根据是否找到标记决定插入位置
            if (insertIndex !== -1) {
                // 在标记位置后插入内容
                // 分割段落数组
                const beforeParagraphs = paragraphs.slice(0, insertIndex + 1); // 包含标记段落
                const afterParagraphs = paragraphs.slice(insertIndex + 1); // 标记段落之后的所有内容

                // 重新组合段落：标记前的内容 + 插入的内容 + 标记后的内容
                documentBody['w:p'] = [...beforeParagraphs, ...insertParagraphs, ...afterParagraphs];
            } else {
                // 未找到标记，将内容添加到文档末尾
                documentBody['w:p'] = documentBody['w:p'] || [];
                documentBody['w:p'].push(...insertParagraphs);
            }
        } catch (error) {
            console.error(`处理追加文件 ${appendFile} 时出错:`, error);
            throw new Error(`处理追加文件时出错: ${error.message}`);
        }

        // 将修改后的XML转换回字符串
        const builder = new xml2js.Builder({
            headless: true, // 不添加XML声明，因为docx中已包含
            renderOpts: {
                'pretty': false // 不格式化输出，保持原始格式
            }
        });

        const modifiedXml = builder.buildObject(xmlDoc);

        // 更新zip中的document.xml文件
        loadedZip.file(documentXmlPath, modifiedXml);

        // 生成修改后的docx文件
        const modifiedDocxBuffer = await loadedZip.generateAsync({
            type: 'nodebuffer',
            compression: 'DEFLATE'
        });

        return modifiedDocxBuffer;


    } catch (error) {
        throw new Error('处理文件时出错: ' + error.message);
    }
}

/**
 * 处理DOCX文件中的图片合并，确保图片引用正确并避免ID冲突
 * @param {Object} loadedZip - 主文档的JSZip实例
 * @param {Object} loadedAppendZip - 要合并的文档的JSZip实例
 * @param {Map} idMapping - ID映射表
 * @param {String} docUniqueId - 文档唯一标识符
 */
async function handleImageMerge(loadedZip, loadedAppendZip, idMapping, docUniqueId) {
    const relsPath = 'word/_rels/document.xml.rels';
    const mediaFolder = 'word/media/';

    // 确保media目录存在
    // 在JSZip中，目录是通过文件路径隐式创建的，不需要显式创建目录

    // 读取追加文档的关系文件
    const appendRelsEntry = loadedAppendZip.file(relsPath);
    if (!appendRelsEntry) return;

    const appendRelsXml = await appendRelsEntry.async('string');
    const appendRelsDoc = await new xml2js.Parser({ explicitArray: true }).parseStringPromise(appendRelsXml);

    // 读取主文档的关系文件
    let mainRelsDoc;
    const mainRelsEntry = loadedZip.file(relsPath);
    if (mainRelsEntry) {
        const mainRelsXml = await mainRelsEntry.async('string');
        mainRelsDoc = await new xml2js.Parser({ explicitArray: true }).parseStringPromise(mainRelsXml);
    } else {
   //     mainRelsDoc = { 'Relationships': { '$': { 'xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships' }, 'Relationship': [] } };
        mainRelsDoc = {  '$': { 'xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships' }, 'Relationship': []  };
   }
    /*
    console.log('mainRelsDoc',mainRelsDoc.Relationships);
    console.log(mainRelsDoc.Relationships.$);
    console.log(mainRelsDoc.Relationships.Relationship);
*/


  
    /*
      // 确保mainRelsDoc具有正确的结构
      if (!mainRelsDoc.Relationships) {
          mainRelsDoc.Relationships = { '$': { 'xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships' }, 'Relationship': [] };
      } else if (!mainRelsDoc.Relationships.$) {
          mainRelsDoc.Relationships.$ = { 'xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships' };
      } else if (!mainRelsDoc.Relationships.Relationship) {
          mainRelsDoc.Relationships.Relationship = [];
      } else if (!Array.isArray(mainRelsDoc.Relationships.Relationship)) {
          // 确保Relationship是数组格式
          mainRelsDoc.Relationships.Relationship = [];
      }
      */
    // 收集主文档中已存在的关系ID，以避免冲突
    const existingIds = new Set();
    if (mainRelsDoc.Relationships && Array.isArray(mainRelsDoc.Relationships.Relationship)) {
        mainRelsDoc.Relationships.Relationship.forEach(rel => {
            if (rel.$?.Id) existingIds.add(rel.$.Id);
        });
    }
    //      console.log(mainRelsDoc.Relationships);

    // 生成唯一关系ID的函数
    const getNewRelId = () => {
        let id = 1;
        while (existingIds.has(`rId${id}`)) id++;
        const newId = `rId${id}`;
        existingIds.add(newId);
        return newId;
    };

    // 处理图片关系
    if (appendRelsDoc.Relationships && appendRelsDoc.Relationships.Relationship) {
        for (const rel of appendRelsDoc.Relationships.Relationship) {
            if (rel.$?.Type && rel.$.Type.includes('image')) {
                const oldId = rel.$.Id;
                const oldTarget = rel.$.Target;

                if (!oldId || !oldTarget) continue;

                // 添加调试信息
                //   console.log('处理图片关系:', { oldId, oldTarget });
                // console.log('loadedAppendZip中的文件:', Object.keys(loadedAppendZip.files));

                // 生成新的唯一图片文件名
                const targetParts = oldTarget.split('/');
                const fileName = targetParts.pop();
                const fileExt = fileName.split('.').pop();
                const newFileName = `${docUniqueId}_${fileName}`;
                // 修复Target路径，应该是相对路径，不包含"word/"前缀
                const newTarget = `media/${newFileName}`;
                //  console.log('newTarget', newTarget);

                // 生成新的关系ID
                const newId = getNewRelId();
                /*   
                   // 确保Relationships和Relationship结构存在并且是数组
                   if (!mainRelsDoc.Relationships) {
                       mainRelsDoc.Relationships = { '$': { 'xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships' }, 'Relationship': [] };
                   } else if (!mainRelsDoc.Relationships.$) {
                       mainRelsDoc.Relationships.$ = { 'xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships' };
                   } else if (!mainRelsDoc.Relationships.Relationship) {
                       mainRelsDoc.Relationships.Relationship = [];
                   } else if (!Array.isArray(mainRelsDoc.Relationships.Relationship)) {
                       mainRelsDoc.Relationships.Relationship = [];
                   }
                   */
                // 添加新关系到主文档
                mainRelsDoc.Relationships.Relationship.push({
                    $: { ...rel.$, Id: newId, Target: newTarget }
                });

                // 记录ID映射
                idMapping.set(oldId, newId);

                // 复制图片文件 - 修复路径问题
                // 首先尝试使用oldTarget直接查找
                let imageFile = loadedAppendZip.file(oldTarget);

                // 如果找不到，尝试添加"word/"前缀（处理相对路径问题）
                if (!imageFile && !oldTarget.startsWith('word/')) {
                    const fullTargetPath = `word/${oldTarget}`;
                    //   console.log('尝试使用完整路径查找:', fullTargetPath);
                    imageFile = loadedAppendZip.file(fullTargetPath);
                }

                //  console.log('imageFile', imageFile);
                if (imageFile) {
                    const imageContent = await imageFile.async('nodebuffer');
                    // 修复图片文件路径，应该是"word/media/"开头，并使用与关系文件中一致的文件名
                    //  console.log('imageContent', imageContent);
                    loadedZip.file(`word/${newTarget}`, imageContent);
                } else {
                    console.log('无法找到图片文件:', oldTarget);
                }
            }
        }
    }

    // 保存更新后的关系文件
    const relsBuilder = new xml2js.Builder({
      //  rootName: 'Relationships',注释掉这两个参数，花费了我一天时间，针对的document.xml.rels 文件格式
      ///  xmldec: { version: '1.0', encoding: 'UTF-8' },
        renderOpts: { pretty: true }
    });
    loadedZip.file(relsPath, relsBuilder.buildObject(mainRelsDoc));
}

// API 路由：检查文件是否存在
app.post('/api/check-file-exists', async (req, res) => {
    try {
        const { fileName } = req.body;

        // 获取主目录下的data目录
        const mainDir = process.cwd();
        const dataDir = path.join(mainDir, 'data');

        // 读取data目录中的所有.docx文件
        const allFiles = await fs.readdir(dataDir);
        const docxFiles = allFiles.filter(file => file.endsWith('.docx'));

        // 检查文件是否存在于data目录中
        const exists = docxFiles.includes(fileName);

        res.json({ exists });
    } catch (error) {
        console.error('检查文件时出错:', error);
        res.status(500).json({ error: '服务器内部错误' });
    }
});




// 添加API端点用于更新files.json文件
app.post('/api/update-files-json', async (req, res) => {
    try {
        const { mainfile, appendfiles } = req.body;

        // 获取data目录路径
        const mainDir = process.cwd();
        const dataDir = path.join(mainDir, 'data');
        const filesJsonPath = path.join(dataDir, 'files.json');

        // 构建新的files.json数据
        const filesData = {
            mainfile: mainfile || '',
            appendfiles: appendfiles || []
        };

        // 确保data目录存在
        try {
            await fs.access(dataDir);
        } catch {
            await fs.mkdir(dataDir, { recursive: true });
        }

        // 写入数据到files.json
        await fs.writeFile(filesJsonPath, JSON.stringify(filesData, null, 2));

        // 添加一个小延迟确保文件完全写入
        await new Promise(resolve => setTimeout(resolve, 100));

        res.json({
            message: 'files.json更新成功',
            data: filesData
        });
    } catch (error) {
        console.error('更新files.json失败:', error);
        res.status(500).json({ error: '更新files.json失败: ' + error.message });
    }
});

// 上传缺失的引用文件到data目录的API
app.post('/api/upload-missing-reference-files', upload.array('referenceFiles'), async (req, res) => {
    try {
        // 获取上传的文件
        const files = req.files;
        const mainFileName = req.body.mainFileName || 'main.docx';
        const missingFileNames = JSON.parse(req.body.missingFileNames || '[]');

        if (!files || files.length === 0) {
            return res.status(400).json({ error: '没有上传任何文件' });
        }

        // 获取主目录和data目录路径
        const mainDir = process.cwd();
        const dataDir = path.join(mainDir, 'data');

        // 确保data目录存在
        try {
            await fs.access(dataDir);
        } catch {
            await fs.mkdir(dataDir, { recursive: true });
        }

        // 保存上传的文件到data目录
        const savedFiles = [];
        for (const file of files) {
            try {
                const filePath = path.join(dataDir, file.originalname);
                await fs.writeFile(filePath, file.buffer);
                savedFiles.push(file.originalname);
            } catch (error) {
                console.error(`保存文件 ${file.originalname} 失败:`, error);
            }
        }

        // 更新files.json文件，添加appendfiles属性
        const filesJsonPath = path.join(dataDir, 'files.json');
        let filesData = { mainfile: mainFileName };

        try {
            // 尝试读取现有的files.json
            const existingData = await fs.readFile(filesJsonPath, 'utf8');
            filesData = JSON.parse(existingData);
        } catch (error) {
            // 如果文件不存在或解析失败，使用默认数据
            console.log('files.json不存在，将创建新文件');
        }

        // 添加或更新appendfiles属性
        // 合并现有的appendfiles和新上传的文件
        const existingAppendFiles = filesData.appendfiles || [];
        filesData.appendfiles = [...new Set([...existingAppendFiles, ...savedFiles])]; // 去重合并

        // 写入更新后的数据
        await fs.writeFile(filesJsonPath, JSON.stringify(filesData, null, 2));

        res.json({
            message: '缺失的引用文件上传完成',
            uploadedFiles: savedFiles,
            missingFileNames: missingFileNames,
            filesJsonUpdated: true
        });
    } catch (error) {
        console.error('上传缺失引用文件失败:', error);
        res.status(500).json({ error: '上传缺失引用文件失败: ' + error.message });
    }
});

// API 路由：检查文件是否存在
app.post('/api/check-files', async (req, res) => {
    try {
        const { references } = req.body;

        // 获取主目录下的data目录
        const mainDir = process.cwd();
        const dataDir = path.join(mainDir, 'data');

        // 读取data目录中的所有.docx文件
        const allFiles = await fs.readdir(dataDir);
        const docxFiles = allFiles.filter(file => file.endsWith('.docx'));

        // 如果提供了references，则只检查这些文件
        if (references && references.length > 0) {
            // 检查每个引用的文件是否存在
            const results = [];
            for (const ref of references) {
                // 构造完整的文件名（添加.docx后缀，如果还没有的话）
                const fileName = ref.endsWith('.docx') ? ref : `${ref}.docx`;

                // 检查文件是否存在于目录中
                const exists = docxFiles.includes(fileName);
                results.push({
                    fileName: fileName,
                    exists: exists
                });
            }

            res.json(results);
        } else {
            // 如果没有提供references，返回所有docx文件
            const results = docxFiles.map(file => ({
                fileName: file,
                exists: true
            }));
            res.json(results);
        }
    } catch (error) {
        console.error('检查文件时出错:', error);
        res.status(500).json({ error: '服务器内部错误' });
    }
});




// 上传主文档到data目录的API
app.post('/api/upload-main-file', async (req, res) => {
    try {
        // 获取主目录和data目录路径
        const mainDir = process.cwd();
        const dataDir = path.join(mainDir, 'data');

        // 确保data目录存在
        try {
            await fs.access(dataDir);
        } catch {
            await fs.mkdir(dataDir, { recursive: true });
        }

        // 获取文件名
        const mainFileName = req.headers['x-filename'] || 'main.docx';

        // 将文件保存到data目录
        const filePath = path.join(dataDir, mainFileName);
        await fs.writeFile(filePath, req.body);

        // 创建或更新files.json文件并设置mainfile属性
        const filesJsonPath = path.join(dataDir, 'files.json');
        const filesData = {
            mainfile: mainFileName
        };

        await fs.writeFile(filesJsonPath, JSON.stringify(filesData, null, 2));

        res.json({
            message: '文件上传成功',
            mainfile: mainFileName
        });
    } catch (error) {
        console.error('上传主文档失败:', error);
        res.status(500).json({ error: '上传主文档失败: ' + error.message });
    }
});








// 添加处理追加内容到DOCX文件的API
app.post('/docx-append-file', async (req, res) => {
    try {
        // 读取服务器端的files.json文件
        const dataDir = path.join(process.cwd(), 'data');
        const filesJsonPath = path.join(dataDir, 'files.json');

        // 检查files.json是否存在
        try {
            await fs.access(filesJsonPath);
        } catch (error) {
            return res.status(404).send('配置文件files.json未找到');
        }

        // 读取files.json内容
        const filesData = await fs.readFile(filesJsonPath, 'utf8');
        const filesConfig = JSON.parse(filesData);

        // 获取主文档文件名
        const mainFileName = filesConfig.mainfile;
        if (!mainFileName) {
            return res.status(400).send('未指定主文档文件');
        }

        // 构建主文档文件路径
        const mainFilePath = path.join(dataDir, mainFileName);

        // 检查主文档是否存在
        try {
            await fs.access(mainFilePath);
        } catch (error) {
            return res.status(404).send('主文档文件未找到: ' + mainFileName);
        }


        // 读取主文档内容
        const mainFileBuffer = await fs.readFile(mainFilePath);
  /*      ////////////////
        // 读取主文档的关系文件
        const relsPath = 'word/_rels/document.xml.rels';
        let mainRelsDoc;
        const zip = new JSZip();
        const loadedZip = await zip.loadAsync(mainFileBuffer);
        const mainRelsEntry = loadedZip.file(relsPath);
        const mainRelsXml = await mainRelsEntry.async('string');
        mainRelsDoc = await new xml2js.Parser({ explicitArray: true }).parseStringPromise(mainRelsXml);
        console.log('mainRelsDoc::', mainRelsDoc.Relationships);
        console.log('mainRelsDocRelationship:', mainRelsDoc.Relationships.Relationship[0].$);
*/
        // 读取要追加的文本
        const appendText = req.body.appendText || "你好 nans！";
        try {

            let textDocxBuffer = await insertTextToDocument(mainFileBuffer, appendText, '请插入到这里');

            const appendFiles = filesConfig.appendfiles || [];
            console.log(appendFiles);
            // 使用 for...of 循环替代 forEach，确保异步操作按顺序执行
            for (const file of appendFiles) {
                textDocxBuffer = await insertSingleFileContent(textDocxBuffer, 'wordFile：', file);
            }

            const modifiedDocxBuffer = textDocxBuffer;
            // 设置响应头并发送文件
            res.setHeader('Content-Disposition', 'attachment; filename=appended_document.docx');
            res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
            res.send(modifiedDocxBuffer);

        } catch (error) {
            console.error('处理文件时出错:', error);
            res.status(500).send('处理文件时出错: ' + error.message);
        }



    } catch (error) {
        console.error('处理文件时出错:', error);
        res.status(500).send('处理文件时出错: ' + error.message);
    }
});

// 删除指定文件的API端点
app.post('/api/delete-file', async (req, res) => {
    try {
        const { fileName } = req.body;

        if (!fileName) {
            return res.status(400).json({ error: '文件名不能为空' });
        }

        // 获取data目录路径
        const dataDir = path.join(process.cwd(), 'data');
        const filePath = path.join(dataDir, fileName);

        // 检查文件是否存在
        try {
            await fs.access(filePath);
        } catch (error) {
            return res.status(404).json({ error: '文件不存在' });
        }

        // 删除文件
        await fs.unlink(filePath);

        // 如果删除的是主文件，更新files.json
        const filesJsonPath = path.join(dataDir, 'files.json');
        try {
            const filesData = await fs.readFile(filesJsonPath, 'utf8');
            const filesConfig = JSON.parse(filesData);

            // 如果删除的是主文件，清除mainfile配置
            if (filesConfig.mainfile === fileName) {
                delete filesConfig.mainfile;
                await fs.writeFile(filesJsonPath, JSON.stringify(filesConfig, null, 2));
            }

            // 如果删除的是追加文件，从appendfiles中移除
            if (filesConfig.appendfiles && filesConfig.appendfiles.includes(fileName)) {
                filesConfig.appendfiles = filesConfig.appendfiles.filter(file => file !== fileName);
                await fs.writeFile(filesJsonPath, JSON.stringify(filesConfig, null, 2));
            }
        } catch (error) {
            // files.json不存在或读取失败，不影响文件删除操作
            console.log('files.json处理失败:', error.message);
        }

        res.json({
            message: `文件 ${fileName} 删除成功`,
            fileName: fileName
        });
    } catch (error) {
        console.error('删除文件失败:', error);
        res.status(500).json({ error: '删除文件失败: ' + error.message });
    }
});

// 启动服务器
app.listen(PORT, () => {
    console.log(`服务器运行在 http://localhost:${PORT}`);
});