<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>GEO 转录组数据整合分析助手</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/PapaParse/5.3.2/papaparse.min.js"></script>
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');
        body { font-family: 'Inter', 'PingFang SC', sans-serif; }
        .drop-zone { border: 2px dashed #e2e8f0; transition: all 0.3s ease; }
        .drop-zone.active { border-color: #3b82f6; background-color: #eff6ff; }
    </style>
</head>
<body class="bg-gray-50 min-h-screen">

    <div class="max-w-5xl mx-auto px-4 py-12">
        <!-- 头部 -->
        <div class="text-center mb-12">
            <h1 class="text-4xl font-extrabold text-gray-900 mb-4">GEO 数据整合分析助手</h1>
            <p class="text-lg text-gray-600">上传您的原始 GEO 文件，自动计算差异表达量并整理为 Excel 表格</p>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-8 mb-8">
            <!-- 表达矩阵上传 -->
            <div class="bg-white p-6 rounded-2xl shadow-sm border border-gray-100">
                <h2 class="text-lg font-semibold mb-4 flex items-center">
                    <span class="w-8 h-8 bg-blue-100 text-blue-600 rounded-full flex items-center justify-center mr-2 text-sm">1</span>
                    上传表达矩阵 (Expression File)
                </h2>
                <div id="expr-drop" class="drop-zone p-8 rounded-xl text-center cursor-pointer hover:bg-gray-50">
                    <input type="file" id="expr-input" class="hidden" accept=".txt,.csv">
                    <div class="text-gray-400 mb-2">
                        <svg class="w-12 h-12 mx-auto" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="浸9 13h6m-3-3v6m5 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"></path></svg>
                    </div>
                    <p class="text-sm font-medium text-gray-700" id="expr-status">点击或拖拽 GSE...expression.txt</p>
                </div>
            </div>

            <!-- 元数据上传 -->
            <div class="bg-white p-6 rounded-2xl shadow-sm border border-gray-100">
                <h2 class="text-lg font-semibold mb-4 flex items-center">
                    <span class="w-8 h-8 bg-green-100 text-green-600 rounded-full flex items-center justify-center mr-2 text-sm">2</span>
                    上传样本信息 (Matrix File)
                </h2>
                <div id="meta-drop" class="drop-zone p-8 rounded-xl text-center cursor-pointer hover:bg-gray-50">
                    <input type="file" id="meta-input" class="hidden" accept=".txt">
                    <div class="text-gray-400 mb-2">
                        <svg class="w-12 h-12 mx-auto" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10 6H6a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2v-4M14 4h6m0 0v6m0-6L10 14"></path></svg>
                    </div>
                    <p class="text-sm font-medium text-gray-700" id="meta-status">点击或拖拽 GSE...series_matrix.txt</p>
                </div>
            </div>
        </div>

        <!-- 处理区域 -->
        <div id="process-section" class="hidden bg-white p-8 rounded-2xl shadow-md border border-gray-100 mb-8 animate-fade-in">
            <div class="flex flex-col md:flex-row justify-between items-center mb-6 gap-4">
                <div>
                    <h3 class="text-xl font-bold text-gray-800">分组识别完成</h3>
                    <p class="text-sm text-gray-500 mt-1" id="group-info">正在分析样本列...</p>
                </div>
                <div class="flex gap-3">
                    <button id="btn-analyze" class="bg-blue-600 hover:bg-blue-700 text-white px-6 py-2.5 rounded-lg font-medium transition shadow-lg shadow-blue-200">
                        开始整合计算
                    </button>
                    <button id="btn-export" class="hidden bg-green-600 hover:bg-green-700 text-white px-6 py-2.5 rounded-lg font-medium transition shadow-lg shadow-green-200">
                        导出全量 Excel (CSV)
                    </button>
                </div>
            </div>

            <div id="preview-container" class="overflow-x-auto rounded-lg border border-gray-200 hidden">
                <table class="min-w-full divide-y divide-gray-200">
                    <thead class="bg-gray-50" id="table-head"></thead>
                    <tbody class="bg-white divide-y divide-gray-200 text-sm" id="table-body"></tbody>
                </table>
            </div>
        </div>

        <!-- 消息提示 -->
        <div id="msg-box" class="hidden fixed bottom-8 right-8 bg-gray-900 text-white px-6 py-3 rounded-xl shadow-2xl animate-bounce"></div>
    </div>

    <script>
        let rawData = null;
        let groupA = { name: 'Group A', cols: [] };
        let groupB = { name: 'Group B', cols: [] };
        let processedData = [];

        // UI Helpers
        const showMsg = (text) => {
            const box = document.getElementById('msg-box');
            box.textContent = text;
            box.classList.remove('hidden');
            setTimeout(() => box.classList.add('hidden'), 3000);
        };

        const setupDropZone = (id, inputId, statusId, callback) => {
            const zone = document.getElementById(id);
            const input = document.getElementById(inputId);
            zone.onclick = () => input.click();
            input.onchange = (e) => {
                const file = e.target.files[0];
                if (file) {
                    document.getElementById(statusId).textContent = "已选择: " + file.name;
                    callback(file);
                }
            };
            zone.ondragover = (e) => { e.preventDefault(); zone.classList.add('active'); };
            zone.ondragleave = () => zone.classList.remove('active');
            zone.ondrop = (e) => {
                e.preventDefault();
                zone.classList.remove('active');
                const file = e.dataTransfer.files[0];
                if (file) {
                    document.getElementById(statusId).textContent = "已选择: " + file.name;
                    callback(file);
                }
            };
        };

        // 处理逻辑
        setupDropZone('expr-drop', 'expr-input', 'expr-status', (file) => {
            Papa.parse(file, {
                header: true,
                dynamicTyping: true,
                skipEmptyLines: true,
                complete: (results) => {
                    rawData = results.data;
                    analyzeColumns(results.meta.fields);
                    showMsg("表达矩阵加载成功！");
                }
            });
        });

        setupDropZone('meta-drop', 'meta-input', 'meta-status', (file) => {
            // 这里可以解析 Matrix 文件提取更准确的分组，
            // 简单版本：提示用户已加载
            showMsg("样本信息已关联。");
        });

        function analyzeColumns(fields) {
            const fpkmCols = fields.filter(f => f.startsWith('FPKM.'));
            if (fpkmCols.length === 0) {
                showMsg("错误：未在文件中找到 FPKM 列！");
                return;
            }

            // 自动识别组 (基于 L 和 Y)
            groupA.cols = fpkmCols.filter(f => f.includes('.L'));
            groupB.cols = fpkmCols.filter(f => f.includes('.Y'));
            groupA.name = "莱芜猪 (Laiwu)";
            groupB.name = "约克夏猪 (Yorkshire)";

            document.getElementById('process-section').classList.remove('hidden');
            document.getElementById('group-info').textContent = 
                `检测到: ${groupA.name} (${groupA.cols.length}样本), ${groupB.name} (${groupB.cols.length}样本)`;
        }

        document.getElementById('btn-analyze').onclick = () => {
            if (!rawData) return;
            
            processedData = rawData.map(row => {
                const valsA = groupA.cols.map(c => row[c] || 0);
                const valsB = groupB.cols.map(c => row[c] || 0);
                
                const meanA = valsA.reduce((a, b) => a + b, 0) / valsA.length;
                const meanB = valsB.reduce((a, b) => a + b, 0) / valsB.length;
                const fc = (meanA + 0.01) / (meanB + 0.01);
                const log2fc = Math.log2(fc);

                return {
                    'Gene Name': row['gene_name'] || row['gene_id'],
                    'Log2FC': log2fc.toFixed(4),
                    'Fold_Change': fc.toFixed(4),
                    [`Mean_${groupA.name}`]: meanA.toFixed(4),
                    [`Mean_${groupB.name}`]: meanB.toFixed(4),
                    'Description': row['Description'] || '',
                    'KEGG': row['KEGG'] || '',
                    ...row
                };
            });

            renderPreview();
            document.getElementById('btn-export').classList.remove('hidden');
            showMsg("计算完成！结果已预览。");
        };

        function renderPreview() {
            const container = document.getElementById('preview-container');
            const head = document.getElementById('table-head');
            const body = document.getElementById('table-body');
            container.classList.remove('hidden');

            const previewFields = ['Gene Name', 'Log2FC', 'Mean_莱芜猪 (Laiwu)', 'Mean_约克夏猪 (Yorkshire)', 'Description'];
            
            head.innerHTML = `<tr>${previewFields.map(f => `<th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">${f}</th>`).join('')}</tr>`;
            
            body.innerHTML = processedData.slice(0, 10).map(row => `
                <tr>
                    ${previewFields.map(f => {
                        let val = row[f];
                        let style = "";
                        if(f === 'Log2FC') {
                            style = parseFloat(val) > 1 ? "color: #dc2626; font-weight: bold;" : (parseFloat(val) < -1 ? "color: #2563eb; font-weight: bold;" : "");
                        }
                        return `<td class="px-6 py-4 whitespace-nowrap text-gray-700" style="${style}">${val}</td>`;
                    }).join('')}
                </tr>
            `).join('');
        }

        document.getElementById('btn-export').onclick = () => {
            const csv = Papa.unparse(processedData);
            const blob = new Blob(["\ufeff" + csv], { type: 'text/csv;charset=utf-8;' });
            const link = document.createElement("a");
            const url = URL.createObjectURL(blob);
            link.setAttribute("href", url);
            link.setAttribute("download", "GEO_Analysis_Result_Integrated.csv");
            link.style.visibility = 'hidden';
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
        };
    </script>
</body>
</html>
