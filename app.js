let judgesData1 = [];
let judgesData2 = [];
let candidatesData = [];
let selectedFields = {};
let matchResults = [];
let workloadStats = [];

document.addEventListener('DOMContentLoaded', function() {
    document.getElementById('dataFile').addEventListener('change', handleDataUpload);
    document.getElementById('failureStrategy').addEventListener('change', toggleFailureStrategy);
    
    updateStrictRulesOptions();
    
    const dataUpload = document.getElementById('dataUpload');
    
    dataUpload.addEventListener('dragover', (e) => {
        e.preventDefault();
        dataUpload.classList.add('dragover');
    });
    dataUpload.addEventListener('dragleave', () => {
        dataUpload.classList.remove('dragover');
    });
    dataUpload.addEventListener('drop', (e) => {
        e.preventDefault();
        dataUpload.classList.remove('dragover');
        const files = e.dataTransfer.files;
        if (files.length > 0) {
            document.getElementById('dataFile').files = files;
            handleDataUpload({ target: { files } });
        }
    });
    
    dataUpload.addEventListener('click', (e) => {
        if (e.target.classList.contains('upload-btn')) {
            document.getElementById('dataFile').click();
        }
    });
});

function toggleFailureStrategy() {
    const panel = document.getElementById('failureStrategyPanel');
    panel.classList.toggle('active', document.getElementById('failureStrategy').checked);
}

function handleDataUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            
            const sheet1Name = workbook.SheetNames.find(s => s.includes('评委表1') || s === 'Sheet1');
            const sheet2Name = workbook.SheetNames.find(s => s.includes('评委表2') || s === 'Sheet2');
            const sheet3Name = workbook.SheetNames.find(s => s.includes('候选人') || s === 'Sheet3');
            
            if (!sheet1Name) {
                alert('未找到评委表1工作表');
                return;
            }
            if (!sheet2Name) {
                alert('未找到评委表2工作表');
                return;
            }
            if (!sheet3Name) {
                alert('未找到候选人表工作表');
                return;
            }
            
            judgesData1 = parseSheet(workbook.Sheets[sheet1Name]);
            judgesData2 = parseSheet(workbook.Sheets[sheet2Name]);
            candidatesData = parseSheet(workbook.Sheets[sheet3Name]);
            
            document.getElementById('uploadStatus').textContent = `已上传 - 评委表1: ${judgesData1.length}人, 评委表2: ${judgesData2.length}人, 候选人: ${candidatesData.length}人`;
            document.getElementById('uploadStatus').className = 'status-badge status-success';
        } catch (error) {
            alert('读取Excel文件失败: ' + error.message);
        }
    };
    reader.readAsArrayBuffer(file);
}

function parseSheet(sheet) {
    const json = XLSX.utils.sheet_to_json(sheet, { header: 1 });
    if (json.length < 2) return [];
    
    const headers = json[0].map(h => String(h).trim());
    const data = [];
    
    for (let i = 1; i < json.length; i++) {
        const row = {};
        let hasData = false;
        for (let j = 0; j < headers.length; j++) {
            row[headers[j]] = json[i][j];
            if (json[i][j] !== undefined && json[i][j] !== null && String(json[i][j]).trim() !== '') {
                hasData = true;
            }
        }
        if (hasData) {
            data.push(row);
        }
    }
    
    return data;
}

function renderPreview(containerId, data) {
    const container = document.getElementById(containerId);
    if (data.length === 0) {
        container.innerHTML = '<div class="info-text">暂无数据</div>';
        return;
    }
    
    const headers = Object.keys(data[0]);
    const displayData = data.slice(0, 5);
    
    let html = '<table class="data-table"><thead><tr>';
    headers.forEach(h => {
        html += `<th>${h}</th>`;
    });
    html += '</tr></thead><tbody>';
    
    displayData.forEach(row => {
        html += '<tr>';
        headers.forEach(h => {
            html += `<td>${row[h] || ''}</td>`;
        });
        html += '</tr>';
    });
    
    if (data.length > 5) {
        html += `<tr><td colspan="${headers.length}" style="text-align: center; color: #666;">... 还有 ${data.length - 5} 条记录</td></tr>`;
    }
    
    html += '</tbody></table>';
    container.innerHTML = html;
}

function addRuleRow(tableType) {
    const containerId = tableType === 'judges1' ? 'rulesContainer1' : 'rulesContainer2';
    const prefix = tableType === 'judges1' ? 'judge1' : 'judge2';
    const container = document.getElementById(containerId);
    const rowCount = container.children.length;
    
    if (rowCount >= 10) {
        alert('最多只能添加10条匹配规则');
        return;
    }
    
    const tableNum = tableType === 'judges1' ? '1' : '2';
    const ruleRow = document.createElement('div');
    ruleRow.className = 'rule-row';
    ruleRow.innerHTML = `
        <div class="rule-index">${tableNum}-${rowCount + 1}</div>
        <div class="tag-select-wrapper">
            <div class="tag-select-tags" id="${prefix}Tags_${rowCount}" onclick="toggleDropdown('${prefix}Dropdown_${rowCount}')"><span class="tag-select-placeholder">请选择字段</span></div>
            <div class="tag-select-dropdown" id="${prefix}Dropdown_${rowCount}">
                <input type="text" class="tag-select-search" placeholder="搜索字段..." oninput="filterOptions('${prefix}Dropdown_${rowCount}', this.value)">
                <div class="tag-select-option" data-value="组织1" onclick="toggleOption('${prefix}', ${rowCount}, '组织1')">组织1</div>
                <div class="tag-select-option" data-value="组织2" onclick="toggleOption('${prefix}', ${rowCount}, '组织2')">组织2</div>
                <div class="tag-select-option" data-value="方向A类别1" onclick="toggleOption('${prefix}', ${rowCount}, '方向A类别1')">方向A类别1</div>
                <div class="tag-select-option" data-value="方向A类别2" onclick="toggleOption('${prefix}', ${rowCount}, '方向A类别2')">方向A类别2</div>
                <div class="tag-select-option" data-value="方向A类别3" onclick="toggleOption('${prefix}', ${rowCount}, '方向A类别3')">方向A类别3</div>
                <div class="tag-select-option" data-value="方向A类别4" onclick="toggleOption('${prefix}', ${rowCount}, '方向A类别4')">方向A类别4</div>
                <div class="tag-select-option" data-value="方向A类别5" onclick="toggleOption('${prefix}', ${rowCount}, '方向A类别5')">方向A类别5</div>
                <div class="tag-select-option" data-value="方向B类别1" onclick="toggleOption('${prefix}', ${rowCount}, '方向B类别1')">方向B类别1</div>
                <div class="tag-select-option" data-value="方向B类别2" onclick="toggleOption('${prefix}', ${rowCount}, '方向B类别2')">方向B类别2</div>
                <div class="tag-select-option" data-value="方向B类别3" onclick="toggleOption('${prefix}', ${rowCount}, '方向B类别3')">方向B类别3</div>
                <div class="tag-select-option" data-value="方向B类别4" onclick="toggleOption('${prefix}', ${rowCount}, '方向B类别4')">方向B类别4</div>
                <div class="tag-select-option" data-value="方向B类别5" onclick="toggleOption('${prefix}', ${rowCount}, '方向B类别5')">方向B类别5</div>
                <div class="tag-select-option" data-value="语言1" onclick="toggleOption('${prefix}', ${rowCount}, '语言1')">语言1</div>
                <div class="tag-select-option" data-value="语言2" onclick="toggleOption('${prefix}', ${rowCount}, '语言2')">语言2</div>
                <div class="tag-select-option" data-value="级别" onclick="toggleOption('${prefix}', ${rowCount}, '级别')">级别</div>
                <div class="tag-select-option" data-value="时区" onclick="toggleOption('${prefix}', ${rowCount}, '时区')">时区</div>
                <div class="tag-select-option" data-value="评委" onclick="toggleOption('${prefix}', ${rowCount}, '评委')">评委</div>
            </div>
            <button class="tag-select-toggle" onclick="toggleDropdown('${prefix}Dropdown_${rowCount}')">▼</button>
        </div>
        <select class="rule-select condition-select" id="${prefix}Condition_${rowCount}">
            <option value="equals">等于</option>
            <option value="notEquals">不等于</option>
            <option value="contains">包含</option>
            <option value="notContains">不包含</option>
            <option value="greaterThan">大于</option>
            <option value="lessThan">小于</option>
            <option value="greaterOrEqual">大于等于</option>
            <option value="lessOrEqual">小于等于</option>
        </select>
        <div class="tag-select-wrapper">
            <div class="tag-select-tags" id="candidate${prefix.slice(-1)}Tags_${rowCount}" onclick="toggleDropdown('candidate${prefix.slice(-1)}Dropdown_${rowCount}')"><span class="tag-select-placeholder">请选择字段</span></div>
            <div class="tag-select-dropdown" id="candidate${prefix.slice(-1)}Dropdown_${rowCount}">
                <input type="text" class="tag-select-search" placeholder="搜索字段..." oninput="filterOptions('candidate${prefix.slice(-1)}Dropdown_${rowCount}', this.value)">
                <div class="tag-select-option" data-value="候选人" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '候选人')">候选人</div>
                <div class="tag-select-option" data-value="组织1" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '组织1')">组织1</div>
                <div class="tag-select-option" data-value="组织2" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '组织2')">组织2</div>
                <div class="tag-select-option" data-value="方向A类别1" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '方向A类别1')">方向A类别1</div>
                <div class="tag-select-option" data-value="方向A类别2" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '方向A类别2')">方向A类别2</div>
                <div class="tag-select-option" data-value="方向B类别1" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '方向B类别1')">方向B类别1</div>
                <div class="tag-select-option" data-value="方向B类别2" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '方向B类别2')">方向B类别2</div>
                <div class="tag-select-option" data-value="语言1" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '语言1')">语言1</div>
                <div class="tag-select-option" data-value="语言2" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '语言2')">语言2</div>
                <div class="tag-select-option" data-value="时区" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '时区')">时区</div>
                <div class="tag-select-option" data-value="直属上级" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '直属上级')">直属上级</div>
                <div class="tag-select-option" data-value="级别" onclick="toggleOption('candidate${prefix.slice(-1)}', ${rowCount}, '级别')">级别</div>
            </div>
            <button class="tag-select-toggle" onclick="toggleDropdown('candidate${prefix.slice(-1)}Dropdown_${rowCount}')">▼</button>
        </div>
        <button class="rule-add-btn" onclick="addRuleRow('${tableType}')">+</button>
    `;
    
    const firstBtn = container.querySelector('.rule-add-btn');
    if (firstBtn) {
        firstBtn.classList.remove('rule-add-btn');
        firstBtn.classList.add('rule-remove-btn');
        firstBtn.innerHTML = '×';
        firstBtn.setAttribute('onclick', `removeRuleRow('${tableType}', 0)`);
    }
    
    container.appendChild(ruleRow);
    
    updateStrictRulesOptions();
}

function removeRuleRow(tableType, index) {
    const containerId = tableType === 'judges1' ? 'rulesContainer1' : 'rulesContainer2';
    const prefix = tableType === 'judges1' ? 'judge1' : 'judge2';
    const tableNum = tableType === 'judges1' ? '1' : '2';
    const container = document.getElementById(containerId);
    
    if (container.children.length <= 1) {
        alert('至少保留一条规则');
        return;
    }
    
    container.removeChild(container.children[index]);
    
    const rows = container.children;
    for (let i = index; i < rows.length; i++) {
        const row = rows[i];
        row.innerHTML = row.innerHTML.replace(new RegExp(`${prefix}Dropdown_\\d+`, 'g'), `${prefix}Dropdown_${i}`);
        row.innerHTML = row.innerHTML.replace(new RegExp(`${prefix}Tags_\\d+`, 'g'), `${prefix}Tags_${i}`);
        row.innerHTML = row.innerHTML.replace(new RegExp(`${prefix}Condition_\\d+`, 'g'), `${prefix}Condition_${i}`);
        row.innerHTML = row.innerHTML.replace(new RegExp(`${prefix}Candidate_\\d+`, 'g'), `${prefix}Candidate_${i}`);
        row.innerHTML = row.innerHTML.replace(new RegExp(`candidate${prefix.slice(-1)}Dropdown_\\d+`, 'g'), `candidate${prefix.slice(-1)}Dropdown_${i}`);
        row.innerHTML = row.innerHTML.replace(new RegExp(`candidate${prefix.slice(-1)}Tags_\\d+`, 'g'), `candidate${prefix.slice(-1)}Tags_${i}`);
        row.innerHTML = row.innerHTML.replace(/removeRuleRow\('[^']+', \d+\)/g, `removeRuleRow('${tableType}', ${i})`);
        row.innerHTML = row.innerHTML.replace(/addRuleRow\('[^']+'\)/g, `addRuleRow('${tableType}')`);
        row.innerHTML = row.innerHTML.replace(/toggleDropdown\('[^']+'\)/g, (match) => {
            const parts = match.match(/toggleDropdown\('([^']+)_(\d+)'\)/);
            if (parts) {
                return `toggleDropdown('${parts[1]}_${i}')`;
            }
            return match;
        });
        row.innerHTML = row.innerHTML.replace(/toggleOption\('([^']+)', \d+, '([^']+)'\)/g, `toggleOption('$1', ${i}, '$2')`);
        row.innerHTML = row.innerHTML.replace(/filterOptions\('([^']+)', this\.value\)/g, `filterOptions('$1', this.value)`);
        
        const indexDiv = row.querySelector('.rule-index');
        if (indexDiv) {
            indexDiv.textContent = `${tableNum}-${i + 1}`;
        }
    }
    
    const lastBtn = container.lastElementChild.querySelector('.rule-add-btn, .rule-remove-btn');
    if (lastBtn) {
        lastBtn.classList.remove('rule-remove-btn');
        lastBtn.classList.add('rule-add-btn');
        lastBtn.innerHTML = '+';
        lastBtn.setAttribute('onclick', `addRuleRow('${tableType}')`);
    }
    
    updateStrictRulesOptions();
}

function updateStrictRulesOptions() {
    const optionsDiv = document.getElementById('strictRulesOptions');
    const currentValues = document.getElementById('strictRules').value.split(',').filter(v => v);
    
    let optionsHtml = '';
    
    const container1 = document.getElementById('rulesContainer1');
    if (container1) {
        for (let i = 0; i < container1.children.length; i++) {
            const index = `1-${i + 1}`;
            const isSelected = currentValues.includes(index);
            optionsHtml += `<div class="tag-select-option ${isSelected ? 'selected' : ''}" data-value="${index}" onclick="toggleStrictRule('${index}')">${index}</div>`;
        }
    }
    
    const container2 = document.getElementById('rulesContainer2');
    if (container2) {
        for (let i = 0; i < container2.children.length; i++) {
            const index = `2-${i + 1}`;
            const isSelected = currentValues.includes(index);
            optionsHtml += `<div class="tag-select-option ${isSelected ? 'selected' : ''}" data-value="${index}" onclick="toggleStrictRule('${index}')">${index}</div>`;
        }
    }
    
    optionsDiv.innerHTML = optionsHtml;
}

function toggleStrictRule(value) {
    const input = document.getElementById('strictRules');
    const tagsDiv = document.getElementById('strictRulesTags');
    const dropdown = document.getElementById('strictRulesDropdown');
    
    let values = input.value.split(',').filter(v => v);
    const idx = values.indexOf(value);
    
    if (idx > -1) {
        values.splice(idx, 1);
    } else {
        values.push(value);
        values.sort((a, b) => {
            const aParts = a.split('-').map(Number);
            const bParts = b.split('-').map(Number);
            if (aParts[0] !== bParts[0]) return aParts[0] - bParts[0];
            return aParts[1] - bParts[1];
        });
    }
    
    input.value = values.join(',');
    
    if (values.length === 0) {
        tagsDiv.innerHTML = '<span class="tag-select-placeholder">请选择规则序号</span>';
    } else {
        let tagsHtml = '';
        const displayValues = values.slice(0, 3);
        const remaining = values.length - displayValues.length;
        
        displayValues.forEach(v => {
            tagsHtml += `<span class="tag-select-tag">${v} <span class="tag-remove" onclick="toggleStrictRule('${v}')">×</span></span>`;
        });
        
        if (remaining > 0) {
            tagsHtml += `<span class="tag-select-tag">+${remaining}</span>`;
        }
        
        tagsDiv.innerHTML = tagsHtml;
    }
    
    updateStrictRulesOptions();
    dropdown.classList.remove('show');
}

function toggleDropdown(dropdownId) {
    const dropdown = document.getElementById(dropdownId);
    dropdown.classList.toggle('show');
}

document.addEventListener('click', function(e) {
    document.querySelectorAll('.tag-select-dropdown').forEach(dropdown => {
        if (dropdown.classList.contains('show') && !dropdown.contains(e.target) && !e.target.classList.contains('tag-select-toggle') && !e.target.classList.contains('tag-select-tags')) {
            dropdown.classList.remove('show');
        }
    });
});

function filterOptions(dropdownId, keyword) {
    const dropdown = document.getElementById(dropdownId);
    const options = dropdown.querySelectorAll('.tag-select-option');
    options.forEach(opt => {
        if (keyword === '' || opt.textContent.includes(keyword)) {
            opt.style.display = 'block';
        } else {
            opt.style.display = 'none';
        }
    });
}

function toggleOption(type, index, value) {
    const key = `${type}_${index}`;
    if (!selectedFields[key]) {
        selectedFields[key] = [];
    }
    
    const idx = selectedFields[key].indexOf(value);
    if (idx > -1) {
        selectedFields[key].splice(idx, 1);
    } else {
        selectedFields[key].push(value);
    }
    
    updateTags(type, index);
    
    const dropdown = document.getElementById(type === 'judge1' || type === 'judge2' ? `${type}Dropdown_${index}` : `candidate${type.slice(-1)}Dropdown_${index}`);
    dropdown.classList.remove('show');
}

function updateTags(type, index) {
    const key = `${type}_${index}`;
    const tags = selectedFields[key] || [];
    const tagsId = type === 'judge1' || type === 'judge2' ? `${type}Tags_${index}` : `candidate${type.slice(-1)}Tags_${index}`;
    const tagsContainer = document.getElementById(tagsId);
    
    tagsContainer.innerHTML = '';
    
    if (tags.length === 0) {
        tagsContainer.innerHTML = '<span class="tag-select-placeholder">请选择字段</span>';
        return;
    }
    
    const maxVisible = 3;
    const visibleTags = tags.slice(0, maxVisible);
    const remaining = tags.length - maxVisible;
    
    visibleTags.forEach(tag => {
        const tagElement = document.createElement('span');
        tagElement.className = 'tag-select-tag';
        tagElement.innerHTML = `${tag} <span class="tag-remove" onclick="removeOption('${type}', ${index}, '${tag}')">×</span>`;
        tagsContainer.appendChild(tagElement);
    });
    
    if (remaining > 0) {
        const moreElement = document.createElement('span');
        moreElement.className = 'tag-select-tag';
        moreElement.style.background = '#999';
        moreElement.textContent = `+${remaining}`;
        tagsContainer.appendChild(moreElement);
    }
    
    const dropdownId = type === 'judge1' || type === 'judge2' ? `${type}Dropdown_${index}` : `candidate${type.slice(-1)}Dropdown_${index}`;
    const options = document.querySelectorAll(`#${dropdownId} .tag-select-option`);
    options.forEach(opt => {
        if (tags.includes(opt.dataset.value)) {
            opt.classList.add('selected');
        } else {
            opt.classList.remove('selected');
        }
    });
}

function removeOption(type, index, value) {
    const key = `${type}_${index}`;
    if (selectedFields[key]) {
        const idx = selectedFields[key].indexOf(value);
        if (idx > -1) {
            selectedFields[key].splice(idx, 1);
            updateTags(type, index);
        }
    }
}

function getRules() {
    const rules = [];
    
    const container1 = document.getElementById('rulesContainer1');
    for (let i = 0; i < container1.children.length; i++) {
        const judgeFields = selectedFields[`judge1_${i}`] || [];
        const condition = document.getElementById(`judge1Condition_${i}`).value;
        const candidateFields = selectedFields[`candidate1_${i}`] || [];
        
        if (judgeFields.length > 0 && candidateFields.length > 0) {
            rules.push({ judgeTable: 'judges1', judgeFields, condition, candidateFields });
        }
    }
    
    const container2 = document.getElementById('rulesContainer2');
    for (let i = 0; i < container2.children.length; i++) {
        const judgeFields = selectedFields[`judge2_${i}`] || [];
        const condition = document.getElementById(`judge2Condition_${i}`).value;
        const candidateFields = selectedFields[`candidate2_${i}`] || [];
        
        if (judgeFields.length > 0 && candidateFields.length > 0) {
            rules.push({ judgeTable: 'judges2', judgeFields, condition, candidateFields });
        }
    }
    
    return rules;
}

function executeRematch() {
    const rematchBtn = document.getElementById('rematchBtn');
    const matchResultTitle = document.querySelector('.match-result h3');
    
    rematchBtn.innerHTML = '<span class="spinner"></span>重新匹配中';
    rematchBtn.classList.add('loading');
    rematchBtn.disabled = true;
    
    setTimeout(() => {
        executeMatch(true);
        
        rematchBtn.innerHTML = '重新匹配';
        rematchBtn.classList.remove('loading');
        rematchBtn.disabled = false;
        
        if (matchResultTitle) {
            matchResultTitle.innerHTML = '✅ 重新匹配完成';
        }
    }, 100);
}

function executeMatch(isRematch = false) {
    if (judgesData1.length === 0 || judgesData2.length === 0) {
        alert('请先上传评委表');
        return;
    }
    if (candidatesData.length === 0) {
        alert('请先上传候选人表');
        return;
    }
    
    const rules = getRules();
    
    if (rules.length === 0) {
        alert('请至少设置一条匹配规则');
        return;
    }
    
    const config = {
        judge1Count: parseInt(document.getElementById('judge1Count').value) || 3,
        judge2Count: parseInt(document.getElementById('judge2Count').value) || 3,
        judge1MaxLoad: parseInt(document.getElementById('judge1MaxLoad').value) || 10,
        judge2MaxLoad: parseInt(document.getElementById('judge2MaxLoad').value) || 10,
        levelProximity: document.getElementById('levelProximity').checked,
        loadBalance: document.getElementById('loadBalance').checked,
        failureStrategy: document.getElementById('failureStrategy').checked,
        failureMode: document.querySelector('input[name="failureMode"]:checked')?.value || 'strict',
        strictRules: document.getElementById('strictRules').value.split(',').map(s => s.trim()).filter(n => n)
    };
    
    
    
    matchResults = [];
    workloadStats = {};
    
    const judge1Workload = {};
    const judge2Workload = {};
    
    judgesData1.forEach(j => {
        judge1Workload[j.评委 || j.组织1] = 0;
    });
    judgesData2.forEach(j => {
        judge2Workload[j.评委 || j.组织1] = 0;
    });
    
    let candidateIndex = 0;
    candidatesData.forEach(candidate => {
        const candidateName = candidate.候选人 || candidate.组织1;
        console.log(`\n=== 处理候选人 ${candidateIndex + 1}: ${candidateName} ===`);
        candidateIndex++;
        const matchedJudges1 = findMatchingJudges(candidate, judgesData1, rules, config, judge1Workload, config.judge1MaxLoad, 'judges1');
        const matchedJudges2 = findMatchingJudges(candidate, judgesData2, rules, config, judge2Workload, config.judge2MaxLoad, 'judges2');
        
        matchedJudges1.forEach(j => {
            const name = j.评委 || j.组织1;
            judge1Workload[name]++;
            workloadStats[name] = (workloadStats[name] || 0) + 1;
        });
        
        matchedJudges2.forEach(j => {
            const name = j.评委 || j.组织1;
            judge2Workload[name]++;
            workloadStats[name] = (workloadStats[name] || 0) + 1;
        });
        
        const result = {
            ...candidate,
            '候选人评委表1评委': matchedJudges1.slice(0, config.judge1Count).map(j => j.评委 || j.组织1),
            '候选人评委表2评委': matchedJudges2.slice(0, config.judge2Count).map(j => j.评委 || j.组织1)
        };
        
        for (let i = 0; i < config.judge1Count; i++) {
            result[`候选人评委表1评委${i + 1}`] = result['候选人评委表1评委'][i] || '';
        }
        for (let i = 0; i < config.judge2Count; i++) {
            result[`候选人评委表2评委${i + 1}`] = result['候选人评委表2评委'][i] || '';
        }
        
        delete result['候选人评委表1评委'];
        delete result['候选人评委表2评委'];
        
        matchResults.push(result);
    });
    
    showMatchResult(config);
    
    const usedJudges = Object.keys(workloadStats);
    const totalJudges = judgesData1.length + judgesData2.length;
    const unusedJudges = totalJudges - usedJudges.length;
    const usageRate = ((usedJudges.length / totalJudges) * 100).toFixed(1);
    
    console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
    console.log('          🎯 评委匹配统计报告');
    console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
    console.log(`  总评委数:        ${totalJudges} 人`);
    console.log(`  使用评委数:      ${usedJudges.length} 人`);
    console.log(`  未使用评委数:    ${unusedJudges} 人`);
    console.log(`  评委使用率:      ${usageRate}%`);
    console.log(`  候选人总数:      ${candidatesData.length} 人`);
    console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
    
    if (unusedJudges > 0) {
        console.log(`\n⚠️  未使用的评委可能原因：`);
        console.log(`  1. 不满足严格匹配规则`);
        console.log(`  2. 达到最大评审数量限制`);
        console.log(`  3. 方向/领域不匹配`);
    }
}

function findMatchingJudges(candidate, judges, rules, config, workload, maxLoad, tableType) {
    const applicableRules = rules.filter(r => !r.judgeTable || r.judgeTable === tableType);
    const candidateName = candidate.候选人 || candidate.组织1;
    
    
    
    if (applicableRules.length === 0) {
        return selectJudgesByLoad(judges, workload, maxLoad, tableType === 'judges1' ? config.judge1Count : config.judge2Count);
    }
    
    let qualified = [];
    
    if (!config.failureStrategy) {
        judges.forEach(judge => {
            const judgeName = judge.评委 || judge.组织1;
            if (workload[judgeName] >= maxLoad) return;
            
            let allPassed = true;
            for (const rule of applicableRules) {
                if (!checkRule(judge, candidate, rule)) {
                    allPassed = false;
                    break;
                }
            }
            
            if (allPassed) {
                qualified.push({
                    judge,
                    levelDiff: Math.abs((judge.级别 || 0) - (candidate.级别 || 0)),
                    currentLoad: workload[judgeName]
                });
            }
        });
        
        } else {
        judges.forEach(judge => {
            const judgeName = judge.评委 || judge.组织1;
            const currentLoad = workload[judgeName] || 0;
            
            if (currentLoad >= maxLoad) {
                return;
            }
            
            let score = 0;
            let passedRules = 0;
            let strictPassed = true;
            
            for (let idx = 0; idx < applicableRules.length; idx++) {
                const rule = applicableRules[idx];
                const ruleIndex = tableType === 'judges1' ? `1-${idx + 1}` : `2-${idx + 1}`;
                const isStrict = config.strictRules.includes(ruleIndex);
                const passed = checkRule(judge, candidate, rule);
                
                if (passed) {
                    passedRules++;
                    score += 10;
                } else {
                    score += 1;
                    if (isStrict) {
                        strictPassed = false;
                    }
                }
            }
            
            if (!strictPassed) {
                return;
            }
            
            const levelDiff = Math.abs((judge.级别 || 0) - (candidate.级别 || 0));
            score -= levelDiff * 2;
            
            qualified.push({
                judge,
                score,
                levelDiff,
                passedRules,
                totalRules: applicableRules.length,
                currentLoad
            });
        });
        
        qualified = qualified.filter(q => q.currentLoad < maxLoad);
        
        if (qualified.length === 0) {
            qualified = [];
            judges.forEach(judge => {
                const judgeName = judge.评委 || judge.组织1;
                const currentLoad = workload[judgeName] || 0;
                
                let score = 0;
                let passedRules = 0;
                let strictPassed = true;
                
                for (let idx = 0; idx < applicableRules.length; idx++) {
                    const rule = applicableRules[idx];
                    const ruleIndex = tableType === 'judges1' ? `1-${idx + 1}` : `2-${idx + 1}`;
                    const isStrict = config.strictRules.includes(ruleIndex);
                    const passed = checkRule(judge, candidate, rule);
                    
                    if (passed) {
                        passedRules++;
                        score += 10;
                    } else {
                        score += 1;
                        if (isStrict) {
                            strictPassed = false;
                        }
                    }
                }
                
                if (!strictPassed) {
                    return;
                }
                
                const levelDiff = Math.abs((judge.级别 || 0) - (candidate.级别 || 0));
                score -= levelDiff * 2;
                
                qualified.push({
                    judge,
                    score,
                    levelDiff,
                    passedRules,
                    totalRules: applicableRules.length,
                    currentLoad
                });
            });
        }
        
        qualified.sort((a, b) => {
            const aPassRate = a.passedRules / a.totalRules;
            const bPassRate = b.passedRules / b.totalRules;
            
            if (aPassRate !== bPassRate) {
                return bPassRate - aPassRate;
            }
            
            if (config.levelProximity && a.levelDiff !== b.levelDiff) {
                return a.levelDiff - b.levelDiff;
            }
            
            if (config.loadBalance && a.currentLoad !== b.currentLoad) {
                return a.currentLoad - b.currentLoad;
            }
            
            return b.score - a.score;
        });
    }
    
    if (!config.failureStrategy) {
        qualified.sort((a, b) => {
            if (config.levelProximity && a.levelDiff !== b.levelDiff) {
                return a.levelDiff - b.levelDiff;
            }
            if (config.loadBalance && a.currentLoad !== b.currentLoad) {
                return a.currentLoad - b.currentLoad;
            }
            return 0;
        });
    }
    
    const count = tableType === 'judges1' ? config.judge1Count : config.judge2Count;
    return qualified.slice(0, count).map(q => q.judge);
}

function selectJudgesByLoad(judges, workload, maxLoad, count) {
    const available = judges.filter(j => {
        const name = j.评委 || j.组织1;
        return (workload[name] || 0) < maxLoad;
    });
    
    if (available.length === 0) {
        return judges.slice(0, count);
    }
    
    available.sort((a, b) => {
        const aLoad = workload[a.评委 || a.组织1] || 0;
        const bLoad = workload[b.评委 || b.组织1] || 0;
        return aLoad - bLoad;
    });
    
    return available.slice(0, count);
}

function checkRule(judge, candidate, rule) {
    const { judgeFields, condition, candidateFields } = rule;
    const judgeName = judge.评委 || judge.组织1;
    const candidateName = candidate.候选人 || candidate.组织1;
    
    const judgeValues = new Set();
    for (const jf of judgeFields) {
        const v = String(judge[jf] || '').trim();
        if (v) judgeValues.add(v);
    }
    
    const candidateValues = new Set();
    for (const cf of candidateFields) {
        const v = String(candidate[cf] || '').trim();
        if (v) candidateValues.add(v);
    }
    
    console.log(`  检查评委 ${judgeName} vs 候选人 ${candidateName}`);
    console.log(`    评委字段值: [${Array.from(judgeValues).join(', ')}]`);
    console.log(`    候选人字段值: [${Array.from(candidateValues).join(', ')}]`);
    console.log(`    条件: ${condition}`);
    
    if (condition === 'contains') {
        for (const cv of candidateValues) {
            if (judgeValues.has(cv)) {
                console.log(`      ✓ 匹配成功: 候选人值 "${cv}" 存在于评委的值中`);
                return true;
            }
        }
        return false;
    }
    
    if (condition === 'notContains') {
        for (const cv of candidateValues) {
            if (judgeValues.has(cv)) {
                return false;
            }
        }
        return true;
    }
    
    for (const jf of judgeFields) {
        const judgeValue = String(judge[jf] || '');
        for (const cf of candidateFields) {
            const candidateValue = String(candidate[cf] || '');
            
            if (checkCondition(judgeValue, candidateValue, condition)) {
                return true;
            }
        }
    }
    
    return false;
}

function checkCondition(judgeValue, candidateValue, condition) {
    const jv = judgeValue.trim();
    const cv = candidateValue.trim();
    
    const jvNum = parseFloat(jv);
    const cvNum = parseFloat(cv);
    
    switch (condition) {
        case 'equals':
            return jv === cv;
        case 'notEquals':
            return jv !== cv;
        case 'contains':
            return jv.includes(cv);
        case 'notContains':
            return !jv.includes(cv);
        case 'greaterThan':
            return !isNaN(jvNum) && !isNaN(cvNum) && jvNum > cvNum;
        case 'lessThan':
            return !isNaN(jvNum) && !isNaN(cvNum) && jvNum < cvNum;
        case 'greaterOrEqual':
            return !isNaN(jvNum) && !isNaN(cvNum) && jvNum >= cvNum;
        case 'lessOrEqual':
            return !isNaN(jvNum) && !isNaN(cvNum) && jvNum <= cvNum;
        default:
            return false;
    }
}

function showMatchResult(config) {
    const resultDiv = document.getElementById('matchResult');
    resultDiv.style.display = 'block';
    
    const rematchBtn = document.getElementById('rematchBtn');
    const statusSpan = document.getElementById('matchStatus');
    
    if (rematchBtn.style.display === 'inline-block') {
        statusSpan.textContent = '✅ 重新匹配完成';
    } else {
        rematchBtn.style.display = 'inline-block';
        statusSpan.textContent = '✅ 匹配完成';
    }
    statusSpan.style.display = 'inline-block';
    
    setTimeout(() => {
        statusSpan.style.display = 'none';
    }, 3000);
    
    const totalCandidates = candidatesData.length;
    const totalJudges1 = judgesData1.length;
    const totalJudges2 = judgesData2.length;
    
    let matchedCount = 0;
    matchResults.forEach(r => {
        let hasMatch = false;
        for (let i = 0; i < config.judge1Count; i++) {
            if (r[`候选人评委表1评委${i + 1}`]) {
                hasMatch = true;
                break;
            }
        }
        for (let i = 0; i < config.judge2Count; i++) {
            if (r[`候选人评委表2评委${i + 1}`]) {
                hasMatch = true;
                break;
            }
        }
        if (hasMatch) matchedCount++;
    });
    
    const matchRate = ((matchedCount / totalCandidates) * 100).toFixed(1);
    
    document.getElementById('totalCandidates').textContent = totalCandidates;
    document.getElementById('totalJudges1').textContent = totalJudges1;
    document.getElementById('totalJudges2').textContent = totalJudges2;
    document.getElementById('matchRate').textContent = `${matchRate}%`;
    
    setupDownloads(config);
}

function setupDownloads(config) {
    const resultBtn = document.getElementById('downloadResult');
    const workloadBtn = document.getElementById('downloadWorkload');
    
    resultBtn.onclick = function(e) {
        e.preventDefault();
        downloadMatchResult(config);
    };
    
    workloadBtn.onclick = function(e) {
        e.preventDefault();
        downloadWorkloadStats();
    };
}

function downloadMatchResult(config) {
    const headers = [
        '候选人', '候选人组织1', '候选人组织2', '候选人直属上级',
        '候选人方向A类别1', '候选人方向A类别2', '候选人方向B类别1', '候选人方向B类别2',
        '候选人语言1', '候选人语言2', '候选人时区', '候选人级别'
    ];
    
    for (let i = 0; i < config.judge1Count; i++) {
        headers.push(`候选人评委表1评委${i + 1}`);
    }
    for (let i = 0; i < config.judge2Count; i++) {
        headers.push(`候选人评委表2评委${i + 1}`);
    }
    
    const data = matchResults.map(r => {
        const row = [];
        row.push(r.候选人 || '');
        row.push(r.组织1 || '');
        row.push(r.组织2 || '');
        row.push(r.直属上级 || '');
        row.push(r.方向A类别1 || '');
        row.push(r.方向A类别2 || '');
        row.push(r.方向B类别1 || '');
        row.push(r.方向B类别2 || '');
        row.push(r.语言1 || '');
        row.push(r.语言2 || '');
        row.push(r.时区 || '');
        row.push(r.级别 || '');
        
        for (let i = 0; i < config.judge1Count; i++) {
            row.push(r[`候选人评委表1评委${i + 1}`] || '');
        }
        for (let i = 0; i < config.judge2Count; i++) {
            row.push(r[`候选人评委表2评委${i + 1}`] || '');
        }
        
        return row;
    });
    
    data.unshift(headers);
    
    const worksheet = XLSX.utils.aoa_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, '匹配结果');
    
    XLSX.writeFile(workbook, '候选人评委匹配结果.xlsx');
}

function downloadWorkloadStats() {
    const data = [['评委', '评委工作量']];
    
    Object.entries(workloadStats).forEach(([name, count]) => {
        data.push([name, count]);
    });
    
    const worksheet = XLSX.utils.aoa_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, '工作量统计');
    
    XLSX.writeFile(workbook, '评委工作量统计结果.xlsx');
}