// 전역 변수
let translationData = {};
let sheetNames = [];

// DOM 요소
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
const fileInfo = document.getElementById('fileInfo');
const fileName = document.getElementById('fileName');
const processFile = document.getElementById('processFile');
const mainContent = document.getElementById('mainContent');
const statsSection = document.getElementById('statsSection');

const searchInput = document.getElementById('searchInput');
const searchBtn = document.getElementById('searchBtn');
const searchResults = document.getElementById('searchResults');

const addForm = document.getElementById('addForm');
const newMeaningId = document.getElementById('newMeaningId');
const newKorean = document.getElementById('newKorean');
const newEnglish = document.getElementById('newEnglish');
const newJapanese = document.getElementById('newJapanese');
const sheetSelect = document.getElementById('sheetSelect');
const suggestions = document.getElementById('suggestions');

const checkDuplicate = document.getElementById('checkDuplicate');
const findSimilar = document.getElementById('findSimilar');
const exportJson = document.getElementById('exportJson');
const exportExcel = document.getElementById('exportExcel');

// 초기화
document.addEventListener('DOMContentLoaded', function() {
    initializeEventListeners();
});

function initializeEventListeners() {
    // 파일 업로드 이벤트
    uploadArea.addEventListener('click', () => fileInput.click());
    uploadArea.addEventListener('dragover', handleDragOver);
    uploadArea.addEventListener('drop', handleDrop);
    uploadArea.addEventListener('dragleave', handleDragLeave);
    
    fileInput.addEventListener('change', handleFileSelect);
    processFile.addEventListener('click', processExcelFile);
    
    // 검색 이벤트
    searchBtn.addEventListener('click', performSearch);
    searchInput.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') performSearch();
    });
    searchInput.addEventListener('input', handleSearchInput);
    
    // 폼 이벤트
    addForm.addEventListener('submit', handleAddSubmit);
    checkDuplicate.addEventListener('click', checkForDuplicate);
    findSimilar.addEventListener('click', findSimilarStrings);
    newMeaningId.addEventListener('input', handleMeaningIdInput);
    
    // 내보내기 이벤트
    exportJson.addEventListener('click', exportToJson);
    exportExcel.addEventListener('click', exportToExcel);
}

// 파일 드래그 앤 드롭 처리
function handleDragOver(e) {
    e.preventDefault();
    uploadArea.classList.add('dragover');
}

function handleDragLeave(e) {
    e.preventDefault();
    uploadArea.classList.remove('dragover');
}

function handleDrop(e) {
    e.preventDefault();
    uploadArea.classList.remove('dragover');
    
    const files = e.dataTransfer.files;
    if (files.length > 0) {
        handleFile(files[0]);
    }
}

function handleFileSelect(e) {
    const file = e.target.files[0];
    if (file) {
        handleFile(file);
    }
}

function handleFile(file) {
    if (!file.name.match(/\.(xlsx|xls)$/)) {
        showAlert('엑셀 파일(.xlsx, .xls)만 업로드 가능합니다.', 'error');
        return;
    }
    
    fileName.textContent = file.name;
    fileInfo.style.display = 'block';
    fileInput.file = file;
}

// 엑셀 파일 처리
function processExcelFile() {
    const file = fileInput.files[0];
    if (!file) return;
    
    showLoading(processFile);
    
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            
            translationData = {};
            sheetNames = workbook.SheetNames;
            
            // 각 시트의 데이터 처리
            workbook.SheetNames.forEach(sheetName => {
                const worksheet = workbook.Sheets[sheetName];
                const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                
                if (jsonData.length > 1) {
                    const headers = jsonData[0];
                    const meaningIdIndex = findColumnIndex(headers, ['meaningid', 'key', '키값']);
                    const koreanIndex = findColumnIndex(headers, ['korean', '한국어', '국문']);
                    const englishIndex = findColumnIndex(headers, ['english', '영어', '영문']);
                    const japaneseIndex = findColumnIndex(headers, ['japanese', '일본어', '일문']);
                    
                    if (meaningIdIndex !== -1) {
                        translationData[sheetName] = [];
                        
                        for (let i = 1; i < jsonData.length; i++) {
                            const row = jsonData[i];
                            if (row[meaningIdIndex]) {
                                translationData[sheetName].push({
                                    meaningId: row[meaningIdIndex] || '',
                                    korean: row[koreanIndex] || '',
                                    english: row[englishIndex] || '',
                                    japanese: row[japaneseIndex] || ''
                                });
                            }
                        }
                    }
                }
            });
            
            initializeApp();
            hideLoading(processFile);
            showAlert('파일이 성공적으로 처리되었습니다.', 'success');
            
        } catch (error) {
            console.error('파일 처리 오류:', error);
            hideLoading(processFile);
            showAlert('파일 처리 중 오류가 발생했습니다.', 'error');
        }
    };
    
    reader.readAsArrayBuffer(file);
}

function findColumnIndex(headers, possibleNames) {
    for (let i = 0; i < headers.length; i++) {
        const header = headers[i];
        if (header && possibleNames.some(name => 
            header.toString().toLowerCase().includes(name.toLowerCase())
        )) {
            return i;
        }
    }
    return -1;
}

// 앱 초기화
function initializeApp() {
    mainContent.style.display = 'block';
    statsSection.style.display = 'block';
    
    // 시트 선택 옵션 설정
    sheetSelect.innerHTML = '<option value="">시트를 선택하세요</option>';
    sheetNames.forEach(sheetName => {
        const option = document.createElement('option');
        option.value = sheetName;
        option.textContent = sheetName;
        sheetSelect.appendChild(option);
    });
    
    updateStats();
}

// 통계 업데이트
function updateStats() {
    let totalKeys = 0;
    let commonKeys = 0;
    
    Object.keys(translationData).forEach(sheetName => {
        totalKeys += translationData[sheetName].length;
        if (sheetName.toLowerCase().includes('공통') || sheetName.toLowerCase().includes('common')) {
            commonKeys += translationData[sheetName].length;
        }
    });
    
    document.getElementById('totalKeys').textContent = totalKeys;
    document.getElementById('totalSheets').textContent = sheetNames.length;
    document.getElementById('commonKeys').textContent = commonKeys;
}

// 검색 기능
function performSearch() {
    const query = searchInput.value.trim();
    if (!query) {
        searchResults.innerHTML = '<p>검색어를 입력하세요.</p>';
        return;
    }
    
    const results = searchTranslations(query);
    displaySearchResults(results, query);
}

function searchTranslations(query) {
    const results = [];
    const queryLower = query.toLowerCase();
    
    Object.keys(translationData).forEach(sheetName => {
        translationData[sheetName].forEach(item => {
            const score = calculateMatchScore(item, queryLower);
            if (score > 0) {
                results.push({
                    ...item,
                    sheetName,
                    score
                });
            }
        });
    });
    
    return results.sort((a, b) => b.score - a.score);
}

function calculateMatchScore(item, query) {
    let score = 0;
    
    // 정확한 매치 (높은 점수)
    if (item.meaningId.toLowerCase() === query) score += 100;
    if (item.korean.toLowerCase() === query) score += 90;
    if (item.english.toLowerCase() === query) score += 90;
    if (item.japanese.toLowerCase() === query) score += 90;
    
    // 부분 매치
    if (item.meaningId.toLowerCase().includes(query)) score += 50;
    if (item.korean.toLowerCase().includes(query)) score += 40;
    if (item.english.toLowerCase().includes(query)) score += 40;
    if (item.japanese.toLowerCase().includes(query)) score += 40;
    
    // 단어 시작 매치
    if (item.meaningId.toLowerCase().startsWith(query)) score += 30;
    if (item.korean.toLowerCase().startsWith(query)) score += 25;
    if (item.english.toLowerCase().startsWith(query)) score += 25;
    if (item.japanese.toLowerCase().startsWith(query)) score += 25;
    
    return score;
}

function displaySearchResults(results, query) {
    if (results.length === 0) {
        searchResults.innerHTML = '<p>검색 결과가 없습니다.</p>';
        return;
    }
    
    const html = results.map(result => `
        <div class="result-item">
            <div class="result-header">
                <span class="result-key">${highlightText(result.meaningId, query)}</span>
                <span class="result-sheet">${result.sheetName}</span>
            </div>
            <div class="result-texts">
                <div class="text-item">
                    <div class="text-label">한국어</div>
                    <div class="text-value">${highlightText(result.korean, query)}</div>
                </div>
                <div class="text-item">
                    <div class="text-label">English</div>
                    <div class="text-value">${highlightText(result.english, query)}</div>
                </div>
                <div class="text-item">
                    <div class="text-label">日本語</div>
                    <div class="text-value">${highlightText(result.japanese, query)}</div>
                </div>
            </div>
        </div>
    `).join('');
    
    searchResults.innerHTML = html;
}

function highlightText(text, query) {
    if (!text || !query) return text;
    const regex = new RegExp(`(${escapeRegex(query)})`, 'gi');
    return text.replace(regex, '<span class="highlight">$1</span>');
}

function escapeRegex(string) {
    return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// 실시간 검색 제안
function handleSearchInput() {
    const query = searchInput.value.trim();
    if (query.length > 1) {
        const results = searchTranslations(query).slice(0, 5);
        // 검색 제안 기능은 필요시 구현
    }
}

// 중복 확인
function checkForDuplicate() {
    const meaningId = newMeaningId.value.trim();
    if (!meaningId) {
        showAlert('키 값을 입력하세요.', 'warning');
        return;
    }
    
    const duplicates = findDuplicates(meaningId);
    if (duplicates.length > 0) {
        showDuplicateResults(duplicates);
    } else {
        showAlert('중복되는 키 값이 없습니다.', 'success');
    }
}

function findDuplicates(meaningId) {
    const duplicates = [];
    Object.keys(translationData).forEach(sheetName => {
        translationData[sheetName].forEach(item => {
            if (item.meaningId === meaningId) {
                duplicates.push({ ...item, sheetName });
            }
        });
    });
    return duplicates;
}

function showDuplicateResults(duplicates) {
    const html = `
        <div class="alert alert-error">
            <i class="fas fa-exclamation-triangle"></i>
            중복되는 키 값이 발견되었습니다!
        </div>
        ${duplicates.map(dup => `
            <div class="suggestion-item">
                <strong>${dup.meaningId}</strong> (${dup.sheetName})
                <br>한국어: ${dup.korean}
                <br>English: ${dup.english}
                <br>日本語: ${dup.japanese}
            </div>
        `).join('')}
    `;
    suggestions.innerHTML = html;
    suggestions.style.display = 'block';
}

// 유사 문자열 찾기
function findSimilarStrings() {
    const korean = newKorean.value.trim();
    const english = newEnglish.value.trim();
    const japanese = newJapanese.value.trim();
    
    if (!korean && !english && !japanese) {
        showAlert('한 개 이상의 언어를 입력하세요.', 'warning');
        return;
    }
    
    const similar = findSimilarTranslations(korean, english, japanese);
    if (similar.length > 0) {
        showSimilarResults(similar);
    } else {
        showAlert('유사한 문자열이 없습니다.', 'success');
    }
}

function findSimilarTranslations(korean, english, japanese) {
    const similar = [];
    const threshold = 0.6; // 유사도 임계값
    
    Object.keys(translationData).forEach(sheetName => {
        translationData[sheetName].forEach(item => {
            let maxSimilarity = 0;
            
            if (korean && item.korean) {
                maxSimilarity = Math.max(maxSimilarity, calculateSimilarity(korean, item.korean));
            }
            if (english && item.english) {
                maxSimilarity = Math.max(maxSimilarity, calculateSimilarity(english, item.english));
            }
            if (japanese && item.japanese) {
                maxSimilarity = Math.max(maxSimilarity, calculateSimilarity(japanese, item.japanese));
            }
            
            if (maxSimilarity > threshold) {
                similar.push({
                    ...item,
                    sheetName,
                    similarity: maxSimilarity
                });
            }
        });
    });
    
    return similar.sort((a, b) => b.similarity - a.similarity);
}

function calculateSimilarity(str1, str2) {
    const longer = str1.length > str2.length ? str1 : str2;
    const shorter = str1.length > str2.length ? str2 : str1;
    
    if (longer.length === 0) return 1.0;
    
    const distance = levenshteinDistance(longer, shorter);
    return (longer.length - distance) / longer.length;
}

function levenshteinDistance(str1, str2) {
    const matrix = [];
    
    for (let i = 0; i <= str2.length; i++) {
        matrix[i] = [i];
    }
    
    for (let j = 0; j <= str1.length; j++) {
        matrix[0][j] = j;
    }
    
    for (let i = 1; i <= str2.length; i++) {
        for (let j = 1; j <= str1.length; j++) {
            if (str2.charAt(i - 1) === str1.charAt(j - 1)) {
                matrix[i][j] = matrix[i - 1][j - 1];
            } else {
                matrix[i][j] = Math.min(
                    matrix[i - 1][j - 1] + 1,
                    matrix[i][j - 1] + 1,
                    matrix[i - 1][j] + 1
                );
            }
        }
    }
    
    return matrix[str2.length][str1.length];
}

function showSimilarResults(similar) {
    const html = `
        <div class="alert alert-warning">
            <i class="fas fa-info-circle"></i>
            유사한 문자열이 발견되었습니다. 기존 컨벤션을 참고하세요.
        </div>
        ${similar.slice(0, 5).map(sim => `
            <div class="suggestion-item">
                <strong>${sim.meaningId}</strong> (${sim.sheetName}) - 유사도: ${(sim.similarity * 100).toFixed(1)}%
                <br>한국어: ${sim.korean}
                <br>English: ${sim.english}
                <br>日본語: ${sim.japanese}
            </div>
        `).join('')}
    `;
    suggestions.innerHTML = html;
    suggestions.style.display = 'block';
}

// 키 값 입력 시 제안
function handleMeaningIdInput() {
    const value = newMeaningId.value.trim();
    if (value.length > 2) {
        suggestMeaningIdPattern(value);
    }
}

function suggestMeaningIdPattern(partial) {
    const patterns = extractPatterns();
    const suggestions = patterns.filter(pattern => 
        pattern.toLowerCase().includes(partial.toLowerCase())
    ).slice(0, 5);
    
    if (suggestions.length > 0) {
        const html = `
            <div class="alert alert-info">
                <i class="fas fa-lightbulb"></i>
                기존 컨벤션 제안:
            </div>
            ${suggestions.map(suggestion => `
                <div class="suggestion-item" style="cursor: pointer;" onclick="selectSuggestion('${suggestion}')">
                    ${suggestion}
                </div>
            `).join('')}
        `;
        suggestions.innerHTML = html;
        suggestions.style.display = 'block';
    }
}

function extractPatterns() {
    const patterns = new Set();
    
    Object.keys(translationData).forEach(sheetName => {
        translationData[sheetName].forEach(item => {
            const parts = item.meaningId.split('.');
            if (parts.length >= 2) {
                patterns.add(parts.slice(0, 2).join('.'));
            }
        });
    });
    
    return Array.from(patterns);
}

function selectSuggestion(suggestion) {
    newMeaningId.value = suggestion + '.';
    newMeaningId.focus();
    suggestions.style.display = 'none';
}

// 새 항목 추가
function handleAddSubmit(e) {
    e.preventDefault();
    
    const meaningId = newMeaningId.value.trim();
    const korean = newKorean.value.trim();
    const english = newEnglish.value.trim();
    const japanese = newJapanese.value.trim();
    const sheet = sheetSelect.value;
    
    if (!meaningId || !korean || !english || !japanese || !sheet) {
        showAlert('모든 필드를 입력하세요.', 'warning');
        return;
    }
    
    // 중복 확인
    const duplicates = findDuplicates(meaningId);
    if (duplicates.length > 0) {
        showAlert('이미 존재하는 키 값입니다.', 'error');
        return;
    }
    
    // 데이터 추가
    if (!translationData[sheet]) {
        translationData[sheet] = [];
    }
    
    translationData[sheet].push({
        meaningId,
        korean,
        english,
        japanese
    });
    
    // 폼 초기화
    addForm.reset();
    suggestions.style.display = 'none';
    
    // 통계 업데이트
    updateStats();
    
    showAlert('새로운 키가 성공적으로 추가되었습니다.', 'success');
}

// 내보내기 기능
function exportToJson() {
    const dataStr = JSON.stringify(translationData, null, 2);
    const dataBlob = new Blob([dataStr], {type: 'application/json'});
    
    const link = document.createElement('a');
    link.href = URL.createObjectURL(dataBlob);
    link.download = 'arc_brain_translations.json';
    link.click();
}

function exportToExcel() {
    const wb = XLSX.utils.book_new();
    
    Object.keys(translationData).forEach(sheetName => {
        const data = [['meaningid', 'korean', 'english', 'japanese']];
        translationData[sheetName].forEach(item => {
            data.push([item.meaningId, item.korean, item.english, item.japanese]);
        });
        
        const ws = XLSX.utils.aoa_to_sheet(data);
        XLSX.utils.book_append_sheet(wb, ws, sheetName);
    });
    
    XLSX.writeFile(wb, 'arc_brain_translations_updated.xlsx');
}

// 유틸리티 함수
function showAlert(message, type) {
    const alertDiv = document.createElement('div');
    alertDiv.className = `alert alert-${type}`;
    alertDiv.innerHTML = `
        <i class="fas fa-${type === 'success' ? 'check-circle' : type === 'error' ? 'exclamation-circle' : 'info-circle'}"></i>
        ${message}
    `;
    
    document.querySelector('.container').insertBefore(alertDiv, document.querySelector('.container').firstChild);
    
    setTimeout(() => {
        alertDiv.remove();
    }, 5000);
}

function showLoading(button) {
    button.disabled = true;
    button.innerHTML = '<span class="loading"></span> 처리 중...';
}

function hideLoading(button) {
    button.disabled = false;
    button.innerHTML = '<i class="fas fa-cog"></i> 파일 처리하기';
}
