let currentData = null;
let currentChart = null;

// 파일 입력 이벤트 리스너
document.getElementById('fileInput').addEventListener('change', handleFileUpload);

function showError(message) {
    const errorDiv = document.getElementById('errorMessage');
    errorDiv.textContent = message;
    errorDiv.style.display = 'block';
    setTimeout(() => {
        errorDiv.style.display = 'none';
    }, 5000);
}

function showSuccess(message) {
    const successDiv = document.getElementById('successMessage');
    successDiv.textContent = message;
    successDiv.style.display = 'block';
    setTimeout(() => {
        successDiv.style.display = 'none';
    }, 3000);
}

function handleFileUpload(event) {
    const file = event.target.files[0];
    if (!file) return;

    const fileName = file.name;
    const fileExtension = fileName.split('.').pop().toLowerCase();

    if (!['xlsx', 'csv'].includes(fileExtension)) {
        showError('Excel(.xlsx) 또는 CSV(.csv) 파일만 업로드할 수 있습니다.');
        return;
    }

    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            if (fileExtension === 'xlsx') {
                parseExcelFile(e.target.result, fileName);
            } else {
                parseCSVFile(e.target.result, fileName);
            }
        } catch (error) {
            showError('파일을 읽는 중 오류가 발생했습니다: ' + error.message);
        }
    };

    if (fileExtension === 'xlsx') {
        reader.readAsArrayBuffer(file);
    } else {
        reader.readAsText(file, 'UTF-8');
    }
}

function parseExcelFile(data, fileName) {
    const workbook = XLSX.read(data, { type: 'array' });
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];
    const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

    if (jsonData.length < 2) {
        showError('데이터가 충분하지 않습니다. 최소 2행의 데이터가 필요합니다.');
        return;
    }

    currentData = jsonData;
    displayFileInfo(fileName, jsonData.length - 1);
    populateColumnSelector(jsonData[0]);
    showSuccess('파일이 성공적으로 업로드되었습니다!');
}

function parseCSVFile(data, fileName) {
    const lines = data.split('\n').filter(line => line.trim());
    if (lines.length < 2) {
        showError('데이터가 충분하지 않습니다. 최소 2행의 데이터가 필요합니다.');
        return;
    }

    const csvData = lines.map(line => {
        // 간단한 CSV 파싱 (쉼표로 구분)
        return line.split(',').map(cell => cell.trim().replace(/^["']|["']$/g, ''));
    });

    currentData = csvData;
    displayFileInfo(fileName, csvData.length - 1);
    populateColumnSelector(csvData[0]);
    showSuccess('파일이 성공적으로 업로드되었습니다!');
}

function displayFileInfo(fileName, rowCount) {
    document.getElementById('fileName').textContent = `파일명: ${fileName}`;
    document.getElementById('rowCount').textContent = `데이터 행 수: ${rowCount}개`;
    document.getElementById('fileInfo').style.display = 'block';
}

function populateColumnSelector(headers) {
    const select = document.getElementById('columnSelect');
    select.innerHTML = '<option value="">열을 선택하세요</option>';
    
    headers.forEach((header, index) => {
        if (header && header.toString().trim()) {
            const option = document.createElement('option');
            option.value = index;
            option.textContent = header;
            select.appendChild(option);
        }
    });

    document.getElementById('columnSelector').style.display = 'block';
    
    select.addEventListener('change', function() {
        const generateBtn = document.getElementById('generateBtn');
        generateBtn.disabled = !this.value;
    });
}

function loadSampleData() {
    const sampleData = [
        ['학생', '수학점수'],
        ['학생1', '85'],
        ['학생2', '92'],
        ['학생3', '78'],
        ['학생4', '88'],
        ['학생5', '95'],
        ['학생6', '82'],
        ['학생7', '90'],
        ['학생8', '76'],
        ['학생9', '89'],
        ['학생10', '93'],
        ['학생11', '81'],
        ['학생12', '87'],
        ['학생13', '94'],
        ['학생14', '79'],
        ['학생15', '91']
    ];

    currentData = sampleData;
    displayFileInfo('샘플 데이터 (수학점수)', sampleData.length - 1);
    populateColumnSelector(sampleData[0]);
    showSuccess('샘플 데이터가 로드되었습니다!');
}

function generateBoxplot() {
    const columnIndex = parseInt(document.getElementById('columnSelect').value);
    if (isNaN(columnIndex) || !currentData) {
        showError('올바른 열을 선택해주세요.');
        return;
    }

    const columnData = [];
    for (let i = 1; i < currentData.length; i++) {
        const value = parseFloat(currentData[i][columnIndex]);
        if (!isNaN(value)) {
            columnData.push(value);
        }
    }

    if (columnData.length < 5) {
        showError('상자그림을 그리기 위해서는 최소 5개의 숫자 데이터가 필요합니다.');
        return;
    }

    const stats = calculateBoxplotStats(columnData);
    drawBoxplot(stats, currentData[0][columnIndex]);
    displayStatistics(stats, columnData.length);
}

function calculateBoxplotStats(data) {
    const sorted = data.slice().sort((a, b) => a - b);
    const n = sorted.length;

    const q1Index = Math.floor(n * 0.25);
    const q2Index = Math.floor(n * 0.5);
    const q3Index = Math.floor(n * 0.75);

    const q1 = sorted[q1Index];
    const q2 = sorted[q2Index]; // 중앙값
    const q3 = sorted[q3Index];

    const iqr = q3 - q1;
    const lowerFence = q1 - 1.5 * iqr;
    const upperFence = q3 + 1.5 * iqr;

    const outliers = sorted.filter(x => x < lowerFence || x > upperFence);
    const nonOutliers = sorted.filter(x => x >= lowerFence && x <= upperFence);

    return {
        min: Math.min(...nonOutliers),
        q1: q1,
        median: q2,
        q3: q3,
        max: Math.max(...nonOutliers),
        outliers: outliers,
        allData: sorted
    };
}

function drawBoxplot(stats, columnName) {
    const canvas = document.createElement('canvas');
    canvas.width = 600;
    canvas.height = 400;
    
    const chartContainer = document.getElementById('chartContainer');
    chartContainer.innerHTML = '';
    chartContainer.appendChild(canvas);

    const ctx = canvas.getContext('2d');

    // 그래프 설정
    const padding = 80;
    const boxWidth = 100;
    const chartWidth = canvas.width - 2 * padding;
    const chartHeight = canvas.height - 2 * padding;

    const dataRange = stats.max - stats.min;
    const scale = chartHeight / (dataRange * 1.2);
    const centerX = canvas.width / 2;

    function getY(value) {
        return canvas.height - padding - ((value - stats.min + dataRange * 0.1) * scale);
    }

    // 배경
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    // 박스 그리기
    ctx.strokeStyle = '#2c3e50';
    ctx.lineWidth = 2;

    // 박스 사각형
    const boxLeft = centerX - boxWidth / 2;
    const boxRight = centerX + boxWidth / 2;
    const boxTop = getY(stats.q3);
    const boxBottom = getY(stats.q1);

    ctx.strokeRect(boxLeft, boxTop, boxWidth, boxBottom - boxTop);
    ctx.fillStyle = 'rgba(74, 172, 254, 0.3)';
    ctx.fillRect(boxLeft, boxTop, boxWidth, boxBottom - boxTop);

    // 중앙값 선
    ctx.strokeStyle = '#e74c3c';
    ctx.lineWidth = 3;
    ctx.beginPath();
    ctx.moveTo(boxLeft, getY(stats.median));
    ctx.lineTo(boxRight, getY(stats.median));
    ctx.stroke();

    // 수염 그리기
    ctx.strokeStyle = '#2c3e50';
    ctx.lineWidth = 2;

    // 상단 수염
    ctx.beginPath();
    ctx.moveTo(centerX, boxTop);
    ctx.lineTo(centerX, getY(stats.max));
    ctx.stroke();

    // 하단 수염
    ctx.beginPath();
    ctx.moveTo(centerX, boxBottom);
    ctx.lineTo(centerX, getY(stats.min));
    ctx.stroke();

    // 수염 끝 표시
    const whiskerWidth = 30;
    ctx.beginPath();
    ctx.moveTo(centerX - whiskerWidth / 2, getY(stats.max));
    ctx.lineTo(centerX + whiskerWidth / 2, getY(stats.max));
    ctx.moveTo(centerX - whiskerWidth / 2, getY(stats.min));
    ctx.lineTo(centerX + whiskerWidth / 2, getY(stats.min));
    ctx.stroke();

    // 이상치 표시
    if (stats.outliers.length > 0) {
        ctx.fillStyle = '#e74c3c';
        stats.outliers.forEach(outlier => {
            ctx.beginPath();
            ctx.arc(centerX, getY(outlier), 4, 0, 2 * Math.PI);
            ctx.fill();
        });
    }

    // 레이블 추가
    ctx.fillStyle = '#2c3e50';
    ctx.font = '14px Malgun Gothic';
    ctx.textAlign = 'center';

    // 제목
    ctx.font = '18px Malgun Gothic';
    ctx.fillText(`${columnName}의 상자그림`, centerX, 30);

    // 값 레이블
    ctx.font = '12px Malgun Gothic';
    ctx.textAlign = 'left';
    ctx.fillText(`최댓값: ${stats.max.toFixed(1)}`, boxRight + 10, getY(stats.max) + 5);
    ctx.fillText(`3사분위수: ${stats.q3.toFixed(1)}`, boxRight + 10, getY(stats.q3) + 5);
    ctx.fillText(`중앙값: ${stats.median.toFixed(1)}`, boxRight + 10, getY(stats.median) + 5);
    ctx.fillText(`1사분위수: ${stats.q1.toFixed(1)}`, boxRight + 10, getY(stats.q1) + 5);
    ctx.fillText(`최솟값: ${stats.min.toFixed(1)}`, boxRight + 10, getY(stats.min) + 5);

    showSuccess('상자그림이 성공적으로 생성되었습니다!');
}

function displayStatistics(stats, count) {
    document.getElementById('minValue').textContent = stats.min.toFixed(1);
    document.getElementById('q1Value').textContent = stats.q1.toFixed(1);
    document.getElementById('medianValue').textContent = stats.median.toFixed(1);
    document.getElementById('q3Value').textContent = stats.q3.toFixed(1);
    document.getElementById('maxValue').textContent = stats.max.toFixed(1);
    document.getElementById('countValue').textContent = count;

    document.getElementById('statisticsPanel').style.display = 'block';
}