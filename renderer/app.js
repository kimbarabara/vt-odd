const runBtn = document.getElementById('runBtn');
const downloadBtn = document.getElementById('downloadBtn');
const fileInput1 = document.getElementById('fileInput1');
const fileInput2 = document.getElementById('fileInput2');
const daysInput1 = document.getElementById('daysInput1');
const daysInput2 = document.getElementById('daysInput2');
const phase1CountInput = document.getElementById('phase1Count');
const phase2CountInput = document.getElementById('phase2Count');
const loading = document.getElementById('loading');
const resultSection = document.getElementById('resultSection');

let finalTestWords = [];
let fileInfos = []; // [{ name, days }]
let phase1Count = 20;
let phase2Count = 20;

function buildOutputFilename(infos) {
  const parts = infos.map(({ name, days }) => `${name}(Day${days.join(',')})`);
  return `VT_${parts.join('_')}.xlsx`;
}

// ── 시험지 생성 ──────────────────────────────────────────────

runBtn.addEventListener('click', async () => {
  const parseDays = val => val.split(',').map(d => d.trim()).filter(d => d !== '');

  phase1Count = Math.max(1, parseInt(phase1CountInput.value, 10) || 20);
  phase2Count = Math.max(1, parseInt(phase2CountInput.value, 10) || 20);
  const totalCount = phase1Count + phase2Count;

  const inputs = [
    { file: fileInput1.files[0], days: parseDays(daysInput1.value) },
    { file: fileInput2.files[0], days: parseDays(daysInput2.value) },
  ].filter(({ file }) => file);

  if (inputs.length === 0) {
    alert('엑셀 파일을 최소 1개 선택해주세요.');
    return;
  }
  if (inputs.some(({ days }) => days.length === 0)) {
    alert('선택한 파일의 Day 번호를 모두 입력해주세요.');
    return;
  }

  fileInfos = inputs.map(({ file, days }) => ({
    name: file.name.replace(/\.[^/.]+$/, ''),
    days,
  }));

  runBtn.disabled = true;
  loading.classList.remove('hidden');
  resultSection.style.display = 'none';

  try {
    let allWords = [];

    for (const { file, days } of inputs) {
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data);
      const sheetNames = workbook.SheetNames;

      days.forEach(targetDay => {
        const matchedSheetName = sheetNames.find(name =>
          name.toString().includes(targetDay) || name.toString() === targetDay
        );

        if (matchedSheetName) {
          const worksheet = workbook.Sheets[matchedSheetName];
          const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 'A', defval: '' });

          jsonData.forEach(row => {
            const word = row['B']?.toString().trim();
            const mean = row['C']?.toString().trim();
            if (word && mean && word !== '영어단어') {
              allWords.push({ word, mean });
            }
          });
        }
      });
    }

    const uniqueWords = Array.from(
      new Map(allWords.map(item => [item.word, item])).values()
    );

    finalTestWords = uniqueWords.sort(() => Math.random() - 0.5).slice(0, totalCount);

    if (finalTestWords.length === 0) {
      throw new Error('일치하는 시트를 찾지 못했거나 단어 데이터가 없습니다.');
    }

    const actual1 = Math.min(phase1Count, finalTestWords.length);
    const actual2 = finalTestWords.length - actual1;

    document.getElementById('resultText').innerHTML = `
      ✅ 분석 완료!<br>
      - 중복 제외 검색된 단어: ${uniqueWords.length}개<br>
      - <strong>최종 추출된 시험 문제: ${finalTestWords.length}개</strong> (1차 ${actual1}개 / 2차 ${actual2}개)
    `;
    resultSection.style.display = 'block';

  } catch (err) {
    alert('오류 발생: ' + err.message);
  } finally {
    runBtn.disabled = false;
    loading.classList.add('hidden');
  }
});

// ── 엑셀 파일 저장 (Desktop) ─────────────────────────────────

downloadBtn.addEventListener('click', async () => {
  if (finalTestWords.length === 0) return;

  const fileName = buildOutputFilename(fileInfos);
  const result = await window.claudeAPI.saveXlsx(finalTestWords, fileName, phase1Count);

  if (result.success) {
    alert(`저장 완료!\n${result.filePath}`);
  } else {
    alert(`저장 실패: ${result.error}`);
  }
});
