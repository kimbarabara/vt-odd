require('dotenv').config();
const { app, BrowserWindow, ipcMain } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const ExcelJS = require('exceljs');
const Anthropic = require('@anthropic-ai/sdk');

// Claude API 클라이언트 초기화
const anthropic = new Anthropic({
  apiKey: process.env.ANTHROPIC_API_KEY,
});

// 스킬 파일 읽기
function loadSkill(skillName) {
  const skillPath = path.join(__dirname, 'skills', `${skillName}.md`);
  if (fs.existsSync(skillPath)) {
    return fs.readFileSync(skillPath, 'utf-8');
  }
  return '';
}

// 앱 창 생성
function createWindow() {
  const win = new BrowserWindow({
    width: 900,
    height: 700,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,  // 보안 설정
      nodeIntegration: false,  // 보안 설정
    },
    titleBarStyle: 'hiddenInset',
    backgroundColor: '#1a1a2e',
  });

  win.loadFile('renderer/index.html');
}

// Electron 앱 준비되면 창 열기
app.whenReady().then(createWindow);

// 모든 창이 닫히면 앱 종료 (macOS 제외)
app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

// 엑셀 파일 생성 및 저장 핸들러 (exceljs, Desktop에 저장)
ipcMain.handle('save-xlsx', async (event, { words, fileName, phase1Count = 20 }) => {
  try {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('테스트');

    ws.columns = [
      { key: 'num', width: 8 },
      { key: 'word', width: 22 },
      { key: 'mean', width: 30 },
    ];

    // 헤더
    const headerRow = ws.addRow(['번호', '영단어', '뜻']);
    headerRow.font = { bold: true, size: 11 };
    headerRow.alignment = { horizontal: 'center' };

    const dividerStyle = {
      font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
      fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } },
      alignment: { horizontal: 'center', vertical: 'middle' },
    };

    function addDivider(label) {
      const row = ws.addRow(['', label, '']);
      ws.mergeCells(`A${row.number}:C${row.number}`);
      const cell = ws.getCell(`A${row.number}`);
      cell.value = label;
      Object.assign(cell, dividerStyle);
      row.height = 20;
    }

    const first = words.slice(0, phase1Count);
    const second = words.slice(phase1Count);

    addDivider('── 1차 테스트 ──');
    first.forEach((item, i) => {
      const row = ws.addRow([i + 1, item.word, item.mean]);
      row.getCell(1).alignment = { horizontal: 'center' };
    });

    addDivider('── 2차 테스트 ──');
    second.forEach((item, i) => {
      const row = ws.addRow([i + phase1Count + 1, item.word, item.mean]);
      row.getCell(1).alignment = { horizontal: 'center' };
    });

    const desktopPath = path.join(os.homedir(), 'Desktop', fileName);
    await wb.xlsx.writeFile(desktopPath);
    return { success: true, filePath: desktopPath };
  } catch (error) {
    return { success: false, error: error.message };
  }
});

// Claude API 호출 핸들러
ipcMain.handle('run-skill', async (event, { skillName, userInput }) => {
  try {
    // 스킬 지시문 로드
    const skillContent = loadSkill(skillName);

    const response = await anthropic.messages.create({
      model: 'claude-opus-4-5',
      max_tokens: 2048,
      system: skillContent || '당신은 도움이 되는 AI 어시스턴트입니다.',
      messages: [
        { role: 'user', content: userInput }
      ],
    });

    return {
      success: true,
      result: response.content[0].text,
    };
  } catch (error) {
    return {
      success: false,
      error: error.message,
    };
  }
});
