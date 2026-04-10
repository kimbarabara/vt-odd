const ExcelJS = require("exceljs");
const readline = require("readline");
const path = require("path");
const fs = require("fs");

// ── 유틸 ─────────────────────────────────────────────────────

function ask(rl, question) {
  return new Promise((resolve) => rl.question(question, resolve));
}

function deduplicate(words) {
  const seen = new Set();
  return words.filter(({ eng }) => {
    const key = eng.toLowerCase();
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

function shuffle(arr) {
  const a = [...arr];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

function buildFilename(fileInfos) {
  const parts = fileInfos.map(({ filePath, days }) => {
    const stem = path.basename(filePath, path.extname(filePath));
    return `${stem}(Day${days.join(",")})`;
  });
  return "VT_" + parts.join("_") + ".xlsx";
}

function isHeaderRow(eng, kor) {
  if (!eng || !kor) return false;
  const headerWords = ["word", "english", "단어", "영어", "뜻", "meaning", "korean", "번호", "no"];
  return headerWords.some((h) => String(eng).toLowerCase().includes(h) || String(kor).toLowerCase().includes(h));
}

// ── 추출 ─────────────────────────────────────────────────────

async function extractWords(filePath, days) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);

  const words = [];
  const matched = [];
  const missing = [];

  for (const day of days) {
    const ws = wb.getWorksheet(String(day));
    if (!ws) {
      missing.push(day);
      continue;
    }
    matched.push(day);

    ws.eachRow((row, rowNum) => {
      const eng = row.getCell(2).value; // B열
      const kor = row.getCell(3).value; // C열
      if (!eng || !kor) return;
      if (rowNum === 1 && isHeaderRow(eng, kor)) return; // 헤더면 스킵
      words.push({ eng: String(eng).trim(), kor: String(kor).trim() });
    });
  }

  return { words, matched, missing };
}

// ── 출력 ─────────────────────────────────────────────────────

async function writeOutput(words, outputPath) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("테스트");

  ws.columns = [
    { header: "번호", key: "num", width: 8 },
    { header: "영단어", key: "eng", width: 22 },
    { header: "뜻", key: "kor", width: 30 },
  ];

  ws.getRow(1).font = { bold: true, size: 11 };
  ws.getRow(1).alignment = { horizontal: "center" };

  const dividerStyle = {
    font: { bold: true, size: 10, color: { argb: "FFFFFFFF" } },
    fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FF4472C4" } },
    alignment: { horizontal: "center", vertical: "middle" },
  };

  function addDivider(label) {
    const row = ws.addRow(["", label, ""]);
    ws.mergeCells(`A${row.number}:C${row.number}`);
    const cell = ws.getCell(`A${row.number}`);
    cell.value = label;
    Object.assign(cell, dividerStyle);
    row.height = 20;
  }

  const sections = [
    { label: "── 1차 테스트 ──", chunk: words.slice(0, 20), start: 1 },
    { label: "── 2차 테스트 ──", chunk: words.slice(20), start: 21 },
  ];

  for (const { label, chunk, start } of sections) {
    addDivider(label);
    chunk.forEach(({ eng, kor }, i) => {
      const row = ws.addRow([start + i, eng, kor]);
      row.getCell(1).alignment = { horizontal: "center" };
    });
  }

  await wb.xlsx.writeFile(outputPath);
}

// ── 공통 처리 ─────────────────────────────────────────────────

async function run(fileInfos) {
  let allWords = [];

  for (const { filePath, days } of fileInfos) {
    if (!fs.existsSync(filePath)) {
      console.log(`  ✗ 파일 없음: ${filePath}`);
      process.exit(1);
    }

    const { words, matched, missing } = await extractWords(filePath, days);

    if (missing.length) {
      console.log(`  ⚠  ${path.basename(filePath)}: Day ${missing.join(", ")} 시트 없음 — 건너뜁니다.`);
    }
    if (matched.length) {
      console.log(`  ✓ ${path.basename(filePath)}  Day ${matched.join(", ")} → ${words.length}개 추출`);
    }

    allWords = allWords.concat(words);
  }

  if (!allWords.length) {
    console.log("\n추출된 단어가 없습니다. 종료합니다.");
    process.exit(1);
  }

  const unique = deduplicate(allWords);
  console.log(`\n중복 제거 후: ${unique.length}개`);

  let sampled;
  if (unique.length < 40) {
    console.log(`  ⚠  단어가 40개 미만(${unique.length}개)입니다. 있는 만큼 출력합니다.`);
    sampled = shuffle(unique);
  } else {
    sampled = shuffle(unique).slice(0, 40);
  }

  const outputName = buildFilename(fileInfos);
  const outputDir = path.dirname(path.resolve(fileInfos[0].filePath));
  const outputPath = path.join(outputDir, outputName);

  await writeOutput(sampled, outputPath);
  console.log(`\n✓ 저장 완료: ${outputPath}`);
}

// ── CLI 모드 (node main.js "파일.xlsx" "17,18" ["파일B.xlsx" "1,2"]) ──

async function cliMode() {
  const args = process.argv.slice(2);
  if (args.length === 0) return false;

  if (args.length % 2 !== 0) {
    console.log("사용법: node main.js \"파일.xlsx\" \"17,18\" [\"파일B.xlsx\" \"1,2\"]");
    process.exit(1);
  }

  const fileInfos = [];
  for (let i = 0; i < args.length; i += 2) {
    const filePath = args[i];
    const days = args[i + 1].split(",").map((d) => d.trim()).filter(Boolean);
    fileInfos.push({ filePath, days });
  }

  console.log("========================================");
  console.log("   VT-ODD  단어 시험지 생성기");
  console.log("========================================\n");

  await run(fileInfos);
  return true;
}

// ── 대화형 모드 ───────────────────────────────────────────────

async function interactiveMode() {
  const rl = readline.createInterface({ input: process.stdin, output: process.stdout });

  console.log("========================================");
  console.log("   VT-ODD  단어 시험지 생성기");
  console.log("========================================\n");

  const fileInfos = [];

  for (let i = 1; i <= 2; i++) {
    const rawPath = (await ask(rl, `파일 ${i} 경로 (없으면 엔터): `)).trim().replace(/^["']|["']$/g, "");
    if (!rawPath) break;

    const daysRaw = (await ask(rl, `파일 ${i}  Day 번호 (쉼표 구분, 예: 1,2,3): `)).trim();
    const days = daysRaw.split(",").map((d) => d.trim()).filter(Boolean);

    if (!days.length) {
      console.log("  ✗ Day 번호를 입력해주세요.");
      rl.close();
      process.exit(1);
    }

    fileInfos.push({ filePath: rawPath, days });
    console.log();
  }

  rl.close();

  if (!fileInfos.length) {
    console.log("파일을 최소 1개 입력해주세요.");
    process.exit(1);
  }

  await run(fileInfos);
}

// ── 진입점 ────────────────────────────────────────────────────

(async () => {
  const handled = await cliMode();
  if (!handled) await interactiveMode();
})().catch((err) => {
  console.error("오류:", err.message);
  process.exit(1);
});
