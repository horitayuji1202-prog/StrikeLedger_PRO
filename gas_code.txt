

function verifyPasscode_(provided) {
  const expected = PropertiesService.getScriptProperties().getProperty('TEAM_PASSCODE');
  if (!expected) return true; // TEAM_PASSCODE未設定時は互換動作
  return String(provided || '').trim() === String(expected).trim();
}

function doGet(e) {
  const pass = (e && e.parameter && e.parameter.pass) || '';
  if (!verifyPasscode_(pass)) {
    return jsonOut_({ status: 'unauthorized', message: '合言葉（パスコード）が正しくありません' });
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scores = readSheetObjects_(getOrCreateScoresSheet_(ss)).reverse();
  const conditions = readSheetObjects_(getOrCreateConditionsSheet_(ss)).reverse();
  const centerMaster = readSheetObjects_(getOrCreateCenterMasterSheet_(ss));
  const centers = centerMaster.length ? centerMaster : readSheetObjects_(getOrCreateCentersSheet_(ss));
  const ballMaster = readSheetObjects_(getOrCreateBallMasterSheet_(ss));
  const players = readSheetObjects_(getOrCreatePlayersSheet_(ss));
  const formAnalyses = readSheetObjects_(getOrCreateFormAnalysesSheet_(ss)).reverse();
  const aiMonthlyReports = readSheetObjects_(getOrCreateAiMonthlyReportSheet_(ss)).reverse();
  return jsonOut_({
    status: 'ok',
    records: scores,
    conditions: conditions,
    centers: centers,
    ballMaster: ballMaster,
    players: players,
    formAnalyses: formAnalyses,
    aiMonthlyReports: aiMonthlyReports
  });
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    if (!verifyPasscode_(data.pass)) {
      return jsonOut_({ status: 'unauthorized', message: '合言葉（パスコード）が正しくありません' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (data.action === 'analyzeCondition') {
      return handleConditionAnalyzeOnly_(ss, data);
    }
    if (data.action === 'analyzeScoreSheet') {
      return handleScoreSheetAnalyze_(data);
    }
    if (data.action === 'analyzeThrowingForm') {
      return handleThrowingFormAnalyze_(ss, data);
    }
    if (data.action === 'deleteFormAnalysis') {
      return withScriptLock_(() => handleDeleteFormAnalysis_(ss, data));
    }
    if (data.action === 'updateFormVideoUrl') {
      return withScriptLock_(() => handleUpdateFormVideoUrl_(ss, data));
    }
    if (data.action === 'getMonthlyAiReport') {
      return handleGetMonthlyAiReport_(ss, data);
    }
    if (data.action === 'updateBallMaster') {
      return withScriptLock_(() => handleUpdateBallMaster_(ss, data));
    }
    if (data.action === 'bulkImportBalls') {
      return withScriptLock_(() => handleBulkImportBalls_(ss, data));
    }
    if (data.action === 'addCenter') {
      return withScriptLock_(() => {
        const cSheet = getOrCreateCenterMasterSheet_(ss);
        cSheet.appendRow([data.pref || '', data.name || '', data.area || '', data.note || '']);
        return jsonOut_({ status: 'ok', centers: readSheetObjects_(cSheet) });
      });
    }
    if (data.action === 'bulkImportCenters') {
      return withScriptLock_(() => handleBulkImportCenters_(ss, data));
    }
    if (data.action === 'savePlayer') {
      return withScriptLock_(() => handleSavePlayer_(ss, data));
    }
    if (data.action === 'updateScore') {
      return withScriptLock_(() => handleUpdateScore_(ss, data));
    }
    if (data.action === 'deleteScore') {
      return withScriptLock_(() => handleDeleteScore_(ss, data));
    }
    if (data.action === 'parseCsv') {
      return handleCsvParse_(data);
    }
    if (data.action === 'bulkImportScores') {
      return withScriptLock_(() => {
        const sheet = getOrCreateScoresSheet_(ss);
        (data.records || []).forEach(r => appendScoreRow_(sheet, r));
        return jsonOut_({ status: 'ok', count: (data.records || []).length });
      });
    }

    return withScriptLock_(() => {
      const sheet = getOrCreateScoresSheet_(ss);
      appendScoreRow_(sheet, data);
      return jsonOut_({ status: 'ok' });
    });
  } catch (err) {
    return jsonOut_({ status: 'error', message: err.toString() });
  }
}

function handleBulkImportBalls_(ss, data) {
  const sheet = getOrCreateBallMasterSheet_(ss);
  const existingRows = sheet.getDataRange().getValues();
  const rowIndexByName = new Map();
  existingRows.slice(1).forEach((r, idx) => {
    const nm = String(r[2] || '').trim().toLowerCase();
    if (nm && !rowIndexByName.has(nm)) rowIndexByName.set(nm, idx + 2);
  });

  const toAdd = [];
  let updated = 0;
  (data.balls || []).forEach(b => {
    const maker = String(b.maker || '').trim();
    const name = String(b.name || '').trim();
    if (!maker || !name) return;
    const rowArr = [
      b.releaseDate || '',
      maker,
      name,
      b.cover || '',
      b.core || '',
      b.rg !== undefined ? b.rg : '',
      b.drg !== undefined ? b.drg : '',
      b.mb !== undefined ? b.mb : 'N/A',
      b.finish || ''
    ];
    const key = name.toLowerCase();
    if (rowIndexByName.has(key)) {
      if (data.upsert) {
        sheet.getRange(rowIndexByName.get(key), 1, 1, 9).setValues([rowArr]);
        updated++;
      }
      return;
    }
    rowIndexByName.set(key, -1);
    toAdd.push(rowArr);
  });
  if (toAdd.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, toAdd.length, 9).setValues(toAdd);
  }
  return jsonOut_({ status: 'ok', added: toAdd.length, updated: updated, total: rowIndexByName.size });
}

function handleUpdateBallMaster_(ss, data) {
  const sheet = getOrCreateBallMasterSheet_(ss);
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return jsonOut_({ status: 'error', message: 'ボール一覧シートにデータがありません' });
  const headers = rows[0];
  const idxMaker = headers.indexOf('メーカー');
  const idxName = headers.indexOf('ボール名');
  const idxCover = headers.indexOf('カバーストック');
  const idxCore = headers.indexOf('コア');
  const idxRg = headers.indexOf('RG');
  const idxDrg = headers.indexOf('ΔRG');
  const idxMb = headers.indexOf('マスバイアス差');
  const idxFinish = headers.indexOf('表面仕上げ');

  const origMaker = String(data.origMaker || '').trim();
  const origName = String(data.origName || '').trim();
  let updated = false;

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idxMaker]).trim() === origMaker && String(rows[i][idxName]).trim() === origName) {
      if (idxMaker >= 0 && data.maker !== undefined) sheet.getRange(i + 1, idxMaker + 1).setValue(data.maker);
      if (idxName >= 0 && data.name !== undefined) sheet.getRange(i + 1, idxName + 1).setValue(data.name);
      if (idxCover >= 0 && data.cover !== undefined) sheet.getRange(i + 1, idxCover + 1).setValue(data.cover);
      if (idxCore >= 0 && data.core !== undefined) sheet.getRange(i + 1, idxCore + 1).setValue(data.core);
      if (idxRg >= 0 && data.rg !== undefined) sheet.getRange(i + 1, idxRg + 1).setValue(data.rg);
      if (idxDrg >= 0 && data.drg !== undefined) sheet.getRange(i + 1, idxDrg + 1).setValue(data.drg);
      if (idxMb >= 0 && data.mb !== undefined) sheet.getRange(i + 1, idxMb + 1).setValue(data.mb);
      if (idxFinish >= 0 && data.finish !== undefined) sheet.getRange(i + 1, idxFinish + 1).setValue(data.finish);
      updated = true;
      break;
    }
  }
  return jsonOut_({
    status: updated ? 'ok' : 'error',
    message: updated ? '' : '対象のボールが見つかりませんでした',
    ballMaster: readSheetObjects_(sheet)
  });
}

function buildScoreRowValues_(data, existingTimestamp) {
  return [
    existingTimestamp || new Date(),
    data.date || '',
    data.player || 'ゲスト',
    data.center || '',
    data.event || '',
    Number(data.gamesCount || 0),
    Number(data.scratchTotal || 0),
    Number(data.hdcpPerGame || 0),
    Number(data.totalWithHdcp || 0),
    Number(data.average || 0),
    data.strikeRate || '',
    data.spareRate || '',
    data.tenPinRate || '',
    data.splitRate || '',
    data.punchOutRate || '',
    Number(data.highGame || 0),
    data.condName || '',
    data.condType || '',
    data.condLength || '',
    data.condVolume || '',
    data.condRatio || '',
    data.condNote || '',
    data.condImageUrl || '',
    typeof data.gamesJson === 'string' ? data.gamesJson : JSON.stringify(data.games || [])
  ];
}

function appendScoreRow_(sheet, data) {
  sheet.appendRow(buildScoreRowValues_(data, new Date()));
}

function findScoreRowIndex_(sheet, data) {
  const rowNum = Number(data.rowNumber || data._rowNumber || 0);
  const lastRow = sheet.getLastRow();
  if (rowNum >= 2 && rowNum <= lastRow) {
    return rowNum;
  }
  return -1;
}

function handleUpdateScore_(ss, data) {
  const sheet = getOrCreateScoresSheet_(ss);
  const rowIdx = findScoreRowIndex_(sheet, data);
  if (rowIdx < 2) {
    return jsonOut_({ status: 'error', message: '修正対象のスコア行が見つかりませんでした' });
  }
  const existingTs = sheet.getRange(rowIdx, 1).getValue();
  const rowValues = buildScoreRowValues_(data, existingTs);
  sheet.getRange(rowIdx, 1, 1, rowValues.length).setValues([rowValues]);
  return jsonOut_({
    status: 'ok',
    records: readSheetObjects_(sheet).reverse()
  });
}

function handleDeleteScore_(ss, data) {
  const sheet = getOrCreateScoresSheet_(ss);
  const rowIdx = findScoreRowIndex_(sheet, data);
  if (rowIdx < 2) {
    return jsonOut_({ status: 'error', message: '削除対象のスコア行が見つかりませんでした' });
  }
  sheet.deleteRow(rowIdx);
  return jsonOut_({
    status: 'ok',
    records: readSheetObjects_(sheet).reverse()
  });
}

function calcFrameTotalsGas_(game) {
  const frames = (game && Array.isArray(game.frames)) ? game.frames : [];
  const allRolls = [];
  frames.forEach((f, idx) => (f.rolls || []).forEach(r => allRolls.push({ pins: Number(r || 0), frame: idx })));
  let rollIdx = 0, running = 0;
  const totals = [];
  for (let f = 0; f < 10; f++) {
    const r = (frames[f] && Array.isArray(frames[f].rolls)) ? frames[f].rolls.map(v => Number(v || 0)) : [];
    if (f < 9) {
      if (r[0] === 10) {
        if (allRolls[rollIdx + 1] && allRolls[rollIdx + 2]) {
          running += 10 + allRolls[rollIdx + 1].pins + allRolls[rollIdx + 2].pins;
          totals.push(running);
        } else totals.push(null);
        rollIdx += 1;
      } else if (r.length >= 2) {
        if (r[0] + r[1] === 10) {
          if (allRolls[rollIdx + 2]) {
            running += 10 + allRolls[rollIdx + 2].pins;
            totals.push(running);
          } else totals.push(null);
        } else {
          running += r[0] + r[1];
          totals.push(running);
        }
        rollIdx += 2;
      } else {
        totals.push(null);
        rollIdx += r.length;
      }
    } else {
      if ((r[0] === 10 || (r[0] + (r[1] || 0) === 10)) && r.length >= 3) {
        running += r[0] + r[1] + r[2];
        totals.push(running);
      } else if (r.length >= 2 && r[0] + r[1] < 10) {
        running += r[0] + r[1];
        totals.push(running);
      } else totals.push(null);
    }
  }
  return { totals: totals, current: running };
}

function autoDeduceMissing10thThirdRoll_(parsed) {
  const games = (parsed && Array.isArray(parsed.games)) ? parsed.games : [];
  games.forEach(g => {
    const rep = Number(g && g.reportedTotal || 0);
    if (rep <= 0 || !g || !Array.isArray(g.frames) || g.frames.length < 10) return;
    const f10 = g.frames[9];
    if (!f10 || !Array.isArray(f10.rolls)) return;
    const rolls = f10.rolls.map(v => Number(v || 0));
    if (rolls.length !== 2) return;
    const r0 = rolls[0], r1 = rolls[1];
    if (!(r0 === 10 || r0 + r1 === 10)) return;

    const clone = JSON.parse(JSON.stringify(g));
    clone.frames[9].rolls = [r0, r1, 0];
    const baseTotal = calcFrameTotalsGas_(clone).current;
    const diff = rep - baseTotal;
    const isFresh3 = (r0 === 10 && r1 === 10) || (r0 < 10 && r0 + r1 === 10);
    const maxR2 = isFresh3 ? 10 : (10 - r1);

    if (Number.isInteger(diff) && diff >= 0 && diff <= maxR2) {
      f10.rolls.push(diff);
      if (!Array.isArray(f10.leaves)) f10.leaves = [];
      while (f10.leaves.length < 3) f10.leaves.push([]);
      if (!Array.isArray(f10.splits)) f10.splits = [];
      while (f10.splits.length < 3) f10.splits.push(false);
      g.autoDeduced10th3rd = diff;
    }
  });
}

function collectScoreSheetMismatches_(parsed) {
  const issues = [];
  const games = (parsed && Array.isArray(parsed.games)) ? parsed.games : [];
  games.forEach((g, gi) => {
    const calc = calcFrameTotalsGas_(g);
    const rep = Number(g.reportedTotal || 0);
    const fTotals = Array.isArray(g.frameTotals) ? g.frameTotals : [];
    let firstBadFrame = -1;
    for (let f = 0; f < 10; f++) {
      const printed = Number(fTotals[f] || 0);
      if (printed > 0 && calc.totals[f] !== null && calc.totals[f] !== printed) {
        firstBadFrame = f + 1;
        break;
      }
    }
    if ((rep > 0 && calc.current !== rep) || firstBadFrame > 0) {
      issues.push(
        'Game ' + (gi + 1) + ': 計算合計=' + calc.current + '点 / 印字合計=' + (rep || '?') + '点' +
        (firstBadFrame > 0 ? ('（' + firstBadFrame + 'F付近で累計ズレ: 計算' + calc.totals[firstBadFrame - 1] + ' ≠ 印字' + fTotals[firstBadFrame - 1] + '）') : '')
      );
    }
  });
  return issues;
}

function handleScoreSheetAnalyze_(data) {
  const base64 = (data.imageBase64 || '').split(',')[1];
  if (!base64) {
    return jsonOut_({ status: 'error', message: '画像データが空です' });
  }
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return jsonOut_({ status: 'error', message: 'スクリプトプロパティに GEMINI_API_KEY が設定されていません' });
  }

  const prompt = [
    'あなたはボウリングスコアシートの高精度OCR専門アナリストです。',
    'この画像はボウリング場の紙スコアシート・レーンモニター・またはボウリングアプリのスコア画面です（全フレーム下に10本ピン配置図があります）。',
    '1文字・1ピンも間違えないよう、各フレームの「投球記号」「印字されたフレーム累計点」「下の10本ピン配置図」の3つを必ず照合しながら読み取り、以下のJSON形式のみで返してください。',
    '{',
    '  "center": "ボウリング場名（ロゴや印字から。不明なら空文字）",',
    '  "date": "YYYY-MM-DD形式の日付（不明なら空文字）",',
    '  "player": "プレイヤー名（不明なら空文字）",',
    '  "games": [',
    '    {',
    '      "reportedTotal": 最終合計スコア数値,',
    '      "frameTotals": [1F印字累計, 2F印字累計, 3F印字累計, 4F印字累計, 5F印字累計, 6F印字累計, 7F印字累計, 8F印字累計, 9F印字累計, 10F印字累計],',
    '      "frames": [',
    '        {',
    '          "rolls": [1投目倒ピン数, 2投目倒ピン数],',
    '          "leaves": [[1投目後に残ったピン番号の配列], [2投目後に残ったピン番号の配列]],',
    '          "splits": [1投目スプリットならtrue, false]',
    '        }',
    '      ]',
    '    }',
    '  ]',
    '}',
    '厳守ルール:',
    '- framesは必ず1ゲームにつき10要素（1F〜10F）にする。',
    '- ストライク（X / 黒い蝶ネクタイ型・交差マーク）= 10、ガター・ミス（- / G / F）= 0、スペア（/ / 黒い右上がり三角マーク）=「10 - 1投目」（例: 9,/ → [9, 1]）。',
    '- 1〜9Fでストライクのときは rolls:[10], leaves:[[]], splits:[false] の1要素のみ。',
    '- 10Fは最大3要素（例: X,9,/ → rolls:[10,9,1]、X,X,9 → rolls:[10,10,9]、9,- → rolls:[9,0]）。',
    '- 【10F3投目が切れている／印字が無いシート】10Fの3投目欄が画像に写っていない場合は無理に推測せず rolls を2要素（例: [10, 10] や [9, 1]）のまま返し、reportedTotal（合計点）を正確に読み取ること（3投目はシステム側で合計点から正確に自動逆算します）。',
    '- スプリット記号（丸囲み数字⑧⑦・赤字・Sマーク等）が付いている投球は splits を true にする。',
    '- 【10本ピン配置図の厳密な読み取り】各フレーム下の逆三角形ドット図（上段左から7,8,9,10 / 2段目4,5,6 / 3段目2,3 / 最下段1）を読み取る：',
    '  - 薄いグレー点 = 1投目で倒れたピン（leavesに含めない）',
    '  - 黒い点（または濃い点） = 1投目で残り、2投目でカバーしたピン（leaves[0]に含め、leaves[1]には含めない）',
    '  - 赤い点 = 1投目で残り、2投目でも残った（ミスした）ピン（leaves[0]とleaves[1]の両方に含める）',
    '  - 【10F3投目などピン図に写っていない投球の扱い】各フレーム下のピン図は1枠しかないため、10Fの3投目（例: 9 / 9 の最後の9や、X X 9 の最後の9）など画像から残りピン配置が判断できない投球については、絶対に推測して適当なピン番号（10番ピン等）を入れず、倒した本数（rolls）のみ記載し、対応する leaves は必ず空配列 []（残りピンなし）にすること。',
    '  - 整合性チェック：ピン図から明確に読み取れる投球のみ leaves の個数を残り本数と一致させ、判断できない投球は無理に埋めず [] にすること。',
    '- 【検算ルール】各フレームの rolls からボウリング公式ルールで計算した1〜10F累計点が、画像に印字されている frameTotals および reportedTotal と100%一致することを必ず確認してから出力すること。'
  ].join('\n');

  const imgPart = { inline_data: { mime_type: 'image/jpeg', data: base64 } };
  let parsed = callGeminiJson_(apiKey, [{ text: prompt }, imgPart], { highAccuracy: true, temperature: 0 });
  autoDeduceMissing10thThirdRoll_(parsed);

  // 1回目の結果をGAS側で公式ルール検算し、印字スコアとズレがあれば自動で2回目のピンポイント再確認を実行
  const issues1 = collectScoreSheetMismatches_(parsed);
  if (issues1.length > 0) {
    try {
      const fixPrompt = [
        '先ほどあなたが読み取ったスコアシートJSONをボウリング公式ルールで検算したところ、以下のゲームで印字スコアと計算スコアが一致しませんでした：',
        issues1.join('\n'),
        '',
        '【先ほどの読取JSON】',
        JSON.stringify(parsed),
        '',
        '画像をもう一度よく見直し、特にズレが発生したフレームの「投球記号（X / スペア / 数字 / ガター）」「10Fの3投目」「下の10本ピン図」を精査して、すべてのゲームの計算スコアが印字された frameTotals・reportedTotal と100%一致するように修正した完全なJSONのみを返してください。'
      ].join('\n');
      const fixed = callGeminiJson_(apiKey, [{ text: fixPrompt }, imgPart], { highAccuracy: true, temperature: 0 });
      autoDeduceMissing10thThirdRoll_(fixed);
      const issues2 = collectScoreSheetMismatches_(fixed);
      if (fixed && Array.isArray(fixed.games) && fixed.games.length && issues2.length <= issues1.length) {
        parsed = fixed;
      }
    } catch (e) {}
  }

  return jsonOut_({
    status: 'ok',
    parsed: parsed
  });
}

function handleConditionAnalyzeOnly_(ss, data) {
  const base64 = data.imageBase64.split(',')[1];
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return jsonOut_({ status: 'error', message: 'スクリプトプロパティに GEMINI_API_KEY が設定されていません' });
  }

  const prompt = 'この画像はボウリング場のレーンコンディション表（オイルパターン表）です。画像から読み取れる情報をJSONのみで返してください。キー: patternName(パターン名), length(数字とft 例: 41ft), volume(数字とmL 例: 24.8mL), ratio(例: 1:6.5 や 1:2.8), note(オイル分布の特徴と攻略ポイントを日本語80文字以内で)';
  const parsed = callGeminiJson_(apiKey, [
    { text: prompt },
    { inline_data: { mime_type: 'image/jpeg', data: base64 } }
  ]);

  const condType = classifyCondition_(parsed.length || '', parsed.ratio || '');
  parsed.type = condType;

  const conditions = withScriptLock_(() => {
    const cSheet = getOrCreateConditionsSheet_(ss);
    cSheet.appendRow([
      new Date(),
      data.center || '',
      parsed.patternName || '無題パターン',
      condType,
      parsed.length || '',
      parsed.volume || '',
      parsed.ratio || '',
      parsed.note || '',
      ''
    ]);
    return readSheetObjects_(cSheet).reverse();
  });

  return jsonOut_({
    status: 'ok',
    imageUrl: '',
    parsed: parsed,
    conditions: conditions
  });
}

function classifyCondition_(lengthStr, ratioStr) {
  const lenMatch = String(lengthStr).match(/(\d+(?:\.\d+)?)/);
  const len = lenMatch ? parseFloat(lenMatch[1]) : 0;

  let ratioVal = 99;
  const rStr = String(ratioStr);
  if (rStr.includes(':')) {
    const parts = rStr.split(':').map(s => parseFloat(s.replace(/[^0-9.]/g, '')));
    if (parts.length === 2 && parts[0] > 0 && parts[1] > 0) {
      ratioVal = Math.max(parts[0], parts[1]) / Math.min(parts[0], parts[1]);
    }
  } else {
    const num = parseFloat(rStr.replace(/[^0-9.]/g, ''));
    if (!isNaN(num) && num > 0) ratioVal = num;
  }

  const isSport = ratioVal <= 3.0;
  if (!len) return isSport ? 'スポコンM' : 'ミドル';
  if (len <= 37) return isSport ? 'スポコンS' : 'ショート';
  if (len <= 42) return isSport ? 'スポコンM' : 'ミドル';
  return isSport ? 'スポコンL' : 'ロング';
}

function handleCsvParse_(data) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) return jsonOut_({ status: 'error', message: 'GEMINI_API_KEYが未設定です' });
  const sampleCsv = (data.csvText || '').split(/\r?\n/).slice(0, 40).join('\n');
  const prompt = '以下は他社ボウリングアプリやスプレッドシートのCSVデータです。各行を統一フォーマットのJSON配列に変換してください。キー: date(YYYY-MM-DD), player(プレイヤー名), center(ボウリング場), event(イベント名), gamesCount(ゲーム数 数値), scratchTotal(スクラッチ合計 数値), hdcpPerGame(1Gハンデ 数値), totalWithHdcp(ハンデ込合計 数値), average(アベレージ 数値), highGame(ハイスコア 数値), strikeRate(例: 45%), spareRate(例: 70%), tenPinRate(例: 80%), splitRate(例: 10%), punchOutRate(例: 20%), condName(パターン名), condLength(例: 41ft)\n\nCSV:\n' + sampleCsv;
  const records = callGeminiJson_(apiKey, [{ text: prompt }]);
  return jsonOut_({ status: 'ok', records: Array.isArray(records) ? records : [] });
}

function callGeminiJson_(apiKey, parts, opts) {
  const options = opts || {};
  const highAccuracy = Boolean(options.highAccuracy);
  const cache = CacheService.getScriptCache();
  const cacheKey = highAccuracy ? 'GEMINI_OCR_WORKING_MODEL' : 'GEMINI_WORKING_MODEL';
  const cachedModel = cache.get(cacheKey);
  const baseCandidates = highAccuracy
    ? [
        'gemini-2.5-flash',
        'gemini-3.5-flash',
        'gemini-3-flash-preview',
        'gemini-2.5-pro',
        'gemini-2.0-flash',
        'gemini-3.5-flash-lite',
        'gemini-2.5-flash-lite',
        'gemini-flash-latest'
      ]
    : [
        'gemini-3.5-flash-lite',
        'gemini-3.5-flash',
        'gemini-3-flash-preview',
        'gemini-2.5-flash-lite',
        'gemini-2.5-flash',
        'gemini-2.0-flash',
        'gemini-flash-latest'
      ];
  const candidates = cachedModel
    ? [cachedModel, ...baseCandidates.filter(m => m !== cachedModel)]
    : baseCandidates;
  const genCfg = { responseMimeType: 'application/json' };
  if (typeof options.temperature === 'number') {
    genCfg.temperature = options.temperature;
  }
  const payload = JSON.stringify({
    contents: [{ parts: parts }],
    generationConfig: genCfg
  });

  const tried = {};
  let lastErr = '';
  let retryable503Model = '';

  for (let i = 0; i < candidates.length; i++) {
    const model = String(candidates[i]).replace(/^models\//, '');
    if (tried[model]) continue;
    tried[model] = true;
    const result = fetchGeminiModel_(apiKey, model, payload);
    if (result.ok) {
      if (model !== cachedModel) cache.put(cacheKey, model, 21600);
      return result.data;
    }
    lastErr = result.error;
    if (result.code === 503 && !retryable503Model) retryable503Model = model;
    if (![400, 404, 429, 500, 503].includes(result.code)) {
      throw new Error(lastErr);
    }
  }

  // 上記候補がすべて使えない場合、利用可能なflashモデル一覧を自動検出して順に試す
  const fallbackModels = findAvailableFlashModels_(apiKey);
  for (let i = 0; i < fallbackModels.length && i < 8; i++) {
    const model = String(fallbackModels[i]).replace(/^models\//, '');
    if (tried[model]) continue;
    tried[model] = true;
    const result = fetchGeminiModel_(apiKey, model, payload);
    if (result.ok) {
      cache.put(cacheKey, model, 21600);
      return result.data;
    }
    lastErr = result.error;
    if (result.code === 503 && !retryable503Model) retryable503Model = model;
    if (![400, 404, 429, 500, 503].includes(result.code)) {
      throw new Error(lastErr);
    }
  }

  // 一時混雑(503)のモデルがあった場合は少し待って1回だけ再試行
  if (retryable503Model) {
    Utilities.sleep(1800);
    const retryRes = fetchGeminiModel_(apiKey, retryable503Model, payload);
    if (retryRes.ok) {
      cache.put(cacheKey, retryable503Model, 21600);
      return retryRes.data;
    }
    lastErr = retryRes.error;
  }

  throw new Error(lastErr || 'Gemini API呼び出しに失敗しました');
}

function fetchGeminiModel_(apiKey, model, payload) {
  const cleanModel = String(model).replace(/^models\//, '');
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + cleanModel + ':generateContent?key=' + apiKey;
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: payload,
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  const rawText = res.getContentText();
  let json;
  try {
    json = JSON.parse(rawText);
  } catch (e) {
    return { ok: false, code: code, error: 'Gemini APIから不正なレスポンスを受信しました (HTTP ' + code + ')' };
  }
  if (code < 200 || code >= 300) {
    const errMsg = (json.error && json.error.message) ? json.error.message : ('HTTP ' + code);
    return { ok: false, code: code, error: 'Gemini APIエラー (' + cleanModel + '): ' + errMsg };
  }
  const cand = json.candidates && json.candidates[0];
  const txt = cand && cand.content && cand.content.parts && cand.content.parts[0] && cand.content.parts[0].text;
  if (!txt) {
    return { ok: false, code: 500, error: 'Gemini APIから解析結果が返されませんでした' };
  }
  const cleaned = txt.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/i, '').trim();
  try {
    return { ok: true, code: code, data: JSON.parse(cleaned) };
  } catch (e) {
    return { ok: false, code: 500, error: 'Gemini APIのJSON解析に失敗しました: ' + e.message };
  }
}

function findAvailableFlashModels_(apiKey) {
  try {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?key=' + apiKey, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];
    const json = JSON.parse(res.getContentText());
    const excludeRe = /(omni|tts|audio|image|live|robotics|computer-use|embedding)/i;
    const list = (json.models || []).filter(m =>
      m.name &&
      /^models\/gemini-/i.test(m.name) &&
      /flash/i.test(m.name) &&
      !excludeRe.test(m.name) &&
      Array.isArray(m.supportedGenerationMethods) &&
      m.supportedGenerationMethods.includes('generateContent')
    );
    if (!list.length) return [];
    // 新しい世代の標準flashモデルを優先（lite / preview / stable）
    list.sort((a, b) => String(b.name).localeCompare(String(a.name)));
    return list.map(m => String(m.name).replace(/^models\//, ''));
  } catch (e) {
    return [];
  }
}

function withScriptLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('他のユーザーがデータを書き込み中です。数秒後にもう一度お試しください。');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateBallMasterSheet_(ss) {
  let sheet = ss.getSheetByName('ボール一覧');
  if (!sheet) {
    sheet = ss.insertSheet('ボール一覧');
    sheet.appendRow(['発売日', 'メーカー', 'ボール名', 'カバーストック', 'コア', 'RG', 'ΔRG', 'マスバイアス差', '表面仕上げ']);
  }
  return sheet;
}

function getOrCreateScoresSheet_(ss) {
  let sheet = ss.getSheetByName('Scores');
  if (!sheet) {
    sheet = ss.insertSheet('Scores');
    sheet.appendRow(['timestamp', 'date', 'player', 'center', 'event', 'gamesCount', 'scratchTotal', 'hdcpPerGame', 'totalWithHdcp', 'average', 'strikeRate', 'spareRate', 'tenPinRate', 'splitRate', 'punchOutRate', 'highGame', 'condName', 'condType', 'condLength', 'condVolume', 'condRatio', 'condNote', 'condImageUrl', 'gamesJson']);
  }
  return sheet;
}

function getOrCreateConditionsSheet_(ss) {
  let sheet = ss.getSheetByName('Conditions');
  if (!sheet) {
    sheet = ss.insertSheet('Conditions');
    sheet.appendRow(['timestamp', 'center', 'patternName', 'type', 'length', 'volume', 'ratio', 'note', 'imageUrl']);
  }
  return sheet;
}

function handleSavePlayer_(ss, data) {
  const sheet = getOrCreatePlayersSheet_(ss);
  const name = String(data.player || '').trim();
  if (!name) return jsonOut_({ status: 'error', message: 'プレイヤー名を入力してください' });
  const hdcp = Number(data.hdcp || 0);
  const ballsJson = typeof data.ballsJson === 'string' ? data.ballsJson : JSON.stringify(data.balls || []);
  const reqStanceFoot = String(data.stanceFoot || '').trim();
  const now = new Date();

  const rows = sheet.getDataRange().getValues();
  let updated = false;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === name) {
      const existingFoot = String(rows[i][4] || '').trim() || '左足基準';
      const nextFoot = reqStanceFoot || existingFoot;
      sheet.getRange(i + 1, 2, 1, 4).setValues([[hdcp, ballsJson, now, nextFoot]]);
      updated = true;
      break;
    }
  }
  if (!updated) {
    sheet.appendRow([name, hdcp, ballsJson, now, reqStanceFoot || '左足基準']);
  }
  return jsonOut_({
    status: 'ok',
    players: readSheetObjects_(sheet)
  });
}

function getOrCreatePlayersSheet_(ss) {
  let sheet = ss.getSheetByName('Players');
  if (!sheet) {
    sheet = ss.insertSheet('Players');
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['player', 'hdcp', 'ballsJson', 'updatedAt', 'stanceFoot']);
  } else if (sheet.getLastColumn() < 5 || String(sheet.getRange(1, 5).getValue() || '').trim() !== 'stanceFoot') {
    sheet.getRange(1, 5).setValue('stanceFoot');
  }
  if (sheet.getLastRow() === 1) {
    const defaultHoritaBalls = [
      { name: 'ブラックウィドー マニア', brand: 'HAMMER', cover: 'Pearl', core: 'Gas Mask', rg: '2.50 / 0.058', finish: '#1500 Polish' },
      { name: 'ブラックウィドー ツアー V1', brand: 'HAMMER', cover: 'Solid', core: 'Gas Mask', rg: '2.50 / 0.036', finish: '#2000 Abralon' },
      { name: 'エフェクトツアー', brand: 'HAMMER', cover: 'Solid', core: 'Huntsman', rg: '2.47 / 0.036', finish: '#2000 Abralon' },
      { name: 'アイオンマックスパール', brand: 'STORM', cover: 'Pearl', core: 'Element Max A.I.', rg: '2.47 / 0.055', finish: '#1000 Abralon' },
      { name: 'フェイズIII SE', brand: 'STORM', cover: 'Hybrid', core: 'Velocity', rg: '2.48 / 0.051', finish: '#1500 Polish' },
      { name: 'マーヴェル・マックス・ワールド', brand: 'STORM', cover: 'Solid', core: 'Centripetal', rg: '2.48 / 0.050', finish: '#2000 Abralon' },
      { name: 'ノットウレタン', brand: 'HAMMER', cover: 'Urethane', core: 'LED', rg: '2.65 / 0.015', finish: '#1000 Abralon' }
    ];
    sheet.appendRow(['堀田', 0, JSON.stringify(defaultHoritaBalls), new Date(), '左足基準']);
  }
  return sheet;
}

function handleBulkImportCenters_(ss, data) {
  const sheet = getOrCreateCenterMasterSheet_(ss);
  const existingRows = sheet.getDataRange().getValues();
  const existingNames = new Set(existingRows.slice(1).map(r => String(r[1] || '').trim()).filter(Boolean));
  const toAdd = [];
  (data.centers || []).forEach(c => {
    const name = String(c.name || '').trim();
    if (!name || existingNames.has(name)) return;
    existingNames.add(name);
    toAdd.push([c.pref || '', name, c.area || '', c.note || '']);
  });
  if (toAdd.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, toAdd.length, 4).setValues(toAdd);
  }
  return jsonOut_({ status: 'ok', added: toAdd.length, total: existingNames.size });
}

function getOrCreateCenterMasterSheet_(ss) {
  let sheet = ss.getSheetByName('センター一覧');
  if (!sheet) {
    sheet = ss.insertSheet('センター一覧');
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['都道府県', 'センター名', '市区町村・エリア', 'メモ']);
  }
  return sheet;
}

function getOrCreateCentersSheet_(ss) {
  let sheet = ss.getSheetByName('Centers');
  if (!sheet) {
    sheet = ss.insertSheet('Centers');
    sheet.appendRow(['name', 'area', 'note']);
    sheet.appendRow(['ラウンドワン尼崎', '兵庫県尼崎市', '']);
    sheet.appendRow(['ボウルアロー松原店', '大阪府松原市', '']);
    sheet.appendRow(['エックスボウル東大阪', '大阪府東大阪市', '']);
    sheet.appendRow(['四條畷ボウル', '大阪府四條畷市', '']);
  }
  return sheet;
}

function readSheetObjects_(sheet) {
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  const headers = rows[0];
  const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
  return rows.slice(1).map((r, idx) => {
    const obj = { _rowNumber: idx + 2 };
    headers.forEach((h, i) => {
      const val = r[i];
      if (val instanceof Date) {
        if (h === 'timestamp') {
          obj[h] = Utilities.formatDate(val, tz, 'yyyy-MM-dd HH:mm:ss');
        } else {
          obj[h] = Utilities.formatDate(val, tz, 'yyyy-MM-dd');
        }
      } else {
        obj[h] = val;
      }
    });
    return obj;
  });
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateFormAnalysesSheet_(ss) {
  let sheet = ss.getSheetByName('FormAnalyses');
  if (!sheet) {
    sheet = ss.insertSheet('FormAnalyses');
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'timestamp', 'date', 'player', 'style', 'hand',
      'speedLevel', 'revLevel', 'summary', 'detailsJson',
      'framesJson', 'videoUrl', 'note'
    ]);
  }
  return sheet;
}

function handleThrowingFormAnalyze_(ss, data) {
  const player = String(data.player || '').trim();
  if (!player) {
    return jsonOut_({ status: 'error', message: 'プレイヤーを選択してください' });
  }
  const frames = Array.isArray(data.frames) ? data.frames : [];
  if (!frames.length) {
    return jsonOut_({ status: 'error', message: '動画からコマ画像を抽出できませんでした' });
  }
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return jsonOut_({ status: 'error', message: 'スクリプトプロパティに GEMINI_API_KEY が設定されていません' });
  }

  const note = String(data.note || '').trim();
  const analysisMode = String(data.analysisMode || 'form');
  const videoDuration = Number(data.videoDuration || 0);
  const frameTimestamps = Array.isArray(data.frameTimestamps) ? data.frameTimestamps : [];

  const prompt = (analysisMode === 'ball')
    ? [
      'あなたはプロボウリングコーチ兼リリース・回転データ解析アナリストです。',
      '以下の画像は、プレイヤー「' + player + '」のボール中心の投球動画（総時間: ' + (videoDuration ? videoDuration.toFixed(2) + '秒' : '不明') + '）から時系列順に抽出した連続分解写真（' + frames.length + 'コマ）です。',
      (frameTimestamps.length ? '各コマの経過秒数: ' + frameTimestamps.map((t, i) => '#' + (i + 1) + '=' + Number(t).toFixed(2) + 's').join(', ') : ''),
      (note ? 'プレイヤーからの補足情報: ' + note : ''),
      '【最重要ルール】レーンコンディション（オイルの長さや量）は動画から判別できないため、「何フィートで曲がった」「何枚曲がった」「スキッド／フック／ロール区間」「オイル耐性」「バックエンドのキレ」「キャリーダウン」などレーン環境に依存する推測・記述は一切行わないこと。',
      '純粋にプレイヤー自身のリリースとボールの物理特性（球速・おおよその回転数RPM・スピード/レブ比・アクシスチルト・アクシスローテーション・PAP/トラック傾向・着床と回転軸の安定性）のみを分析し、以下のJSON形式のみで返してください。',
      '{',
      '  "style": "球質タイプ（例: スピードドミナント / マッチド（バランス型） / レブドミナント）",',
      '  "hand": "回転方向・利き手（例: 右投げフック / 左投げフック / バックアップ 等）",',
      '  "speedLevel": "推定球速（例: 約25〜27 km/h）",',
      '  "revLevel": "推定回転数（例: 約320〜360 RPM）",',
      '  "summary": "球速・回転数・チルト・ローテーションの組み合わせから見たこの選手の球質の特徴まとめ（レーン依存の記述なし、80〜130文字）",',
      '  "ballMetrics": {',
      '    "speedKmh": "推定球速（例: 約25.5〜27.0 km/h ※経過秒数から推定）",',
      '    "rpmEstimate": "推定回転数（例: 約330〜370 RPM ※模様・ロゴ・テープの回転進みから推定）",',
      '    "axisTiltDeg": "推定アクシスチルト（例: 約12°〜18° / 中チルト）",',
      '    "axisRotationDeg": "推定アクシスローテーション（例: 約45°〜60°）",',
      '    "speedRevBalance": "スピード／レブ比の評価（例: 球速と回転のバランスが取れたマッチド型 等）",',
      '    "papTendency": "PAP・トラック傾向（例: 標準〜ハイトラック傾向 / 回転軸の傾きから推定）",',
      '    "releaseStability": "リリース・着床・回転の純度評価（例: ロフトが少なく初速と回転軸が安定 等）"',
      '  },',
      '  "checks": {',
      '    "approach": "リリース直後のロフト・着床の安定性（40〜70文字）",',
      '    "timing": "球速と回転数（スピード／レブ比）のバランス評価（40〜70文字）",',
      '    "swing": "アクシスチルト（回転軸の傾き）の傾向と安定性（40〜70文字）",',
      '    "release": "アクシスローテーション（横回転の入り方・手首維持）の評価（40〜70文字）",',
      '    "finish": "回転の純度・ブレの少なさ（リリース再現性）の評価（40〜70文字）"',
      '  },',
      '  "strengths": ["球速・回転・リリースの強み1", "強み2"],',
      '  "improvements": ["回転効率やリリース安定性をさらに高める課題1", "課題2"],',
      '  "advice": "球速・回転数・チルト・ローテーションのみを踏まえた実践的なリリース調整アドバイス（レーン依存の記述なし、100〜150文字）",',
      '  "ballRecommendation": "この球質（球速/RPM/チルト/ローテーション）に一般的に相性が良いコア特性・カバー傾向・ドリルレイアウトの目安（80〜120文字）"',
      '}',
      '注意: 動画画質や角度で見えにくい数値は「約◯◯〜◯◯（推定）」のように誠実なレンジ表記で回答し、レーンのオイルや曲がり開始距離（ft）には絶対に言及しないでください。'
    ].filter(Boolean).join('\n')
    : [
      'あなたはプロボウリングコーチです。',
      '以下の画像は、ボウリングプレイヤー「' + player + '」の投球動画から時系列順に抽出した連続分解写真（' + frames.length + 'コマ）です。',
      (note ? 'プレイヤーからの補足情報: ' + note : ''),
      '画像から読み取れるフォームの特徴・詳細データ・実践的なアドバイスを分析し、以下のJSON形式のみで返してください。',
      '{',
      '  "style": "投球タイプ（例: ストローカー / トゥイーナー / クランカー / 両手投げ（ツーハンド） / ローダウン 等）",',
      '  "hand": "利き手・投げ方（例: 右投げ（片手） / 左投げ（片手） / 両手投げ（右） 等）",',
      '  "speedLevel": "球速の傾向（例: 速め / やや速め / 標準 / ややゆったり）",',
      '  "revLevel": "回転の傾向（例: 高回転 / やや高回転 / 中回転 / ナチュラル）",',
      '  "summary": "このプレイヤーのフォーム全体の印象と特徴（日本語80〜130文字）",',
      '  "checks": {',
      '    "approach": "アプローチ・歩数・リズムの観察と評価（40〜70文字）",',
      '    "timing": "プッシュアウェイ〜スイングのタイミング評価（40〜70文字）",',
      '    "swing": "バックスイングの高さ・軌道・肩の開きの評価（40〜70文字）",',
      '    "release": "リリース時の手首・前傾・ボールの転がり評価（40〜70文字）",',
      '    "finish": "スライド・体幹バランス・フォロースルーの評価（40〜70文字）"',
      '  },',
      '  "strengths": ["良い点・強み1（簡潔に）", "良い点・強み2"],',
      '  "improvements": ["伸びしろ・改善ポイント1（簡潔に）", "伸びしろ・改善ポイント2"],',
      '  "advice": "次回の練習ですぐ意識できる実践的なワンポイントアドバイス（日本語100〜150文字）",',
      '  "ballRecommendation": "この投球タイプに相性の良いボール傾向（カバー・コア・表面仕上げの目安、60〜100文字）"',
      '}',
      '注意: 画像から見えにくい項目がある場合も、写っている範囲から無理のない丁寧な表現でプロの視点からコメントしてください。'
    ].filter(Boolean).join('\n');

  const maxFrames = analysisMode === 'ball' ? 10 : 8;
  const parts = [{ text: prompt }];
  frames.slice(0, maxFrames).forEach(f => {
    const b64 = String(f || '').split(',')[1];
    if (b64) {
      parts.push({ inline_data: { mime_type: 'image/jpeg', data: b64 } });
    }
  });

  const parsed = callGeminiJson_(apiKey, parts);

  // スプレッドシートの1セル上限(50,000文字)を超えないようサムネイル配列を安全に収める
  let thumbs = Array.isArray(data.thumbs) ? data.thumbs.slice(0, maxFrames) : [];
  let thumbsStr = JSON.stringify(thumbs);
  while (thumbs.length > 0 && thumbsStr.length > 46000) {
    thumbs.pop();
    thumbsStr = JSON.stringify(thumbs);
  }

  const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const detailsObj = {
    mode: analysisMode,
    ballMetrics: parsed.ballMetrics || null,
    checks: parsed.checks || {},
    strengths: Array.isArray(parsed.strengths) ? parsed.strengths : [],
    improvements: Array.isArray(parsed.improvements) ? parsed.improvements : [],
    advice: parsed.advice || '',
    ballRecommendation: parsed.ballRecommendation || ''
  };

  const formAnalyses = withScriptLock_(() => {
    const sheet = getOrCreateFormAnalysesSheet_(ss);
    sheet.appendRow([
      new Date(),
      todayStr,
      player,
      parsed.style || '',
      parsed.hand || '',
      parsed.speedLevel || '',
      parsed.revLevel || '',
      parsed.summary || '',
      JSON.stringify(detailsObj),
      thumbsStr,
      String(data.videoUrl || '').trim(),
      note
    ]);
    return readSheetObjects_(sheet).reverse();
  });

  return jsonOut_({
    status: 'ok',
    parsed: parsed,
    formAnalyses: formAnalyses
  });
}

function handleDeleteFormAnalysis_(ss, data) {
  const rowNum = Number(data._rowNumber || 0);
  if (!rowNum || rowNum < 2) {
    return jsonOut_({ status: 'error', message: '削除対象の行番号が不正です' });
  }
  const sheet = getOrCreateFormAnalysesSheet_(ss);
  if (rowNum > sheet.getLastRow()) {
    return jsonOut_({ status: 'error', message: '対象データが見つかりません' });
  }
  sheet.deleteRow(rowNum);
  return jsonOut_({
    status: 'ok',
    formAnalyses: readSheetObjects_(sheet).reverse()
  });
}

function handleUpdateFormVideoUrl_(ss, data) {
  const rowNum = Number(data._rowNumber || 0);
  if (!rowNum || rowNum < 2) {
    return jsonOut_({ status: 'error', message: '更新対象の行番号が不正です' });
  }
  const sheet = getOrCreateFormAnalysesSheet_(ss);
  if (rowNum > sheet.getLastRow()) {
    return jsonOut_({ status: 'error', message: '対象データが見つかりません' });
  }
  sheet.getRange(rowNum, 11).setValue(String(data.videoUrl || '').trim());
  return jsonOut_({
    status: 'ok',
    formAnalyses: readSheetObjects_(sheet).reverse()
  });
}

function getOrCreateAiMonthlyReportSheet_(ss) {
  let sheet = ss.getSheetByName('AI月次レポート');
  if (!sheet) {
    sheet = ss.insertSheet('AI月次レポート');
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['対象年月', 'プレイヤー名', '生成日時', '集計サマリーJSON', 'AI分析コメント']);
  }
  return sheet;
}

function handleGetMonthlyAiReport_(ss, data) {
  const player = String(data.player || '').trim();
  const targetYm = String(data.targetYm || '').trim();
  const sheet = getOrCreateAiMonthlyReportSheet_(ss);
  const rows = readSheetObjects_(sheet).reverse();
  if (player && targetYm) {
    const found = rows.find(r => String(r['対象年月'] || '').trim() === targetYm && String(r['プレイヤー名'] || '').trim() === player);
    return jsonOut_({ status: 'ok', report: found || null });
  }
  if (player) {
    const list = rows.filter(r => String(r['プレイヤー名'] || '').trim() === player);
    return jsonOut_({ status: 'ok', reports: list });
  }
  return jsonOut_({ status: 'ok', reports: rows });
}

function calcGameScoreGas_(game) {
  const frames = (game && Array.isArray(game.frames)) ? game.frames : [];
  const allRolls = [];
  frames.forEach(f => (f.rolls || []).forEach(r => allRolls.push(Number(r || 0))));
  let rollIdx = 0, running = 0;
  for (let f = 0; f < 10; f++) {
    const r = (frames[f] && Array.isArray(frames[f].rolls)) ? frames[f].rolls : [];
    if (f < 9) {
      if (r[0] === 10) {
        if (allRolls[rollIdx + 1] !== undefined && allRolls[rollIdx + 2] !== undefined) {
          running += 10 + allRolls[rollIdx + 1] + allRolls[rollIdx + 2];
        }
        rollIdx += 1;
      } else if (r.length === 2) {
        if (r[0] + r[1] === 10) {
          if (allRolls[rollIdx + 2] !== undefined) running += 10 + allRolls[rollIdx + 2];
        } else {
          running += r[0] + r[1];
        }
        rollIdx += 2;
      } else {
        rollIdx += r.length;
      }
    } else {
      if ((r[0] === 10 || (r[0] + (r[1] || 0) === 10)) && r.length === 3) {
        running += r[0] + r[1] + r[2];
      } else if (r.length === 2 && r[0] + r[1] < 10) {
        running += r[0] + r[1];
      }
    }
  }
  return running;
}

function buildMonthlyPlayerSummaries_(allRecords, targetYm) {
  const byPlayer = {};
  (allRecords || []).forEach(r => {
    const dStr = String(r.date || '').trim().replace(/\//g, '-');
    if (dStr.slice(0, 7) !== targetYm) return;
    const player = String(r.player || '').trim();
    if (!player) return;
    if (!byPlayer[player]) byPlayer[player] = [];
    byPlayer[player].push(r);
  });

  const summaries = {};
  Object.keys(byPlayer).forEach(player => {
    const recs = byPlayer[player];
    let gamesCount = 0, totalPins = 0, highGame = 0;
    let strikes = 0, strikeChances = 0, spares = 0, spareChances = 0;
    let tenPinChances = 0, tenPinConverted = 0, splits = 0, firstRolls = 0;
    let nonStrikeWithLeaves = 0;
    const pinLeaveCounts = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0, 7: 0, 8: 0, 9: 0, 10: 0 };
    const ballStats = {};
    const condStats = {};

    recs.forEach(r => {
      const condType = String(r.condType || classifyCondition_(r.condLength || '', r.condRatio || '') || '不明');
      let parsedGames = [];
      try {
        const gs = typeof r.gamesJson === 'string' ? JSON.parse(r.gamesJson) : (r.gamesJson || []);
        if (Array.isArray(gs) && gs.length > 0 && gs[0] && Array.isArray(gs[0].frames)) {
          parsedGames = gs;
        }
      } catch (e) { }

      if (parsedGames.length > 0) {
        parsedGames.forEach(g => {
          const sc = calcGameScoreGas_(g);
          gamesCount++;
          totalPins += sc;
          if (sc > highGame) highGame = sc;

          const bName = String(g.ball || '未指定').trim() || '未指定';
          if (!ballStats[bName]) ballStats[bName] = { games: 0, pins: 0 };
          ballStats[bName].games++;
          ballStats[bName].pins += sc;

          if (!condStats[condType]) condStats[condType] = { games: 0, pins: 0 };
          condStats[condType].games++;
          condStats[condType].pins += sc;

          (g.frames || []).forEach((fr, fi) => {
            const rolls = fr.rolls || [];
            const leaves = fr.leaves || [];
            const sp = fr.splits || [];
            if (fi < 9) {
              if (rolls.length > 0) {
                firstRolls++;
                strikeChances++;
                if (sp[0]) splits++;
                if (rolls[0] === 10) {
                  strikes++;
                } else {
                  const l0 = Array.isArray(leaves[0]) ? leaves[0] : [];
                  if (l0.length > 0) {
                    nonStrikeWithLeaves++;
                    l0.forEach(p => { if (pinLeaveCounts[p] !== undefined) pinLeaveCounts[p]++; });
                  }
                  if (rolls.length === 2) {
                    spareChances++;
                    const isSpare = (rolls[0] + rolls[1] === 10);
                    if (isSpare) spares++;
                    if (l0.length === 1 && l0[0] === 10) {
                      tenPinChances++;
                      if (isSpare) tenPinConverted++;
                    }
                  }
                }
              }
            } else {
              if (rolls.length > 0) {
                firstRolls++;
                strikeChances++;
                if (sp[0]) splits++;
                if (rolls[0] === 10) {
                  strikes++;
                } else {
                  const l0 = Array.isArray(leaves[0]) ? leaves[0] : [];
                  if (l0.length > 0) {
                    nonStrikeWithLeaves++;
                    l0.forEach(p => { if (pinLeaveCounts[p] !== undefined) pinLeaveCounts[p]++; });
                  }
                  if (rolls.length >= 2) {
                    spareChances++;
                    const isSpare = (rolls[0] + rolls[1] === 10);
                    if (isSpare) spares++;
                    if (l0.length === 1 && l0[0] === 10) {
                      tenPinChances++;
                      if (isSpare) tenPinConverted++;
                    }
                  }
                }
              }
            }
          });
        });
      } else {
        const gc = Math.max(1, Number(r.gamesCount || 1));
        const scTot = Number(r.scratchTotal || 0);
        gamesCount += gc;
        totalPins += scTot;
        if (Number(r.highGame || 0) > highGame) highGame = Number(r.highGame || 0);
        if (!condStats[condType]) condStats[condType] = { games: 0, pins: 0 };
        condStats[condType].games += gc;
        condStats[condType].pins += scTot;
      }
    });

    const topLeavePins = Object.keys(pinLeaveCounts)
      .map(k => ({
        pin: Number(k),
        count: pinLeaveCounts[k],
        rate: nonStrikeWithLeaves ? Math.round((pinLeaveCounts[k] / nonStrikeWithLeaves) * 100) + '%' : '0%'
      }))
      .filter(x => x.count > 0)
      .sort((a, b) => b.count - a.count)
      .slice(0, 5);

    const byBall = Object.keys(ballStats)
      .map(k => ({
        ball: k,
        games: ballStats[k].games,
        average: Number((ballStats[k].pins / ballStats[k].games).toFixed(1))
      }))
      .sort((a, b) => b.games - a.games)
      .slice(0, 6);

    const byCondition = Object.keys(condStats)
      .map(k => ({
        condition: k,
        games: condStats[k].games,
        average: Number((condStats[k].pins / condStats[k].games).toFixed(1))
      }))
      .sort((a, b) => b.games - a.games);

    summaries[player] = {
      targetYm: targetYm,
      player: player,
      seriesCount: recs.length,
      gamesCount: gamesCount,
      average: gamesCount ? Number((totalPins / gamesCount).toFixed(1)) : 0,
      highGame: highGame,
      strikeRate: strikeChances ? Math.round((strikes / strikeChances) * 100) + '%' : '-',
      spareRate: spareChances ? Math.round((spares / spareChances) * 100) + '%' : '-',
      tenPinRate: tenPinChances ? Math.round((tenPinConverted / tenPinChances) * 100) + '%' : '-',
      splitRate: firstRolls ? Math.round((splits / firstRolls) * 100) + '%' : '-',
      nonStrikeFramesWithPinData: nonStrikeWithLeaves,
      topLeavePins: topLeavePins,
      byBall: byBall,
      byCondition: byCondition
    };
  });

  return summaries;
}

/**
 * 毎月1日に時間主導型トリガーで自動実行する月次AIコーチングレポート生成関数
 * @param {string} targetYmOptional 省略時は先月（YYYY-MM）を自動対象。手動テスト時は '2026-11' のように指定可能。
 */
function generateMonthlyAiReports(targetYmOptional) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
  let targetYm = String(targetYmOptional || '').trim();
  if (!/^\d{4}-\d{2}$/.test(targetYm)) {
    const now = new Date();
    const prevMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1);
    targetYm = Utilities.formatDate(prevMonth, tz, 'yyyy-MM');
  }

  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('スクリプトプロパティに GEMINI_API_KEY が設定されていません');
  }

  const scores = readSheetObjects_(getOrCreateScoresSheet_(ss));
  const summaries = buildMonthlyPlayerSummaries_(scores, targetYm);
  const playerNames = Object.keys(summaries);
  if (!playerNames.length) {
    Logger.log('対象年月 ' + targetYm + ' のスコアデータがありません。');
    return { targetYm: targetYm, generated: 0, skipped: 0 };
  }

  const reportSheet = getOrCreateAiMonthlyReportSheet_(ss);
  const existingRows = readSheetObjects_(reportSheet);
  const existingKeys = new Set(
    existingRows.map(r => String(r['対象年月'] || '').trim() + '||' + String(r['プレイヤー名'] || '').trim())
  );

  let generated = 0;
  let skipped = 0;

  playerNames.forEach(player => {
    const key = targetYm + '||' + player;
    if (existingKeys.has(key)) {
      Logger.log('スキップ（生成済み）: ' + key);
      skipped++;
      return;
    }

    const summary = summaries[player];
    const prompt = [
      'あなたはプロボウリングコーチです。',
      '以下はプレイヤー「' + player + '」の ' + targetYm + '（先月）の事前集計スタッツです。',
      'このデータをもとに、実践的でわかりやすい月次コーチングレポートを以下のJSON形式のみで日本語出力してください。',
      '{',
      '  "overview": "① 先月の総評（成績・ストライク/スペアのバランス・良かった点、120〜180文字）",',
      '  "pocketAndCarrydown": "② 残ピン傾向から見るポケット入射角・キャリーダウンの課題（残ピンTOP5や10ピン率から読み取れるレーン攻略・入射角の分析、130〜200文字）",',
      '  "nextMonthAction": "③ 今月の改善アクションとボール選択の提案（ボール別・オイル長さ別成績を踏まえた具体的な練習テーマとボール運用提案、130〜200文字）"',
      '}',
      '',
      '【先月サマリーデータ】',
      JSON.stringify(summary)
    ].join('\n');

    const aiRes = callGeminiJson_(apiKey, [{ text: prompt }]);
    const commentObj = {
      overview: aiRes.overview || '',
      pocketAndCarrydown: aiRes.pocketAndCarrydown || '',
      nextMonthAction: aiRes.nextMonthAction || ''
    };

    withScriptLock_(() => {
      reportSheet.appendRow([
        targetYm,
        player,
        Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'),
        JSON.stringify(summary),
        JSON.stringify(commentObj)
      ]);
    });
    existingKeys.add(key);
    generated++;
    Logger.log('生成完了: ' + key);
  });

  return { targetYm: targetYm, generated: generated, skipped: skipped };
}

// 初回のみApps Scriptエディタから「実行」して外部通信（Gemini API）の権限を許可するための関数
function authorizeExternalRequest() {
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/', { muteHttpExceptions: true });
  Logger.log('External request authorized. HTTP ' + res.getResponseCode());
}