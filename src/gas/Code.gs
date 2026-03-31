/**
 * ==========================================================
 * 設定項目 (環境に合わせて変更してください)
 * ==========================================================
 */
const SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID_HERE'; // 手順2のID
const DRIVE_FOLDER_ID = 'YOUR_DRIVE_FOLDER_ID_HERE'; // 手順3のID
const GEMINI_API_KEY = 'YOUR_GEMINI_API_KEY_HERE'; // 手順4のキー
const MODEL_NAME = 'gemini-3.1-flash-lite-preview';

/**
 * ==========================================================
 * Webアプリのエントリーポイント
 * ==========================================================
 */
function doGet(e) {
  // index.htmlを評価して出力
  const htmlTemplate = HtmlService.createTemplateFromFile('index');
  return htmlTemplate.evaluate()
    .setTitle('WEB3D Generator & Viewer')
    .setSandboxMode(HtmlService.SandboxMode.IFRAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1'); // モバイル・VRブラウザ対応
}

/**
 * ==========================================================
 * スプレッドシート関連の関数
 * ==========================================================
 */

// シートから全データを取得
function getSpreadsheetData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();

  if (data.length <= 1) return []; // ヘッダーのみの場合は空配列

  const headers = data[0];
  const result = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    result.push({
      rowIndex: i + 1, // シート上の行番号
      id: row[0], // A列: ID
      prompt: row[1], // B列: テーマ・初期プロンプト
      fileId: row[2], // C列: Google Drive ファイルID
      status: row[3], // D列: 生成ステータス
      feedback: row[4], // E列: フィードバックメモ
      regenerateFlag: row[5], // F列: 再生成フラグ
      baseId: row[6] // G列: ベースID
    });
  }
  return result;
}

// データの更新 (特定の行の特定列)
function updateRowData(rowIndex, dataObj) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheets()[0];

  // A=1, B=2, C=3, D=4, E=5, F=6, G=7
  if (dataObj.id !== undefined) sheet.getRange(rowIndex, 1).setValue(dataObj.id);
  if (dataObj.prompt !== undefined) sheet.getRange(rowIndex, 2).setValue(dataObj.prompt);
  if (dataObj.fileId !== undefined) sheet.getRange(rowIndex, 3).setValue(dataObj.fileId);
  if (dataObj.status !== undefined) sheet.getRange(rowIndex, 4).setValue(dataObj.status);
  if (dataObj.feedback !== undefined) sheet.getRange(rowIndex, 5).setValue(dataObj.feedback);
  if (dataObj.regenerateFlag !== undefined) sheet.getRange(rowIndex, 6).setValue(dataObj.regenerateFlag);
  if (dataObj.baseId !== undefined) sheet.getRange(rowIndex, 7).setValue(dataObj.baseId);
}

// 新規行の追加 (フェーズ4 派生保存など)
function appendNewRow(prompt, baseId = '') {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheets()[0];

  const newId = generateUniqueId();
  // [A:ID, B:プロンプト, C:FileID, D:Status, E:Feedback, F:RegenFlag, G:BaseID]
  sheet.appendRow([newId, prompt, '', '未生成', '', false, baseId]);

  return { id: newId, rowIndex: sheet.getLastRow() };
}

function generateUniqueId() {
  return 'W3D_' + new Date().getTime() + '_' + Math.floor(Math.random() * 1000);
}

/**
 * ==========================================================
 * Driveへのファイル保存関連
 * ==========================================================
 */

// ファイルの新規作成
function saveHtmlToDrive(filename, content) {
  const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const blob = Utilities.newBlob(content, MimeType.HTML, filename + '.html');
  const file = folder.createFile(blob);

  // プレビュー用に一般公開権限を付与 (iframeで表示するため)
  // 注: iframeでDriveファイルを表示するのはセキュリティ上制限があるため、
  // 実運用では file.getDownloadUrl() の代わりに WebApp経由で配信するか、
  // 代替手段 (Driveホスティング等) を検討しますが、
  // 最も手軽なのは file.getAlternateLink() などを利用するか、
  // GAS自体からHTMLをテキストで返してフロントエンドのiframe(srcdoc)に流し込む方式です。
  // 今回はフロント側で iframe.srcdoc を使うため、ここでは単に保存するだけにします。

  return file.getId();
}

// ファイルの上書き (フェーズ3 再生成時)
function overwriteHtmlInDrive(fileId, content) {
  try {
    const file = DriveApp.getFileById(fileId);
    file.setContent(content);
    return true;
  } catch (e) {
    console.error('File overwrite failed:', e);
    return false;
  }
}

// ファイル内容の読み取り (フロントエンドでのプレビュー用)
function getHtmlFromDrive(fileId) {
  try {
    const file = DriveApp.getFileById(fileId);
    return file.getBlob().getDataAsString();
  } catch (e) {
    console.error('File read failed:', e);
    return '';
  }
}

/**
 * ==========================================================
 * Gemini API 呼び出し (AI HTML生成処理)
 * ==========================================================
 */

const SYSTEM_PROMPT = `
あなたはプロフェッショナルなWEB3D(A-Frame)エンジニアであり、Generative Artの専門家です。
ユーザーの指示に従い、A-Frame (https://aframe.io/releases/1.5.0/aframe.min.js) を用いた「1ファイルで完結するHTMLコード」を生成してください。
コードは必ず \`\`\`html と \`\`\` で囲み、それ以外の解説テキストは一切出力しないでください。

【最重要要件：プロシージャル・リアルタイム変形（フェーズ4対応）】
生成するHTMLは、後からパラメータをスライダー等で動的に変更できる「プロシージャルな設計」にしてください。
以下の3点を必ずHTML内の \`<script>\` に実装してください。

1. **変数の露出 (WEB3D_CONFIG)**:
   \`<head>\` 内で \`window.WEB3D_CONFIG\` を JSON オブジェクトとして定義し、シーンの主要な要素（波の振幅、速度、オブジェクトの数、メインカラー等）を調整可能にしてください。
   例: \`window.WEB3D_CONFIG = { "amplitude": 1.5, "speed": 0.05, "mainColor": "#ff0088", "count": 20 };\`
   ※必ずキー名にはダブルクォーテーションを付け、有効なJSON形式に近い形で記述してください。

2. **外部からの値受信 (postMessageリスナー)**:
   親フレーム(ビューワー)からの変数更新イベントを受け取る以下のリスナーを必ず記述してください。
   \`\`\`javascript
   window.addEventListener('message', function(event) {
     if (event.data && event.data.type === 'UPDATE_CONFIG') {
       window.WEB3D_CONFIG[event.data.key] = event.data.value;
       // 必要に応じてここでマテリアルの更新や再描画フラグを立てる
     }
   });
   \`\`\`

3. **カスタムコンポーネントによるリアルタイム反映 (tick等)**:
   A-Frameのカスタムコンポーネント(\`AFRAME.registerComponent\`)を作成し、その \`tick\` 関数内で毎フレーム \`window.WEB3D_CONFIG\` の値を読み取り、メッシュの頂点座標（Geometry）や位置・回転・色（Material）に動的に反映させる処理を記述してください。

【その他の要件】
- スマホやMeta Quest 2でも快適に動作するようパフォーマンスに配慮すること。
- A-Frameの primitive (\`<a-box>\` 等) だけでなく、必要に応じて \`THREE.js\` のレベルまで降りて頂点操作を行っても構いません。
- 美しいライティング、影の設定、環境マップ(Environment)等を含めてください。
`;

function callGeminiAPI(userPrompt, previousFeedback = '') {
  const apiUrl = \`https://generativelanguage.googleapis.com/v1beta/models/\${MODEL_NAME}:generateContent?key=\${GEMINI_API_KEY}\`;

  let finalPrompt = "以下のテーマに沿ったA-Frameシーンを作成してください。\nテーマ: " + userPrompt;
  if (previousFeedback) {
    finalPrompt += "\n\n【前回の出力に対する修正指示】\n以下の指示に従って内容を改善してください:\n" + previousFeedback;
  }

  const payload = {
    contents: [
      {
        role: "user",
        parts: [{ text: SYSTEM_PROMPT + "\n\n" + finalPrompt }]
      }
    ],
    generationConfig: {
      temperature: 0.7, // 創造性と安定性のバランス
      maxOutputTokens: 8192 // HTML全文を出力するため大きめに設定
    }
  };

  const options = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(apiUrl, options);
  const json = JSON.parse(response.getContentText());

  if (json.error) {
    throw new Error('Gemini API Error: ' + json.error.message);
  }

  let text = json.candidates[0].content.parts[0].text;

  // HTMLコードブロックの抽出
  const match = text.match(/\`\`\`html\n([\s\S]*?)\n\`\`\`/);
  if (match) {
    return match[1];
  }

  // もしマークダウンがない場合はそのまま返すか、簡単な整形をする
  return text.replace(/\`\`\`/g, '');
}

/**
 * ==========================================================
 * フロントエンドから呼ばれるメイン処理群
 * ==========================================================
 */

// 1. 新規生成 or 再生成の実行 (フェーズ1, フェーズ3)
function executeGeneration(rowIndex) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheets()[0];

  // 指定行のデータを取得
  const rowData = sheet.getRange(rowIndex, 1, 1, 7).getValues()[0];
  const id = rowData[0];
  const prompt = rowData[1];
  let fileId = rowData[2];
  const feedback = rowData[4];
  const isRegen = rowData[5]; // boolean

  try {
    // ステータスを「生成中」に更新
    updateRowData(rowIndex, { status: '生成中...' });

    // AIに生成依頼
    const generatedHtml = callGeminiAPI(prompt, isRegen ? feedback : '');

    if (isRegen && fileId) {
      // 再生成時は上書き
      overwriteHtmlInDrive(fileId, generatedHtml);
      updateRowData(rowIndex, {
        status: '生成済(更新)',
        regenerateFlag: false, // フラグを落とす
        feedback: '' // フィードバックもクリア(任意)
      });
    } else {
      // 新規保存
      fileId = saveHtmlToDrive(id, generatedHtml);
      updateRowData(rowIndex, {
        fileId: fileId,
        status: '生成済'
      });
    }

    return { success: true, fileId: fileId, message: '生成が完了しました' };

  } catch (e) {
    updateRowData(rowIndex, { status: 'エラー: ' + e.message });
    return { success: false, message: e.message };
  }
}

// 2. プレビュー用HTMLの取得
function fetchPreviewHtml(fileId) {
  if (!fileId) return { success: false, html: '' };
  const html = getHtmlFromDrive(fileId);
  return { success: true, html: html };
}

// 3. フィードバックの保存と再生成フラグON (フェーズ3 UIから呼ばれる)
function saveFeedback(rowIndex, feedbackText) {
  updateRowData(rowIndex, {
    feedback: feedbackText,
    regenerateFlag: true
  });
  return { success: true };
}

// 4. 派生保存 (フェーズ4: 変更した変数を埋め込んで別名保存)
function saveDerivedVariant(originalRowIndex, newConfigJsonStr) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheets()[0];
  const rowData = sheet.getRange(originalRowIndex, 1, 1, 7).getValues()[0];

  const baseId = rowData[0];
  const originalPrompt = rowData[1];
  const originalFileId = rowData[2];

  // 元のHTMLを取得
  let html = getHtmlFromDrive(originalFileId);

  // html内の window.WEB3D_CONFIG を置換する
  // (簡単な正規表現で置換。AIの出力フォーマットに依存するため多少のリスクあり)
  const configRegex = /(window\.WEB3D_CONFIG\s*=\s*)([\s\S]*?)(;|\n|<\/script>)/;
  if (configRegex.test(html)) {
    html = html.replace(configRegex, \`$1\${newConfigJsonStr}$3\`);
  } else {
    // もし見つからなければ headの終わりに追加
    html = html.replace('</head>', \`\n<script>\nwindow.WEB3D_CONFIG = \${newConfigJsonStr};\n</script>\n</head>\`);
  }

  // 新規行追加
  const newPrompt = originalPrompt + " (派生パラメータ適用版)";
  const newRow = appendNewRow(newPrompt, baseId);

  // Driveに新規保存
  const newFileId = saveHtmlToDrive(newRow.id, html);

  // スプレッドシート更新
  updateRowData(newRow.rowIndex, {
    fileId: newFileId,
    status: '生成済(派生)'
  });

  return { success: true, newRowIndex: newRow.rowIndex, newFileId: newFileId };
}
