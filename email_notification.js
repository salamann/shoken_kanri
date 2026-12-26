function sendReportByMail(sheetName, reportType) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`${sheetName} シートが見つかりません`);
  }

  const values = sheet.getDataRange().getDisplayValues();
  const chartSheetNames = ["まとめ", "時系列円", "アセットアロケーション"];

  const inlineImages = {};
  let comment;

  try {
    comment = retryWithBackoff(
      () => generateComment(sheetName, reportType),
      4
    );
  }
  catch (e) {
    Logger.log(`AI generation failed: ${e}`);
    comment = reportType === "月報"
      ? "前月のAIコメント生成は利用できませんでした。"
      : "前週のAIコメント生成は利用できませんでした。";
  }

  const escapedComment = escapeHtml(comment).replace(/\r?\n/g, "<br>");

  let html = `
  <html>
  <head>
  <style>
  body {
    font-family: Arial, sans-serif;
    background: #f5f7fb;
    color: #333;
    padding: 20px;
  }

  .container {
    max-width: 900px;
    margin: auto;
    background: white;
    border-radius: 12px;
    padding: 24px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
  }

  h2 {
    margin-top: 0;
    color: #1a73e8;
    border-bottom: 2px solid #e0e0e0;
    padding-bottom: 8px;
  }

  .chart {
    text-align: center;
    margin: 20px 0;
  }

  .chart img {
    max-width: 100%;
    border-radius: 8px;
  }

  table {
    width: 100%;
    border-collapse: collapse;
    margin-top: 24px;
    font-size: 14px;
  }

  th {
    background: #1a73e8;
    color: white;
    padding: 10px;
    text-align: left;
  }

  td {
    padding: 10px;
    border-bottom: 1px solid #e5e7eb;
  }

  tr:nth-child(even) {
    background: #f8fafc;
  }

  tr:hover {
    background: #eef5ff;
  }
  </style>
  </head>
  <body>
  <div class="container">
  <h2>投資${reportType}</h2>

  <div style="
    background:#f8fafc;
    border-left:4px solid #1a73e8;
    padding:14px;
    margin:20px 0;
    border-radius:8px;
    line-height:1.6;
  ">
    <div style="
      font-weight:600;
      margin-bottom:6px;
      color:#1a73e8;
    ">
      ${reportType === "月報" ? "前月のまとめ" : "前週のまとめ"}
    </div>
    ${escapedComment}
  </div>
`;

  let chartId = 0;

  chartSheetNames.forEach((name) => {
    const chartSheet = ss.getSheetByName(name);
    if (!chartSheet) {
      return;
    }

    chartSheet.getCharts().forEach((chart) => {
      const cid = `chart${chartId++}`;
      const blob = chart.getBlob().setName(cid);
      inlineImages[cid] = blob;

      html += `
      <div class="chart">
        <img src="cid:${cid}">
      </div>
    `;
    });
  });

  html += '<table>';

  const diffColNames = reportType === "月報"
    ? ["先月比", "前月比"]
    : ["先週比"];
  const diffCol = diffColNames
    .map(header => values[0].indexOf(header))
    .find(index => index >= 0) ?? -1;

  values.forEach((row, i) => {
    html += '<tr>';

    row.forEach((cell, col) => {
      if (i === 0) {
        html += `<th>${escapeHtml(cell)}</th>`;
        return;
      }

      let style = "";
      if (col === diffCol) {
        if (cell.includes("+")) {
          style = `
            color:#2563eb;
            font-weight:600;
            background:#eff6ff;
          `;
        }
        else if (cell.includes("-")) {
          style = `
            color:#dc2626;
            font-weight:600;
            background:#fef2f2;
          `;
        }
      }

      html += `<td style="${style}">${escapeHtml(cell)}</td>`;
    });

    html += '</tr>';
  });

  html += `
  </table>
  </div>
  </body>
  </html>
  `;

  GmailApp.sendEmail(
    EMAIL_TO,
    `資産${reportType}`,
    "HTMLメールをご覧ください",
    {
      htmlBody: html,
      inlineImages: inlineImages
    }
  );
}

function sendSheetByMail() {
  sendReportByMail("週報", "週報");
}

function sendMonthlyReportByMail() {
  sendReportByMail("月報", "月報");
}

function sendAnnualAssetReportByMail(sheetName = "年報個別", rangeA1 = null) {
  let report;
  let generationFailed = false;

  try {
    report = generateAnnualAssetReport(sheetName, rangeA1);
  } catch (e) {
    Logger.log(`Annual AI generation failed: ${e}`);
    report = "年次金融資産レポートの生成に失敗しました。詳細はGASの実行ログをご確認ください。";
    generationFailed = true;
  }

  const subject = `${sheetName} 年次金融資産レポート`;
  const body = generationFailed
    ? `${sheetName} の年次金融資産レポート生成に失敗しました。\n\n${report}`
    : `以下は ${sheetName} の年次金融資産レポートです。\n\n${report}`;

  GmailApp.sendEmail(EMAIL_TO, subject, body);
  return report;
}

function getAnnualReportIndividualJson() {
  return convertSheetRangeToJson(
    "年報個別",
    getLatestAnnualReportRange("年報個別")
  );
}

function parseDateTimestamp(value) {
  if (value instanceof Date) {
    const timestamp = value.getTime();
    return Number.isFinite(timestamp) ? timestamp : null;
  }

  if (typeof value !== "string") {
    return null;
  }

  const match = value.trim().match(/^(\d{4})([/-])(\d{1,2})\2(\d{1,2})$/);
  if (!match) {
    return null;
  }

  const year = Number(match[1]);
  const month = Number(match[3]);
  const day = Number(match[4]);
  const date = new Date(0);
  date.setUTCHours(0, 0, 0, 0);
  date.setUTCFullYear(year, month - 1, day);

  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    return null;
  }

  return date.getTime();
}

function parseNewsDateTimestamp(value) {
  if (value instanceof Date) {
    if (!Number.isFinite(value.getTime())) {
      return null;
    }

    return parseDateTimestamp(
      Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy/MM/dd")
    );
  }

  if (typeof value !== "string") {
    return null;
  }

  const dateOnlyTimestamp = parseDateTimestamp(value);
  if (dateOnlyTimestamp !== null) {
    return dateOnlyTimestamp;
  }

  const timestamp = Date.parse(value.trim());
  if (!Number.isFinite(timestamp)) {
    return null;
  }

  return parseDateTimestamp(
    Utilities.formatDate(
      new Date(timestamp),
      Session.getScriptTimeZone(),
      "yyyy/MM/dd"
    )
  );
}

function getNewsItemsForPeriod(startTimestamp, endTimestamp, targetPeriod) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("ニュース");
  if (!sheet) {
    throw new Error("ニュース シートが見つかりません");
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    throw new Error("ニュース シートにRSS記事がありません");
  }

  const formulaError = values
    .flat()
    .find(value =>
      typeof value === "string" &&
      /^#(?:N\/A|VALUE!|REF!|DIV\/0!|NAME\?|NUM!|NULL!|ERROR!|GETTING_DATA|LOADING\.\.\.|BLOCKED!|SPILL!|CALC!|UNKNOWN!)$/i
        .test(value.trim())
    );
  if (formulaError) {
    throw new Error(`ニュース シートのRSS取得に失敗しています: ${formulaError}`);
  }

  const headers = values[0].map(value =>
    typeof value === "string" ? value.trim().toLowerCase() : ""
  );
  const findHeader = pattern => headers.findIndex(header => pattern.test(header));
  const titleIndex = findHeader(/title|headline|タイトル|見出し/);
  const urlIndex = findHeader(/url|link|リンク|記事url/);
  const dateIndex = findHeader(/date|created|published|日時|日付|公開日|投稿日/);
  const sourceIndex = findHeader(/author|source|publisher|媒体|出典/);
  const summaryIndex = findHeader(/summary|description|概要|要約|説明/);
  const resolvedTitleIndex = titleIndex >= 0 ? titleIndex : 0;

  const items = [];
  const seenUrls = new Set();
  let skippedRows = 0;

  values.slice(1).forEach(row => {
    if (!row.some(value => String(value ?? "").trim() !== "")) {
      return;
    }

    const title = String(row[resolvedTitleIndex] ?? "").trim();
    const urlValue = urlIndex >= 0 ? row[urlIndex] : null;
    const url = /^https?:\/\//i.test(String(urlValue ?? "").trim())
      ? String(urlValue).trim()
      : row.map(value => String(value ?? "").trim())
        .find(value => /^https?:\/\//i.test(value));
    const dateValue = dateIndex >= 0 ? row[dateIndex] : null;
    const dateTimestamp = parseNewsDateTimestamp(dateValue) ??
      row.map(parseNewsDateTimestamp).find(timestamp => timestamp !== null);

    if (!title || !url || dateTimestamp === undefined || dateTimestamp === null) {
      skippedRows++;
      return;
    }

    if (
      dateTimestamp < startTimestamp ||
      dateTimestamp > endTimestamp ||
      seenUrls.has(url)
    ) {
      return;
    }

    seenUrls.add(url);
    const sourceValue = sourceIndex >= 0
      ? String(row[sourceIndex] ?? "").trim()
      : "";
    const source = sourceValue || url.match(/^https?:\/\/([^/?#]+)/i)?.[1] || url;
    const summary = summaryIndex >= 0
      ? String(row[summaryIndex] ?? "").trim()
      : "";

    items.push({
      date: Utilities.formatDate(new Date(dateTimestamp), "UTC", "yyyy/MM/dd"),
      source,
      title,
      summary,
      url
    });
  });

  if (skippedRows > 0) {
    Logger.log(`Skipped ${skippedRows} RSS rows with missing title, URL, or date`);
  }
  if (items.length === 0) {
    throw new Error(`ニュース シートに対象期間内の記事がありません: ${targetPeriod}`);
  }

  return items;
}

function getLatestAnnualReportRange(sheetName = "年報個別") {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`${sheetName} シートが見つかりません`);
  }

  const rows = sheet.getDataRange().getValues();
  const dateGroups = [];
  let currentGroup = null;

  rows.forEach((row, index) => {
    const timestamp = parseDateTimestamp(row[0]);

    if (timestamp === null) {
      currentGroup = null;
      return;
    }

    const rowNumber = index + 1;
    if (currentGroup && rowNumber === currentGroup.endRow + 1) {
      currentGroup.endRow = rowNumber;
      currentGroup.latestDate = Math.max(currentGroup.latestDate, timestamp);
      currentGroup.count++;
      return;
    }

    currentGroup = {
      startRow: rowNumber,
      endRow: rowNumber,
      latestDate: timestamp,
      count: 1
    };
    dateGroups.push(currentGroup);
  });

  const latestGroup = dateGroups
    .filter(group => group.count >= 2)
    .sort((a, b) => b.latestDate - a.latestDate)[0];

  if (!latestGroup) {
    throw new Error(`${sheetName} シートに年報対象期間の日付行が見つかりません`);
  }

  const headerRow = rows[latestGroup.startRow - 2];
  const headers = headerRow
    ? headerRow.slice(0, 12).map(value =>
      typeof value === "string" ? value.trim() : ""
    )
    : [];
  if (
    headers.length !== 12 ||
    headers.some(header => !header) ||
    new Set(headers).size !== headers.length
  ) {
    throw new Error(`${sheetName} シートの年報データの直前に見出し行が見つかりません`);
  }

  return `A${latestGroup.startRow - 1}:L${latestGroup.endRow}`;
}

function convertSheetRangeToJson(sheetName, rangeA1) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`${sheetName} シートが見つかりません`);
  }

  const values = sheet.getRange(rangeA1).getDisplayValues();
  if (values.length === 0) {
    return JSON.stringify({ sheetName, range: rangeA1, headers: [], rows: [] }, null, 2);
  }

  const formulaErrors = values
    .flat()
    .filter(value =>
      /^#(?:N\/A|VALUE!|REF!|DIV\/0!|NAME\?|NUM!|NULL!|ERROR!|GETTING_DATA|LOADING\.\.\.|BLOCKED!|SPILL!|CALC!|UNKNOWN!)$/i
        .test(value.trim())
    );
  if (formulaErrors.length > 0) {
    throw new Error(
      `${sheetName} ${rangeA1} に計算エラーが残っています: ${formulaErrors[0]}`
    );
  }

  const rawHeaders = values[0];
  const dateHeader = rawHeaders[0] || "date";
  const headers = rawHeaders.slice(1).map((h, index) => h || `col${index + 1}`);

  const rows = values.slice(1).map((row) => {
    const item = {
      [dateHeader]: row[0] || null,
    };

    row.slice(1).forEach((cell, colIndex) => {
      item[headers[colIndex]] = parseSheetCellValue(cell);
    });

    return item;
  });

  return JSON.stringify({
    sheetName,
    range: rangeA1,
    headers,
    rows,
  }, null, 2);
}

function parseSheetCellValue(value) {
  if (typeof value !== "string") {
    return value;
  }

  const trimmed = value.trim();
  if (trimmed === "") {
    return null;
  }

  const diffMatch = trimmed.match(/^([+-]¥?[\d,]+)\s*\(([^)]+)\)$/);
  if (diffMatch) {
    return {
      raw: trimmed,
      amount: Number(diffMatch[1].replace(/[¥,]/g, "")),
      rate: diffMatch[2],
    };
  }

  const currencyMatch = trimmed.match(/^([+-]¥?[\d,]+)$/);
  if (currencyMatch) {
    return Number(currencyMatch[1].replace(/[¥,]/g, ""));
  }

  return trimmed;
}

function generateAnnualAssetReport(sheetName = "年報個別", rangeA1 = null) {
  const reportRange = rangeA1 || getLatestAnnualReportRange(sheetName);
  const json = convertSheetRangeToJson(sheetName, reportRange);
  const reportData = JSON.parse(json);
  const dateKey = reportData.rows.length > 0
    ? Object.keys(reportData.rows[0])[0]
    : null;
  const dates = dateKey
    ? reportData.rows
      .map(row => row[dateKey])
      .filter(value => typeof value === "string" && parseDateTimestamp(value) !== null)
      .map(value => value.trim())
    : [];

  if (dates.length < 2) {
    throw new Error(`${sheetName} ${reportRange} から年報対象期間を判定できません`);
  }

  const timestamps = dates.map(parseDateTimestamp);
  const minDate = new Date(Math.min(...timestamps));
  const maxDate = new Date(Math.max(...timestamps));
  const formatDate = date => Utilities.formatDate(date, "UTC", "yyyy/MM/dd");
  const targetPeriod = `${formatDate(minDate)}～${formatDate(maxDate)}`;
  const newsItems = getNewsItemsForPeriod(
    minDate.getTime(),
    maxDate.getTime(),
    targetPeriod
  );
  const prompt = `
あなたは金融資産レポートの編集者です。
以下のJSONデータをもとに、年次の金融資産レポートを日本語で作成してください。

対象期間：
${targetPeriod}

条件:
- 事実ベース
- 金融レポート風
- 投資助言禁止
- 誇張禁止
- 対象期間中の市場の動向を添えてください。（例：FOMC、日銀政策決定会合、大統領発言、主要なセクター動向、○○ショック、等）
- 市場休場日を考慮し、実際に取引が行われた日の市場データを使用してください。
- 対象期間外に公開されたニュースを、対象期間中の出来事として扱わないでください。
- ニュースシートにある記事だけを根拠にし、記載のないニュースや市場データを推測しないでください。

JSONデータ:
${json}

ニュースシートのRSS記事:
${JSON.stringify(newsItems, null, 2)}
`;

  return retryWithBackoff(
    () => generateTextWithGemini(prompt, newsItems),
    4
  );
}


function generateTextWithGemini(prompt, newsItems) {
  const apiKey = PropertiesService
    .getScriptProperties()
    .getProperty("GEMINI_API_KEY");

  if (!apiKey) {
    throw new Error("GEMINI_API_KEY が設定されていません。");
  }

  const model = "gemini-3.5-flash-lite";
  const url =
    `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${apiKey}`;

  const payload = {
    contents: [{
      role: "user",
      parts: [{ text: prompt }]
    }],
    generationConfig: {
      temperature: 0.2
    }
  };

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const status = response.getResponseCode();
  const body = response.getContentText();

  if (status !== 200) {
    const error = new Error(
      `Gemini API Error ${status}: ${body}`
    );
    error.status = status;
    throw error;
  }

  const json = JSON.parse(body);
  const candidate = json.candidates?.[0];

  if (!candidate?.content?.parts) {
    throw new Error("Geminiから有効な回答がありません。");
  }

  // 回答テキスト
  const answer = candidate.content.parts
    .map(part => part.text || "")
    .join("")
    .trim();

  if (!answer) {
    throw new Error("Geminiから空の回答が返されました。");
  }

  Logger.log("=== Gemini Answer ===");
  Logger.log(answer);

  const sourceText = newsItems
    .map((source, index) =>
      `${index + 1}. ${source.date} ${source.source}: ${source.title}\n${source.url}`
    )
    .join("\n");

  return `${answer}\n\n参考情報（ニュースシートのRSS）\n${sourceText}`;
}


function getComparisonPeriodFromTimeSeries(daysBack, reportType) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("時系列円");
  if (!sheet) {
    throw new Error("時系列円 シートが見つかりません");
  }

  const lastRow = sheet.getLastRow();
  if (lastRow === 0) {
    throw new Error("時系列円 シートに日付データがありません");
  }

  const timezone = Session.getScriptTimeZone();
  const timestamps = sheet.getRange(1, 1, lastRow, 1).getValues()
    .map(([value]) => {
      if (value instanceof Date && Number.isFinite(value.getTime())) {
        const [year, month, day] = Utilities
          .formatDate(value, timezone, "yyyy,M,d")
          .split(",")
          .map(Number);
        return Date.UTC(year, month - 1, day);
      }
      return parseDateTimestamp(value);
    })
    .filter(timestamp => timestamp !== null)
    .sort((a, b) => a - b);

  if (timestamps.length === 0) {
    throw new Error("時系列円 シートに有効な日付データがありません");
  }

  const latestTimestamp = timestamps[timestamps.length - 1];
  const comparisonThreshold = latestTimestamp - daysBack * 24 * 60 * 60 * 1000;
  const comparisonTimestamp = timestamps
    .filter(timestamp => timestamp <= comparisonThreshold)
    .pop();

  if (comparisonTimestamp === undefined) {
    throw new Error(`時系列円 シートに${reportType}の比較基準日がありません`);
  }

  const formatDate = timestamp => {
    const date = new Date(timestamp);
    const weekdays = ["日", "月", "火", "水", "木", "金", "土"];
    return `${date.getUTCFullYear()}年${date.getUTCMonth() + 1}月${date.getUTCDate()}日（${weekdays[date.getUTCDay()]}）`;
  };

  return {
    startTimestamp: comparisonTimestamp,
    endTimestamp: latestTimestamp,
    label: `${formatDate(comparisonTimestamp)}～${formatDate(latestTimestamp)}`
  };
}


function escapeHtml(text) {
  return text.replace(/[&<>"']/g, character => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;"
  })[character]);
}


function generateComment(sheetName = "週報", reportType = "週報") {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`${sheetName} シートが見つかりません`);
  }

  const values = sheet.getDataRange().getDisplayValues();

  // ヘッダ
  const headers = values[0];
  if (!headers) {
    throw new Error(`${sheetName} シートにヘッダー行がありません`);
  }

  const nameCol = headers.indexOf("商品名");
  const valueCol = headers.indexOf("市場価値円");
  const diffColNames = reportType === "月報"
    ? ["先月比", "前月比"]
    : ["先週比"];
  const diffCol = diffColNames
    .map(header => headers.indexOf(header))
    .find(index => index >= 0) ?? -1;

  if (nameCol < 0 || valueCol < 0 || diffCol < 0) {
    throw new Error(
      `${sheetName} シートに必要な列がありません。` +
      `商品名=${nameCol}, 市場価値円=${valueCol}, 比較列=${diffCol}`
    );
  }

  if (values.length < 3) {
    throw new Error(`${sheetName} シートの商品データが不足しています`);
  }

  // 商品名のある行だけを商品データとして扱い、空行や小計行を除外する。
  const rows = values
    .slice(1, -1)
    .filter(row => typeof row[nameCol] === "string" && row[nameCol].trim() !== "");
  if (rows.length === 0) {
    throw new Error(`${sheetName} シートに商品データがありません`);
  }

  // 合計行
  const totalRow = values[values.length - 1];

  const totalValue = totalRow[valueCol];
  const totalDiff = diffCol >= 0 ? totalRow[diffCol] : "";

  // 先週比 / 先月比 抽出（数値化）
  const movers = rows.map(r => {
    const diffText = diffCol >= 0 ? r[diffCol] : "";
    const match = diffText.match(/[+-]?¥?([\d,]+)/);
    const diff =
      match ?
        Number(match[1].replace(/,/g, '')) *
        (diffText.includes('-') ? -1 : 1)
        : 0;

    return {
      name: r[nameCol],
      diff: diff
    };
  });

  movers.sort((a, b) => b.diff - a.diff);

  const topGain = movers[0] || { name: "", diff: 0 };
  const topLoss = movers[movers.length - 1] || { name: "", diff: 0 };
  const summaryLabel = reportType === "月報" ? "前月のまとめ" : "前週のまとめ";
  const compareLabel = diffCol >= 0 ? headers[diffCol] : "先週比";
  const targetPeriod = getComparisonPeriodFromTimeSeries(
    reportType === "月報" ? 30 : 7,
    reportType
  );
  const newsItems = getNewsItemsForPeriod(
    targetPeriod.startTimestamp,
    targetPeriod.endTimestamp,
    targetPeriod.label
  );

  const prompt = `
あなたは金融市場を専門とするリサーチアナリストです。

以下の資産データをもとに、投資${reportType}の
「${summaryLabel}」を200～300字程度の日本語で作成してください。

【ニュース情報】
以下のニュースシートのRSS記事を使って、対象期間の市場動向を説明してください。

対象期間：
${targetPeriod.label}

以下の市場について、RSS記事に根拠がある範囲で説明してください。
記事がない市場については触れないでください。

1. 米国株式市場
   - S&P500、NASDAQ、NYダウの動向
   - 主要企業決算、AI・半導体関連ニュース
   - インフレ、FRB、米国金利の動向

2. 新興国市場
   - 中国経済・中国株の動向
   - ドル高・ドル安の影響
   - 新興国市場に影響した具体的ニュース

3. 日本市場
   - 日経平均、TOPIXの動向
   - 日銀政策、為替の影響

【分析ルール】

- ニュースシートの記事だけを根拠にし、記載のないニュースや市場データを推測しない。
- ニュースの発生日と公開日を確認する。
- 対象期間中の市場休場日を考慮し、実際に取引が行われた日の市場データを使用する。
- 対象期間外に公開されたニュースを、対象期間中の出来事として扱わない。
- 市場の上昇・下落を説明する際は具体的な根拠を示す。
- 市場データが確認できない場合、騰落率を推測しない。
- 事実と推測を区別する。
- 一般論を実際に起きたニュースのように記述しない。
- RSS記事だけでは説明できない市場について、無理に動向を説明しない。

【出典】
重要なニュースについて、ニュースシートの記事タイトルとURLを回答に含めること。

ニュースシートのRSS記事:
${JSON.stringify(newsItems, null, 2)}

【資産データ】

総資産: ${totalValue}
${compareLabel}: ${totalDiff}

上昇寄与:
${topGain.name} ${topGain.diff}

下落寄与:
${topLoss.name} ${topLoss.diff}

【出力】
資産データと市場ニュースを関連付けた金融レポートを作成してください。
投資助言は禁止。誇張は禁止。
`;

  return generateTextWithGemini(prompt, newsItems);
}



function retryWithBackoff(fn, maxRetries = 4) {

  for (let attempt = 0; attempt <= maxRetries; attempt++) {

    try {
      return fn();
    }
    catch (e) {
      const retryableStatuses = [408, 429, 500, 502, 503, 504];
      if (
        e &&
        Number.isInteger(e.status) &&
        !retryableStatuses.includes(e.status)
      ) {
        throw e;
      }

      Logger.log(
        `AI call failed attempt=${attempt + 1} error=${e}`
      );

      // 最後なら投げる
      if (attempt === maxRetries) {
        throw e;
      }

      // 8s → 16s → 32s → 64s
      const waitMs =
        Math.pow(2, attempt) * 1000 * 8 +
        Math.floor(Math.random() * 500); // jitter

      Logger.log(`Retry after ${waitMs} ms`);

      Utilities.sleep(waitMs);
    }
  }
}