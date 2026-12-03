/**
 * MING HIUS CHINESE LEARNING OS — Google Apps Script Backend (Code.gs)
 * Kiến trúc 4 lớp: Google Sheet (6 Tab) + Google Calendar (Meet) + Code.gs (LockService) + Index.html
 * Kết hợp Gemini Notebook API (quản lý Notebook & nạp nguồn) + Gemini API (tự sinh đề 50 câu / đề Test & ghi thẳng Sheet)
 */

const DEFAULT_CONFIG = {
  timezone: 'Asia/Ho_Chi_Minh',
  sheets: {
    schedule: 'Lịch Học Meet Cố Định',
    roadmap: 'Lộ Trình 1 Chuyên Đề',
    scores: 'Sổ Điểm & Đánh Giá',
    process: 'Quy Trình 40 Câu Lý Thuyết',
    quizzes: 'Kho Đề & 40 Câu',
    vocabs: 'Kho Từ Vựng Unit'
  },
  notebookApi: {
    mode: 'personal_preview', // 'personal_preview' | 'enterprise'
    projectId: '',
    location: 'global'
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MING HIUS CHINESE LEARNING OS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getWorkspaceConfig_() {
  const props = PropertiesService.getUserProperties();
  const saved = props.getProperty('MING_HIUS_WS_CONFIG');
  if (!saved) return DEFAULT_CONFIG;
  try {
    const parsed = JSON.parse(saved);
    return {
      ...DEFAULT_CONFIG,
      ...parsed,
      sheets: { ...DEFAULT_CONFIG.sheets, ...(parsed.sheets || {}) },
      notebookApi: { ...DEFAULT_CONFIG.notebookApi, ...(parsed.notebookApi || {}) }
    };
  } catch (e) {
    return DEFAULT_CONFIG;
  }
}

function saveWorkspaceConfig(newConfig) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const merged = {
      ...getWorkspaceConfig_(),
      ...newConfig,
      sheets: { ...getWorkspaceConfig_().sheets, ...(newConfig.sheets || {}) },
      notebookApi: { ...getWorkspaceConfig_().notebookApi, ...(newConfig.notebookApi || {}) }
    };
    PropertiesService.getUserProperties().setProperty('MING_HIUS_WS_CONFIG', JSON.stringify(merged));
    return { ok: true, config: merged };
  } finally {
    lock.releaseLock();
  }
}

function getDashboardData() {
  const cfg = getWorkspaceConfig_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();
  const todayDate = Utilities.formatDate(now, cfg.timezone, 'yyyy-MM-dd');
  const daysVi = ['Chủ Nhật', 'Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7'];
  const todayDayName = daysVi[now.getDay()];

  const endWeek = new Date(now.getTime() + 7 * 24 * 60 * 60 * 1000);
  const weekEvents = CalendarApp.getDefaultCalendar().getEvents(now, endWeek).map(ev => {
    const desc = ev.getDescription() || '';
    const meetMatch = desc.match(/https:\/\/meet\.google\.com\/[a-z0-9-]+/i);
    return {
      title: ev.getTitle(),
      start: Utilities.formatDate(ev.getStartTime(), cfg.timezone, 'dd/MM HH:mm'),
      end: Utilities.formatDate(ev.getEndTime(), cfg.timezone, 'HH:mm'),
      meetLink: meetMatch ? meetMatch[0] : (ev.getLocation() || '')
    };
  });

  const readTab = (name) => {
    const sh = ss.getSheetByName(name);
    if (!sh) return [];
    const vals = sh.getDataRange().getValues();
    return vals.length > 1 ? vals.slice(1) : [];
  };

  return {
    connected: true,
    todayDate,
    todayDayName,
    config: cfg,
    weekEvents,
    schedule: readTab(cfg.sheets.schedule),
    roadmap: readTab(cfg.sheets.roadmap),
    scoreLogs: readTab(cfg.sheets.scores),
    quizzes: readTab(cfg.sheets.quizzes),
    vocabs: readTab(cfg.sheets.vocabs)
  };
}

function saveQuizToSheet(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const cfg = getWorkspaceConfig_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(cfg.sheets.quizzes);
    if (!sh) {
      sh = ss.insertSheet(cfg.sheets.quizzes);
      sh.appendRow(['ID Đề', 'Ngày tạo', 'Môn/Lesson ID', 'Loại bài', 'Tên chuyên đề', 'Số câu', 'Chuỗi JSON câu hỏi', 'Trạng thái']);
    }
    const today = Utilities.formatDate(new Date(), cfg.timezone, 'yyyy-MM-dd HH:mm');
    const id = payload.id || ('QZ-' + new Date().getTime());
    sh.appendRow([
      id,
      today,
      payload.lessonId || 'HAN1-L00',
      payload.type || 'Lý thuyết theo trình tự',
      payload.title || 'Bộ đề NotebookLM',
      (payload.items || []).length,
      JSON.stringify(payload.items || []),
      'Sẵn sàng'
    ]);
    return { ok: true, id };
  } finally {
    lock.releaseLock();
  }
}

function saveVocabToSheet(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const cfg = getWorkspaceConfig_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(cfg.sheets.vocabs);
    if (!sh) {
      sh = ss.insertSheet(cfg.sheets.vocabs);
      sh.appendRow(['ID Bài', 'Ngày tạo', 'Tên Unit/Bài', 'Số từ/câu', 'Chuỗi JSON', 'Trạng thái']);
    }
    const today = Utilities.formatDate(new Date(), cfg.timezone, 'yyyy-MM-dd HH:mm');
    const id = payload.id || ('VB-' + new Date().getTime());
    sh.appendRow([
      id,
      today,
      payload.lessonId + ' — ' + (payload.title || 'Unit'),
      (payload.items || []).length,
      JSON.stringify(payload.items || []),
      'Sẵn sàng'
    ]);
    return { ok: true, id };
  } finally {
    lock.releaseLock();
  }
}

function submitQuizAttempt(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const cfg = getWorkspaceConfig_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(cfg.sheets.scores);
    if (!sh) {
      sh = ss.insertSheet(cfg.sheets.scores);
      sh.appendRow(['Ngày học', 'Lesson ID', 'Chuyên đề', 'Số câu đúng', 'Điểm (/10)', '% hoàn thành', 'Số câu sai', 'Nhận xét']);
    }
    const today = Utilities.formatDate(new Date(), cfg.timezone, 'yyyy-MM-dd HH:mm');
    const score10 = Math.round((payload.scorePct / 10) * 10) / 10;
    sh.appendRow([
      today,
      payload.lessonId,
      payload.title || 'Quiz',
      payload.correctCount + '/' + payload.totalCount,
      score10,
      payload.scorePct + '%',
      payload.wrongCount || 0,
      payload.note || ''
    ]);
    return { ok: true, score10 };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 1) GEMINI NOTEBOOK API (NOTEBOOKLM): Tạo Notebook & nạp nguồn YouTube/Text cho đúng Lesson ID
 */
function syncLessonToNotebookLM(payload) {
  const cfg = getWorkspaceConfig_();
  const token = ScriptApp.getOAuthToken();
  const isEnt = cfg.notebookApi.mode === 'enterprise';

  if (isEnt && !cfg.notebookApi.projectId) {
    return { ok: false, error: 'Chưa cấu hình Google Cloud Project ID cho NotebookLM Enterprise API.' };
  }

  const baseUrl = isEnt
    ? `https://discoveryengine.us.rep.googleapis.com/v1alpha/projects/${cfg.notebookApi.projectId}/locations/${cfg.notebookApi.location || 'global'}/notebooks`
    : 'https://notebook.googleapis.com/v1/notebooks';

  try {
    let notebookId = payload.notebookId || '';
    if (!notebookId) {
      const createRes = UrlFetchApp.fetch(baseUrl, {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + token },
        payload: JSON.stringify({ title: `[${payload.lessonId}] ${payload.title || 'Chinese Lesson'}` }),
        muteHttpExceptions: true
      });
      const body = JSON.parse(createRes.getContentText() || '{}');
      if (createRes.getResponseCode() >= 400) {
        return { ok: false, error: `HTTP ${createRes.getResponseCode()}: ${body.error ? body.error.message : createRes.getContentText()}` };
      }
      notebookId = body.name || body.notebookId || '';
    }

    if (notebookId && payload.sourceUrl) {
      const sourceEndpoint = notebookId.startsWith('http') ? `${notebookId}/sources` : `${baseUrl}/${notebookId.split('/').pop()}/sources`;
      const srcRes = UrlFetchApp.fetch(sourceEndpoint, {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + token },
        payload: JSON.stringify({ youtubeUrl: payload.sourceUrl, title: `${payload.lessonId} Main Video` }),
        muteHttpExceptions: true
      });
      if (srcRes.getResponseCode() >= 400) {
        return { ok: false, notebookId, error: `Đã tạo Notebook nhưng nạp nguồn lỗi: ${srcRes.getContentText()}` };
      }
    }
    return { ok: true, notebookId, message: 'Đã đồng bộ nguồn lên Gemini Notebook API.' };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

/**
 * 2) TỰ SINH ĐỀ LÝ THUYẾT (THEO TRÌNH TỰ 00:00 -> CUỐI) HOẶC ĐỀ TEST QUA GEMINI API + GHI THẲNG GOOGLE SHEET
 * Lưu ý: Gemini Notebook API hiện chưa có endpoint sinh Quiz trực tiếp, nên Code.gs dùng Gemini API Key
 * (lưu trong Script Properties: GEMINI_API_KEY hoặc truyền từ Web App) để tự sinh JSON chuẩn rồi lưu vào Sheet.
 */
function generateQuizWithGeminiApi(payload) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = (payload.apiKey || props.getProperty('GEMINI_API_KEY') || '').trim();
  if (!apiKey) {
    return { ok: false, error: 'Thiếu Gemini API Key (nhập trên Web App hoặc lưu GEMINI_API_KEY trong Script Properties).' };
  }
  const lessonId = payload.lessonId || 'HAN1-L00';
  const count = Math.min(50, Math.max(5, Number(payload.count) || 20));
  const mode = payload.mode || 'theory_seq'; // 'theory_seq' | 'test_mix'
  const sourceText = String(payload.sourceText || '').trim();
  if (!sourceText) {
    return { ok: false, error: 'Chưa có nội dung nguồn (Document/Transcript) để sinh đề.' };
  }

  const prompt = mode === 'theory_seq'
    ? `Bạn là trợ lý giảng dạy tiếng Trung. Dựa DUY NHẤT trên tài liệu/transcript sau của bài ${lessonId}, hãy tạo ĐÚNG ${count} câu hỏi trắc nghiệm lý thuyết trải đều THEO ĐÚNG TRÌNH TỰ từ đầu đến cuối tài liệu (từ 00:00 đến cuối hoặc Phần 1 đến cuối — TUYỆT ĐỐI KHÔNG xáo trộn). Trả về DUY NHẤT mảng JSON hợp lệ:\n[{"id":"${lessonId}-SEQ-1","order":1,"lessonId":"${lessonId}","timestamp":"00:30","section":"Phần 1","difficulty":"Medium","type":"mc","skill":"vocabulary","q":"...","options":["A","B","C","D"],"answer":0,"errorType":"Vocabulary","explain":"...","sourceIds":["GEMINI-API-${lessonId}"],"verificationStatus":"VERIFIED"}]\n\nNGUỒN BÀI HỌC:\n${sourceText}`
    : `Bạn là trợ lý giảng dạy tiếng Trung. Dựa DUY NHẤT trên tài liệu/transcript sau của bài ${lessonId}, hãy tạo ĐÚNG ${count} câu Đề Test tổng hợp (đa dạng nhận diện, hiểu, vận dụng, sửa lỗi). Trả về DUY NHẤT mảng JSON hợp lệ:\n[{"id":"${lessonId}-TEST-1","order":1,"lessonId":"${lessonId}","timestamp":"","section":"Test tổng hợp","difficulty":"Medium","type":"mc","skill":"grammar","q":"...","options":["A","B","C","D"],"answer":0,"errorType":"Grammar","explain":"...","sourceIds":["GEMINI-API-${lessonId}"],"verificationStatus":"VERIFIED"}]\n\nNGUỒN BÀI HỌC:\n${sourceText}`;

  try {
    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-lite:generateContent?key=${encodeURIComponent(apiKey)}`;
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { responseMimeType: 'application/json' }
      }),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const rawBody = JSON.parse(res.getContentText() || '{}');
    if (code >= 400) {
      return { ok: false, error: `Gemini API HTTP ${code}: ${rawBody.error ? rawBody.error.message : res.getContentText()}` };
    }
    const textOut = rawBody.candidates?.[0]?.content?.parts?.[0]?.text || '[]';
    const items = JSON.parse(textOut);
    if (!Array.isArray(items)) return { ok: false, error: 'Phản hồi không phải mảng JSON.' };

    // Tự động đồng bộ trực tiếp vào Google Sheet
    const sheetSave = saveQuizToSheet({
      lessonId,
      type: mode === 'theory_seq' ? `Lý thuyết theo trình tự (${items.length} câu)` : `Đề Test (${items.length} câu)`,
      title: payload.title || lessonId,
      items
    });
    return { ok: true, items, sheetId: sheetSave.id };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

/**
 * 3) TRỢ LÝ AI HỌC TIẾNG TRUNG 100% MIỄN PHÍ (Hỗ trợ Gemini Free Tier / Groq Free / OpenRouter Free)
 * Lưu khóa an toàn trong Script Properties (FREE_AI_API_KEY hoặc GEMINI_API_KEY) hoặc nhận từ Web App.
 */
function askFreeAiAssistant(payload) {
  const props = PropertiesService.getScriptProperties();
  const provider = payload.provider || 'gemini_flash_lite_paid';
  const apiKey = (payload.apiKey || props.getProperty('FREE_AI_API_KEY') || props.getProperty('GEMINI_API_KEY') || '').trim();
  if (!apiKey) {
    return { ok: false, error: 'Chưa có API Key miễn phí. Hãy lấy miễn phí tại aistudio.google.com/apikey, console.groq.com hoặc openrouter.ai.' };
  }

  const systemPrompt = payload.systemPrompt || 'Bạn là trợ lý Ling Ling dạy tiếng Trung cho người Việt, chỉ dùng kiến thức đúng bài học hiện tại.';
  const userMessage = String(payload.message || '').trim();
  if (!userMessage) return { ok: false, error: 'Tin nhắn trống.' };

  try {
    if (provider === 'gemini_flash_lite_paid' || provider === 'gemini_free') {
      const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-lite:generateContent?key=${encodeURIComponent(apiKey)}`;
      const res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({
          systemInstruction: { parts: [{ text: systemPrompt }] },
          contents: [{ parts: [{ text: userMessage }] }]
        }),
        muteHttpExceptions: true
      });
      const data = JSON.parse(res.getContentText() || '{}');
      if (res.getResponseCode() >= 400) return { ok: false, error: data.error ? data.error.message : res.getContentText() };
      return { ok: true, reply: data.candidates?.[0]?.content?.parts?.[0]?.text || 'Không nhận được phản hồi.' };
    }

    const endpoint = provider === 'groq_free'
      ? 'https://api.groq.com/openai/v1/chat/completions'
      : 'https://openrouter.ai/api/v1/chat/completions';
    const model = provider === 'groq_free'
      ? 'llama-3.3-70b-versatile'
      : 'google/gemma-3-27b-it:free';

    const res = UrlFetchApp.fetch(endpoint, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + apiKey },
      payload: JSON.stringify({
        model,
        messages: [
          { role: 'system', content: systemPrompt },
          { role: 'user', content: userMessage }
        ]
      }),
      muteHttpExceptions: true
    });
    const data = JSON.parse(res.getContentText() || '{}');
    if (res.getResponseCode() >= 400) return { ok: false, error: data.error ? data.error.message : res.getContentText() };
    return { ok: true, reply: data.choices?.[0]?.message?.content || 'Không nhận được phản hồi.' };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

/**
 * 4) AI AUTOPILOT: TỰ ĐỘNG TỔNG HỢP BÁO CÁO TUẦN & GỬI GMAIL (CHẠY ĐỊNH KỲ CHỦ NHẬT 20:00)
 * Kết hợp luật cứng (đọc dữ liệu thật từ Sổ Điểm & Kho Đề) + Free AI API để phân tích & đề xuất lộ trình 7 ngày.
 */
function runWeeklyAiReportAndEmail(customPayload) {
  const dash = getDashboardData();
  const recentScores = (dash.scoreLogs || []).slice(-15);
  const summaryRaw = [
    `Ngày báo cáo: ${dash.todayDate} (${dash.todayDayName})`,
    `Số lượt ghi điểm gần đây: ${recentScores.length}`,
    `Dữ liệu điểm gần nhất: ${JSON.stringify(recentScores.slice(-5))}`,
    customPayload && customPayload.errorSummary ? `Lỗi thật từ Error Clinic: ${customPayload.errorSummary}` : ''
  ].filter(Boolean).join('\n');

  const aiRes = askFreeAiAssistant({
    provider: (customPayload && customPayload.provider) || 'gemini_free',
    apiKey: (customPayload && customPayload.apiKey) || '',
    systemPrompt: 'Bạn là AI Strategist của MING HIUS CHINESE LEARNING OS. Hãy viết báo cáo tuần ngắn gọn bằng tiếng Việt gồm: 1) Tiến độ thực tế, 2) Top lỗi cần vá, 3) Lộ trình 7 ngày tới (mỗi ngày 20-30 phút). Không bịa số liệu ngoài dữ liệu được cung cấp.',
    message: `Hãy tổng hợp báo cáo tuần từ dữ liệu thực tế sau:\n${summaryRaw}`
  });

  const reportText = aiRes.ok
    ? aiRes.reply
    : `[Báo cáo tự động - Chưa có Free API Key]\n${summaryRaw}\n\n(Gắn FREE_AI_API_KEY trong Script Properties để AI tự phân tích chuyên sâu.)`;

  const email = Session.getActiveUser().getEmail();
  if (email) {
    MailApp.sendEmail({
      to: email,
      subject: `[MING HIUS CHINESE OS] Báo cáo học tập & Lộ trình tuần (${dash.todayDate})`,
      body: reportText
    });
  }
  return { ok: true, emailedTo: email || 'Chưa xác định email', report: reportText };
}

/**
 * Cài đặt Trigger tự động chạy 20:00 Chủ Nhật hằng tuần (100% miễn phí trên Google Apps Script)
 */
function installWeeklySundayTrigger() {
  const existing = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'runWeeklyAiReportAndEmail');
  existing.forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runWeeklyAiReportAndEmail')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(20)
    .create();
  return { ok: true, message: 'Đã cài Trigger tự động gửi báo cáo tuần vào 20:00 Chủ Nhật hằng tuần!' };
}


/**
 * QUẢN LÝ NGÂN SÁCH GEMINI 2.5 FLASH-LITE PAID TIER ($0.10/1M input, $0.40/1M output)
 * Mặc định trần 3.00 USD/tháng (tối đa cấu hình 5.00 USD/tháng) — tự khóa gọi API nếu chạm trần.
 */
function checkAndRecordBudget_(inTokens, outTokens, maxBudgetUsd) {
  const props = PropertiesService.getScriptProperties();
  const ym = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM');
  const key = 'MING_HIUS_SPEND_' + ym;
  const limit = Math.min(5.0, Math.max(1.0, Number(maxBudgetUsd) || 3.0));
  const current = Number(props.getProperty(key) || '0');
  if (inTokens === 0 && outTokens === 0) {
    return { allowed: current < limit, currentUsd: current, limitUsd: limit, month: ym };
  }
  const delta = (Number(inTokens) * 0.10 + Number(outTokens) * 0.40) / 1000000;
  const next = current + delta;
  props.setProperty(key, next.toFixed(6));
  return { allowed: next < limit, currentUsd: next, limitUsd: limit, deltaUsd: delta, month: ym };
}

/**
 * 5) ALL-IN-ONE GOOGLE WORKSPACE GENERATOR (DRIVE FOLDER + DOCS + FORMS QUIZ + SLIDES)
 * Tự động tạo thư mục Drive theo từng Lesson ID để không bị loạn file, rồi xuất đồng bộ Doc / Form / Slide.
 */
function getOrCreateLessonFolder_(lessonId) {
  const rootName = 'MING_HIUS_CHINESE_OS';
  let rootIter = DriveApp.getFoldersByName(rootName);
  let root = rootIter.hasNext() ? rootIter.next() : DriveApp.createFolder(rootName);
  let subIter = root.getFoldersByName(lessonId);
  return subIter.hasNext() ? subIter.next() : root.createFolder(lessonId);
}

function moveFileToFolder_(fileId, folder) {
  try {
    const file = DriveApp.getFileById(fileId);
    file.moveTo(folder);
  } catch (e) {}
}

/**
 * 5A. Xuất giáo án & Handout bài học ra Google Docs
 */
function exportLessonToGoogleDoc(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const lessonId = payload.lessonId || 'HAN1-L00';
    const title = payload.title || lessonId;
    const folder = getOrCreateLessonFolder_(lessonId);
    const doc = DocumentApp.create(`[${lessonId}] Handout & Ghi chú — ${title}`);
    const body = doc.getBody();

    body.appendParagraph(`MING HIUS CHINESE LEARNING OS — ${lessonId}`).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendParagraph(title).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    if (payload.topic) body.appendParagraph(`Chủ đề: ${payload.topic}`);
    if (payload.videoUrl) body.appendParagraph(`Video YouTube chính: ${payload.videoUrl}`);

    if (payload.objectives && payload.objectives.length) {
      body.appendParagraph('1. Mục tiêu bài học').setHeading(DocumentApp.ParagraphHeading.HEADING2);
      payload.objectives.forEach(o => body.appendListItem(String(o)));
    }

    if (payload.vocabulary && payload.vocabulary.length) {
      body.appendParagraph('2. Từ vựng cốt lõi').setHeading(DocumentApp.ParagraphHeading.HEADING2);
      const tableData = [['Hanzi', 'Pinyin', 'Nghĩa tiếng Việt', 'Ví dụ']];
      payload.vocabulary.forEach(v => {
        tableData.push([String(v.hanzi || ''), String(v.pinyin || ''), String(v.meaning || ''), String(v.example || '')]);
      });
      body.appendTable(tableData);
    }

    if (payload.grammar && payload.grammar.length) {
      body.appendParagraph('3. Trọng tâm Ngữ pháp').setHeading(DocumentApp.ParagraphHeading.HEADING2);
      payload.grammar.forEach(g => {
        body.appendParagraph(`• ${g.title}: ${g.formula}`).setBold(true);
        if (g.meaning) body.appendParagraph(`  Ý nghĩa: ${g.meaning}`);
        if (g.commonMistake) body.appendParagraph(`  Lỗi hay gặp: ${g.commonMistake}`);
      });
    }

    if (payload.errors && payload.errors.length) {
      body.appendParagraph('4. Nhật ký lỗi sai thật (Error Clinic)').setHeading(DocumentApp.ParagraphHeading.HEADING2);
      payload.errors.forEach(er => {
        body.appendListItem(`[${er.errorType} • ${er.status}] Sai: ${er.originalAnswer} → Đúng: ${er.correctContent}`);
      });
    }

    if (payload.freeNote) {
      body.appendParagraph('5. Ghi chú cá nhân (Take Note)').setHeading(DocumentApp.ParagraphHeading.HEADING2);
      body.appendParagraph(String(payload.freeNote));
    }

    doc.saveAndClose();
    moveFileToFolder_(doc.getId(), folder);
    return { ok: true, docUrl: doc.getUrl(), folderUrl: folder.getUrl() };
  } catch (e) {
    return { ok: false, error: String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 5B. Xuất bộ câu hỏi Lý thuyết (theo trình tự) hoặc Đề Test ra Google Form chấm điểm tự động
 */
function exportQuizToGoogleForm(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const lessonId = payload.lessonId || 'HAN1-L00';
    const items = payload.quizBank || [];
    if (!items.length) return { ok: false, error: 'Chưa có câu hỏi nào trong bài để tạo Google Form.' };

    const folder = getOrCreateLessonFolder_(lessonId);
    const form = FormApp.create(`[${lessonId}] ${payload.mode === 'test_mix' ? 'Đề Test Tổng Hợp' : 'Luyện Lý Thuyết Theo Trình Tự'} — ${payload.title || ''}`);
    form.setIsQuiz(true);
    form.setDescription(`Tạo tự động từ MING HIUS CHINESE LEARNING OS (${items.length} câu).`);

    items.forEach((q, idx) => {
      const label = `Câu ${idx + 1}${q.timestamp ? ` [${q.timestamp}]` : ''}: ${q.q}`;
      if (q.options && q.options.length) {
        const mc = form.addMultipleChoiceItem();
        mc.setTitle(label).setPoints(1);
        const choices = q.options.map((opt, oi) => mc.createChoice(String(opt), oi === Number(q.answer)));
        mc.setChoices(choices);
        if (q.explain) {
          mc.setFeedbackForCorrect(FormApp.createFeedback().setText('Chính xác! ' + q.explain).build());
          mc.setFeedbackForIncorrect(FormApp.createFeedback().setText('Cần xem lại: ' + q.explain).build());
        }
      } else {
        const txt = form.addTextItem();
        txt.setTitle(label + (q.accepted ? ` (Gợi ý đáp án: ${q.accepted[0]})` : ''));
      }
    });

    moveFileToFolder_(form.getId(), folder);
    return { ok: true, formUrl: form.getPublishedUrl(), editUrl: form.getEditUrl(), folderUrl: folder.getUrl() };
  } catch (e) {
    return { ok: false, error: String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 5C. Xuất bài giảng tóm tắt & Flashcards ôn tập ra Google Slides
 */
function exportLessonToGoogleSlides(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const lessonId = payload.lessonId || 'HAN1-L00';
    const title = payload.title || lessonId;
    const folder = getOrCreateLessonFolder_(lessonId);
    const deck = SlidesApp.create(`[${lessonId}] Slide Bài Học — ${title}`);

    // Slide 1: Cover
    const s1 = deck.getSlides()[0];
    s1.getBackground().setSolidFill('#FAF7F2');
    const shapes1 = s1.getShapes();
    if (shapes1[0]) shapes1[0].getText().setText(`${lessonId} — ${title}`);
    if (shapes1[1]) shapes1[1].getText().setText(`${payload.topic || ''}\nMING HIUS CHINESE LEARNING OS`);

    // Slide 2: Objectives
    if (payload.objectives && payload.objectives.length) {
      const s2 = deck.appendSlide(SlidesApp.PredefinedLayout.TITLE_AND_BODY);
      s2.getBackground().setSolidFill('#FAF7F2');
      s2.getShapes()[0].getText().setText(`Mục tiêu bài ${lessonId}`);
      s2.getShapes()[1].getText().setText(payload.objectives.map((o, i) => `${i + 1}. ${o}`).join('\n'));
    }

    // Slides Từ vựng (gom 5 từ / slide cho thoáng)
    const vocabs = payload.vocabulary || [];
    for (let i = 0; i < vocabs.length; i += 5) {
      const chunk = vocabs.slice(i, i + 5);
      const sv = deck.appendSlide(SlidesApp.PredefinedLayout.TITLE_AND_BODY);
      sv.getBackground().setSolidFill('#FAF7F2');
      sv.getShapes()[0].getText().setText(`Từ vựng cốt lõi (${i + 1}–${i + chunk.length})`);
      sv.getShapes()[1].getText().setText(chunk.map(v => `• ${v.hanzi} (${v.pinyin}): ${v.meaning}`).join('\n'));
    }

    // Slides Ngữ pháp
    (payload.grammar || []).forEach(g => {
      const sg = deck.appendSlide(SlidesApp.PredefinedLayout.TITLE_AND_BODY);
      sg.getBackground().setSolidFill('#FAF7F2');
      sg.getShapes()[0].getText().setText(g.title || 'Ngữ pháp');
      sg.getShapes()[1].getText().setText(`Công thức: ${g.formula || ''}\nÝ nghĩa: ${g.meaning || ''}\nLỗi hay gặp: ${g.commonMistake || ''}`);
    });

    deck.saveAndClose();
    moveFileToFolder_(deck.getId(), folder);
    return { ok: true, slideUrl: deck.getUrl(), folderUrl: folder.getUrl() };
  } catch (e) {
    return { ok: false, error: String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 5D. 1-CLICK ALL-IN-ONE: Xuất trọn bộ Google Sheet + Docs + Forms Quiz + Slides vào cùng 1 thư mục Drive
 */
function generateAllInOneWorkspacePack(payload) {
  const docRes = exportLessonToGoogleDoc(payload);
  const formRes = exportQuizToGoogleForm(payload);
  const slideRes = exportLessonToGoogleSlides(payload);

  // Ghi nhận link tài liệu vào tab Lộ Trình / Kho Đề trong Google Sheet
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('Kho Học Liệu All-in-One');
    if (!sh) {
      sh = ss.insertSheet('Kho Học Liệu All-in-One');
      sh.appendRow(['Ngày tạo', 'Lesson ID', 'Tên bài', 'Google Doc', 'Google Form Quiz', 'Google Slides', 'Thư mục Drive']);
    }
    const today = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm');
    sh.appendRow([
      today,
      payload.lessonId || '',
      payload.title || '',
      docRes.docUrl || docRes.error || '',
      formRes.formUrl || formRes.error || '',
      slideRes.slideUrl || slideRes.error || '',
      docRes.folderUrl || slideRes.folderUrl || ''
    ]);
  } catch (e) {}

  return {
    ok: true,
    docUrl: docRes.docUrl || '',
    formUrl: formRes.formUrl || '',
    formEditUrl: formRes.editUrl || '',
    slideUrl: slideRes.slideUrl || '',
    folderUrl: docRes.folderUrl || slideRes.folderUrl || ''
  };
}

/**
 * 6) TỰ ĐỘNG TẠO GOOGLE FORM "SĂN LỖI TUẦN" & GỬI KÈM BÁO CÁO CHỦ NHẬT 20:00
 * Đồng bộ lỗi thật từ Error Clinic lên Sheet "Nhật Ký Lỗi Sai", rồi tự dùng Gemini 2.5 Flash-Lite sinh 10 câu Transfer mới.
 */
function syncErrorLogToSheet(errors) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('Nhật Ký Lỗi Sai');
    if (!sh) {
      sh = ss.insertSheet('Nhật Ký Lỗi Sai');
      sh.appendRow(['Error ID', 'Lesson ID', 'Loại lỗi', 'Câu trả lời gốc', 'Nội dung đúng', 'Giải thích', 'Trạng thái', 'Số lần lặp']);
    }
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 8).clearContent();
    const rows = (errors || []).map(e => [
      e.id || '', e.lessonId || '', e.errorType || '', e.originalAnswer || '',
      e.correctContent || '', e.explanation || '', e.status || 'NEW', e.repeatCount || 1
    ]);
    if (rows.length) sh.getRange(2, 1, rows.length, 8).setValues(rows);
    return { ok: true, count: rows.length };
  } finally {
    lock.releaseLock();
  }
}

function generateWeeklyErrorHuntForm_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Nhật Ký Lỗi Sai');
  if (!sh || sh.getLastRow() <= 1) return { ok: false, reason: 'Chưa có lỗi tồn đọng trong tab Nhật Ký Lỗi Sai.' };

  const unresolved = sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues()
    .filter(r => r[0] && String(r[6]).toUpperCase() !== 'RESOLVED');
  if (!unresolved.length) return { ok: false, reason: 'Tất cả lỗi đều đã RESOLVED!' };

  const budget = checkAndRecordBudget_(0, 0, 3.0);
  if (!budget.allowed) return { ok: false, reason: 'Đã chạm trần ngân sách tháng — tạm dừng sinh Form tự động.' };

  const errContext = unresolved.slice(0, 10).map(r => `[${r[1]} - ${r[2]}] Sai: ${r[3]} | Đúng: ${r[4]} (${r[5]})`).join('\n');
  const aiRes = askFreeAiAssistant({
    provider: 'gemini_flash_lite_paid',
    systemPrompt: 'Bạn là hệ thống tạo đề Retest chuyển giao cho người học tiếng Trung. Từ danh sách lỗi thật dưới đây, hãy tạo tối đa 10 câu trắc nghiệm MỚI (khác câu gốc nhưng kiểm tra đúng quy tắc bị sai). Trả về DUY NHẤT mảng JSON: [{"q":"...","options":["A","B","C","D"],"answer":0,"explain":"..."}]',
    message: errContext
  });
  if (!aiRes.ok) return { ok: false, reason: aiRes.error };

  try {
    let cleaned = String(aiRes.reply || '').replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/i, '').trim();
    const items = JSON.parse(cleaned);
    if (!Array.isArray(items) || !items.length) return { ok: false, reason: 'AI không trả về mảng câu hỏi.' };
    const today = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
    const formRes = exportQuizToGoogleForm({
      lessonId: 'WEEKLY_ERROR_HUNTS',
      title: `Săn Lỗi Tuần (${today})`,
      mode: 'test_mix',
      quizBank: items
    });
    return formRes;
  } catch (e) {
    return { ok: false, reason: String(e) };
  }
}

/**
 * Trigger Chủ Nhật 20:00 nâng cấp: Báo cáo AI + Tự sinh Google Form "Săn Lỗi Tuần" + Gửi Gmail
 */
function runWeeklyAutopilotComplete() {
  const formRes = generateWeeklyErrorHuntForm_();
  const extraNote = formRes.ok
    ? `\n\n🎯 LINK GOOGLE FORM "SĂN LỖI TUẦN" (Làm 5 phút để đóng lỗi sang RESOLVED):\n${formRes.formUrl}`
    : `\n\n(Chưa tạo Form Săn Lỗi Tuần: ${formRes.reason || ''})`;
  const rep = runWeeklyAiReportAndEmail({ errorSummary: extraNote });
  const email = Session.getActiveUser().getEmail();
  if (email && formRes.ok) {
    MailApp.sendEmail({
      to: email,
      subject: `[MING HIUS] 🎯 Đề Săn Lỗi Tuần sẵn sàng (${Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM')})`,
      body: `Chào bạn!\n\nForm Mini-Test Săn Lỗi Tuần dựa trên lỗi thật của bạn đã sẵn sàng:\n👉 Làm bài ngay: ${formRes.formUrl}\n✏️ Chỉnh sửa Form: ${formRes.editUrl}\n\nCố lên nhé!`
    });
  }
  return { ok: true, formUrl: formRes.formUrl || '', report: rep.report };
}

/**
 * =========================================================================
 * 7) 6 SIÊU MODULE TỰ ĐỘNG HÓA GOOGLE WORKSPACE + GEMINI 2.5 FLASH-LITE
 * =========================================================================
 */

/**
 * 7A. Đặt lịch ôn tập Spaced Repetition (+1, +3, +7, +21 ngày) lên Google Calendar
 */
function scheduleSpacedRepetitionEvents(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const lessonId = payload.lessonId || 'HAN1-L00';
    const title = payload.title || lessonId;
    const cal = CalendarApp.getDefaultCalendar();
    const offsets = [1, 3, 7, 21];
    const created = [];
    const now = new Date();

    offsets.forEach((days, idx) => {
      const start = new Date(now.getTime() + days * 24 * 60 * 60 * 1000);
      start.setHours(20, 0, 0, 0);
      const end = new Date(start.getTime() + 15 * 60 * 1000);
      const evTitle = `[Ôn SRS #${idx + 1} • +${days}d] ${lessonId} — ${title}`;
      const desc = [
        `Nhắc ôn tập 15 phút (Spaced Repetition) cho bài ${lessonId}.`,
        payload.formUrl ? `📝 Google Form ôn tập: ${payload.formUrl}` : '',
        payload.docUrl ? `📄 Google Doc bài học: ${payload.docUrl}` : '',
        payload.folderUrl ? `📁 Thư mục Drive: ${payload.folderUrl}` : ''
      ].filter(Boolean).join('\n');
      cal.createEvent(evTitle, start, end, { description: desc });
      created.push(`+${days} ngày (${Utilities.formatDate(start, 'Asia/Ho_Chi_Minh', 'dd/MM')})`);
    });
    return { ok: true, message: 'Đã đặt 4 lịch ôn SRS trên Calendar: ' + created.join(', ') };
  } catch (e) {
    return { ok: false, error: String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 7B. Trigger onFormSubmit: Đẩy câu sai từ Google Form Quiz ngược về tab "Nhật Ký Lỗi Sai"
 */
function attachFormErrorTrigger(formId) {
  if (!formId) return { ok: false, error: 'Thiếu Form ID.' };
  try {
    const form = FormApp.openById(formId);
    ScriptApp.newTrigger('onFormSubmitErrorSync').forForm(form).onFormSubmit().create();
    return { ok: true, message: 'Đã gắn trigger tự động đẩy câu sai từ Form về Error Clinic!' };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

function onFormSubmitErrorSync(e) {
  if (!e || !e.response) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Nhật Ký Lỗi Sai');
  if (!sh) {
    sh = ss.insertSheet('Nhật Ký Lỗi Sai');
    sh.appendRow(['Error ID', 'Lesson ID', 'Loại lỗi', 'Câu trả lời gốc', 'Nội dung đúng', 'Giải thích', 'Trạng thái', 'Số lần lặp']);
  }
  const formTitle = e.source ? e.source.getTitle() : 'Google Form';
  const lessonMatch = formTitle.match(/\[([A-Z0-9-]+)\]/);
  const lessonId = lessonMatch ? lessonMatch[1] : 'FORM-QUIZ';
  const itemResponses = e.response.getGradableItemResponses ? e.response.getGradableItemResponses() : [];

  itemResponses.forEach((resp, idx) => {
    if (resp.getScore && resp.getScore() === 0) {
      const qTitle = resp.getItem().getTitle();
      const userAns = String(resp.getResponse() || '(Bỏ trống)');
      sh.appendRow([
        'ERR-FORM-' + new Date().getTime() + '-' + idx,
        lessonId,
        'Form Quiz',
        `${qTitle} → Đã chọn: ${userAns}`,
        'Xem đáp án đúng & giải thích trong Form',
        `Tự động đồng bộ từ ${formTitle}`,
        'RETEST REQUIRED',
        1
      ]);
    }
  });
}

/**
 * 7C. Bản tin sáng 5 phút qua Gmail (Morning Chinese Digest — 07:00 hằng ngày)
 */
function sendMorningChineseDigest() {
  const budget = checkAndRecordBudget_(0, 0, 3.0);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const errSh = ss.getSheetByName('Nhật Ký Lỗi Sai');
  const vocabSh = ss.getSheetByName(getWorkspaceConfig_().sheets.vocabs);
  const sampleErr = (errSh && errSh.getLastRow() > 1) ? errSh.getRange(2, 1, Math.min(3, errSh.getLastRow() - 1), 6).getValues() : [];
  const sampleVoc = (vocabSh && vocabSh.getLastRow() > 1) ? vocabSh.getRange(2, 1, Math.min(3, vocabSh.getLastRow() - 1), 5).getValues() : [];

  let bodyText = 'Chào buổi sáng! Đây là bản tin ôn tiếng Trung 5 phút của bạn:\n\n';
  if (budget.allowed) {
    const aiRes = askFreeAiAssistant({
      provider: 'gemini_flash_lite_paid',
      systemPrompt: 'Viết bản tin sáng 5 phút học tiếng Trung cực gọn (dưới 180 từ) bằng tiếng Việt gồm: 3 từ/điểm cần nhớ + 1 câu ví dụ tự nhiên kèm Hanzi/Pinyin + 1 câu đố nhanh 10 giây.',
      message: `Lỗi gần đây: ${JSON.stringify(sampleErr)}\nTừ vựng gần đây: ${JSON.stringify(sampleVoc)}`
    });
    bodyText = aiRes.ok ? aiRes.reply : (bodyText + 'Chưa gọi được AI: ' + aiRes.error);
  } else {
    bodyText += '(Đã chạm trần ngân sách API tháng — gửi tóm tắt cục bộ.)\n' + JSON.stringify(sampleErr);
  }

  const email = Session.getActiveUser().getEmail();
  if (email) {
    MailApp.sendEmail({
      to: email,
      subject: `☀️ [MING HIUS] 5 phút Tiếng Trung buổi sáng (${Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM')})`,
      body: bodyText
    });
  }
  return { ok: true, message: 'Đã gửi Bản tin sáng 5 phút về Gmail: ' + (email || '') };
}

function installMorningDigestTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendMorningChineseDigest').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendMorningChineseDigest').timeBased().everyDays(1).atHour(7).create();
  return { ok: true, message: 'Đã cài Trigger Bản tin sáng 5 phút vào 07:00 hằng ngày!' };
}

/**
 * 7D. Chấm ảnh vở viết tay chữ Hán / file ghi âm 60s thả trong thư mục Drive bài học (Multimodal Flash-Lite)
 */
function gradeDriveHandwritingOrAudio(payload) {
  const lessonId = payload.lessonId || 'HAN1-L00';
  const apiKey = (payload.apiKey || PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '').trim();
  if (!apiKey) return { ok: false, error: 'Thiếu Gemini API Key để chấm ảnh/audio.' };

  const budget = checkAndRecordBudget_(0, 0, 3.0);
  if (!budget.allowed) return { ok: false, error: 'Đã chạm trần ngân sách tháng.' };

  const folder = getOrCreateLessonFolder_(lessonId);
  const files = folder.getFiles();
  let targetFile = null;
  while (files.hasNext()) {
    const f = files.next();
    const mime = f.getMimeType();
    if (!f.getName().startsWith('[GRADED]') && (mime.startsWith('image/') || mime.startsWith('audio/'))) {
      targetFile = f;
      break;
    }
  }
  if (!targetFile) {
    return { ok: false, error: `Chưa thấy ảnh viết tay (.jpg/.png) hoặc file ghi âm (.mp3/.m4a) mới nào trong thư mục Drive MING_HIUS_CHINESE_OS/${lessonId}.` };
  }

  try {
    const blob = targetFile.getBlob();
    const mime = blob.getContentType();
    const b64 = Utilities.base64Encode(blob.getBytes());
    const prompt = mime.startsWith('image/')
      ? `Đây là ảnh tập viết chữ Hán của bài ${lessonId}. Hãy nhận xét ngắn gọn bằng tiếng Việt: (1) Nét nào viết đẹp/cân đối, (2) Lỗi tỷ lệ hoặc bút thuận cần chỉnh, (3) 1 mẹo sửa ngay.`
      : `Đây là file ghi âm luyện đọc tiếng Trung của bài ${lessonId}. Hãy nhận xét ngắn gọn bằng tiếng Việt về: (1) Độ rõ của thanh điệu (đặc biệt thanh 3 & biến điệu), (2) Âm bật hơi cần sửa, (3) Gợi ý luyện shadowing.`;

    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-lite:generateContent?key=${encodeURIComponent(apiKey)}`;
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }, { inlineData: { mimeType: mime, data: b64 } }] }]
      }),
      muteHttpExceptions: true
    });
    const data = JSON.parse(res.getContentText() || '{}');
    if (res.getResponseCode() >= 400) return { ok: false, error: data.error ? data.error.message : res.getContentText() };
    const feedback = data.candidates?.[0]?.content?.parts?.[0]?.text || 'Không có phản hồi.';

    const doc = DocumentApp.create(`[${lessonId}] AI Nhận Xét (${targetFile.getName()})`);
    doc.getBody().appendParagraph(`AI Nhận Xét — ${targetFile.getName()}`).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    doc.getBody().appendParagraph(feedback);
    doc.saveAndClose();
    moveFileToFolder_(doc.getId(), folder);
    targetFile.setName('[GRADED] ' + targetFile.getName());

    return { ok: true, docUrl: doc.getUrl(), feedback, fileName: targetFile.getName() };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

/**
 * 7E. Xuất "Sổ Tay Hán Ngữ Cá Nhân" tổng hợp toàn khóa ra Google Doc (sẵn sàng in PDF)
 */
function compilePersonalHandbookDoc(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const folder = getOrCreateLessonFolder_('HANDBOOKS');
    const today = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
    const doc = DocumentApp.create(`Sổ Tay Hán Ngữ Cá Nhân — MING HIUS OS (${today})`);
    const body = doc.getBody();
    body.appendParagraph('SỔ TAY HÁN NGỮ CÁ NHÂN — MING HIUS CHINESE LEARNING OS').setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendParagraph(`Giáo trình: ${payload.curriculumTrack || 'Hán Ngữ 1–6'} | Ngày xuất: ${today}`);

    (payload.lessons || []).forEach(l => {
      body.appendParagraph(`${l.lessonId} — ${l.title}`).setHeading(DocumentApp.ParagraphHeading.HEADING2);
      if (l.vocabulary && l.vocabulary.length) {
        l.vocabulary.forEach(v => body.appendListItem(`${v.hanzi} (${v.pinyin}): ${v.meaning}`));
      }
    });

    if (payload.errors && payload.errors.length) {
      body.appendParagraph('BẢNG VÀNG LỖI SAI ĐÃ GẶP (ERROR CLINIC)').setHeading(DocumentApp.ParagraphHeading.HEADING2);
      payload.errors.forEach(er => body.appendListItem(`[${er.lessonId} • ${er.errorType}] ${er.originalAnswer} → ${er.correctContent}`));
    }

    doc.saveAndClose();
    moveFileToFolder_(doc.getId(), folder);
    return { ok: true, docUrl: doc.getUrl(), folderUrl: folder.getUrl() };
  } catch (e) {
    return { ok: false, error: String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 7F. Creator Mode: Xuất Deck 10 Slide dạy lại bài học (chỉ mở khi bài đạt MASTERED)
 */
function generateCreatorSlidesDeck(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const lessonId = payload.lessonId || 'HAN1-L00';
    const folder = getOrCreateLessonFolder_(lessonId);
    const deck = SlidesApp.create(`[Creator Mode] ${lessonId} — Chia Sẻ Lại Kiến Thức`);
    const slidesSpec = [
      { t: `🔥 ${lessonId}: ${payload.title || ''}`, b: 'Hook: 1 lỗi ai mới học tiếng Trung cũng từng dính!' },
      { t: '1. Bẫy phổ biến nhất của bài', b: (payload.errors && payload.errors[0]) ? `Sai: ${payload.errors[0].originalAnswer}\nĐúng: ${payload.errors[0].correctContent}` : 'Đừng học vẹt chữ Hán — hãy nắm logic cấu tạo!' },
      { t: '2. Từ khóa cốt lõi cần nhớ', b: (payload.vocabulary || []).slice(0, 6).map(v => `• ${v.hanzi} (${v.pinyin}): ${v.meaning}`).join('\n') || 'Từ vựng cốt lõi' },
      { t: '3. Công thức vàng', b: (payload.grammar || []).map(g => `• ${g.title}: ${g.formula}`).join('\n') || 'Quy tắc trọng tâm' },
      { t: '4. Thử thách 10 giây cho người xem', b: (payload.quizBank && payload.quizBank[0]) ? `${payload.quizBank[0].q}\nComment đáp án bên dưới nhé!` : 'Hãy đặt 1 câu với từ mới hôm nay!' }
    ];

    slidesSpec.forEach((sp, i) => {
      const s = i === 0 ? deck.getSlides()[0] : deck.appendSlide(SlidesApp.PredefinedLayout.TITLE_AND_BODY);
      s.getBackground().setSolidFill('#FAF7F2');
      if (s.getShapes()[0]) s.getShapes()[0].getText().setText(sp.t);
      if (s.getShapes()[1]) s.getShapes()[1].getText().setText(sp.b);
    });

    deck.saveAndClose();
    moveFileToFolder_(deck.getId(), folder);
    return { ok: true, slideUrl: deck.getUrl(), folderUrl: folder.getUrl() };
  } catch (e) {
    return { ok: false, error: String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 8) ĐỒNG BỘ 2 CHIỀU TỨC THÌ TOÀN BỘ TRẠNG THÁI APP <-> GOOGLE SHEET (Tab "App_State_Sync")
 * Lưu toàn bộ tiến độ, lỗi sai, câu hỏi xem video, bài học NotebookLM JSON trực tiếp vào Sheet (chia chunk an toàn < 45k ký tự/ô).
 */
function saveFullStateToSheet(stateJsonStr) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('App_State_Sync');
    if (!sh) {
      sh = ss.insertSheet('App_State_Sync');
      sh.appendRow(['ChunkIndex', 'UpdatedAt', 'Payload']);
    }
    const str = String(stateJsonStr || '{}');
    const chunkSize = 40000;
    const chunks = [];
    for (let i = 0; i < str.length; i += chunkSize) {
      chunks.push(str.slice(i, i + chunkSize));
    }
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
    const now = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
    const rows = chunks.map((c, idx) => [idx, now, c]);
    if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
    return { ok: true, updatedAt: now, chunks: rows.length };
  } catch (e) {
    return { ok: false, error: String(e) };
  } finally {
    lock.releaseLock();
  }
}

function loadFullStateFromSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('App_State_Sync');
    if (!sh || sh.getLastRow() <= 1) return { ok: true, empty: true };
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
    vals.sort((a, b) => Number(a[0]) - Number(b[0]));
    const fullStr = vals.map(r => String(r[2] || '')).join('');
    return { ok: true, empty: false, updatedAt: String(vals[0][1] || ''), stateJson: fullStr };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

/**
 * 9) TỰ ĐỘNG ĐỒNG BỘ 2 CHIỀU: SỬA LỊCH TRÊN SHEET -> TỰ CẬP NHẬT GOOGLE CALENDAR & WEB APP
 * - Chạy installScheduleCalendarSyncTrigger() 1 lần để kích hoạt trigger tự động mỗi khi bạn sửa tab "Lịch Học Meet Cố Định".
 * - Chỉ cập nhật các sự kiện có tiền tố "[MING HIUS]" trong 7 ngày tới, không ảnh hưởng lịch cá nhân khác.
 */
function syncScheduleSheetToCalendar() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const cfg = getWorkspaceConfig_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(cfg.sheets.schedule);
    if (!sh || sh.getLastRow() <= 1) return { ok: false, error: 'Tab Lịch Học Meet Cố Định đang trống.' };

    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    const cal = CalendarApp.getDefaultCalendar();
    const now = new Date();
    const startWindow = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0);
    const endWindow = new Date(startWindow.getTime() + 7 * 24 * 60 * 60 * 1000);

    // Xóa các sự kiện cũ do [MING HIUS] tạo trong 7 ngày tới để tránh trùng khi đổi giờ/chuyên đề
    cal.getEvents(startWindow, endWindow).forEach(ev => {
      if (String(ev.getTitle() || '').indexOf('[MING HIUS]') === 0) {
        ev.deleteEvent();
      }
    });

    const dayMap = {
      'chủ nhật': 0, 'cn': 0,
      'thứ 2': 1, 't2': 1,
      'thứ 3': 2, 't3': 2,
      'thứ 4': 3, 't4': 3,
      'thứ 5': 4, 't5': 4,
      'thứ 6': 5, 't6': 5,
      'thứ 7': 6, 't7': 6
    };

    let createdCount = 0;
    for (let offset = 0; offset < 7; offset++) {
      const targetDate = new Date(startWindow.getTime() + offset * 24 * 60 * 60 * 1000);
      const dow = targetDate.getDay();

      rows.forEach(r => {
        const dayStr = String(r[0] || '').trim().toLowerCase();
        if (dayMap[dayStr] !== dow) return;

        const timeRange = String(r[2] || '13:00 - 17:00').trim();
        const m = timeRange.match(/(\d{1,2}):(\d{2})\s*[-–]\s*(\d{1,2}):(\d{2})/);
        const shour = m ? Number(m[1]) : 13;
        const smin = m ? Number(m[2]) : 0;
        const ehour = m ? Number(m[3]) : 17;
        const emin = m ? Number(m[4]) : 0;

        const evStart = new Date(targetDate.getFullYear(), targetDate.getMonth(), targetDate.getDate(), shour, smin, 0);
        const evEnd = new Date(targetDate.getFullYear(), targetDate.getMonth(), targetDate.getDate(), ehour, emin, 0);
        if (evEnd <= evStart) return;

        const subject = String(r[4] || 'Hán 1').trim();
        const topic = String(r[5] || 'Tự học tiếng Trung').trim();
        const method = String(r[6] || '').trim();
        const meetLink = String(r[7] || '').trim();
        const note = String(r[8] || '').trim();

        const desc = [
          method ? `Phương pháp: ${method}` : '',
          meetLink ? `Google Meet: ${meetLink}` : '',
          note ? `Ghi chú: ${note}` : '',
          'Đồng bộ tự động từ Sheet Lịch Học Meet Cố Định.'
        ].filter(Boolean).join('\n');

        cal.createEvent(`[MING HIUS] ${subject}: ${topic}`, evStart, evEnd, {
          description: desc,
          location: meetLink
        });
        createdCount++;
      });
    }
    return { ok: true, count: createdCount, message: `Đã đồng bộ ${createdCount} buổi học trong 7 ngày tới lên Google Calendar!` };
  } catch (e) {
    return { ok: false, error: String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Installable onEdit trigger: Tự chạy đồng bộ Calendar ngay khi bạn sửa tab "Lịch Học Meet Cố Định"
 */
function onScheduleSheetEdit(e) {
  if (!e || !e.range) return;
  const cfg = getWorkspaceConfig_();
  const sheetName = e.range.getSheet().getName();
  if (sheetName === cfg.sheets.schedule) {
    syncScheduleSheetToCalendar();
  }
}

/**
 * Chạy hàm này 1 lần trong Apps Script để bật tự động đồng bộ Sheet -> Calendar + đồng bộ ngay lập tức
 */
function installScheduleCalendarSyncTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'onScheduleSheetEdit')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onScheduleSheetEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();
  return syncScheduleSheetToCalendar();
}


/**
 * JSON API Router cho GitHub Pages / PWA (gọi qua POST text/plain không dính lỗi CORS)
 */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    const fn = String(body.fn || '');
    const payload = body.payload;
    const allowed = {
      saveFullStateToSheet: saveFullStateToSheet,
      loadFullStateFromSheet: loadFullStateFromSheet,
      saveQuizToSheet: saveQuizToSheet,
      saveVocabToSheet: saveVocabToSheet,
      syncErrorLogToSheet: syncErrorLogToSheet,
      saveWorkspaceConfig: saveWorkspaceConfig,
      getDashboardData: getDashboardData,
      submitQuizAttempt: submitQuizAttempt,
      generateQuizWithGeminiApi: generateQuizWithGeminiApi,
      askFreeAiAssistant: askFreeAiAssistant,
      compilePersonalHandbookDoc: compilePersonalHandbookDoc,
      generateCreatorSlidesDeck: generateCreatorSlidesDeck,
      gradeDriveHandwritingOrAudio: gradeDriveHandwritingOrAudio,
      installMorningDigestTrigger: installMorningDigestTrigger,
      installWeeklySundayTrigger: installWeeklySundayTrigger,
      runWeeklyAutopilotComplete: runWeeklyAutopilotComplete,
      scheduleSpacedRepetitionEvents: scheduleSpacedRepetitionEvents,
      syncLessonToNotebookLM: syncLessonToNotebookLM
    };
    if (!allowed[fn]) {
      return ContentService.createTextOutput(JSON.stringify({ error: 'Unknown function: ' + fn })).setMimeType(ContentService.MimeType.JSON);
    }
    const result = payload !== undefined ? allowed[fn](payload) : allowed[fn]();
    return ContentService.createTextOutput(JSON.stringify(result !== undefined ? result : { ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ error: err && err.message ? err.message : String(err) })).setMimeType(ContentService.MimeType.JSON);
  }
}
