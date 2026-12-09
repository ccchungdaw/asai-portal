const SHEET_NAME = 'ASAI_Content';
const ADMIN_EMAILS = [];

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'list') {
    return ContentService
      .createTextOutput(JSON.stringify(getPortalData()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('ASAI 專區｜中央研究院 AI 資源入口')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('請將此 Script 綁定於 Google 試算表。');
  return ss.getSheetByName(SHEET_NAME) || setupSheet();
}

function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

  const headers = [
    'ID', '分類', '標題', '摘要', '詳細內容(HTML)', '封面圖片網址',
    '主要連結名稱', '主要連結網址', '次要連結名稱', '次要連結網址',
    '發布日期', '狀態(發布/草稿)'
  ];

  sheet.clear();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground('#0f172a').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(1);

  const seedRows = [
    [
      'SEC1-01', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜本院】GWS 各項 AI 功能與配額提升對照表',
      '綁定後，Gmail、Drive、Docs、Sheets、Slides 等服務右上角會多一顆 Gemini 星星（✦）！完整比較各方案配額與授權識別方式。',
      `<h4>一、綁定 Google AI Pro for Education 後，哪些 GWS 服務多了 AI 輔助？</h4>
      <p>當您的 <code>@as.edu.tw</code> 帳號成功配發授權後，以下 Google 服務都會直接解鎖內嵌 AI 輔助（<strong>最直觀的特徵就是各服務右上角多了一顆 Gemini 星星 ✦</strong>）：</p>
      <ul>
        <li><strong>Gmail / Google Drive / Docs / Sheets / Slides：</strong>畫面<strong>右上角多一顆 Gemini 星星（✦）</strong>，隨時可呼叫側邊欄摘要信件、跨文件撰稿、使用 <code>=AI()</code> 函式或生成簡報與配圖。</li>
        <li><strong>Google Meet / Chat：</strong>Meet 右上角多出「幫我記筆記」、Chat 支援 Ask Gemini 整理對話。</li>
        <li><strong>Google Vids / Workspace Studio / Classroom：</strong>解鎖 AI 影片製作、無程式碼自動化與課程出題輔助。</li>
      </ul>
      <h4>二、除了 Quota 提升外，綁定授權還帶來哪些核心效益？</h4>
      <table>
        <thead><tr><th>效益面向</th><th>具體內容說明</th></tr></thead>
        <tbody>
          <tr><td><strong>1. 原生跨應用整合</strong></td><td>無須在外部 AI 網頁與辦公軟體間複製貼上：直接在 Docs 用 <code>@</code> 引用 Drive 文件、在 Gmail 摘要長信、在 Meet 會後自動寄筆記。</td></tr>
          <tr><td><strong>2. 從「無」到「有」解鎖新功能</strong></td><td>不只是額度變多，而是解鎖基礎教育版完全沒有的 <strong>Sheets <code>=AI()</code> 與 Canvas</strong>、<strong>Slides AI 簡報生成</strong>、<strong>Google Vids</strong>、<strong>Meet 記筆記</strong>與 <strong>Workspace Studio</strong>。</td></tr>
          <tr><td><strong>3. 機構級資安與合規保護</strong></td><td>受 Workspace 教育／企業保護條款約束：<strong>院內資料不用於訓練公開模型、不經人工審閱</strong>，並支援院內 DLP 防外洩與管理稽核。</td></tr>
          <tr><td><strong>4. 旗艦模型與 1M Context</strong></td><td>由基礎模型升級為旗艦推理模型（Pro / Thinking），一次可讀入數百頁計畫書或跨文件進行深度比對。</td></tr>
        </tbody>
      </table>
      <h4>三、Google Workspace for Education AI 配額完整比較表</h4>
      <table>
        <thead>
          <tr><th>功能 / 項目</th><th>Education Fundamentals / Standard</th><th>Education Plus（基礎）</th><th>Google AI Pro for Education（本院加購）</th></tr>
        </thead>
        <tbody>
          <tr><td><strong>Context Window</strong></td><td>約 32K tokens</td><td>約 32K tokens</td><td><strong>1 Million tokens</strong></td></tr>
          <tr><td><strong>Deep Research 深度研究</strong></td><td>5 份 / 月</td><td>5 份 / 月</td><td><strong>20 份 / 日</strong></td></tr>
          <tr><td><strong>Gemini 圖片生成</strong></td><td>20 張 / 日</td><td>20 張 / 日</td><td><strong>100 張 / 日</strong></td></tr>
          <tr><td><strong>Docs 風格與語氣調整</strong></td><td>未包含</td><td>30 次 / 月</td><td><strong>150 次 / 月</strong></td></tr>
          <tr><td><strong>Slides / Vids AI 生圖</strong></td><td>5 張 / 月</td><td>30 張 / 月</td><td><strong>300 張 / 月</strong></td></tr>
          <tr><td><strong>Slides AI 簡報生成</strong></td><td>未包含</td><td>未包含</td><td><strong>500 頁 / 月</strong></td></tr>
          <tr><td><strong>Sheets AI 函式請求</strong></td><td>未包含</td><td>未包含</td><td><strong>25,000 次 / 月</strong></td></tr>
          <tr><td><strong>Gemini Notebook 來源上限</strong></td><td>50 個來源 / 本</td><td>300 個來源 / 本</td><td><strong>400 個來源 / 本</strong></td></tr>
          <tr><td><strong>資料隱私與訓練保護</strong></td><td colspan="3">受教育／企業級資料保護規範，院內資料<strong>不會</strong>用於訓練公開模型</td></tr>
        </tbody>
      </table>
      <h4>四、如何識別自己的 GWS 帳號已綁定 Google AI Pro for Education 授權？</h4>
      <p>請先確認瀏覽器已登入<strong>中央研究院 GWS 帳號（<code>@as.edu.tw</code>）</strong>，並檢查下列 3 處特徵：</p>
      <ol>
        <li><strong>Gemini 網頁版（<a href="https://gemini.google.com/" target="_blank" rel="noopener">gemini.google.com ↗</a>）：</strong>模型選單可使用旗艦推理／Pro 模型與 <strong>Deep Research</strong>，且介面顯示受機構資料保護（不會跳出個人版升級付費按鈕）。</li>
        <li><strong>Gmail / Docs / Sheets 編輯器：</strong>畫面右上角或工具列出現 <strong>「詢問 Gemini（Ask Gemini）」星號圖示</strong>，且 Google Sheets 可直接輸入 <code>=AI()</code> 智慧函式。</li>
        <li><strong>Google Meet 會議室：</strong>右上角出現 <strong>「幫我記筆記（Take notes for me）」</strong> 圖示。</li>
      </ol>
      <p><strong>💡 授權申請提醒：</strong>若確認已登入院內 <code>@as.edu.tw</code> 帳號仍未看到上述功能，代表您的帳號尚未配發此授權，<strong>有需要請聯絡貴所／中心資訊單位協助分配授權</strong>。</p>`,
      '', '官方方案說明', 'https://edu.google.com/workspace-for-education/add-ons/gemini/', '', '', '2026-11-26', '發布'
    ],
    [
      'SEC1-02', '1. Google AI Pro for Education 功能與操作指引',
      '【方案比較】教育版（本院）vs 個人版 Google AI Pro 完整比較',
      '清楚區分本院「教育版」與個人自費「個人版」在資安合規、新功能速度、Antigravity、Colab 200U、API $10/月與 5TB 空間的差異。',
      `<h4>教育版（本院）vs 個人版（自費）核心差異</h4>
      <table>
        <thead>
          <tr><th>比較維度</th><th>Google AI Pro for Education（本院教育版）</th><th>Google AI Pro（個人訂閱版）</th></tr>
        </thead>
        <tbody>
          <tr><td><strong>適用帳號與管理</strong></td><td>院內網域帳號（<code>@as.edu.tw</code>），由資服處集中派發授權</td><td>個人 <code>@gmail.com</code> 帳號，自行透過 Google One 月租訂閱</td></tr>
          <tr><td><strong>資料隱私與合規</strong></td><td><strong>嚴格教育／企業保護</strong>：資料不訓練公開模型、支援 DLP</td><td>依個人消費性帳號隱私設定而定</td></tr>
          <tr><td><strong>新功能上線時程</strong></td><td>需經教育／企業合規審查與 Admin Console 分階段推送，<strong>新功能通常比個人版慢</strong>（部分實驗性功能不會立即開放）</td><td><strong>搶先體驗</strong>：最新功能（如 <strong>Spark</strong>、實驗性 Labs 工具與新模型）通常較早上線</td></tr>
          <tr><td><strong>Antigravity 額度</strong></td><td>受機構資安政策與授權架構約束</td><td><strong>額度給得較多</strong>：高優先流量，用盡可加購 AI Credits</td></tr>
          <tr><td><strong>Colab 算力與 API</strong></td><td>無個人版附贈額度（院內算力請見第 8 區 ASCS / AS API）</td><td>附帶 <strong>Colab 200U/月</strong> + <strong>API \$10/月 Credits</strong></td></tr>
          <tr><td><strong>雲端儲存空間</strong></td><td>依院內 Workspace 空間政策，不含個人 5TB</td><td><strong>直接附帶 5 TB</strong> Google One 空間（支援家庭共享）</td></tr>
          <tr><td><strong>核心價值取向</strong></td><td><strong>安全合規 × 團隊協作</strong>：適合處理院內公務、計畫書與跨處室 GWS 整合</td><td><strong>個人極致算力 × 搶先功能</strong>：適合獨立開發、GPU 實驗與體驗最新 AI 功能</td></tr>
        </tbody>
      </table>`,
      '', 'Google One 個人方案', 'https://one.google.com/about/plans',
      'AI for Education 方案', 'https://edu.google.com/workspace-for-education/add-ons/gemini/', '2026-11-26', '發布'
    ],
    [
      'SEC1-03', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜本院】Deep Research 深度研究代理：操作與國際研究案例',
      '教育版每日可使用 20 份 Deep Research：5–15 分鐘自動爬梳百篇公開來源並產出附引註報告，含生命／人文／數理案例與 API 連結。',
      `<h4>一、Deep Research 運作流程圖</h4>
      <svg viewBox="0 0 680 110" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="14" y="26" width="128" height="56" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="78" y="50" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">1. 設定研究目標</text>
        <text x="78" y="68" text-anchor="middle" font-size="10" fill="#475569">限定年份與比較維度</text>
        <path d="M146 54 H170" stroke="#94a3b8" stroke-width="2"/>
        <rect x="174" y="26" width="144" height="56" rx="10" fill="#ecfeff" stroke="#06b6d4"/>
        <text x="246" y="50" text-anchor="middle" font-size="12" font-weight="700" fill="#155e75">2. 審核 Research Plan</text>
        <text x="246" y="68" text-anchor="middle" font-size="10" fill="#475569">微調搜尋策略再啟動</text>
        <path d="M322 54 H346" stroke="#94a3b8" stroke-width="2"/>
        <rect x="350" y="26" width="150" height="56" rx="10" fill="#f0fdf4" stroke="#22c55e"/>
        <text x="425" y="50" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">3. 背景爬梳 100+ 來源</text>
        <text x="425" y="68" text-anchor="middle" font-size="10" fill="#475569">5–15 分鐘自動綜述</text>
        <path d="M504 54 H528" stroke="#94a3b8" stroke-width="2"/>
        <rect x="532" y="26" width="134" height="56" rx="10" fill="#fefce8" stroke="#eab308"/>
        <text x="599" y="50" text-anchor="middle" font-size="12" font-weight="700" fill="#854d0e">4. 匯出 &amp; 引註覆核</text>
        <text x="599" y="68" text-anchor="middle" font-size="10" fill="#475569">CrossRef / OpenAlex</text>
      </svg>
      <h4>二、功能定位與操作流程（教育版每日 20 份）</h4>
      <ol>
        <li>於 Gemini 開啟 <strong>Deep Research</strong>，輸入研究主題、限定年份與比較維度。</li>
        <li>先檢視並微調系統產出的 <strong>Research Plan（研究計畫）</strong> 再開始執行。</li>
        <li>5–15 分鐘後產出結構化報告與引用來源，可一鍵匯出至 Google Docs 或匯入 NotebookLM。</li>
      </ol>
      <h4>二、國際實務案例與研究治理提醒</h4>
      <ul>
        <li><strong>時間壓縮案例：</strong>國際大學研究實測顯示，結合 Deep Research 探索與人工精讀，可將傳統 60–80 小時的初期文獻盤點壓縮至約 6 小時。</li>
        <li><strong>Paywall 與引註查核（CQUniversity 評測）：</strong>Deep Research 無法穿透 IEEE / ScienceDirect 付費牆，且仍有約 10%–15% 引註誤差風險；正式投稿前務必經 <strong>CrossRef / OpenAlex</strong> 覆核。</li>
        <li><strong>開發者自動化（Interactions API）：</strong>可透過 <code>deep-research-preview-04-2026</code> 以程式背景執行研究任務（詳見上方連結）。</li>
      </ul>`,
      '', '開啟 Gemini Deep Research', 'https://gemini.google.com/',
      'Deep Research API 文件', 'https://ai.google.dev/gemini-api/docs/deep-research', '2026-12-09', '發布'
    ],
    [
      'SEC1-04', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜本院】Gemini Notebook（原 NotebookLM）：400 來源封閉研究知識庫',
      '單一筆記本支援 400 個來源，克服開放爬蟲付費牆限制：匯入本院圖書館全文 PDF 進行跨論文比對、Audio Overview 與 Mind Map。',
      `<h4>一、封閉式研究知識庫架構圖</h4>
      <svg viewBox="0 0 680 110" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="18" y="24" width="180" height="60" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="108" y="48" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">本院圖書館全文 PDF</text>
        <text x="108" y="66" text-anchor="middle" font-size="10" fill="#475569">逐字稿 / 簡報（上限 400 來源）</text>
        <path d="M204 54 H238" stroke="#94a3b8" stroke-width="2"/>
        <rect x="242" y="24" width="190" height="60" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="337" y="48" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">Gemini Notebook 來源約束</text>
        <text x="337" y="66" text-anchor="middle" font-size="10" fill="#475569">僅依指定文獻回答・附原頁引註</text>
        <path d="M438 54 H472" stroke="#94a3b8" stroke-width="2"/>
        <rect x="476" y="24" width="186" height="60" rx="10" fill="#faf5ff" stroke="#9333ea"/>
        <text x="569" y="48" text-anchor="middle" font-size="12" font-weight="700" fill="#6b21a8">多模態研究產出</text>
        <text x="569" y="66" text-anchor="middle" font-size="10" fill="#475569">Audio Overview / Mind Map</text>
      </svg>
      <h4>二、教育版特殊能力（每本 400 個來源）</h4>
      <ul>
        <li><strong>嚴格來源約束（Source-Grounding）：</strong>僅根據您上傳的論文 PDF、簡報或逐字稿回答，大幅降低 AI 幻覺，並附帶可點擊跳轉原文頁碼的引註。</li>
        <li><strong>Studio 多模態輸出：</strong>支援生成雙人對談語音摘要（Audio Overview）、心智圖（Mind Map）與研究簡報大綱。</li>
      </ul>
      <h4>二、三大領域實際應用案例</h4>
      <table>
        <thead><tr><th>領域</th><th>實際操作案例</th></tr></thead>
        <tbody>
          <tr><td><strong>生命科學／生醫</strong></td><td>將本院圖書館下載的 50–100 篇 PubMed/Nature 全文 PDF 匯入筆記本，直接提問比對各篇對照組、劑量與統計檢定差異。</td></tr>
          <tr><td><strong>人文／社會科學</strong></td><td>匯入田野訪談逐字稿與跨語系專書 PDF，進行概念對齊與不同學者觀點交叉檢索。</td></tr>
          <tr><td><strong>數理／資訊科學</strong></td><td>匯入歷年實驗室論文與技術報告，自動產出 Mind Map 作為新生 Onboarding 教材。</td></tr>
        </tbody>
      </table>`,
      '', '開啟 NotebookLM', 'https://notebooklm.google.com/',
      'Google Workspace 官方介紹', 'https://blog.google/technology/ai/notebooklm-google-workspace/', '2026-12-09', '發布'
    ],
    [
      'SEC1-05', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜本院】Gemini 網頁版（gemini.google.com）：核心模型與功能介紹',
      '介紹 Gemini 網頁版主介面、1M Context 長文本處理、Canvas 協作編輯、Gems 自訂助理，以及院內教育版資料保護機制。',
      `<h4>一、Gemini 協作工作流圖解</h4>
      <svg viewBox="0 0 680 104" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="24" width="166" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="99" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">上傳長篇 PDF / 程式碼</text>
        <text x="99" y="64" text-anchor="middle" font-size="10" fill="#475569">支援 1M Context 長文本</text>
        <path d="M188 51 H222" stroke="#94a3b8" stroke-width="2"/>
        <rect x="226" y="24" width="200" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="326" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">套用 Gems / Canvas 協作</text>
        <text x="326" y="64" text-anchor="middle" font-size="10" fill="#475569">自訂角色・逐段同步修訂</text>
        <path d="M432 51 H466" stroke="#94a3b8" stroke-width="2"/>
        <rect x="470" y="24" width="194" height="54" rx="10" fill="#faf5ff" stroke="#9333ea"/>
        <text x="567" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#6b21a8">輸出論文潤稿 / 互動原型</text>
        <text x="567" y="64" text-anchor="middle" font-size="10" fill="#475569">院內帳號資料不訓練模型</text>
      </svg>
      <h4>二、Gemini 核心能力一覽（教育版預設啟用）</h4>
      <table>
        <thead><tr><th>功能模組</th><th>能力說明</th><th>院內研究與公務應用</th></tr></thead>
        <tbody>
          <tr><td><strong>1M Context 對話</strong></td><td>支援一次上傳數百頁 PDF、程式碼庫或長篇計畫書</td><td>跨章節問答、條文比對、長篇報告重點萃取</td></tr>
          <tr><td><strong>Canvas 協作畫布</strong></td><td>與 Gemini 在右側獨立編輯區即時共同修改文章或程式碼</td><td>逐段潤飾英文期刊論文、即時預覽互動網頁原型</td></tr>
          <tr><td><strong>Gems / Skills</strong></td><td>自訂專屬系統指令與角色（如「中研院公文秘書」、「英文潤稿專家」）</td><td>團隊共享標準化審稿、翻譯或行政公文格式</td></tr>
          <tr><td><strong>圖片生成與多模態</strong></td><td>每日最高 100 張圖片生成，並可上傳圖表、照片解析</td><td>研討會簡報示意圖、手寫筆記數位化整理</td></tr>
        </tbody>
      </table>`,
      '', '開啟 Gemini', 'https://gemini.google.com/',
      '官方教學：職場 AI 實務', 'https://support.google.com/a/users/answer/13623696', '2026-12-09', '發布'
    ],
    [
      'SEC1-05B', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜本院】Gmail & Google Chat 中的 Gemini：信件摘要與智慧擬稿',
      '獨立介紹 Gmail「幫我寫 (Help me write)」、長討論串 AI Overview 摘要，以及 Google Chat 跨區搜尋與對話整理。',
      `<h4>一、Gmail / Chat 智慧溝通流程圖</h4>
      <svg viewBox="0 0 680 100" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="22" width="184" height="54" rx="10" fill="#fef2f2" stroke="#ef4444"/>
        <text x="108" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#991b1b">數十封往返長討論串</text>
        <text x="108" y="62" text-anchor="middle" font-size="10" fill="#475569">Gmail 信件 / Chat 群組</text>
        <path d="M206 49 H242" stroke="#94a3b8" stroke-width="2"/>
        <rect x="246" y="22" width="192" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="342" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">AI Overview 一鍵摘要</text>
        <text x="342" y="62" text-anchor="middle" font-size="10" fill="#475569">自動條列決議與待辦事項</text>
        <path d="M444 49 H480" stroke="#94a3b8" stroke-width="2"/>
        <rect x="484" y="22" width="180" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="574" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">Help me write 回覆</text>
        <text x="574" y="62" text-anchor="middle" font-size="10" fill="#475569">調整正式／精簡語氣寄出</text>
      </svg>
      <h4>二、實際應用與操作教學</h4>
      <ul>
        <li><strong>Gmail AI Overview：</strong>開啟長討論串頂端自動顯示重點摘要，快速掌握跨單位協調結論。</li>
        <li><strong>Help me write（幫我寫）：</strong>輸入簡短中英文要點，草擬國際研討會邀約信或審稿回覆。</li>
        <li><strong>Ask Gemini in Google Chat：</strong>在多人專案群組一鍵彙整未讀訊息並跨區搜尋 Drive 文件。</li>
      </ul>`,
      '', '開啟 Gmail', 'https://mail.google.com/',
      'Workspace AI 官方教學', 'https://support.google.com/a/users/answer/13623696', '2026-12-09', '發布'
    ],
    [
      'SEC1-05C', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜本院】Google Docs & Drive 中的 Gemini：跨文件撰稿與知識檢索',
      '介紹 Docs「幫我寫」、風格語氣統一（150 次/月），以及 Ask Gemini in Drive 跨資料夾問答與文件引用。',
      `<h4>一、跨文件引用撰稿流程圖</h4>
      <svg viewBox="0 0 680 100" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="22" width="184" height="54" rx="10" fill="#fefce8" stroke="#eab308"/>
        <text x="108" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#854d0e">Drive 資料夾多份文件</text>
        <text x="108" y="62" text-anchor="middle" font-size="10" fill="#475569">PDF / 簡報 / 會議紀錄</text>
        <path d="M206 49 H242" stroke="#94a3b8" stroke-width="2"/>
        <rect x="246" y="22" width="192" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="342" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">Docs 輸入 @檔名 引用</text>
        <text x="342" y="62" text-anchor="middle" font-size="10" fill="#475569">自動綜合多份資料草擬</text>
        <path d="M444 49 H480" stroke="#94a3b8" stroke-width="2"/>
        <rect x="484" y="22" width="180" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="574" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">風格與語氣統一 (150/月)</text>
        <text x="574" y="62" text-anchor="middle" font-size="10" fill="#475569">產出一致的正式計畫報告</text>
      </svg>
      <h4>二、實際應用案例</h4>
      <ul>
        <li><strong>計畫書彙整：</strong>在 Docs 側邊欄輸入 <code>@</code> 引用 Drive 內各子計畫簡報，自動草擬年度總結報告。</li>
        <li><strong>Ask Gemini in Drive：</strong>無須逐一點開檔案，直接在資料夾右側提問比較多份簡報結論。</li>
      </ul>`,
      '', '開啟 Google Drive', 'https://drive.google.com/',
      'Docs 編輯器 AI 教學', 'https://support.google.com/docs/answer/13843355', '2026-12-09', '發布'
    ],
    [
      'SEC1-05D', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜本院】Google Sheets 中的 Gemini：=AI() 函式與 Canvas 儀表板',
      '教育版解鎖 25,000 次/月 Sheets AI 函式請求，支援儲存格自然語言分類、摘要與 Sheets Canvas 互動儀表板。',
      `<h4>一、Sheets =AI() 批次處理圖解</h4>
      <svg viewBox="0 0 680 100" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="22" width="184" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="108" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">上千筆問卷 / 開放文字</text>
        <text x="108" y="62" text-anchor="middle" font-size="10" fill="#475569">Google 表單自動匯入</text>
        <path d="M206 49 H242" stroke="#94a3b8" stroke-width="2"/>
        <rect x="246" y="22" width="192" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="342" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">輸入 =AI() 智慧函式</text>
        <text x="342" y="62" text-anchor="middle" font-size="10" fill="#475569">自動分類・翻譯・擷取重點</text>
        <path d="M444 49 H480" stroke="#94a3b8" stroke-width="2"/>
        <rect x="484" y="22" width="180" height="54" rx="10" fill="#faf5ff" stroke="#9333ea"/>
        <text x="574" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#6b21a8">Sheets Canvas 儀表板</text>
        <text x="574" y="62" text-anchor="middle" font-size="10" fill="#475569">一鍵生成統計圖表與樞紐</text>
      </svg>
      <h4>二、=AI() 實戰公式範例（25,000 次/月）</h4>
      <pre><code>=AI("請將這則同仁意見分類為：硬體、軟體、課程或行政建議", A2)</code></pre>`,
      '', '開啟 Google Sheets', 'https://sheets.google.com/',
      'Sheets AI 官方教學', 'https://support.google.com/docs/answer/13843355', '2026-12-09', '發布'
    ],
    [
      'SEC1-05E', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜本院】Google Slides & Google Vids：簡報生成與 AI 影片製作',
      '教育版每月可生成 500 頁 AI 簡報與 300 張專屬配圖，並可透過 Google Vids 將研究報告轉為教學與宣傳短片。',
      `<h4>一、研究報告轉簡報／教學影片圖解</h4>
      <svg viewBox="0 0 680 100" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="22" width="184" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="108" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">研究報告 / 系統手冊</text>
        <text x="108" y="62" text-anchor="middle" font-size="10" fill="#475569">Google Docs 來源文件</text>
        <path d="M206 49 H242" stroke="#94a3b8" stroke-width="2"/>
        <rect x="246" y="22" width="192" height="54" rx="10" fill="#fefce8" stroke="#eab308"/>
        <text x="342" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#854d0e">Slides 生成 (500 頁/月)</text>
        <text x="342" y="62" text-anchor="middle" font-size="10" fill="#475569">自動排版 + 300 張專屬生圖</text>
        <path d="M444 49 H480" stroke="#94a3b8" stroke-width="2"/>
        <rect x="484" y="22" width="180" height="54" rx="10" fill="#faf5ff" stroke="#9333ea"/>
        <text x="574" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#6b21a8">Google Vids 教學短片</text>
        <text x="574" y="62" text-anchor="middle" font-size="10" fill="#475569">自動分鏡・旁白・轉場</text>
      </svg>
      <h4>二、院內應用案例</h4>
      <ul>
        <li><strong>研討會簡報製作：</strong>關聯 Google Docs 計畫書自動拆解投影片大綱並生成無版權示意插圖。</li>
        <li><strong>系統操作教學片：</strong>用 Google Vids 匯入簡報，快速產出含 AI 旁白與字幕的院內教學短片。</li>
      </ul>`,
      '', '開啟 Google Slides', 'https://slides.google.com/',
      'Docs/Slides/Vids 教學', 'https://support.google.com/docs/answer/13843355', '2026-12-09', '發布'
    ],
    [
      'SEC1-05F', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜本院】Google Meet 會議筆記 & Workspace Studio 自動化',
      '介紹 Meet「幫我記筆記（Take notes for me）」自動產出逐字稿與待辦，以及 Workspace Studio 無程式碼工作流。',
      `<h4>一、Meet 自動會議記錄與自動化流程圖</h4>
      <svg viewBox="0 0 680 100" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="22" width="184" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="108" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">Meet 會議開啟「記筆記」</text>
        <text x="108" y="62" text-anchor="middle" font-size="10" fill="#475569">即時整理討論重點</text>
        <path d="M206 49 H242" stroke="#94a3b8" stroke-width="2"/>
        <rect x="246" y="22" width="192" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="342" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">會後自動寄送 Doc 摘要</text>
        <text x="342" y="62" text-anchor="middle" font-size="10" fill="#475569">含逐字稿與 Action Items</text>
        <path d="M444 49 H480" stroke="#94a3b8" stroke-width="2"/>
        <rect x="484" y="22" width="180" height="54" rx="10" fill="#fefce8" stroke="#eab308"/>
        <text x="574" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#854d0e">Workspace Studio 串接</text>
        <text x="574" y="62" text-anchor="middle" font-size="10" fill="#475569">自動同步待辦至 Chat/Sheets</text>
      </svg>
      <h4>二、實際應用案例</h4>
      <ul>
        <li><strong>跨處室會議：</strong>開啟 Meet「Take notes for me」，會後無須人工整理，所有與會者立即收到重點摘要與待辦清單。</li>
        <li><strong>Workspace Studio：</strong>免寫程式設定「收到特定主旨信件 → 自動摘要 → 通知團隊 Chat 群組」。</li>
      </ul>`,
      '', '開啟 Google Meet', 'https://meet.google.com/',
      'Workspace 學習中心', 'https://support.google.com/a/users/', '2026-12-09', '發布'
    ],
    [
      'SEC1-06', '1. Google AI Pro for Education 功能與操作指引',
      '【教育版｜研究】Gemini Deep Think / Deep Review 科學推導與國際大學案例',
      '收錄 Rutgers、Maryland（數學／物理）與 Stanford 醫學院（基因組研究）等國際大學真實案例，及理論證明對抗式審查。',
      `<h4>一、進階推理研究架構圖</h4>
      <svg viewBox="0 0 680 100" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="22" width="184" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="108" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">數學證明 / 基因組數據</text>
        <text x="108" y="62" text-anchor="middle" font-size="10" fill="#475569">高複雜度研究問題</text>
        <path d="M206 49 H242" stroke="#94a3b8" stroke-width="2"/>
        <rect x="246" y="22" width="192" height="54" rx="10" fill="#0f172a"/>
        <text x="342" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#fff">Deep Think / Deep Review</text>
        <text x="342" y="62" text-anchor="middle" font-size="10" fill="#38bdf8">邏輯推導・對抗式漏洞檢查</text>
        <path d="M444 49 H480" stroke="#94a3b8" stroke-width="2"/>
        <rect x="484" y="22" width="180" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="574" y="45" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">投稿前壓力測試完成</text>
        <text x="574" y="62" text-anchor="middle" font-size="10" fill="#475569">定位隱藏假設與加速診斷</text>
      </svg>
      <h4>二、國際頂尖大學真實案例</h4>
      <table>
        <thead><tr><th>機構 / 領域</th><th>實際研究案例</th></tr></thead>
        <tbody>
          <tr><td><strong>Rutgers &amp; Maryland 大學</strong>（數學／物理）</td><td>運用 Gemini 進階推理（Deep Think）解析高階數學論文邏輯，並輔助複雜物理／核融合模擬（如 Grad's conjecture 相關研究）。</td></tr>
          <tr><td><strong>Stanford 醫學院</strong>（基因組／生醫）</td><td>運用 Gemini 生態系分析去識別化臨床與罕見疾病基因組資料集，大幅縮短罕病診斷與映射時間。</td></tr>
          <tr><td><strong>Google Research</strong>（密碼學／理論 CS）</td><td>以 Deep Review 對抗式審查系統在論文投稿前檢查證明步驟中的隱藏假設與邏輯缺口。</td></tr>
        </tbody>
      </table>`,
      '', 'Google Research Blog', 'https://research.google/blog/',
      'Gemini 教育研究案例', 'https://blog.google/outreach-initiatives/education/', '2026-12-09', '發布'
    ],
    [
      'SEC1-07', '1. Google AI Pro for Education 功能與操作指引',
      '【個人版｜自費】Colab 200U 算力、API $10/月與 5TB 空間福利',
      '明確區分：本項為「個人版 Google AI Pro」專屬福利（本院教育版不含此項），包含每月 200 Colab 計算單位與 $10 API Credits。',
      `<h4>一、個人版 Google AI Pro 專屬開發福利（本院教育版不含）</h4>
      <table>
        <thead><tr><th>個人版專屬福利</th><th>配額與規則</th><th>研究／開發實務案例</th></tr></thead>
        <tbody>
          <tr><td><strong>Google Colab 算力</strong></td><td><strong>每月 200 Compute Units</strong></td><td>掛載 NVIDIA A100 / V100 GPU 跑生醫影像推論、Hugging Face 模型微調（建議搭配 Drive 掛載保存權重）。</td></tr>
          <tr><td><strong>Gemini / Cloud API</strong></td><td><strong>每月 \$10 美元 Credits</strong>（可累積 12 個月）</td><td>綁定 AI Studio 帳單後，執行數百篇論文 PDF 批次結構化擷取或語料標註。</td></tr>
          <tr><td><strong>5 TB Google One</strong></td><td>5 TB 個人空間（支援家庭群組共享）</td><td>備份大型實驗資料集、模型權重與個人研究檔案。</td></tr>
        </tbody>
      </table>
      <h4>二、Colab 掛載 A100 與 Google Drive 教學</h4>
      <pre><code>!nvidia-smi  # 確認已分配 NVIDIA A100
from google.colab import drive
drive.mount('/content/drive')  # 將模型輸出存至 /content/drive/MyDrive/</code></pre>`,
      '', 'Google One 個人方案', 'https://one.google.com/about/plans',
      '開啟 Google Colab', 'https://colab.research.google.com/', '2026-12-09', '發布'
    ],
    [
      'SEC2-01', '2. 本處 Open Source 工具介紹',
      'AS-AIGC / ThiannLive：即時多語系字幕與 AI 翻譯（安裝與使用教學）',
      '提供跨語言研討會、演講與國際會議之即時語音辨識字幕與 AI 翻譯，含環境建置與現場操作步驟。',
      `<h4>一、適用情境</h4>
      <p><strong>ThiannLive</strong> 專為國際研討會、雙語演講與跨國團隊會議設計，可即時將講者語音轉為多語系同步字幕。</p>
      <h4>二、快速安裝步驟</h4>
      <pre><code>git clone https://github.com/AS-AIGC/ThiannLive.git
cd ThiannLive
# 依專案 README 複製環境設定檔並填入語音／翻譯模型參數
cp .env.example .env</code></pre>
      <h4>三、現場使用教學</h4>
      <ol>
        <li><strong>啟動服務與連線麥克風：</strong>開啟本機或院內伺服器服務，於瀏覽器授權麥克風／系統音訊輸入。</li>
        <li><strong>選擇來源與目標語言：</strong>設定講者語言（如中文／英文）與翻譯顯示語言（支援雙語並排）。</li>
        <li><strong>投影全螢幕字幕：</strong>切換至全螢幕字幕檢視模式並投影至會議室副螢幕，或分享連結供與會者手機掃碼同步觀看。</li>
      </ol>`,
      '', '前往 GitHub', 'https://github.com/AS-AIGC/ThiannLive', '', '', '2026-11-26', '發布'
    ],
    [
      'SEC2-02', '2. 本處 Open Source 工具介紹',
      'AS-AIGC / TranscriptHub：AI 語音轉錄與逐字稿平台（安裝與使用教學）',
      '整合 WhisperX 引擎的開源語音轉錄平台（Go + Node.js），含完整安裝指令、資料庫初始化與操作流程。',
      `<h4>一、環境安裝與啟動步驟（以 Backend 為例）</h4>
      <pre><code>git clone https://github.com/AS-AIGC/TranscriptHub.git
cd TranscriptHub/apps/backend

# 1. 複製並編輯環境設定（DB_*, TASK_HOME, PYTHON_BIN 等）
cp .env.example .env
cp scripts/config.json.example scripts/config.json

# 2. 安裝 Node.js 與 Python (WhisperX) 相依套件
npm install
python -m pip install -r requirements.txt

# 3. 初始化資料庫並啟動服務
node scripts/db-migrate.js
./run.sh start   # Windows 請執行: powershell -ExecutionPolicy Bypass -File .\\scripts\\run-windows.ps1</code></pre>
      <h4>二、使用教學</h4>
      <ol>
        <li><strong>上傳音訊／影片：</strong>透過網頁介面拖放音檔或影片上傳，支援排程與多核心佇列處理。</li>
        <li><strong>追蹤進度與檢視逐字稿：</strong>即時查看轉錄進度，完成後可於互動式逐字稿檢視器校對語者與時間軸並匯出檔案。</li>
      </ol>`,
      '', '前往 GitHub', 'https://github.com/AS-AIGC/TranscriptHub', '', '', '2026-11-26', '發布'
    ],
    [
      'SEC3-01', '3. GWS 常見應用介紹',
      '院內 Google Apps Script 實務應用（示範服務 1 & 2）',
      '收錄兩項院內建置之 Google Apps Script 網頁應用範例（需登入 @as.edu.tw 帳號）。',
      `<p>透過 Google Apps Script 串接 Sheets、Drive 與 Gmail，可快速建置表單自動化與內部小工具。</p>`,
      '', '開啟 GAS 應用 1', 'https://script.google.com/a/macros/as.edu.tw/s/AKfycbw_CeZjH_7Q45egTFuetVpyvfzyJV-zyCYQMclEgTD4v21HngP5cNMqD_JeIg16J1XV/exec',
      '開啟 GAS 應用 2', 'https://script.google.com/a/macros/as.edu.tw/s/AKfycbzyKsOjOISrNAB2lT6kc4Gb8ucUVXyYGeyC061u2lPBpQZPU72Q9cGni5-fnA8305o/exec',
      '2026-11-26', '發布'
    ],
    [
      'SEC3-02', '3. GWS 常見應用介紹',
      'GWS 常見行政自動化腳本範本',
      '包含試算表信件合併、Google Doc 範本自動轉 PDF 歸檔、定時提醒與 Gmail 附件自動整理。',
      `<ul>
        <li><strong>自動化信件合併：</strong>讀取試算表名單透過 Gmail 批次寄發並回寫狀態。</li>
        <li><strong>範本產製 PDF：</strong>將試算表欄位套入 Doc 範本後轉存 PDF 至指定 Drive 資料夾。</li>
        <li><strong>定時提醒與歸檔：</strong>設定時間觸發器檢查待辦或自動歸檔郵件附件。</li>
      </ul>`,
      '', 'Apps Script 官方文件', 'https://developers.google.com/apps-script', '', '', '2026-11-26', '發布'
    ],
    [
      'SEC3-03', '3. GWS 常見應用介紹',
      'GWS 實戰案例：研習證明自動產製 & ASAI 專區 CMS 後台',
      '以中研院實際場景為例：從 Google 表單報名自動寄發 PDF 研習證明，以及用 Sheets + GAS 打造免主機資訊專區。',
      `<h4>自動發證工作流架構圖</h4>
      <svg viewBox="0 0 680 104" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="24" width="140" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="86" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">Google 表單報名</text>
        <text x="86" y="64" text-anchor="middle" font-size="10" fill="#475569">自動寫入 Sheets 名單</text>
        <path d="M162 51 H188" stroke="#94a3b8" stroke-width="2"/>
        <rect x="192" y="24" width="144" height="54" rx="10" fill="#fefce8" stroke="#eab308"/>
        <text x="264" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#854d0e">Apps Script 觸發</text>
        <text x="264" y="64" text-anchor="middle" font-size="10" fill="#475569">套入 Google Doc 範本</text>
        <path d="M342 51 H368" stroke="#94a3b8" stroke-width="2"/>
        <rect x="372" y="24" width="140" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="442" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">轉存 PDF 至 Drive</text>
        <text x="442" y="64" text-anchor="middle" font-size="10" fill="#475569">自動歸檔並記錄連結</text>
        <path d="M518 51 H544" stroke="#94a3b8" stroke-width="2"/>
        <rect x="548" y="24" width="116" height="54" rx="10" fill="#fef2f2" stroke="#ef4444"/>
        <text x="606" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#991b1b">Gmail 寄發</text>
        <text x="606" y="64" text-anchor="middle" font-size="10" fill="#475569">通知同仁領取證明</text>
      </svg>
      <h4>案例一：教育訓練／研討會自動發證流程</h4>
      <p>Google 表單收集簽到名單 → 試算表觸發 Apps Script 套入 Google Doc 證明書範本 → 自動轉存 PDF 至 Drive 並透過 Gmail 寄給與會同仁，省去人工排版與寄信工時。</p>
      <h4>案例二：ASAI 專區免主機 CMS 與定時爬蟲（即本網站）</h4>
      <p>以 Google 試算表作為資料庫，搭配 Apps Script <code>doGet()</code> 嵌入 Google Sites，並設定每週排程自動爬取 Google Developers 與 Workspace Updates 新訊。</p>`,
      '', 'Apps Script 官方文件', 'https://developers.google.com/apps-script', '', '', '2026-12-09', '發布'
    ],
    [
      'SEC4-01', '4. Antigravity 使用教學',
      'Antigravity 核心功能與自動 Coding 流程介紹',
      '介紹 Agent Manager、自然語言自動寫程式、終端機除錯、內建瀏覽器驗證與 Diff 審查機制。',
      `<svg viewBox="0 0 680 120" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="32" width="116" height="56" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="74" y="56" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">1. 自然語言需求</text>
        <text x="74" y="74" text-anchor="middle" font-size="10" fill="#475569">描述目標與規則</text>
        <path d="M136 60 H160" stroke="#94a3b8" stroke-width="2" marker-end="url(#arr)"/>
        <rect x="164" y="32" width="116" height="56" rx="10" fill="#f0fdf4" stroke="#22c55e"/>
        <text x="222" y="56" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">2. 自動規劃與寫碼</text>
        <text x="222" y="74" text-anchor="middle" font-size="10" fill="#475569">跨檔案自動編輯</text>
        <path d="M284 60 H308" stroke="#94a3b8" stroke-width="2"/>
        <rect x="312" y="32" width="116" height="56" rx="10" fill="#fefce8" stroke="#eab308"/>
        <text x="370" y="56" text-anchor="middle" font-size="12" font-weight="700" fill="#854d0e">3. 終端機測試</text>
        <text x="370" y="74" text-anchor="middle" font-size="10" fill="#475569">自動執行與除錯</text>
        <path d="M432 60 H456" stroke="#94a3b8" stroke-width="2"/>
        <rect x="460" y="32" width="116" height="56" rx="10" fill="#faf5ff" stroke="#a855f7"/>
        <text x="518" y="56" text-anchor="middle" font-size="12" font-weight="700" fill="#6b21a8">4. 瀏覽器驗證</text>
        <text x="518" y="74" text-anchor="middle" font-size="10" fill="#475569">操作檢查與截圖</text>
        <path d="M580 60 H604" stroke="#94a3b8" stroke-width="2"/>
        <rect x="608" y="32" width="58" height="56" rx="10" fill="#0f172a"/>
        <text x="637" y="64" text-anchor="middle" font-size="12" font-weight="700" fill="#fff">完成</text>
      </svg>
      <h4>一、什麼是自動 Coding（Agentic Development）？</h4>
      <ul>
        <li><strong>1. 自然語言需求 → 自動規劃：</strong>Agent 分析專案結構並產出實作計畫。</li>
        <li><strong>2. 跨檔案自動撰寫與修改：</strong>自動建立或編輯多個前後端檔案。</li>
        <li><strong>3. 終端機自動執行與除錯：</strong>依權限執行測試與伺服器，遇錯自行判讀 Log 修正。</li>
        <li><strong>4. 內建瀏覽器自動驗證：</strong>自動開啟網頁點擊與視覺檢查，並提供 Diff 審查。</li>
      </ul>`,
      '', 'Google Developers', 'https://me.developers.google.com/',
      'YouTube 教學影片', 'https://www.youtube.com/results?search_query=Google+Antigravity+IDE+tutorial',
      '2026-11-26', '發布'
    ],
    [
      'SEC4-02', '4. Antigravity 使用教學',
      'Antigravity Skills 擴充技能專區（放置路徑與精選清單）',
      '集中存放與介紹 Antigravity Skills（SKILL.md），讓 AI 具備特定領域 SOP、工具操作與自動化能力。',
      `<h4>一、什麼是 Antigravity Skills？</h4>
      <p><strong>Skill</strong> 是以 <code>SKILL.md</code> 為核心的模組化知識與工具包，教導 Antigravity 在特定任務中遵循標準作業流程。</p>
      <h4>二、Skills 放置與安裝位置</h4>
      <ul>
        <li><strong>專案專屬 Skills：</strong>放於 <code>.agent/skills/&lt;skill-name&gt;/SKILL.md</code>。</li>
        <li><strong>個人全域 Skills：</strong>放於本機 <code>~/.gemini/config/skills/&lt;skill-name&gt;/SKILL.md</code>。</li>
        <li><strong>Marketplace Plugins：</strong>直接從內建 Marketplace 安裝官方或社群 Plugin。</li>
      </ul>
      <h4>三、院內 / 常用 Skills 收錄區</h4>
      <ul>
        <li><strong>gsheets：</strong>Google 試算表讀寫與批次處理技能。</li>
        <li><strong>generative_ui：</strong>產生互動式 HTML 圖表與視覺化介面。</li>
        <li><strong>antigravity-guide：</strong>Antigravity CLI 與客製化系統指南。</li>
      </ul>`,
      '', 'antigravity.google', 'https://antigravity.google/',
      '更新日誌 Changelog', 'https://antigravity.google/docs/changelog',
      '2026-11-26', '發布'
    ],
    [
      'SEC4-03', '4. Antigravity 使用教學',
      'YouTube 入門實作教學與官方 Changelog 更新追蹤',
      '收錄 Codebasics、Tasia Custode、Teachers Tech 等 YouTube 新手教學，以及 antigravity.google/docs/changelog 最新功能異動。',
      `<ul>
        <li><strong>YouTube 新手必看主題：</strong>安裝與免費帳號設定、Agent Manager 介面導覽、Orchestrator 模式從零建置 Web App。</li>
        <li><strong>官方文件與 Changelog：</strong>可隨時瀏覽 <code>antigravity.google/docs/changelog</code> 或於終端機輸入 <code>/changelog</code> 查看最新功能。</li>
        <li><strong>自動追蹤：</strong>本區已整合後端定時爬蟲，可自動從 Google for Developers YouTube 頻道抓取最新 Antigravity 影片。</li>
      </ul>`,
      '', 'YouTube 教學搜尋', 'https://www.youtube.com/results?search_query=Google+Antigravity+tutorial+for+beginners',
      '官方 Changelog', 'https://antigravity.google/docs/changelog',
      '2026-12-01', '發布'
    ],
    [
      'SEC4-04', '4. Antigravity 使用教學',
      'Google Developers Discover & Codelabs 實作路徑',
      '彙整 Google Developers Discover 上的 Building with Google Antigravity Codelabs 與官方開發者指南。',
      `<h4>一、推薦進階學習路線</h4>
      <table>
        <thead><tr><th>階段</th><th>學習主題</th><th>實作重點</th></tr></thead>
        <tbody>
          <tr><td><strong>1. 入門實作</strong></td><td>工作區設定與單一代理開發</td><td>建立專案計畫（Implementation Plan）、審查 Diff 與終端機指令權限。</td></tr>
          <tr><td><strong>2. 擴充整合</strong></td><td>MCP Server 與自訂 Skills</td><td>撰寫 <code>SKILL.md</code> 規範團隊開發標準，並串接外部資料庫或 API 工具。</td></tr>
          <tr><td><strong>3. 品質驗證</strong></td><td>Browser Subagent 自動化檢查</td><td>讓代理自動啟動本機伺服器、操作網頁 UI 並截圖回報版面問題。</td></tr>
        </tbody>
      </table>
      <p>本區亦支援後端排程定時從 Google Developers Blog 同步最新 Antigravity 技術文章。</p>`,
      '', 'Developers Discover', 'https://me.developers.google.com/discover',
      'Google Developers', 'https://me.developers.google.com/',
      '2026-11-28', '發布'
    ],
    [
      'SEC4-05', '4. Antigravity 使用教學',
      'Antigravity 實戰案例：POS_GEMINI 財產系統與 ASAI 專區建置',
      '實際展示如何以 Antigravity 規格驅動開發（Spec-Driven），完成財產標籤 OCR、智慧搜尋系統與全院資訊入口。',
      `<h4>Spec-Driven 開發實戰架構圖</h4>
      <svg viewBox="0 0 680 104" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="24" width="144" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="88" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">SPECIFICATION.md</text>
        <text x="88" y="64" text-anchor="middle" font-size="10" fill="#475569">規格文件定義需求</text>
        <path d="M166 51 H192" stroke="#94a3b8" stroke-width="2"/>
        <rect x="196" y="24" width="150" height="54" rx="10" fill="#0f172a"/>
        <text x="271" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#fff">Antigravity 代理</text>
        <text x="271" y="64" text-anchor="middle" font-size="10" fill="#cbd5e1">自動建置前後端與測試</text>
        <path d="M352 51 H378" stroke="#94a3b8" stroke-width="2"/>
        <rect x="382" y="24" width="144" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="454" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">FastAPI + Gemma4</text>
        <text x="454" y="64" text-anchor="middle" font-size="10" fill="#475569">地端 OCR 與智慧搜尋</text>
        <path d="M532 51 H558" stroke="#94a3b8" stroke-width="2"/>
        <rect x="562" y="24" width="104" height="54" rx="10" fill="#faf5ff" stroke="#9333ea"/>
        <text x="614" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#6b21a8">瀏覽器驗證</text>
        <text x="614" y="64" text-anchor="middle" font-size="10" fill="#475569">自動操作與截圖</text>
      </svg>
      <h4>案例一：POS_GEMINI 財產管理與智慧盤點系統</h4>
      <ul>
        <li><strong>開發模式：</strong>透過 Antigravity 規劃 <code>SPECIFICATION.md</code> 與多階段任務，由代理自動撰寫 FastAPI 後端、Supabase 資料表與前端介面。</li>
        <li><strong>AI 整合：</strong>串接地端 <code>gemma-4-31B-it</code> 實現財產標籤多模態 OCR 與全庫自然語言智慧搜尋，並以自動化測試與 Browser Subagent 驗證。</li>
      </ul>
      <h4>案例二：ASAI 資源專區入口網</h4>
      <p>由自然語言需求出發，自動產出 Google Sites 嵌入版、本機 Demo 與 Apps Script 定時爬蟲，並於內建瀏覽器即時預覽與修正版面。</p>`,
      '', 'antigravity.google', 'https://antigravity.google/',
      '成果簡報資料夾', 'https://drive.google.com/drive/folders/1CI_AgbrMOm3YtL67zfq2RuDGZd1D-eoi',
      '2026-12-09', '發布'
    ],
    [
      'SEC5-01', '5. Google 各種 AI 應用介紹',
      'Google AI Studio 與 Gemini API Key 申請及 Python 快速上手',
      '圖解申請 Gemini API Key（免費層即可原型驗證），並使用官方 google-genai SDK 與 Interactions API 呼叫模型。',
      `<ol>
        <li>前往 <strong>Google AI Studio</strong> 點選「Get API key」→「Create API key」（切勿上傳至公開程式庫）。</li>
        <li>安裝官方 SDK：<code>pip install google-genai</code>。</li>
        <li>設定環境變數 <code>GEMINI_API_KEY</code>，即可在 Playground 調整 System Instructions、Thinking Level 後點選「Get code」匯出程式碼。</li>
      </ol>`,
      '', 'Google AI Studio', 'https://aistudio.google.com/',
      'Gemini API 文件', 'https://ai.google.dev/',
      '2026-11-26', '發布'
    ],
    [
      'SEC5-02', '5. Google 各種 AI 應用介紹',
      'AI Studio Build（Vibe Coding）與 Stream 即時多模態互動',
      '用自然語言從單一提示詞建置含登入與資料庫的全端／Android 應用，或透過螢幕分享讓 Gemini 即時協助除錯。',
      `<ul>
        <li><strong>Build 分頁（Vibe Coding）：</strong>支援一鍵整合 Firebase、Google Sheets 與地圖，快速生成可運行的網頁與 Android 原型。</li>
        <li><strong>Stream 即時互動：</strong>可共享電腦畫面或視訊鏡頭，讓模型即時觀看操作畫面並提供語音／文字教學與除錯指引。</li>
        <li><strong>Grounding 與結構化輸出：</strong>支援串接 Google Search 即時查證並輸出標準 JSON 格式。</li>
      </ul>`,
      '', '開啟 AI Studio', 'https://aistudio.google.com/',
      'Developers Discover', 'https://me.developers.google.com/discover',
      '2026-11-20', '發布'
    ],
    [
      'SEC5-03', '5. Google 各種 AI 應用介紹',
      'Google Developers Discover：AI 開發工具與最新技術資源',
      '定期彙整 Google Developers 生態系最新 AI 開發工具、模型更新（Gemini / Gemma）與實作教學（支援自動定時爬取）。',
      `<h4>常用模型與工具選型對照</h4>
      <table>
        <thead><tr><th>模型 / 工具</th><th>適用場景</th><th>特色說明</th></tr></thead>
        <tbody>
          <tr><td><strong>Gemini Flash 系列</strong></td><td>日常 API 串接、批次摘要、即時對話</td><td>延遲低、免費層額度高，適合原型開發與大量文件處理。</td></tr>
          <tr><td><strong>Gemini Pro / Thinking</strong></td><td>複雜推理、長篇研究綜述、程式架構規劃</td><td>支援 1M+ Context 與深度推理模式。</td></tr>
          <tr><td><strong>地端 Gemma (ASCS)</strong></td><td>機敏公務／研究資料、OCR 與內部搜尋</td><td>部署於院內算力，資料完全不離開中研院網域。</td></tr>
        </tbody>
      </table>
      <p>透過 <strong>Google Developers Discover</strong> 可探索最新 SDK 與代理框架；本區亦支援定時自動爬取最新文章。</p>`,
      '', 'Developers Discover', 'https://me.developers.google.com/discover',
      'Google Developers Blog', 'https://developers.googleblog.com/',
      '2026-11-15', '發布'
    ],
    [
      'SEC5-04', '5. Google 各種 AI 應用介紹',
      'AI Studio 實戰案例：PDF 結構化數據擷取 & 研究原型建置',
      '以實際研究與行政場景示範如何運用 Gemini Structured Outputs 擷取論文數據，及透過 Build 快速生成儀器預約原型。',
      `<h4>案例一：批次論文／實驗報告結構化擷取（JSON Schema）</h4>
      <p>透過 Google AI Studio 測試 Prompt 並開啟 <strong>Structured Outputs</strong>，將數十頁 PDF 報告自動轉換為標準 JSON 表格（作者、方法、指標、誤差值），直接匯入試算表分析。</p>
      <h4>案例二：AI Studio Build 快速原型 &amp; Stream 除錯</h4>
      <ul>
        <li><strong>Build：</strong>輸入需求即產出整合 Google Sheets 的實驗室儀器預約網頁原型。</li>
        <li><strong>Stream：</strong>共享螢幕畫面請 Gemini 即時協助排查 Python 資料視覺化腳本錯誤。</li>
      </ul>`,
      '', '前往 AI Studio', 'https://aistudio.google.com/',
      'Developers Discover', 'https://me.developers.google.com/discover',
      '2026-12-09', '發布'
    ],
    [
      'SEC5-05', '5. Google 各種 AI 應用介紹',
      'Google Colab 實戰案例：呼叫 Gemini / 地端模型與 A100 GPU 應用',
      '示範如何在 Colab 安全讀取 Secrets 金鑰，呼叫 Gemini API 批次整理 Drive 論文、串接院內 AS API，或用 A100 跑開源模型。',
      `<h4>Colab 串接雲端／地端模型架構圖</h4>
      <svg viewBox="0 0 680 104" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="24" width="176" height="54" rx="10" fill="#fefce8" stroke="#eab308"/>
        <text x="104" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#854d0e">Colab Secrets &amp; Drive</text>
        <text x="104" y="64" text-anchor="middle" font-size="10" fill="#475569">安全讀取金鑰 + 掛載 PDF</text>
        <path d="M198 51 H234" stroke="#94a3b8" stroke-width="2"/>
        <rect x="238" y="24" width="204" height="54" rx="10" fill="#fae8ff" stroke="#9333ea"/>
        <text x="340" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#6b21a8">Gemini API / 院內 AS API / A100</text>
        <text x="340" y="64" text-anchor="middle" font-size="10" fill="#475569">批次推論・結構化擷取・微調</text>
        <path d="M448 51 H484" stroke="#94a3b8" stroke-width="2"/>
        <rect x="488" y="24" width="176" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="576" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">匯出 CSV / 模型權重</text>
        <text x="576" y="64" text-anchor="middle" font-size="10" fill="#475569">持久化存回 Google Drive</text>
      </svg>
      <h4>一、安全讀取 API Key（使用 Colab 左側 Secrets 鑰匙圖示）</h4>
      <pre><code>from google.colab import userdata, drive
from google import genai

drive.mount('/content/drive')
client = genai.Client(api_key=userdata.get('GEMINI_API_KEY'))</code></pre>
      <h4>二、案例 1：批次萃取 Drive 論文 PDF 並匯出 CSV</h4>
      <pre><code>import glob, csv

rows = []
for path in glob.glob('/content/drive/MyDrive/papers/*.pdf'):
    f = client.files.upload(file=path)
    res = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=[f, "以繁體中文精簡摘要：1.研究問題 2.方法 3.主要結論"]
    )
    rows.append([path.split('/')[-1], res.text])

with open('/content/drive/MyDrive/paper_summary.csv', 'w', newline='', encoding='utf-8-sig') as out:
    csv.writer(out).writerows([['檔名', '摘要']] + rows)</code></pre>
      <h4>三、案例 2：在 Colab 呼叫院內 AS API（gemma-4-31B-it）</h4>
      <p>將 <code>AS_API_KEY</code> 存入 Colab Secrets 後，即可用 <code>requests</code> / <code>httpx</code> 呼叫 <code>https://api.ascs.sinica.edu.tw/v1/chat/completions</code> 進行資料標註或 OCR。</p>
      <h4>四、案例 3：掛載 A100 GPU 跑 Hugging Face 開源模型</h4>
      <p>切換「變更執行階段類型 → GPU (A100)」後，安裝 <code>transformers accelerate</code> 即可直接載入開源模型進行視覺／語音推論或 LoRA 微調，結果存回 <code>/content/drive/MyDrive/</code>。</p>`,
      '', '開啟 Google Colab', 'https://colab.research.google.com/',
      'AI Studio 取得金鑰', 'https://aistudio.google.com/',
      '2026-12-09', '發布'
    ],
    [
      'SEC6-01', '6. GWS 最新功能與更新資訊',
      '【2026/11】Gemini in Google Apps Script 全面推出',
      'Apps Script 編輯器內建 Gemini 側邊欄，支援以自然語言撰寫、修改與除錯 GWS 自動化腳本。',
      `<h4>一、功能亮點與編輯器整合</h4>
      <table>
        <thead><tr><th>能力項目</th><th>說明</th><th>行政／研究應用</th></tr></thead>
        <tbody>
          <tr><td><strong>自然語言生碼</strong></td><td>於編輯器右側 Gemini 面板輸入中文需求即可產出 <code>.gs</code> 腳本</td><td>快速建立試算表寄信、表單通知與資料整理工具</td></tr>
          <tr><td><strong>自動除錯與解釋</strong></td><td>貼上錯誤訊息或既有程式碼，請 Gemini 說明邏輯與修復</td><td>接手前人留下的舊腳本時大幅降低維護成本</td></tr>
        </tbody>
      </table>
      <h4>二、3 步驟上手</h4>
      <ol>
        <li>開啟試算表 →「擴充功能」→「Apps Script」，點選右上角 <strong>Gemini 圖示</strong>開啟側邊欄。</li>
        <li>輸入提示詞（例如：<em>「每天早上 9 點檢查 A 欄到期日，若小於 7 天則用 Gmail 寄信給 B 欄承辦人」</em>）。</li>
        <li>檢視產出的程式碼 → 點選「插入」→ 儲存並執行授權測試。</li>
      </ol>`,
      '', 'Workspace Updates', 'https://workspaceupdates.googleblog.com/',
      'Google Developers', 'https://me.developers.google.com/',
      '2026-11-18', '發布'
    ],
    [
      'SEC6-02', '6. GWS 最新功能與更新資訊',
      '【2026/11】Gmail 擴大開放 Gemini 摘要與「幫我寫」功能',
      '18 歲以上 Workspace 核心用戶全面享有長信件串 AI Overview 重點摘要與 Help me write 草稿輔助。',
      `<h4>一、核心功能與操作對照</h4>
      <table>
        <thead><tr><th>功能名稱</th><th>使用位置</th><th>實務效益</th></tr></thead>
        <tbody>
          <tr><td><strong>AI Overview 信件摘要</strong></td><td>開啟超過多封往返的長討論串頂端</td><td>一鍵條列決議事項與待辦重點，無須逐封爬文</td></tr>
          <tr><td><strong>Help me write（幫我寫）</strong></td><td>寫信視窗下方工具列「筆＋星號」圖示</td><td>輸入簡短要點即可生成正式公文、英文學術邀約或審稿回覆草稿</td></tr>
          <tr><td><strong>語氣與長度調整</strong></td><td>草稿生成後選單</td><td>支援一鍵轉換為「更正式」、「精簡」或「詳盡」版本</td></tr>
        </tbody>
      </table>
      <h4>二、院內資安提醒</h4>
      <p>使用院內 <code>@as.edu.tw</code> Workspace 帳號時，信件內容受教育／企業資料保護規範，<strong>不會</strong>被用於訓練公開 AI 模型。</p>`,
      '', 'Workspace Updates', 'https://workspaceupdates.googleblog.com/',
      '', '', '2026-11-10', '發布'
    ],
    [
      'SEC6-03', '6. GWS 最新功能與更新資訊',
      '【2026 秋】Gemini 與 Workspace 導入可堆疊「Skills」與 Gemini Notebook',
      '推出可重複套用的自訂指令 Skills，並將 NotebookLM 更名為 Gemini Notebook 深化 Drive 同步。',
      `<h4>一、Workspace Skills vs 傳統單次指令</h4>
      <table>
        <thead><tr><th>比較項目</th><th>傳統單次 Prompt</th><th>Workspace Skills（新功能）</th></tr></thead>
        <tbody>
          <tr><td><strong>重用性</strong></td><td>每次需重新貼上格式與規則</td><td>將常用 SOP 存為 Skill，於對話與應用中一鍵呼叫</td></tr>
          <tr><td><strong>可堆疊性</strong></td><td>單一長指令難以維護</td><td>支援在同一個任務中疊加多個 Skills（如「公文語氣」＋「雙語摘要」）</td></tr>
        </tbody>
      </table>
      <h4>二、Gemini Notebook（原 NotebookLM）更新重點</h4>
      <ul>
        <li><strong>Drive 深度同步：</strong>直接連動 Google Drive 資料夾內的論文與簡報來源。</li>
        <li><strong>多模態研究輸出：</strong>支援 Deep Research 一鍵匯入來源、Audio Overview 雙人語音摘要及心智圖整理。</li>
      </ul>
      <p><em>註：本區未來亦擬邀請中華電信定期提供教育／企業版最新服務異動資訊，並搭配排程爬蟲自動更新。</em></p>`,
      '', 'Workspace Updates', 'https://workspaceupdates.googleblog.com/',
      'Google Developers', 'https://me.developers.google.com/',
      '2026-10-15', '發布'
    ],
    [
      'SEC7-01', '7. 院內 AI 課程與活動資訊',
      '【數位學習】古老師研究室 - ChatGPT 系列（第一～三集）',
      '115 年數位學習專區熱門微學習課程（認證時數 1 小時／集），累計超過 1,500 位同仁選讀。',
      `<ul>
        <li><strong>開課日期：</strong>2026/01/01（線上隨選）</li>
        <li><strong>課程類型：</strong>微學習（認證時數 1 小時）</li>
        <li><strong>課程內容：</strong>從基礎對話技巧到研究與行政實務應用，適合院內同仁入門自學。</li>
      </ul>`,
      '', '教材資料夾 1', 'https://drive.google.com/drive/u/1/folders/1s1UHuvS6GI2seywinlFgJ4ybccnx0bhW',
      '課程總表', 'https://docs.google.com/spreadsheets/d/1hutHcI8vwuDpDSTNvg6cd1IKhPKrcyu6fjyg0wf86wE/edit?gid=343873248#gid=343873248',
      '2026-01-01', '發布'
    ],
    [
      'SEC7-02', '7. 院內 AI 課程與活動資訊',
      '【院內講座】好用必收 AI 工具番外篇：Prompt 密技大公開',
      '實務分享如何設計精準提示詞（Prompt），提升文件整理、資料分析與行政作業效率。',
      `<ul>
        <li><strong>辦理日期：</strong>2025/10/31</li>
        <li><strong>辦理方式：</strong>院內專題講座（含簡報與範例）</li>
        <li><strong>教材領取：</strong>可至本處課程教材共享資料夾下載當日投影片。</li>
      </ul>`,
      '', '教材資料夾 2', 'https://drive.google.com/drive/u/1/folders/1CI_AgbrMOm3YtL67zfq2RuDGZd1D-eoi',
      '課程總表', 'https://docs.google.com/spreadsheets/d/1hutHcI8vwuDpDSTNvg6cd1IKhPKrcyu6fjyg0wf86wE/edit?gid=343873248#gid=343873248',
      '2025-10-31', '發布'
    ],
    [
      'SEC7-03', '7. 院內 AI 課程與活動資訊',
      '【辦公應用】ChatGPT 輔助 Excel 函數與 Notion AI 實務',
      '數位學習專區「AI 輔助辦公室應用系列」微學習課程，解決試算表函數與筆記整理痛點。',
      `<ul>
        <li><strong>開課時間：</strong>即日起（線上微學習）</li>
        <li><strong>包含單元：</strong>Excel 問題排除、突破 Excel 功能限制、Notion AI 提升工作效率。</li>
      </ul>`,
      '', '教材資料夾 1', 'https://drive.google.com/drive/u/1/folders/1s1UHuvS6GI2seywinlFgJ4ybccnx0bhW',
      '', '', '2025-08-20', '發布'
    ],
    [
      'SEC7-04', '7. 院內 AI 課程與活動資訊',
      '【歷年總覽】本處 AI 課程紀錄、ASAI 用量與教材資料夾',
      '彙整歷年院內/外 46 場 AI 課程完整清單、教材雲端硬碟及 ASAI 服務統計總表。',
      `<h4>一、歷年院內 AI 課程辦理成果</h4>
      <table>
        <thead><tr><th>年度</th><th>辦理場次</th><th>參與人次</th></tr></thead>
        <tbody>
          <tr><td>113 年</td><td>17 場</td><td>1,706 人</td></tr>
          <tr><td>114 年</td><td>12 場</td><td>1,407 人</td></tr>
          <tr><td>115 年</td><td>17 場</td><td>2,470 人</td></tr>
          <tr><td><strong>累計總計</strong></td><td><strong>46 場</strong></td><td><strong>5,583 人</strong></td></tr>
        </tbody>
      </table>
      <h4>二、ASAI 服務平台累計用量</h4>
      <ul>
        <li><strong>AS 萬事通互動：</strong>74,554 次｜<strong>AI 助理互動：</strong>12,365 次</li>
        <li><strong>AI 逐字稿轉檔：</strong>4,135 次（累計錄製 218,716 分鐘、轉出 6,889 萬字）</li>
      </ul>`,
      '', '課程與用量總表', 'https://docs.google.com/spreadsheets/d/1hutHcI8vwuDpDSTNvg6cd1IKhPKrcyu6fjyg0wf86wE/edit?gid=343873248#gid=343873248',
      '教材資料夾 2', 'https://drive.google.com/drive/u/1/folders/1CI_AgbrMOm3YtL67zfq2RuDGZd1D-eoi',
      '2026-11-26', '發布'
    ],
    [
      'SEC8-01', '8. 院內計算資源與 ASAI / AS API 應用範例',
      'ASAI Suite 主題套餐（院內落地 AI 服務平台）',
      '資服處建置之院內落地 AI 服務，透過中研院 SSO 登入即可使用 AI 助理、AS 萬事通與 AI 逐字稿，資料不外流。',
      `<ul>
        <li><strong>AI 助理：</strong>輔助公文撰寫、資料摘要、翻譯與日常研究任務。</li>
        <li><strong>AS 萬事通：</strong>即時查詢院內行政作業、會計、智財與資安等常見規定。</li>
        <li><strong>AI 逐字稿：</strong>支援多國語言音訊轉文字（單檔上限 200 MB，資料保留 1 個月）。</li>
        <li><strong>資安特色：</strong>所有推論皆於院內伺服器落地完成，大幅降低機敏資料外洩風險。</li>
      </ul>`,
      '', '前往 ASAI Suite', 'https://asai.sinica.edu.tw/', '', '', '2026-12-09', '發布'
    ],
    [
      'SEC8-02', '8. 院內計算資源與 ASAI / AS API 應用範例',
      'AS API Console 計算資源申請與 OpenAI 相容串接指南',
      '提供院內研究與開發人員申請專屬 API Key，串接 ASCS 地端 GPU 託管之開源大型語言模型（如 gemma-4-31B-it）。',
      `<h4>一、申請與使用規範</h4>
      <ul>
        <li><strong>申請對象：</strong>院內研究人員（助研究員及研究助技師級以上）或核准之院內系統。</li>
        <li><strong>基本規格：</strong>OpenAI 相容介面（<code>/v1/chat/completions</code>），金鑰效期最長 1 年（60 RPM、每日 200 萬 Tokens、3 同時連線）。</li>
        <li><strong>資安規範：</strong>僅限院內研究與公務系統使用，嚴禁轉供院外平台或公開服務。</li>
      </ul>
      <h4>二、環境變數設定範例</h4>
      <pre><code>OCR_BASE_URL=https://api.ascs.sinica.edu.tw
OCR_API_KEY=your_as_api_key_here
OCR_MODEL=gemma-4-31B-it</code></pre>`,
      '', '開啟 AS API Console', 'https://api.ascs.sinica.edu.tw/main/', '', '', '2026-12-09', '發布'
    ],
    [
      'SEC8-03', '8. 院內計算資源與 ASAI / AS API 應用範例',
      '實戰範例（POS_GEMINI）：地端 gemma-4-31B-it 用於 OCR 與智慧搜尋',
      '展示本處實際系統如何呼叫 AS API 地端 gemma-4-31B-it 模型，完成「財產標籤多模態 OCR」與「自然語言智慧搜尋」。',
      `<h4>地端 gemma-4-31B-it 院內推論架構圖</h4>
      <svg viewBox="0 0 680 104" style="width:100%;height:auto;margin-bottom:14px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;">
        <rect x="16" y="24" width="180" height="54" rx="10" fill="#eff6ff" stroke="#3b82f6"/>
        <text x="106" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#1e3a8a">標籤照片 / 財產 TSV</text>
        <text x="106" y="64" text-anchor="middle" font-size="10" fill="#475569">Base64 圖片或精簡表格</text>
        <path d="M202 51 H238" stroke="#94a3b8" stroke-width="2"/>
        <rect x="242" y="24" width="200" height="54" rx="10" fill="#0f172a"/>
        <text x="342" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#fff">院內 AS API (gemma-4-31B-it)</text>
        <text x="342" y="64" text-anchor="middle" font-size="10" fill="#38bdf8">資料落地院內・完全不外流</text>
        <path d="M448 51 H484" stroke="#94a3b8" stroke-width="2"/>
        <rect x="488" y="24" width="176" height="54" rx="10" fill="#f0fdf4" stroke="#16a34a"/>
        <text x="576" y="47" text-anchor="middle" font-size="12" font-weight="700" fill="#166534">結構化 JSON / 匹配 ID</text>
        <text x="576" y="64" text-anchor="middle" font-size="10" fill="#475569">自動帶入表單與搜尋結果</text>
      </svg>
      <h4>範例一：地端多模態 OCR（財產標籤／單據辨識）</h4>
      <p>透過 OpenAI 相容格式將 Base64 圖片傳給地端 <code>gemma-4-31B-it</code>，設定 <code>temperature: 0.0</code> 取得穩定結構化 JSON：</p>
      <pre><code>import httpx

url = "https://api.ascs.sinica.edu.tw/v1/chat/completions"
headers = {"Authorization": "Bearer YOUR_AS_API_KEY", "Content-Type": "application/json"}
payload = {
  "model": "gemma-4-31B-it",
  "messages": [{
    "role": "user",
    "content": [
      {"type": "text", "text": "請辨識圖片中的設備名稱與財產編號，以 JSON 回傳。"},
      {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64,..."}}
    ]
  }],
  "temperature": 0.0,
  "max_tokens": 4096
}
resp = httpx.post(url, headers=headers, json=payload, timeout=30.0)
print(resp.json()["choices"][0]["message"]["content"])</code></pre>
      <h4>範例二：自然語言智慧搜尋（Full-Inventory NL Search）</h4>
      <p>將資料表壓縮為精簡 TSV（含短整數 Row ID）送入 <code>gemma-4-31B-it</code>，讓使用者直接以口語搜尋（例如：「找出去年購買的筆電」），由模型回傳符合的 ID 清單與原因，免寫複雜 SQL。</p>`,
      '', '前往 AS API Console', 'https://api.ascs.sinica.edu.tw/main/',
      '前往 ASAI Suite', 'https://asai.sinica.edu.tw/',
      '2026-12-09', '發布'
    ],
    [
      'SEC8-04', '8. 院內計算資源與 ASAI / AS API 應用範例',
      '處內 AI 應用小成果精選（6 項實務分享案例）',
      '彙整本處同仁於內部成果分享會發表之 6 項 AI 應用：視覺化報表、資安痛點排查、日誌分析、行政 AI 助手與規格驅動開發。',
      `<h4>處內同仁 AI 實務應用成果一覽（簡報資料夾）</h4>
      <table>
        <thead><tr><th>編號</th><th>應用主題</th><th>報告人</th><th>解決痛點與應用亮點</th></tr></thead>
        <tbody>
          <tr><td>1</td><td>AI 驅動視覺化報表平台建置方案</td><td>章美蘭</td><td>以自然語言輔助產出統計圖表與管理報表，縮短跨表彙整時間</td></tr>
          <tr><td>2</td><td>運用 AI 提升現行業務效率</td><td>蕭炳南</td><td>針對日常行政與系統維運流程導入 AI 輔助，加速文件與資料處理</td></tr>
          <tr><td>3</td><td>讓 AI 協助你解決資安痛點（含互動 DEMO）</td><td>張宗典</td><td>結合 AI 快速判讀資安弱點與事件處置建議（資料夾內附互動式 HTML DEMO）</td></tr>
          <tr><td>4</td><td>輔助系統告警、設定與日誌分析</td><td>顏景喆</td><td>利用 LLM 解析大量系統 Log 與設定檔，迅速定位異常告警原因</td></tr>
          <tr><td>5</td><td>告別行政迷宮！處內專屬「行政 AI 助手」</td><td>張康菁、杜昀儒</td><td>彙整處內行政規定與流程，提供同仁即時問答導引</td></tr>
          <tr><td>6</td><td>規格驅動的 AI 協作開發</td><td>温子增</td><td>以規格文件（Spec）驅動 AI 代理進行系統開發與測試驗證</td></tr>
        </tbody>
      </table>`,
      '', '開啟成果簡報資料夾', 'https://drive.google.com/drive/folders/1CI_AgbrMOm3YtL67zfq2RuDGZd1D-eoi',
      '', '', '2026-12-09', '發布'
    ]
  ];

  sheet.getRange(2, 1, seedRows.length, headers.length).setValues(seedRows);
  sheet.autoResizeColumns(1, headers.length);
  return sheet;
}

function getPortalData() {
  const sheet = getOrCreateSheet_();
  const data = sheet.getDataRange().getValues();
  const canEdit = checkCanEdit_();
  const items = [];

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const status = String(r[11] || '').trim();
    if (!canEdit && status !== '發布') continue;
    items.push({
      rowIndex: i + 1,
      id: String(r[0] || ''),
      category: String(r[1] || ''),
      title: String(r[2] || ''),
      summary: String(r[3] || ''),
      contentHtml: String(r[4] || ''),
      imageUrl: String(r[5] || ''),
      primaryLinkLabel: String(r[6] || ''),
      primaryLinkUrl: String(r[7] || ''),
      secondaryLinkLabel: String(r[8] || ''),
      secondaryLinkUrl: String(r[9] || ''),
      date: formatDate_(r[10]),
      status: status || '發布'
    });
  }

  return {
    items: items,
    canEdit: canEdit,
    sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl()
  };
}

function addContentItem(payload) {
  if (!checkCanEdit_()) throw new Error('無後台權限');
  const sheet = getOrCreateSheet_();
  const id = 'ITEM-' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd-HHmmss');
  const today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');

  sheet.appendRow([
    id,
    payload.category,
    payload.title,
    payload.summary,
    payload.contentHtml || '',
    payload.imageUrl || '',
    payload.primaryLinkLabel || '',
    payload.primaryLinkUrl || '',
    payload.secondaryLinkLabel || '',
    payload.secondaryLinkUrl || '',
    today,
    payload.status || '發布'
  ]);
  return { success: true, id: id };
}

function toggleItemStatus(rowIndex) {
  if (!checkCanEdit_()) throw new Error('無後台權限');
  const sheet = getOrCreateSheet_();
  const cell = sheet.getRange(rowIndex, 12);
  const next = String(cell.getValue()).trim() === '發布' ? '草稿' : '發布';
  cell.setValue(next);
  return { status: next };
}

function deleteContentItem(rowIndex) {
  if (!checkCanEdit_()) throw new Error('無後台權限');
  const sheet = getOrCreateSheet_();
  sheet.deleteRow(rowIndex);
  return { success: true };
}

function checkCanEdit_() {
  if (ADMIN_EMAILS.length === 0) return true;
  return ADMIN_EMAILS.includes(Session.getActiveUser().getEmail());
}

function formatDate_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]') {
    return Utilities.formatDate(val, 'Asia/Taipei', 'yyyy-MM-dd');
  }
  return String(val);
}

/**
 * 定時爬蟲：自動從 Workspace Updates 與 Google Developers Blog 抓取最新文章，分別寫入第 6 區與第 5 區
 */
function syncLatestGwsUpdates() {
  const feeds = [
    {
      name: 'Workspace Updates',
      url: 'https://workspaceupdates.googleblog.com/feeds/posts/default?alt=rss',
      category: '6. GWS 最新功能與更新資訊'
    },
    {
      name: 'Google Developers',
      url: 'https://developers.googleblog.com/feeds/posts/default/',
      category: '5. Google 各種 AI 應用介紹',
      keywords: ['ai', 'gemini', 'studio', 'gemma']
    },
    {
      name: 'Antigravity (Developers Blog)',
      url: 'https://developers.googleblog.com/feeds/posts/default/',
      category: '4. Antigravity 使用教學',
      keywords: ['antigravity', 'agentic', 'agent manager']
    },
    {
      name: 'Google Developers YouTube',
      url: 'https://www.youtube.com/feeds/videos.xml?channel_id=UC_x5XG1OV2P6uZZ5FSM9Ttw',
      category: '4. Antigravity 使用教學',
      keywords: ['antigravity', 'agent']
    }
  ];
  const sheet = getOrCreateSheet_();
  const data = sheet.getDataRange().getValues();
  const existingUrls = new Set(data.slice(1).map(r => String(r[7] || '').trim()));
  let added = 0;

  feeds.forEach(feed => {
    try {
      const xml = UrlFetchApp.fetch(feed.url, { muteHttpExceptions: true }).getContentText();
      const doc = XmlService.parse(xml);
      const root = doc.getRootElement();
      const ns = root.getNamespace();
      const channel = root.getChild('channel');
      const entries = channel ? channel.getChildren('item') : root.getChildren('entry', ns);

      entries.slice(0, 3).forEach(entry => {
        const title = channel
          ? (entry.getChildText('title') || '').trim()
          : (entry.getChildText('title', ns) || '').trim();
        let link = '';
        if (channel) {
          link = (entry.getChildText('link') || '').trim();
        } else {
          const linkEl = entry.getChildren('link', ns).find(l => l.getAttribute('rel')?.getValue() === 'alternate') || entry.getChild('link', ns);
          link = linkEl ? (linkEl.getAttribute('href')?.getValue() || '') : '';
        }
        if (!title || !link || existingUrls.has(link)) return;

        const rawDesc = channel
          ? (entry.getChildText('description') || '')
          : (entry.getChildText('summary', ns) || entry.getChildText('content', ns) || '');
        const cleanDesc = rawDesc.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 140) + '...';
        if (feed.keywords && !feed.keywords.some(k => (title + ' ' + cleanDesc).toLowerCase().includes(k))) return;

        const today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
        const id = 'AUTO-' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMddHHmmss') + '-' + added;

        sheet.appendRow([
          id,
          feed.category,
          `【${feed.name}】${title}`,
          cleanDesc,
          `<p><strong>來源：${feed.name}</strong></p><p>${cleanDesc}</p>`,
          '',
          '閱讀原文',
          link,
          '',
          '',
          today,
          '發布'
        ]);
        existingUrls.add(link);
        added++;
      });
    } catch (e) {
      Logger.log('爬蟲略過 ' + feed.name + ': ' + e.message);
    }
  });
  return added;
}

/**
 * 執行一次即可建立「每週一上午 9 點自動爬取」排程
 */
function installWeeklySyncTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncLatestGwsUpdates')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncLatestGwsUpdates')
    .timeBased()
    .everyWeeks(1)
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(9)
    .create();
}

