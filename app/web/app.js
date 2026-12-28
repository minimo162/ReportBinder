const qs = new URLSearchParams(location.search);
function readCookie(name) {
  const prefix = `${name}=`;
  for (const part of document.cookie.split(';')) {
    const item = part.trim();
    if (item.startsWith(prefix)) return decodeURIComponent(item.slice(prefix.length));
  }
  return '';
}
const urlToken = qs.get('token') || '';
if (urlToken) {
  try { sessionStorage.setItem('ReportBinderToken', urlToken); } catch {}
  try { document.cookie = `ReportBinderToken=${encodeURIComponent(urlToken)}; Path=/; SameSite=Lax`; } catch {}
  // トークンはAPI全体に対する資格情報。アドレスバーとブラウザ履歴に残すと、
  // 履歴同期や拡張機能経由で漏れる。保存した直後にURLから取り除く。
  try { history.replaceState(null, '', location.pathname); } catch {}
}
const token = urlToken || (() => { try { return sessionStorage.getItem('ReportBinderToken') || ''; } catch { return ''; } })() || readCookie('ReportBinderToken') || '';
function withToken(path) {
  const sep = path.includes('?') ? '&' : '?';
  return `${path}${sep}token=${encodeURIComponent(token)}`;
}
const clientId = (globalThis.crypto && globalThis.crypto.randomUUID)
  ? globalThis.crypto.randomUUID()
  : `client-${Date.now()}-${Math.random().toString(16).slice(2)}`;

let state = null;
let availableFiles = [];
let availableFilesScannedAt = '';
let activePreset = '';
// 一式の選択はタブを越えて覚える。起動は毎回「新しいタブ」なので sessionStorage
// だけだと空になり、既定が「作成順の先頭」＝最も古い一式になっていた。1か月ぶりに
// 開いた人が、先月以前の一式に今月の原稿を登録し、提出用PDFを開くまで気づかない。
let activePackId = (() => {
  try { return sessionStorage.getItem('ReportBinderPackId') || localStorage.getItem('ReportBinderPackId') || ''; } catch { return ''; }
})();
function rememberActivePack(packId) {
  try {
    if (packId) { sessionStorage.setItem('ReportBinderPackId', packId); localStorage.setItem('ReportBinderPackId', packId); }
    else { sessionStorage.removeItem('ReportBinderPackId'); localStorage.removeItem('ReportBinderPackId'); }
  } catch {}
}
let packAdminPacks = [];
let archivedPacksExpanded = false;
let packEditorMode = 'create';
let packEditorPackId = '';
let packEditorReturnFocus = null;
let templateManagerReturnFocus = null;
let lastSubmissionDefaultBase = '';
let draggingRow = null;
let boardSaveTimer = null;
let boardSavePromise = Promise.resolve(true);
let boardSaveRevision = 0;
let pendingBoardSaveVolumes = null;
let boardSaveMutationBusy = false;
let selectedFiles = new Set();
let selectedWorkbooks = new Set();
let expandedSourceSettings = new Set();
let selectedPages = new Set();
let pageBoardView = (() => { try { const saved=sessionStorage.getItem('ReportBinderPageBoardView'); return saved === 'detail' || saved === 'spread' || saved === 'pdf' ? saved : 'thumbnail'; } catch { return 'thumbnail'; } })();
// renderPages() opens the main output lane (the first target that has pages) once
// per session so its cards get the full width. 「全体」 keeps every lane side by
// side for dragging between them, and is the start when nothing is placed yet.
let activePageVolume = (() => { try { return sessionStorage.getItem('ReportBinderActivePageVolume') || 'all'; } catch { return 'all'; } })();
// Opening on the 未振り分け tab showed an empty board whenever everything was
// already sorted, which reads as "my pages are gone". Pick a tab that has pages
// once per session, then respect whatever the user selects.
let pageVolumeAutoPicked = (() => { try { return !!sessionStorage.getItem('ReportBinderActivePageVolume'); } catch { return false; } })();
let pageFilterText = '';
let pageThumbnailSize = (() => { try { const value=Number(sessionStorage.getItem('ReportBinderPageThumbnailSize'));return Number.isFinite(value)?Math.min(260,Math.max(150,value)):190; } catch { return 190; } })();
let pageLayoutUndoStack = [];
let pageLayoutRedoStack = [];
let pageLayoutHistoryBusy = false;
let pageMutationBusy = false;
let pendingPageLayoutUndo = null;
let pageThumbnailObserver = null;
let pageThumbnailRenderActive = 0;
const pageThumbnailRenderQueue = [];
const pageThumbnailCache = new Map();
const pageVolumeCollapseOverrides = new Map();
// 見開き表示は物理ページごとに描くため、複数ページのシートは1枚で複数の枠を使う。
const PAGE_THUMBNAIL_CACHE_LIMIT = 64;
const PAGE_THUMBNAIL_RENDER_LIMIT = 3;
// 変換PDFの文書（PDFDocumentProxy）を、ページ項目と版ごとに1つだけ持つ。複数ページの
// シートを見開きで描いても、同じ変換PDFを頁数分取得し直さない。key → {promise, refs, lastUsed}
const pageDocumentCache = new Map();
const PAGE_DOCUMENT_CACHE_LIMIT = 8;
let pageDocumentCacheClock = 0;
// 開いた変換PDFの頁数（pageId → numPages）。PDFイメージ表示の頁数表で使う。
const pdfImageObservedPageCounts = new Map();
// サムネイルの「全N枚」バッジ用（pageId → 使用する枚数）。renderPages が readiness から作る。
let pageThumbnailPartCounts = new Map();
// PDFイメージ表示の頁数表（collectPdfImagePageCounts の結果）。PDFイメージ表示のときだけ renderPages が作る。
let pdfImagePageCounts = new Map();
let pdfImageCountRefreshFrame = 0;
// 描いた紙の縦横比（サムネイルのキャッシュキー → "幅 / 高さ"）。描き直しで紙の高さが跳ねないようにする。
const pdfImagePaperRatios = new Map();
const PDF_IMAGE_PAPER_RATIO_LIMIT = 2000;
// 横パネル「PDFイメージを横に表示」（サムネイル・詳細で、操作しながら物理ページの並びを見る）。
// 並びは盤面のDOM（collectBoardVolumes）から読むので、保存を待たずに追従する。
let pdfImagePaneEnabled = readPdfImagePaneEnabled();
let pdfImagePaneFrame = 0;
let pdfImagePaneVolumes = null;
let pdfImagePaneSignature = '';
let pdfImagePaneObserver = null;
let pdfImagePaneObserveDirty = false;
let pdfImagePaneLastVolume = '';
const PDF_IMAGE_PANE_MIN_WIDTH = 1100;
const PAGE_LAYOUT_HISTORY_LIMIT = 20;
let lastFileRangeAnchor = '';
let lastWorkbookRangeAnchor = '';
let lastPageRangeAnchor = '';
let currentPreviewObjectUrl = '';
let currentPreviewPageId = '';
let previewPageIds = [];
let previewOrganizerMode = false;
let updateMonitorTimer = null;
let updateMonitorInFlight = false;
let updateVisibilityBound = false;
let lastUpdateScanAt = 0;
let renderJobActive = false;
let activeRenderJobId = '';
let activeRenderCancelRequested = false;
// 提出用PDFの出力ジョブ。進捗パネルは変換PDFと共用するため、中止の宛先を区別する。
let activeFinalJobId = '';
let activeFinalCancelRequested = false;
let activeRenderJobStatus = null;
let folderPickerBusy = false;
let diagnosticsResult = null;
let packProgressAttentionOnly = false;
let finalPreflightCheckedAt = '';
let packReviewState = null;
let packReviewInFlight = null;
let autoStateInFlight = null;
const seenAutoNotificationIds = new Set();
// 同じタブでの移動は覚える。新しいタブ（＝.cmd からの起動）は「ホーム」に着地させる。
// 以前は毎回ステップ1に降りていたため、1か月ぶりに開いた人が「前回どこまで
// 終わったか」を示すカードに一度もたどり着けなかった。
let activeView = (() => {
  try {
    const stored=sessionStorage.getItem('ReportBinderView');
    if(!stored) return 'dashboard';
    return stored==='folders'?'excel':stored;
  } catch { return 'dashboard'; }
})();
let fileFilterText = '';
const pdfObjectUrls = new Set();
let noticeTimer = null;
// hideMessage() のフェードアウト完了タイマー。取り消せないままだと、直後に出した
// 通知を180ms後に消してしまう（setActiveView が hideMessage を呼ぶため、画面遷移を
// 伴う案内がこれに当たる）。showMessage 側で必ず取り消す。
let noticeHideTimer = null;
let lastPageBoardRenderSignature = '';
let modalReturnFocus = null;
let confirmReturnFocus = null;
let confirmResolver = null;
let diffReturnFocus = null;
let diffPollToken = 0;
let diffSyncingScroll = false;
let diffBrowserRenderSerial = 0;
let diffPdfJsPromise = null;
let diffAnalysisWorker = null;
let diffAnalysisRequestSerial = 0;
const diffAnalysisPending = new Map();
const diffActiveRenderTasks = new Set();
const diffPdfDocumentCache = new Map();
const diffPdfTextDocumentCache = new Map();
const diffBrowserPageCache = new Map();
const diffDetailResponseCache = new Map();
let diffDetailOpenSerial = 0;
// 保存済み出力の一覧。変更点の入口（出力先カード）と「ほかの版と比べる」の選択欄でも使う。
// 組み込み一式は版を比べられないので覚えない（loaded=false）。
let finalArchivesState = { packId:'', loaded:false, list:[] };
// 提出用PDF一式の変更点（#pack-change-modal）。通し番号は openDiffDetail と同じく古い応答を捨てるため。
let packChangeState = { volume:'', targetId:'', fromBuildId:'', toBuildId:'', requestPath:'', changes:null, archives:[], filter:'all', showAll:false };
let packChangeOpenSerial = 0;
let packChangeReturnFocus = null;
// 変更点PDFの作成ジョブ（画面に出ている組み合わせの分だけ）。組み合わせを切り替えたら捨てる。
let packChangeReportJob = null;
const DIFF_RENDER_SCALE = 120 / 72;
const DIFF_PAGE_CACHE_LIMIT = 6;
const DIFF_PDF_CACHE_LIMIT = 16;
const DIFF_DETAIL_CACHE_LIMIT = 12;
// 行構造の比較に渡すテキスト項目数の上限。巻全体を平坦化した配列も通るため、
// 上限が無いとページ数×1ページの項目数だけ膨らんで実用時間を超える。
const DIFF_TEXT_ROW_ITEM_LIMIT = 4000;
// 枠に添える変更前後の文字（変更点PDF用）の長さの上限。原稿の中身そのものなので必要な分だけ持つ。
const DIFF_REGION_TEXT_LIMIT = 200;
// 変更点PDF用に「くわしく見る」の計算を回すページ数の上限。
const PACK_CHANGE_DETAIL_LIMIT = 200;
// 1行に載せる枠の数と、送る details 全体の大きさ（UTF-8）の上限。サーバーは 1MB を超える要求本文を
// 受け付けないので、それより小さく収める。収まらない行は送らない（サーバーが埋める）。
const PACK_CHANGE_DETAIL_REGION_LIMIT = 30;
const PACK_CHANGE_DETAIL_BYTES_LIMIT = 786432;
const DIFF_DETAIL_TIMEOUT_MS = 15000;
const SNAPSHOT_HISTORY_CACHE_MS = 60000;
let historyPanelsInitialized = false;
let snapshotHistoryLoadSerial = 0;
let snapshotHistoryWorkbookOptionsSignature = '';
const snapshotHistoryResponseCache = new Map();
const snapshotHistoryRequestCache = new Map();
const diffViewState = {
  workbookId: '',
  fromSnapshotId: '',
  toSnapshotId: '',
  // 版の指定（任意）。提出用PDF一式の変更点から開いたときは、提出用PDFに入った版どうしで比べる。
  fromVersionId: '',
  toVersionId: '',
  detail: null,
  selectedSheetKey: '',
  pageIndex: 0,
  regionIndex: -1,
  filter: 'all',
  unreviewedOnly: false,
  mode: 'side',
  mobileTab: 'before'
};
let highlightedPageIds = new Set();
let pageHighlightTimer = null;
// サーバー側 $Script:ExcelPrintProfileVersion のフォールバック値。
// 実行時は /api/state の excelPrintProfileVersion を優先する（二重管理によるズレを防ぐ）。
const CURRENT_RENDER_PROFILE_VERSION = 2026060403;
const CURRENT_PDF_IMPORT_PROFILE_VERSION = 2026080601;
const CURRENT_WORD_RENDER_PROFILE_VERSION = 2026080601;
const CURRENT_POWERPOINT_RENDER_PROFILE_VERSION = 2026080701;
function currentRenderProfileVersion() {
  const v = Number(state?.excelPrintProfileVersion || 0);
  return Number.isFinite(v) && v > 0 ? v : CURRENT_RENDER_PROFILE_VERSION;
}

const $ = (id) => document.getElementById(id);

const VIEW_NAMES = {
  dashboard: '全体状況（ホーム）',
  excel: '1. 原稿をそろえる',
  history: '変更履歴・差分',
  pages: '2. 順番とページを整える',
  final: '3. 提出用PDFをつくる'
};

function setActiveView(view, options = {}) {
  const next = VIEW_NAMES[view] ? view : 'excel';
  const viewChanged = next !== activeView;
  activeView = next;
  try { sessionStorage.setItem('ReportBinderView', activeView); } catch {}
  document.querySelectorAll('[data-view-panel]').forEach(panel => {
    panel.classList.toggle('active', panel.getAttribute('data-view-panel') === activeView);
  });
  document.querySelector('main.shell')?.classList.toggle('pages-shell', activeView === 'pages');
  document.querySelectorAll('[data-view-nav]').forEach(btn => {
    const on = btn.getAttribute('data-view-nav') === activeView;
    btn.classList.toggle('active', on);
    // 3つの手順は進み具合の「いまここ」、右上の補助ボタンはページ。どちらも
    // data-view-nav を持つので、aria-current の値は要素ごとに選ぶ。
    if (on) btn.setAttribute('aria-current', btn.hasAttribute('data-progress-view') ? 'step' : 'page');
    else btn.removeAttribute('aria-current');
  });
  // renderStepBar() only ran from renderAll(), so the "you are here" mark on the
  // step bar lagged behind plain navigation. It is visible during work now, so
  // it has to track every view change.
  if (state) renderStepBar();
  if (!options.noScroll) {
    hideMessage();
    // なめらかに送ると、途中の再描画で前の画面の位置に止まることがある。すぐ先頭を見せる。
    window.scrollTo(0, 0);
    requestAnimationFrame(() => {
      const heading=document.querySelector(`[data-view-panel="${CSS.escape(activeView)}"] h2`);
      if(!heading)return;
      heading.setAttribute('tabindex','-1');
      heading.focus({preventScroll:true});
      heading.addEventListener('blur',()=>heading.removeAttribute('tabindex'),{once:true});
    });
  }
  // renderAll also reapplies the active tab. Do not turn that DOM refresh into another
  // shared-folder request; load only on first initialization, actual tab entry, or explicit refresh.
  if (activeView === 'history' && state && (viewChanged || !historyPanelsInitialized || options.reloadPanels)) {
    void loadHistoryPanels({force:!!options.reloadPanels});
  }
  // aggregateFinalState() (header badge, nav dot, dashboard next-action) reads
  // finalReadiness, which used to be fetched only when the final screen was
  // opened - so a fresh launch showed "提出用PDF 未出力" for a pack that was
  // already output. Fetch it once for the active pack whatever the view.
  if (state && !finalReadinessLoaded()) {
    void loadFinalReadiness({render:false}).then(()=>{
      renderGlobalHeader();renderNavBadges();renderStepBar();renderDashboardOverview();
      // Repaint the output cards unconditionally, not just while the final view
      // is showing. At boot activePackId is not resolved yet, so this late load
      // is often the first one that succeeds; skipping the cards left them at
      // 0ページ until the user opened the screen, and the correction was then
      // visible as a flash right after the panel appeared.
      renderFinalOverview();renderVolumeLinks();
    });
  }
  if (activeView === 'final' && state) {
    // These three used to be fired here unguarded. renderAll() calls
    // setActiveView(), so every repaint restarted all three, and each one
    // repainted on its own when its request landed - the screen visibly
    // reshuffled a few hundred ms after it had already been drawn.
    if(viewChanged||options.reloadPanels||!finalReadinessLoaded()||finalSourcePreflight.packId!==String(activePackRecord()?.packId||''))void loadFinalPanels({force: !!options.reloadPanels});
  }
  if (activeView === 'excel' && state?.configured) void loadAutoStateDetail();
}

function formatDateTime(value) {
  const text = String(value || '').trim();
  if (!text) return '—';
  const normalized = text.replace('T', ' ').replace(/\.\d+Z?$/, '').replace(/Z$/, '');
  const m = normalized.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})\s+(\d{1,2}):(\d{2})/);
  if (m) return `${m[1]}/${m[2].padStart(2,'0')}/${m[3].padStart(2,'0')} ${m[4].padStart(2,'0')}:${m[5]}`;
  return text.length > 22 ? text.slice(0, 22) : text;
}
function formatDateOnly(value) {
  const text = String(value || '').trim();
  if (!text) return '—';
  const m = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  return m ? `${m[1]}/${m[2].padStart(2,'0')}/${m[3].padStart(2,'0')}` : text;
}
function compactDateTime(value) {
  const f = formatDateTime(value);
  return f === '—' ? '' : f;
}
function formatDateTimeWithSeconds(value) {
  const text = String(value || '').trim();
  if (!text) return '—';
  const normalized = text.replace('T', ' ').replace(/\.\d+Z?$/, '').replace(/Z$/, '');
  const m = normalized.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})\s+(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (m) return `${m[1]}/${m[2].padStart(2,'0')}/${m[3].padStart(2,'0')} ${m[4].padStart(2,'0')}:${m[5]}:${(m[6] || '00').padStart(2,'0')}`;
  return formatDateTime(value);
}
function formatLocalDateTimeMinuteFromUnixMs(value) {
  const ms = Number(value);
  if (!Number.isFinite(ms) || ms <= 0) return '';
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return '';
  const pad = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}/${pad(d.getMonth() + 1)}/${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
function formatSubmissionFileModifiedAt(file) {
  // The server returns the Windows/Explorer local display value. Do not convert it
  // again in the browser, because timezone conversion and SMB metadata caching can
  // make the minute differ from Explorer.
  const direct = String(file?.modifiedAtDisplay || '').trim();
  if (direct) return direct;
  return formatDateTime(file?.modifiedAt || file?.modifiedAtUtc || file?.updatedAt || '');
}
function fileListScanSuffix() {
  const formatted = formatDateTimeWithSeconds(availableFilesScannedAt);
  return formatted === '—' ? '' : ` ・ 一覧更新 ${formatted.slice(11)}`;
}
function setFileSelectionSummary(total) {
  const summary = $('file-selection-summary');
  if (summary) summary.textContent = `${total}件${fileListScanSuffix()}`;
}
function workbookDisplayName(w) { return String(w?.displayName || w?.fileName || w?.relativePath || w?.workbookId || '').trim() || '原稿'; }
function fileDisplayName(f) { return String(f?.fileName || f?.relativePath || '').trim() || '原稿'; }
function pageCountsByVolume() {
  const pages = pagesForActivePreset();
  const first=activeTargetVolumes()[0]||mainVolume();
  const counts={none:pages.filter(p=>p.enabled===false||String(p.volume||first)==='none').length,total:pages.length,volumes:{}};
  for(const volume of activeTargetVolumes())counts.volumes[volume]=pages.filter(p=>p.enabled!==false&&String(p.volume||first)===volume).length;
  counts.main=counts.volumes[mainVolume()]||0;counts.appendix=counts.volumes[appendixVolume()]||0;
  return counts;
}
function latestWorkbookStamp(w) { return w?.lastRenderedAt || w?.updatedAt || w?.modifiedAt || w?.registeredAt || ''; }
function outputFileName(path) { return String(path || '').split(/[\\/]/).filter(Boolean).pop() || 'PDF'; }
function escapeAttr(s) { return escapeHtml(s).replace(/`/g, '&#96;'); }

function asArray(value) {
  if (value == null) return [];
  if (Array.isArray(value)) return value;
  // PowerShell は空の一覧を {} で返すことがある。1件と数えると、中身の無い行を描いてしまう。
  if (typeof value === 'object' && Object.prototype.toString.call(value) === '[object Object]' && Object.keys(value).length === 0) return [];
  return [value];
}
function normalizeStatePayload(payload) {
  const p = payload || {};
  p.packTemplates = asArray(p.packTemplates);
  p.packs = asArray(p.packs);
  p.structure = p.structure || {};
  p.structure.workbooks = asArray(p.structure.workbooks);
  p.structure.pages = asArray(p.structure.pages);
  p.structure.volumes = p.structure.volumes || {};
  p.finalReadiness = p.finalReadiness || {};
  p.recentErrors = asArray(p.recentErrors);
  return p;
}


function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
function normPath(s) { return String(s || '').replace(/\\/g, '/').replace(/\/+/g, '/').toLowerCase(); }
function pathJoin(base, child) { return String(base || '').replace(/[\\/]+$/,'') + '\\' + child; }
function badge(text, cls='') { return `<span class="badge ${cls}">${escapeHtml(text)}</span>`; }
// Volume IDs retain a private compatibility prefix. Language belongs to a
// document pack/template and never selects another application workspace.
const INTERNAL_VOLUME_PREFIX = 'ja';
function mainVolume() { return `${INTERNAL_VOLUME_PREFIX}-main`; }
function appendixVolume() { return `${INTERNAL_VOLUME_PREFIX}-appendix`; }
function targetVolume(targetId) { return `${INTERNAL_VOLUME_PREFIX}-${String(targetId || '').trim().toLowerCase()}`; }
function targetIdFromVolume(volume) {
  const match=String(volume||'').toLowerCase().match(/^(?:ja|en)-([a-z0-9][a-z0-9_-]{0,47})$/);
  return match?match[1]:String(volume||'').toLowerCase()==='none'?'unassigned':'';
}
function activeTargetDefinitions() {
  const targets=asArray(activePackRecord()?.targets).filter(target=>String(target?.targetId||'').trim());
  return targets;
}
function activePackDefaultTargetLabel() {
  const targetId=String(activePackRecord()?.rules?.newItemDestination||'unassigned');
  if(!targetId||targetId==='unassigned')return '未振り分け（手順2で決めます）';
  const target=activeTargetDefinitions().find(item=>String(item?.targetId||'')===targetId);
  return String(target?.displayName||targetId);
}
function activeTargetVolumes() { return activeTargetDefinitions().map(target=>targetVolume(target.targetId)); }

function volumeLabel(v) { return ({'ja-main':'本体','ja-appendix':'補足','en-main':'Main','en-appendix':'Appendix','none':'出力しない'})[v] || v; }
function assignmentVolumeLabel(v) { return String(v)==='none'?'未振り分け':volumeLabel(v); }
function configured() { return !!(state?.configured && state?.paths?.submissionDir && state?.paths?.dataDir && state?.paths?.outputDir); }
function getWorkbook(workbookId) { return (asArray(state?.structure?.workbooks)).find(w => String(w.workbookId) === String(workbookId)); }
function sheetKey(sheetName) { return String(sheetName ?? '').replace(/[^0-9A-Za-z]+/g, '-'); }
function resolvedPageId(page) {
  if (!page) return '';
  const explicit = String(page.pageId || page.id || '').trim();
  if (explicit) return explicit;
  const wb = String(page.workbookId || '').trim();
  const sheet = String(page.sheetName ?? '').trim();
  if (!wb || !sheet) return '';
  return `${wb}-${sheetKey(sheet) || 'sheet'}`;
}
function getPage(pageId) {
  const target = String(pageId || '').trim();
  if (!target) return null;
  return (asArray(state?.structure?.pages)).find(p => resolvedPageId(p) === target || String(p.pageId || '') === target || String(p.id || '') === target) || null;
}
function getPageByWorkbookSheet(workbookId, sheetName) {
  const wb = String(workbookId || '');
  const sheet = String(sheetName || '');
  if (!wb || !sheet) return null;
  return (asArray(state?.structure?.pages)).find(p => String(p.workbookId || '') === wb && String(p.sheetName || '') === sheet) || null;
}


function volumeReadiness(volume, preset=activePreset) {
  const key=activePackRecord()?.category ? preset : (activePackId||preset);
  return state?.finalReadiness?.[key]?.volumes?.[volume] || {
    loaded:false, canBuild:false, pageCount:0, status:'not-built', displayState:'not-built', blockers:[], staleReasons:[], outputPdf:'', outputPdfExists:false
  };
}
// readiness の pageCount は manifest に入った物理出力頁数で、変換PDFが未作成だと
// 振り分け済みでも0になる。出力先に「ページがあるか」は振り分け件数 itemCount で見る。
// itemCount を返さない古い応答だけ pageCount で代用する。
function targetItemCount(ready) {
  const raw=ready?.itemCount ?? ready?.snapshot?.itemCount;
  if(raw!==undefined&&raw!==null&&raw!=='')return Number(raw)||0;
  return Number(ready?.pageCount||0);
}
// まだ readiness を受け取っていない出力先（volumeReadiness の既定値）。
function targetReadinessPending(ready) {
  return !ready||ready.loaded===false;
}
function activeReadinessItems() {
  return activeTargetVolumes().map(volume => ({volume, ready:volumeReadiness(volume)})).filter(x => Number(x.ready.pageCount || 0) > 0);
}
// 出力先チップは色だけで3つの警告状態を分けていた。加齢による色の見分けにくさと
// 正面衝突するので、状態を語で添える。
function targetStateSuffix(displayState){
  const map={'needs-rebuild':'・作り直しが必要','output-missing':'・ファイルなし','not-built':'・これから作成'};
  return map[String(displayState||'')]||'';
}
function aggregateFinalState() {
  const items = activeReadinessItems();
  if (!items.length) return {state:'not-built', text:'提出用PDFはまだ作成していません'};
  const displays = items.map(x => String(x.ready.displayState || 'not-built'));
  if (displays.includes('blocked')) return {state:'blocked', text:'提出用PDFをまだ作成できません'};
  if (displays.includes('needs-rebuild')) return {state:'needs-rebuild', text:'提出用PDFの作り直しが必要'};
  if (displays.includes('output-missing')) return {state:'output-missing', text:'前に作ったPDFが見つかりません'};
  if (displays.includes('not-built')) return {state:'not-built', text:'提出用PDFはまだ作成していません'};
  return {state:'built', text:'提出用PDFは最新です'};
}
function finalIsComplete() {
  const items = activeReadinessItems();
  return items.length > 0 && items.every(x => x.ready.status === 'built' && x.ready.outputPdfExists === true && asArray(x.ready.blockers).length === 0);
}
// 出力先がまだ決まっていないページと、利用者が意図して外したページを分ける。サーバーが
// excludedByUser を返すときはその値に従い、返さないときは enabled=false を「外した」とみなす。
// 外したページを「未振り分け」に混ぜると、まとめて追加したときに提出物へ紛れ込む。
function isUnassignedPage(p) { return String(p?.volume || 'none') === 'none' || p?.enabled === false; }
function isExcludedByUser(p, someAssigned = true) {
  if (!isUnassignedPage(p)) return false;
  // 印の無い古いデータでは、変換したばかりのページも enabled=false で届く。どの出力先にも
  // まだ1ページも入っていない一式では「外した」とは言えないので、未決定として案内する。
  return typeof p?.excludedByUser === 'boolean' ? p.excludedByUser : (p?.enabled === false && someAssigned);
}
function unassignedPagesBy(excluded) {
  const pages = pagesForActivePreset(), someAssigned = pages.some(p => !isUnassignedPage(p));
  return pages.filter(p => isUnassignedPage(p) && isExcludedByUser(p, someAssigned) === excluded);
}
function undecidedPages() { return unassignedPagesBy(false); }
function excludedPages() { return unassignedPagesBy(true); }
// 未振り分けの並びは「新しいものが先」になりうる。まとめて入れるときは、取り込んだ原稿の順・元のページの順にそろえる。
function pagesInSourceOrder(pages) {
  const rank = new Map(asArray(state?.structure?.workbooks).map((w, index) => [String(w?.workbookId || ''), index]));
  const at = p => rank.get(String(p?.workbookId || '')) ?? rank.size;
  return [...pages].sort((a, b) => at(a) - at(b) || Number(a?.sheetIndex || 0) - Number(b?.sheetIndex || 0));
}
function unresolvedPageCount() { return undecidedPages().length; }
function isEditing() {
  const el = document.activeElement;
  return !!el && el.matches('input:not([readonly]), select, textarea');
}
function isModalOpen() { return !!$('preview-modal') && !$('preview-modal').classList.contains('hidden'); }
function isConfirmModalOpen() { return !!$('confirm-modal') && !$('confirm-modal').classList.contains('hidden'); }
function isPackEditorOpen() { return !!$('pack-editor-modal') && !$('pack-editor-modal').classList.contains('hidden'); }
function isTemplateManagerOpen() { return !!$('template-manager-modal') && !$('template-manager-modal').classList.contains('hidden'); }
function isPageLayoutRevisionsOpen() { return !!$('page-layout-revisions-modal') && !$('page-layout-revisions-modal').classList.contains('hidden'); }
function isAnyModalOpen() { return isModalOpen() || isDiffModalOpen() || isSpreadMoveOpen() || isConfirmModalOpen() || isPackEditorOpen() || isTemplateManagerOpen() || isPageLayoutRevisionsOpen() || isPackChangeOpen(); }
function shouldPreserveEditorDom() { return isEditing() || draggingRow !== null || isAnyModalOpen() || isRelinkOpen(); }
function iconUse(id, cls='') { return `<svg class="icon ${cls}" aria-hidden="true"><use href="#${id}"></use></svg>`; }

function statusLabel(s) {
  return ({
    missing:'ファイル欠損', new:'PDF未作成', rendering:'PDF作成中', 'rendered-unchecked':'PDF済み', confirmed:'PDF済み',
    'excel-updated':'更新あり', 'source-updated':'更新あり', rejected:'差し戻し', finalized:'完了', rendered:'PDF済み', stale:'更新あり',
    'not-rendered':'PDF未作成', 'render-error':'作成エラー', 'needs-rebuild':'再出力待ち', built:'出力済み', 'not-built':'未出力'
  })[s] || (s || '未設定');
}
function statusClass(s) {
  if (s === 'missing' || s === 'rejected' || s === 'render-error') return 'danger';
  if (s === 'excel-updated' || s === 'source-updated' || s === 'stale' || s === 'needs-rebuild' || s === 'new' || s === 'not-rendered' || s === 'rendering') return 'attention';
  return 'neutral';
}

function isLatestPdfWorkbook(w) {
  if (!w || String(w.status || '') === 'missing' || String(w.status || '') === 'render-error') return false;
  const current = String(w.currentExcelHash || '').trim();
  const rendered = String(w.lastRenderedExcelHash || '').trim();
  const profileVersion = Number(w.renderProfileVersion || 0);
  if (!w.lastRenderedAt || !rendered) return false;
  if (profileVersion < requiredRenderProfileVersion(w)) return false;
  if (current && current !== rendered) return false;
  if (['new','excel-updated','source-updated','not-rendered'].includes(String(w.status || ''))) return false;
  if (sourceTypeValue(w) === 'excel') {
    const wantedSheetSelection = ['all-visible','numeric-only'].includes(String(w.excelSheetSelectionMode || 'all-visible')) ? String(w.excelSheetSelectionMode || 'all-visible') : 'all-visible';
    const renderedSheetSelection = ['all-visible','numeric-only'].includes(String(w.lastRenderedSheetSelectionMode || 'all-visible')) ? String(w.lastRenderedSheetSelectionMode || 'all-visible') : 'all-visible';
    if (wantedSheetSelection !== renderedSheetSelection) return false;
  }
  return true;
}
function latestPdfStatusForWorkbook(w) {
  return isLatestPdfWorkbook(w) ? '' : badge('未変換', 'attention');
}

function latestPdfDetailForWorkbook(w) {
  if (!w) return '';
  if (String(w.status || '') === 'render-error') return w.lastErrorUser || userFriendlyError(w.lastError || 'PDF作成エラー');
  return '';
}
function pdfStatusForPage(p) {
  const wb = getWorkbook(p?.workbookId);
  if (wb && !isLatestPdfWorkbook(wb)) return badge('未変換', 'attention');
  if (p.status === 'render-error') return badge('作成エラー', 'danger');
  if (p.contentPdf) return '<span class="caption">変換済み</span>';
  return badge('未変換', 'attention');
}

function pagePreviewAvailable(p) {
  const wb = getWorkbook(p?.workbookId);
  return !!(p?.contentPdf && (!wb || isLatestPdfWorkbook(wb)));
}
function pagePdfSubtext(p) {
  const wb = getWorkbook(p?.workbookId);
  if (wb && !isLatestPdfWorkbook(wb)) return '先にPDF作成してください';
  return p?.contentPdf ? 'クリックで確認' : 'PDF作成してください';
}
// サーバーが居なくなったときの案内。fetch の失敗は素の "Failed to fetch" で、
// 何が起きたのかも、どう戻ればよいのかも分からない。30分の無操作やノートPCの
// スリープで自動終了する仕様なので、これは事故ではなく日常の状態。
const SERVER_GONE_MESSAGE = '「資料をPDFにまとめる.cmd」をもう一度開くと、続きから再開できます。作業内容は保存されています。新しい画面が開いたら、この画面は閉じてください。（30分間操作がないと自動で終了します）';
// 同梱Python（と、それで動かす pdf_engine.py）が無い・動かないエラーか。原稿の名前に
// 「python」が入っているだけの「ファイルが見つかりません」は、ここに含めない。
function isBundledPythonMissing(text) {
  const part = "(?:python\\.exe|pdf_engine\\.py|同梱(?:の|版)?\\s*Python|Python\\s*(?:Runtime|ランタイム|実行環境))";
  const failure = "(?:見つかりません|ありません|起動できません|実行できません|認識され|is not recognized|not found|cannot find)";
  return new RegExp(`${part}[^\\n。]{0,80}?${failure}|${failure}[^\\n。]{0,200}?(?:python\\.exe|pdf_engine\\.py)`, 'i').test(text);
}
function userFriendlyError(message) {
  const text = String(message || '');
  const raw = text.length > 300 ? text.slice(0, 300) + '（以下省略）' : text;
  if (/structure\.json|登録情報を安全に読み込めません|不完全な登録情報/i.test(text)) {
    return '作業データを読み込めませんでした。原稿ファイルは変更されていません。別の資料フォルダーを選ぶか、ReportBinderを終了してもう一度開いてください。';
  }
  // サーバーが日本語で説明しているメッセージは、そのまま表示するのが最も正確。
  // 技術的なエラー(例外・スタックトレース等)のときだけ、対処ヒントを付けて原文も併記する。
  const isTechnical = /Exception|StackTrace|HRESULT|Traceback \(most recent call last\)|COMException|System\./i.test(text);
  const hasJapanese = /[ぁ-んァ-ヶ一-龠]/.test(text);
  const pdfRejectCode = /\b(?:ENCRYPTED|UNSUPPORTED|CORRUPT)_PDF\b/.test(text);
  // 取り込めないPDFの案内は、対処まで含めてサーバーが書いている。末尾の補足に反応して別の対処を重ねない。
  const pdfRejectText = text.includes('非対応形式のPDFのため取り込めません');
  if (pdfRejectText && !isTechnical && !pdfRejectCode) return raw;
  let hint = '';
  if (pdfRejectCode || pdfRejectText) {
    hint = '暗号化（保護）または非対応形式のPDFのため取り込めません。保護を解除するか、Edge／ブラウザで『PDFとして印刷』してから登録してください。';
  } else if (isBundledPythonMissing(text)) {
    // install-thirdparty.cmd は、同じフォルダーの install-thirdparty.ps1 をダブルクリックで動かす入口。
    hint = 'PDFの処理に必要な同梱ソフト（Python）を使えません。情報システム担当者に、ReportBinderフォルダーの app\\tools\\install-thirdparty.cmd の実行を依頼してください。';
  } else if (/別のプロセスが使用中|being used by another process|使用中です/i.test(text)) {
    hint = 'ファイルが他のアプリで開かれています。該当ファイルを閉じてから再実行してください。';
  } else if (/アクセスが拒否|Access is denied|UnauthorizedAccess/i.test(text)) {
    hint = 'ファイルへのアクセスが拒否されました。共有フォルダーの権限や一時的な競合の可能性があります。少し待って再試行してください。';
  } else if (/COMException|HRESULT|RPC/i.test(text)) {
    hint = 'Excelの操作に失敗しました。Excelをすべて閉じてから再試行してください。';
  } else if (!isTechnical && /フォルダー?が見つかりません/.test(text)) {
    // フォルダーの指定間違いに「ファイルが見つかりません」と添えると、探す相手を取り違える。
    return raw;
  } else if (/DirectoryNotFoundException|パスの一部が見つかりません|Could not find a part of the path/i.test(text)) {
    hint = '指定されたフォルダーが見つかりません。場所を確認してください。';
  } else if (/FileNotFoundException|not found|見つかりません/i.test(text)) {
    hint = 'ファイルが見つかりません。削除・移動・名前変更されていないか確認してください。';
  } else if (/OutOfMemory/i.test(text)) {
    hint = 'メモリ不足で処理できませんでした。他のアプリを閉じてから再試行してください。';
  }
  // 対処ヒントが取れたら必ず付ける。ヒント表の分岐は「別のプロセスが使用中」
  // 「アクセスが拒否」など日本語のOS/PowerShellエラーを狙って書かれているので、
  // 日本語を理由にここより手前で打ち切ってはいけない。
  if (!hint) return raw;
  if (hasJapanese && !isTechnical) return hint + '\n(' + raw + ')';
  return hint + '\n(元のエラー: ' + raw + ')';
}
// userFriendlyError() は対処のあとに元のエラーを改行つきで添える。エラーの枠では対処を大きく出し、
// 元のエラーは「詳細を表示」の中へ分ける。
function splitTechnicalDetail(message) {
  const text = String(message || '');
  const match = /^([\s\S]*?)\n\((?:元のエラー: )?([\s\S]*)\)$/.exec(text) || /^([\s\S]*?[。．])\s*詳細[:：]\s*([\s\S]+)$/.exec(text);
  return match ? {main: match[1].trim(), technical: match[2].trim()} : {main: text, technical: ''};
}

function hasUsefulDetail(detail) {
  if (detail == null) return false;
  if (Array.isArray(detail)) return detail.length > 0;
  if (typeof detail === 'object') {
    return Object.values(detail).some(v => Array.isArray(v) ? v.length > 0 : (v !== undefined && v !== null && String(v) !== ''));
  }
  return String(detail) !== '';
}
function showMessage(type, title, message, detail, actions=[], autoHideMs=null) {
  const box = $('notice');
  if (noticeTimer) { clearTimeout(noticeTimer); noticeTimer = null; }
  if (noticeHideTimer) { clearTimeout(noticeHideTimer); noticeHideTimer = null; }
  if (type === 'danger') {
    if (box) box.classList.add('hidden');
    showErrorPanel(title, message, detail || message, actions);
    return;
  }
  if (!box) return;
  // 画面の知らせは、あとから開いた窓の背後に回す。窓を開いたまま出す知らせ（取り消しや入力の
  // 誤り）だけは、窓の手前に出さないと気づけない。
  const overModal = !!document.querySelector('.modal:not(.hidden),.diff-modal:not(.hidden)');
  // 進捗パネルが消えても位置は変えない（押そうとしたボタンが動くため）。
  const aboveProgress = !!document.querySelector('#progress-panel:not(.hidden)');
  box.className = `notice ${type || ''}${overModal ? ' over-modal' : ''}${aboveProgress ? ' above-progress' : ''}`;
  box.classList.remove('hidden','fade-out');
  $('notice-title').textContent = title || '';
  $('notice-message').style.whiteSpace = 'pre-line';
  $('notice-message').textContent = message || '';
  const actionBox = $('notice-actions');
  if (actionBox) {
    actionBox.innerHTML = '';
    for (const action of asArray(actions)) {
      if (!action?.label) continue;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `btn ${action.emphasis ? 'primary' : 'secondary'}`;
      btn.textContent = action.label;
      btn.addEventListener('click', async () => {
        const previousTitle = $('notice-title')?.textContent || '';
        const previousMessage = $('notice-message')?.textContent || '';
        const siblings = Array.from(actionBox.querySelectorAll('button'));
        siblings.forEach(b => { b.disabled = true; });
        btn.classList.add('busy');
        try {
          if (action.view) setActiveView(action.view);
          if (typeof action.handler === 'function') await action.handler();
        } finally {
          siblings.forEach(b => { b.disabled = false; });
          btn.classList.remove('busy');
        }
        if (($('notice-title')?.textContent || '') === previousTitle && ($('notice-message')?.textContent || '') === previousMessage) hideMessage();
      });
      actionBox.appendChild(btn);
    }
  }
  if (hasUsefulDetail(detail)) log(title || 'message', detail);
  if (type === 'ok') hideErrorPanel();
  // 注意の通知は、読み終える前に消えないように自分で閉じるまで残す。
  const delay = autoHideMs ?? (type === 'warn' ? 0 : 4000);
  if (delay > 0) noticeTimer = setTimeout(hideMessage, delay);
}

function hideMessage() {
  const box = $('notice');
  if (!box || box.classList.contains('hidden')) return;
  box.classList.add('fade-out');
  if (noticeHideTimer) clearTimeout(noticeHideTimer);
  noticeHideTimer = setTimeout(() => { noticeHideTimer = null; box.classList.add('hidden'); }, 180);
}

function extractErrorItems(detail, fallbackMessage='') {
  const items = [];
  const push = (name, msg, raw) => {
    const message = userFriendlyError(raw?.userError || msg || raw?.message || raw?.detail || fallbackMessage || '処理できませんでした。');
    const label = String(name || raw?.workbookName || raw?.displayName || raw?.fileName || raw?.relativePath || raw?.workbookId || '').trim();
    items.push({label, message});
  };
  if (Array.isArray(detail)) {
    for (const d of detail) {
      if (!d) continue;
      if (d.ok === false || d.error || d.userError || d.message || d.detail) push('', d.userError || d.error || d.message || d.detail, d);
      else if (Array.isArray(d.errors)) d.errors.forEach(e => push('', e.userError || e.error || e.message || e.detail, e));
    }
  } else if (detail && typeof detail === 'object') {
    if (Array.isArray(detail.errors)) detail.errors.forEach(e => push('', e.userError || e.error || e.message || e.detail, e));
    else if (Array.isArray(detail.results)) detail.results.forEach(e => { if (e.ok === false || e.error || e.userError) push('', e.userError || e.error || e.message || e.detail, e); });
    else if (detail.userError || detail.error || detail.message || detail.detail) push('', detail.userError || detail.error || detail.message || detail.detail, detail);
  } else if (fallbackMessage) {
    push('', fallbackMessage, null);
  }
  return items.filter(Boolean).slice(0, 8);
}
let lastErrorSignature='';
let dismissedErrorSignature='';
function showErrorPanel(title, summary, detail, actions=[]) {
  const panel = $('error-panel');
  if (!panel) return;
  const friendlySummary=userFriendlyError(summary);
  const items = extractErrorItems(detail, summary).filter(item=>String(item.message||'').trim()!==String(friendlySummary||'').trim());
  // Reveal before writing: a display:none region is not rendered, so screen
  // readers never picked up the text change and every failure was announced
  // as silence.
  // 同じ内容を何度も開き直さない。5分ごとの自動更新のたびに復活し、入力中でも
  // フォーカスとスクロールを奪っていたため、「閉じ方が分からない」「壊した」と
  // 受け取られていた。内容が変わったときだけ、改めて開く。
  const signature = `${title}||${summary}||${asArray(detail).length||String(detail||'').length}`;
  if (dismissedErrorSignature === signature) return;
  const wasHidden = panel.classList.contains('hidden');
  lastErrorSignature = signature;
  panel.classList.remove('hidden');
  $('error-title').textContent = title || 'エラーがあります';
  const summaryParts = splitTechnicalDetail(friendlySummary);
  $('error-summary').textContent = summaryParts.main || '画面を読み込み直してから、もう一度お試しください。';
  const list=$('error-list');
  const itemParts = items.map(i => Object.assign({label: i.label}, splitTechnicalDetail(i.message)));
  const shownItems = itemParts.filter(i => i.label || i.main !== summaryParts.main);
  list.innerHTML = shownItems.map(i => `<li>${i.label ? `<strong>${escapeHtml(i.label)}</strong>：` : ''}${escapeHtml(i.main)}</li>`).join('');
  list.classList.toggle('hidden',shownItems.length===0);
  // 文字列で渡された元のエラー（例外の内容など）も、情報システム担当者へ渡せるよう折りたたみに残す。
  const rawDetail = typeof detail === 'string' && detail.trim() !== String(summary||'').trim() && detail.trim() !== summaryParts.main ? detail.trim() : '';
  const technical = [...new Set([summaryParts.technical, ...itemParts.map(i => i.technical), rawDetail].filter(Boolean))].join('\n');
  const detailBox = $('error-detail');
  if (detailBox) {
    detailBox.classList.toggle('hidden', !technical);
    detailBox.removeAttribute('open');
    $('error-detail-text').textContent = technical;
  }
  const actionBox = $('error-actions');
  if (actionBox) {
    actionBox.innerHTML = '';
    for (const action of asArray(actions)) {
      if (!action?.label) continue;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `btn ${action.emphasis ? 'primary' : 'secondary'}`;
      btn.textContent = action.label;
      btn.addEventListener('click', async () => {
        const previousTitle = $('error-title')?.textContent || '';
        const previousSummary = $('error-summary')?.textContent || '';
        const siblings = Array.from(actionBox.querySelectorAll('button'));
        siblings.forEach(b => { b.disabled = true; });
        btn.classList.add('busy');
        try {
          if (action.view) setActiveView(action.view);
          if (typeof action.handler === 'function') await action.handler();
        } finally {
          siblings.forEach(b => { b.disabled = false; });
          btn.classList.remove('busy');
        }
        if (($('error-title')?.textContent || '') === previousTitle && ($('error-summary')?.textContent || '') === previousSummary) hideErrorPanel();
      });
      actionBox.appendChild(btn);
    }
  }
  // Pull the viewport and focus to the panel; it sits at the top of <main> and
  // was routinely off-screen when a failure happened deep in the page board.
  // 新しく開いたときだけ移動する。既に出ているパネルへ自動更新のたびに
  // 飛ばされると、入力中の手が止まる。
  if (wasHidden) { panel.scrollIntoView({block:'nearest'}); panel.focus({preventScroll:true}); }
}
function hideErrorPanel(dismissedByUser=false) {
  const panel = $('error-panel');
  if (panel) panel.classList.add('hidden');
  // 利用者が閉じたときだけ「この内容は見た」と覚える。状態が直って消える
  // 場合まで覚えると、次に本当に起きた失敗を出せなくなる。
  dismissedErrorSignature = dismissedByUser ? lastErrorSignature : '';
}

function log(message, obj) {
  const time = new Date().toLocaleTimeString();
  const detail = obj ? `\n${typeof obj === 'string' ? obj : JSON.stringify(obj, null, 2)}` : '';
  const target = $('log');
  if (target) target.textContent = `[${time}] ${message}${detail}\n\n` + target.textContent;
}

async function api(path, options = {}) {
  const headers = Object.assign({'X-ReportBinder-Token': token}, options.headers || {});
  const hasBody = Object.prototype.hasOwnProperty.call(options, 'body');
  const rawBody = hasBody ? options.body : undefined;
  const isBinaryBody = hasBody && (rawBody instanceof FormData || rawBody instanceof Blob);
  if (hasBody && !isBinaryBody) headers['Content-Type'] = 'application/json';
  let res;
  try{
    res = await fetch(withToken(path), {
      method: options.method || 'GET',
      headers,
      body: hasBody ? (isBinaryBody ? rawBody : JSON.stringify(rawBody ?? {})) : undefined,
      keepalive: !!options.keepalive,
      signal: options.signal,
      cache: 'no-store'
    });
  }catch(e){
    // 中止(AbortController)は呼び出し側が扱うので、そのまま通す。
    if(e && e.name === 'AbortError') throw e;
    // それ以外の fetch の失敗は、ほぼ常に「ローカルサーバーが終了している」。
    // 30分の無操作やスリープで自動終了するため日常的に起きるが、既定では
    // 英語の "Failed to fetch" しか出ず、戻り方が画面のどこにも無かった。
    throw new Error(SERVER_GONE_MESSAGE);
  }
  const text = await res.text();
  let data;
  try { data = JSON.parse(text); } catch { data = {ok: false, error: text}; }
  if (!res.ok || data.ok === false) {
    const err = new Error(data.error || `HTTP ${res.status}`);
    err.detail = data.detail || text;
    err.payload = data;
    err.status = res.status;
    err.code = String(data.code || '');
    throw err;
  }
  return data;
}



function sleep(ms) { return new Promise(resolve => setTimeout(resolve, ms)); }
// 進捗パネル全体をライブ領域にすると、0.85秒ごとのポーリング更新が読み上げキューを
// 埋め尽くし、他の要素を読めなくする。節目だけを専用のライブ領域へ流す。
let lastProgressAnnounceKey = '';
// 進捗パネルは原稿の変換と提出用PDFの作成で共用する。変換が終わっただけの段階で
// 「PDF作成が完了」と出すと、提出用PDFまでできたと読めるため、作業の名前を分ける。
function progressWorkLabel() { return activeFinalJobId ? '提出用PDFの作成' : '原稿のPDF変換'; }
function announceProgressMilestone(pct, status, terminal, total, done) {
  const box = $('progress-announce');
  if (!box) return;
  let key = '', text = '';
  const work = progressWorkLabel();
  if (terminal) {
    key = `terminal:${status}`;
    text = status === 'cancelled' ? `${work}を中止しました。`
      : status === 'completed' ? `${work}が完了しました。`
      : (status === 'completed-with-errors' || status === 'failed') ? `${work}が終わりました。確認が必要な項目があります。`
      : `${work}が完了しました。`;
  } else {
    const step = Math.floor(Math.max(0, pct) / 25) * 25;
    key = `step:${step}`;
    text = step <= 0
      ? `${work}を開始しました。`
      : (total ? `${work}中、${step}パーセント。${Math.min(done, total)} / ${total}件。` : `${work}中、${step}パーセント。`);
  }
  if (key === lastProgressAnnounceKey) return;
  lastProgressAnnounceKey = key;
  box.textContent = text;
}
function updateDocumentTitle(status, pct) {
  const base = 'ReportBinder';
  const work = progressWorkLabel();
  if (status === 'completed') document.title = `${work}が完了 - ${base}`;
  else if (status === 'completed-with-errors' || status === 'failed') document.title = `PDFにできない原稿があります - ${base}`;
  else if (status === 'cancelled') document.title = `中止 - ${base}`;
  else document.title = `(${pct}%) ${work}中 - ${base}`;
}
function resetDocumentTitle() { document.title = 'ReportBinder'; }
function updateProgressPanel(job) {
  const panel = $('progress-panel');
  if (!panel || !job) return;
  job = Object.assign({}, activeRenderJobStatus || {}, job);
  activeRenderJobStatus = job;
  let pct = Math.max(0, Math.min(100, Number(job.percent || 0)));
  const status = String(job.status || '');
  if (pct <= 0 && ['queued','running','waiting'].includes(status)) pct = status === 'queued' ? 1 : 3;
  const total = Math.max(0, Number(job.total || 0));
  const done = Math.max(0, Number(job.completed || 0) + Number(job.failed || 0));
  const checking = status === 'waiting' || status === 'missing' || job.transient || job.transientMissing;
  const work = progressWorkLabel();
  $('progress-title').textContent = status === 'cancelled'
    ? `${work}を中止しました`
    : status === 'completed'
    ? `${work}が完了しました`
    : (status === 'completed-with-errors' || status === 'failed'
      ? `${work}を確認してください`
      : (checking ? `${work}の状況を確認中` : `${work}中`));
  panel.style.setProperty('--progress', `${pct}%`);
  $('progress-percent').textContent = `${pct}%`;
  const countLabel = $('progress-count-label');
  // 原稿ごとに重さが違い、残り時間の見積もりは当たらない。終わった件数だけを出す。
  const finished = ['completed', 'completed-with-errors', 'failed', 'cancelled'].includes(status);
  if (countLabel) countLabel.textContent = total ? `${Math.min(done, total)} / ${total} 件${finished ? '' : 'を変換中'}` : '';
  // 会議中はタブしか見えない。タイトルに進捗を出すのがいちばん安く効く。
  updateDocumentTitle(status, pct);
  $('progress-fill').style.width = `${pct}%`;
  const currentSource = getWorkbook(job.currentWorkbookId);
  const target = job.currentSheet ? `${job.currentWorkbookName || ''} / ${sourceUnitReference(currentSource, job.currentSheet)}` : (job.currentWorkbookName || '');
  $('progress-message').textContent = job.message || (target ? `${target} を処理しています。` : '処理しています。');
  const track = panel.querySelector('.progress-track');
  const terminal = pct >= 100 || ['completed','completed-with-errors','failed','cancelled'].includes(status);
  if (track) {
    // 不定状態では値を公開しない（支援技術は「進行中」として扱う）。
    if ((checking || pct <= 0) && !terminal) track.removeAttribute('aria-valuenow');
    else track.setAttribute('aria-valuenow', String(pct));
    track.setAttribute('aria-valuetext', total ? `${Math.min(done, total)} / ${total}件 (${pct}%)` : `${pct}%`);
  }
  announceProgressMilestone(pct, status, terminal, total, done);
  const cancelButton = $('progress-cancel');
  if (cancelButton) {
    const requested = activeRenderCancelRequested || !!job.cancelRequested;
    cancelButton.hidden = !activeRenderJobId || terminal;
    cancelButton.disabled = requested;
    cancelButton.textContent = requested ? '中止を受け付けました' : 'PDF作成を中止';
  }
  panel.classList.toggle('indeterminate', (checking || pct <= 0) && !terminal);
  panel.classList.toggle('running', !terminal);
  $('notice')?.classList.add('above-progress');
  if (renderJobActive) syncRenderProgressButtons();
  panel.classList.remove('hidden');
}
// 押したボタンの文字が変わらないと、固まったように見える。ボタンにも終わった件数を出す。
function renderJobProgressText() {
  const job = activeRenderJobStatus || {}, total = Math.max(0, Number(job.total || 0));
  const done = Math.min(total, Math.max(0, Number(job.completed || 0) + Number(job.failed || 0)));
  return total ? `PDFに変換中（${done} / ${total}件）` : 'PDFに変換中';
}
function syncRenderProgressButtons() {
  const text = renderJobProgressText(), register = $('register-selected-btn');
  setTextIfChanged($('render-selected-btn'), text);
  if (register?.classList.contains('busy')) setTextIfChanged(register, text);
}
function hideProgressPanel() {
  const panel = $('progress-panel');
  if (panel) { panel.classList.add('hidden'); panel.classList.remove('running'); }
  resetDocumentTitle();
  lastProgressAnnounceKey = '';
  const box = $('progress-announce');
  if (box) box.textContent = '';
}
function normalizeRenderJobFromStart(started) {
  if (!started) return null;
  const candidates = [started.job, started.renderJob, started.result, started.data, started]
    .flatMap(x => Array.isArray(x) ? x : [x])
    .filter(Boolean);
  for (const job of candidates) {
    if (typeof job !== 'object') continue;
    const jobId = String(job.jobId || job.JobId || job.id || started.jobId || started.JobId || '').trim();
    if (jobId) return Object.assign({}, job, {jobId});
  }
  const direct = String(started.jobId || started.JobId || '').trim();
  if (direct) return {jobId: direct, status: started.status || 'queued', percent: started.percent || 0, message: started.message || 'PDF作成を開始しました。'};
  return null;
}
function normalizeRenderJobId(value) {
  const text = String(value || '').trim();
  const match = text.match(/job_\d{8}_\d{6}_[0-9a-fA-F]{8}/);
  return match ? match[0].toLowerCase() : '';
}
function assertJobId(job, raw) {
  const jobId = normalizeRenderJobId(job?.jobId || job?.JobId || job?.id || raw?.jobId || raw?.JobId || raw?.id || '');
  if (jobId) return jobId;
  const err = new Error('PDF作成を開始できませんでした。もう一度ボタンを押してください。');
  err.detail = raw || job || 'ジョブIDが画面へ返りませんでした。';
  console.warn('ReportBinder render start response without jobId', raw || job);
  throw err;
}
function isTransientRenderStatusError(e) {
  const parts = [e?.message, e?.detail, e?.payload?.message, e?.payload?.error, e?.payload?.status, e?.payload?.jobId]
    .map(v => typeof v === 'string' ? v : (v ? JSON.stringify(v) : ''));
  const text = parts.join('\n');
  return /アクセスが拒否|access is denied|access denied|UnauthorizedAccess|PDF作成ジョブが見つかりません|status"?\s*:?\s*"?missing|missing|別のプロセス|being used/i.test(text);
}
async function waitForRenderJob(jobId) {
  jobId = assertJobId({jobId}, {jobId});
  let last = null;
  let unchangedCount = 0;
  let lastUpdated = '';
  let transientStatusErrors = 0;
  let transientStatuses = 0;
  while (true) {
    // Send the job id in the JSON body instead of relying only on query-string parsing.
    // This prevents empty / malformed jobId polling when the URL is rewritten or a browser
    // keeps an old query string around. The server still accepts GET for compatibility.
    try {
      last = await api('/api/jobs/status', {method:'POST', body:{jobId}});
      transientStatusErrors = 0;
    } catch (e) {
      if (isTransientRenderStatusError(e) && transientStatusErrors < 60) {
        transientStatusErrors += 1;
        updateProgressPanel(Object.assign({status:'waiting', transient:true, percent: last?.percent || 0, total: last?.total || 0, completed: last?.completed || 0, failed: last?.failed || 0}, last || {}, {message:'PDF作成の進捗を確認しています。'}));
        await sleep(900);
        continue;
      }
      throw e;
    }
    updateProgressPanel(last);
    const status = String(last.status || '');
    if (['completed','completed-with-errors','failed','cancelled'].includes(status)) return last;
    if (status === 'waiting' || status === 'missing' || last.transient || last.transientMissing) {
      transientStatuses += 1;
      if (transientStatuses > 70) {
        const err = new Error('変換の進み具合を確認できません。処理が続いている場合があります。1分ほど待ってから「フォルダー内を再確認」を押してください。');
        err.detail = last;
        throw err;
      }
      await sleep(900);
      continue;
    }
    transientStatuses = 0;
    const updated = String(last.updatedAt || '');
    if (updated && updated === lastUpdated) unchangedCount += 1;
    else { unchangedCount = 0; lastUpdated = updated; }
    if (unchangedCount > 600) {
      const err = new Error('PDF作成の進捗が更新されていません。Excelの確認ダイアログが出ていないか、またはExcelが応答していない可能性があります。');
      err.detail = last;
      throw err;
    }
    await sleep(850);
  }
}

async function cancelActiveRenderJob() {
  const jobId = normalizeRenderJobId(activeRenderJobId);
  if (!jobId || activeRenderCancelRequested) return;
  const accepted = await confirmAction({
    title:'PDF作成を中止しますか？',
    message:'未処理の原稿を残して、PDF作成ジョブを停止します。',
    detail:'現在処理中の原稿は、安全に完了した後で停止します。完了済みの変換PDFとページの並びは保持されます。',
    confirmLabel:'PDF作成を中止',
    danger:true
  });
  if (!accepted) return;
  activeRenderCancelRequested = true;
  updateProgressPanel({status:'running',cancelRequested:true,percent:0,message:'中止を受け付けています。'});
  try {
    const response = await api('/api/jobs/cancel',{method:'POST',body:{jobId}});
    updateProgressPanel({status:String(response.status||'running'),cancelRequested:true,percent:0,message:response.message||'中止を受け付けました。現在処理中の原稿が終わると停止します。'});
  } catch (error) {
    activeRenderCancelRequested = false;
    showMessage('danger','PDF作成を中止できませんでした',userFriendlyError(error.message||'中止要求を送信できませんでした。'),error.detail||error);
  }
}

function apiUrl(path, params={}) {
  const url = new URL(withToken(path), window.location.origin);
  for (const [k, v] of Object.entries(params || {})) {
    if (v !== undefined && v !== null && String(v) !== '') url.searchParams.set(k, String(v));
  }
  return url.toString();
}

async function fetchPdfObjectUrl(path, params={}) {
  const postPdf = (path === '/api/file' || path === '/api/final/file' || path === '/api/v2/outputs/file' || path === '/api/v2/outputs/changes/report/file');
  const headers = {'X-ReportBinder-Token': token, 'Accept': 'application/pdf,application/json'};
  if (postPdf) headers['Content-Type'] = 'application/json';
  let res;
  try{
    res = await fetch(apiUrl(path, postPdf ? {} : params), {
      method: postPdf ? 'POST' : 'GET',
      cache: 'no-store',
      headers,
      body: postPdf ? JSON.stringify(params || {}) : undefined
    });
  }catch(e){
    if(e && e.name === 'AbortError') throw e;
    throw new Error(SERVER_GONE_MESSAGE);
  }
  const contentType = (res.headers.get('content-type') || '').toLowerCase();
  if (!res.ok || contentType.includes('application/json')) {
    let detail = null;
    // The raw status code told the user nothing actionable; keep it in detail.
    let message = `PDFを取得できませんでした。時間をおいて、もう一度お試しください。改善しない場合はReportBinderを開き直してください。（状態 ${res.status}）`;
    try {
      detail = await res.json();
      message = detail.error || detail.message || message;
    } catch {
      try { message = await res.text() || message; } catch {}
    }
    const err = new Error(message);
    err.detail = detail;
    throw err;
  }
  const blob = await res.blob();
  if (!blob || blob.size === 0) throw new Error('PDFファイルが空です。PDF作成をやり直してください。');
  const pdfBlob = blob.type === 'application/pdf' ? blob : new Blob([blob], {type:'application/pdf'});
  const objectUrl = URL.createObjectURL(pdfBlob);
  pdfObjectUrls.add(objectUrl);
  return objectUrl;
}

function revokePdfObjectUrl(url) {
  if (url && pdfObjectUrls.has(url)) {
    try { URL.revokeObjectURL(url); } catch {}
    pdfObjectUrls.delete(url);
  }
}

function clearPreviewObjectUrl() {
  if (currentPreviewObjectUrl) {
    revokePdfObjectUrl(currentPreviewObjectUrl);
    currentPreviewObjectUrl = '';
  }
}


async function loadFilesSilently() {
  if (!configured()) return [];
  const data = await api('/api/submission-files');
  availableFiles = asArray(data.files);
  availableFilesScannedAt = String(data.scannedAt || '');
  renderFolderOverview();
  selectedFiles = new Set([...selectedFiles].filter(r => visibleUnregisteredFiles(availableFiles).some(f => normPath(f.relativePath) === normPath(r))));
  return availableFiles;
}
async function scanUpdatesSilently({withFiles=false}={}) {
  // A background refresh during a build re-renders the final cards and hands
  // back a fresh, enabled build button, which let a second job start on top of
  // the first and orphaned the running job's cancel button.
  if (!configured() || updateMonitorInFlight || renderJobActive || activeFinalJobId) return;
  updateMonitorInFlight = true;
  try {
    await api('/api/scan-updates', {method:'POST', body:{force:false}});
    await replaceStatePayload(await api('/api/state'));
    if (withFiles && !shouldPreserveEditorDom()) await loadFilesSilently();
    renderAll({preserveEditors:true});
  } catch (e) {
    log('更新確認でエラー', e.detail || e.stack || e.message);
  } finally { lastUpdateScanAt=Date.now(); updateMonitorInFlight = false; }
}

function startUpdateMonitor() {
  if (updateMonitorTimer) clearInterval(updateMonitorTimer);
  // 共有フォルダー全走査は5分間隔。必要なときは画面の更新ボタンで即時確認できる。
  updateMonitorTimer = setInterval(() => scanUpdatesSilently({withFiles:true}), 300000);
  if (!updateVisibilityBound) {
    document.addEventListener('visibilitychange', () => {
      if (!document.hidden && Date.now()-lastUpdateScanAt>=300000) scanUpdatesSilently({withFiles:true});
    });
    updateVisibilityBound = true;
  }
}

// Readiness requests are keyed by the active pack.  A single global promise
// used to let an in-flight request for pack A be reused after switching to B,
// leaving B without an authoritative request (and allowing A's late response
// to repaint the B screen).  Keep the request epoch with each key as well so
// page mutations can invalidate a request without cancelling the network call.
const finalReadinessInFlight = new Map();
// A page-layout mutation can finish while the boot-time readiness request is
// still in flight.  Keep an epoch so that the old response cannot repaint a
// "最新" card after the mutation has already made its input stale.
let finalReadinessEpoch = 0;
// readiness-failed（変換PDFの置き換え中・ファイルロックなど）の取り直しまでの待ち時間。
// すぐ取り直すと同じ一時的な失敗に当たり、「確認できませんでした」が一瞬出てから直っていた。
let finalReadinessRetryDelayMs = 1200;
// Repaint guards. Entering the final screen re-rendered every block even when
// the data was identical, so the page visibly redrew ~250ms after it appeared.
// Keep signatures off the DOM (a dataset attribute would carry the whole HTML).
const renderSignatures=new WeakMap();
// 読み込み中の見た目はこの1種類だけにする。
function skeletonHtml(label){return `<div class="ui-skeleton" role="status"><span class="sr-only">${escapeHtml(label)}</span><i></i><i></i><i></i></div>`;}
function setHtmlIfChanged(el, html){
  if(!el)return false;
  if(renderSignatures.get(el)===html)return false;
  el.innerHTML=html; renderSignatures.set(el,html); return true;
}
function setTextIfChanged(el, text){
  if(!el||el.textContent===text)return false;
  el.textContent=text; return true;
}
function setClassIfChanged(el, cls){
  if(!el||el.className===cls)return false;
  el.className=cls; return true;
}
let finalPanelsInFlight=null;
function finalReadinessKey(){
  const pack=activePackRecord();
  if(!pack?.packId)return '';
  return pack.category?activePreset:String(pack.packId);
}
// True once readiness for the active pack is actually in state. Used instead of
// a "loaded" flag: an early call during boot can bail before fetching anything,
// and a flag set up-front would then suppress every later attempt, leaving the
// screen showing 0 ページ forever.
function finalReadinessLoaded(){
  const key=finalReadinessKey();
  if(!key)return true;
  const entry=state?.finalReadiness?.[key];
  // 取り直し待ちの出力先が残っていれば未取得として扱う（取り直しが捨てられても確認中で止めない）。
  return !!entry&&!Object.values(entry.volumes||{}).some(ready=>ready?.readinessRetrying);
}
// 「作成」を押す前に分かる問題（前に作ったPDFを開いたまま・原稿が使用中など）。
// readiness には出ないので別に聞く。取れなければ何も足さない（作成時には同じ理由で止まる）。
let finalSourcePreflight={packId:'',issues:[]};
async function loadSourcePreflight(){
  const packId=String(activePackRecord()?.packId||'');
  if(!state||!configured()||!packId)return;
  let issues=[];
  try{issues=asArray((await api(`/api/v2/sources/preflight?packId=${encodeURIComponent(packId)}`))?.issues);}catch{}
  if(String(activePackRecord()?.packId||'')===packId)finalSourcePreflight={packId,issues};
}
function sourcePreflightChecks(){
  if(finalSourcePreflight.packId!==String(activePackRecord()?.packId||''))return [];
  const group=(label,codes,view,recheck)=>{
      // 最新まで作り終えた冊子を開いて見ているのは普通の状態。カードの「作り直す」だけを止め、ここでは問題にしない。
    const builtAndOpen=issue=>String(issue?.code||'')==='output-locked'&&String(volumeReadiness(targetVolume(issue?.targetId)).displayState||'')==='built';
    const found=finalSourcePreflight.issues.filter(issue=>codes.includes(String(issue?.code||''))&&!builtAndOpen(issue));
    if(!found.length)return null;
    const blocking=found.some(issue=>String(issue.severity)==='error');
    return {label,state:blocking?'danger':'attention',soft:!blocking,detail:found.slice(0,3).map(issue=>`${issue.message||''}${issue.nextAction||''}`).join(' ')+(found.length>3?` ほか${found.length-3}件`:''),view,recheck};
  };
  return [group('前に作ったPDF',['output-locked'],'final',true),group('原稿ファイル',['open-in-app','locked','empty'],'excel',false)].filter(Boolean);
}
// 出力先のPDFがほかのアプリで開かれていて、今は上書きできないか。別のファイルに作る場合の注意（warning）は止めない。
function outputTargetLocked(volume,ready=volumeReadiness(volume)){
  if(asArray(ready?.blockers).some(blocker=>String(blocker?.code||'')==='output-locked'))return true;
  return finalSourcePreflight.packId===String(activePackRecord()?.packId||'')&&finalSourcePreflight.issues.some(issue=>String(issue?.code||'')==='output-locked'&&String(issue?.severity||'')==='error'&&targetVolume(issue?.targetId)===volume);
}
// Load everything the final screen needs, then paint once.
// force: 進行中の読込を使い回さない。出力完了の前に始まった readiness の要求が
// 完了後の表示になり、「再出力が必要」が残り続けていた。区切り番号を進めて古い応答を捨て、取り直す。
async function loadFinalPanels(options = {}){
  if(options.force)advanceFinalReadinessEpoch();
  if(!finalPanelsInFlight||options.force){
    const panels=Promise.allSettled([
      loadFinalReadiness({render:false}),
      loadFinalArchives(),
      // 確認の記録は届いた時点で描く。出力先や原稿の確認が終わるまで「状態を確認中」を残さない。
      loadPackReview(),
      loadSourcePreflight()
    ]).finally(()=>{if(finalPanelsInFlight===panels)finalPanelsInFlight=null;});
    finalPanelsInFlight=panels;
  }
  await finalPanelsInFlight;
  if(options.render===false) return;
  if(activeView==='final'){renderGlobalHeader();renderNavBadges();renderStepBar();renderFinalOverview();renderVolumeLinks();}
}
async function loadFinalReadiness(options){
  options=options||{};
  if(!state||!configured())return;
  const pack=activePackRecord(),preset=activePreset,key=pack?.category?preset:String(pack?.packId||activePackId);
  if(!pack?.packId)return;
  const existing=finalReadinessInFlight.get(key);
  if(existing&&existing.epoch===finalReadinessEpoch)return existing.promise;
  const requestEpoch=finalReadinessEpoch;
  const requestKey=key;
  const request=pack?.category?api(`/api/final/readiness?category=${encodeURIComponent(preset)}`):api(`/api/v2/outputs/readiness?packId=${encodeURIComponent(key)}`);
  let promise;
  promise=request.then(r=>{
    // A response that began before a reorder/page-setting mutation is not an
    // authoritative snapshot for the new layout.  The mutation path queues a
    // second read after this request settles.
    // Also check the pack key: switching packs while the request is in flight
    // must never let the old response overwrite the newly active pack.
    if(finalReadinessKey()!==requestKey)return;
    if(requestEpoch!==finalReadinessEpoch){
      // 捨てた応答の代わりを1回だけ取り直す。区切り番号を進めた側が既に取り直していれば
      // loadFinalReadiness がその要求を使い回すので、二重には取得しない。待たずに予約し、
      // 届いたら自分で描く（元の呼び出し元はもう描画を終えている）。今の世代の応答が既に届いていれば取り直さない。
      if(!options.retried&&state.finalReadiness?.[requestKey]?.epoch!==finalReadinessEpoch)void loadFinalReadiness({retried:true});
      return;
    }
    state.finalReadiness=state.finalReadiness||{};
    const volumes=r.volumes||Object.fromEntries(Object.entries(r.targets||{}).map(([targetId,ready])=>[targetVolume(targetId),ready]));
    // 応答に出力先が欠けていると既定値（確認中）のまま、取り直しも起きずに止まっていた。確認できなかった出力先として扱う。
    for(const volume of activeTargetVolumes()){
      if(!volumes[volume])volumes[volume]={readinessError:true,canBuild:false,pageCount:0,status:'not-built',displayState:'blocked',outputPdf:'',outputPdfExists:false,blockers:[{code:'readiness-failed',message:'出力先の状態を確認できませんでした（再確認）'}],staleReasons:[]};
    }
    // readiness-failed は変換PDFの置き換え中やファイルロックでも一時的に起きる。1回だけ取り直し、
    // その間は確認中として描く。取り直しても失敗したときだけ、届いたとおり出力できない状態として描く。
    const failedVolumes=Object.keys(volumes).filter(volume=>volumes[volume]?.readinessError);
    if(failedVolumes.length&&!options.readinessRetried){
      for(const volume of failedVolumes)volumes[volume]=Object.assign({},volumes[volume],{loaded:false,readinessRetrying:true});
      state.finalReadiness[requestKey]={volumes,receivedAt:Date.now(),epoch:requestEpoch};
      if(options.render!==false&&activeView==='final'){renderGlobalHeader();renderNavBadges();renderStepBar();renderFinalOverview();renderVolumeLinks();}
      // 一時的な失敗が解けるのを少し待ってから取り直す。待つ間はこの要求を進行中に残し、
      // 同じ世代の呼び出しには取り直しまで含めたこの要求を返す。
      return new Promise(resolve=>setTimeout(resolve,finalReadinessRetryDelayMs)).then(()=>{
        // この要求を進行中から外してから取り直す（同じ世代の要求として使い回されないように）。
        if(finalReadinessInFlight.get(requestKey)?.promise===promise)finalReadinessInFlight.delete(requestKey);
        // 待つ間に一式の切り替え・区切り番号の更新があれば、取り直しは新しい読込に任せる
        // （取り直し待ちの間は finalReadinessLoaded が false なので、次の描画でも読み直す）。
        if(finalReadinessKey()!==requestKey||requestEpoch!==finalReadinessEpoch)return;
        return loadFinalReadiness({render:options.render,readinessRetried:true});
      });
    }
    state.finalReadiness[requestKey]={volumes,receivedAt:Date.now(),epoch:requestEpoch};
    finalPreflightCheckedAt=new Date().toLocaleString('sv-SE',{timeZone:'Asia/Tokyo'});
    if(options.render!==false&&activeView==='final'&&String(activePackId)===String(pack?.packId||activePackId)){renderGlobalHeader();renderNavBadges();renderStepBar();renderFinalOverview();renderVolumeLinks();}
    // 見開きの頁・左右は readiness の physicalPages から描く。読み直しが届いたら「更新中」を外す。
    renderSpreadBoardIfVisible();
  }).catch(e=>{
    log('提出用PDF状態の確認でエラー',e.detail||e.message);
    // 取り直し自体が失敗したら、確認中のまま隠さず「確認できなかった」を出す。
    const volumes=options.readinessRetried?state.finalReadiness?.[requestKey]?.volumes:null;
    for(const [volume,ready] of Object.entries(volumes||{})){
      if(ready?.readinessRetrying){const failed=Object.assign({},ready);delete failed.loaded;delete failed.readinessRetrying;volumes[volume]=failed;}
    }
  }).finally(()=>{
    const current=finalReadinessInFlight.get(requestKey);
    if(current?.promise===promise)finalReadinessInFlight.delete(requestKey);
  });
  finalReadinessInFlight.set(requestKey,{epoch:requestEpoch,promise});
  return promise;
}

function advanceFinalReadinessEpoch(){
  finalReadinessEpoch+=1;
  return finalReadinessEpoch;
}

// state をまるごと差し替える。/api/state の finalReadiness は ecm/bod/dmm だけなので、
// カスタム一式の readiness が消えたまま描くと出力前チェックが一瞬「確認が必要」になっていた。
// 古い「最新」は引き継がず、区切り番号を進めてから取り直し、届いてから呼び出し元が描く。
async function replaceStatePayload(payload){
  advanceFinalReadinessEpoch();
  state=normalizeStatePayload(payload);
  if(!finalReadinessLoaded())await loadFinalReadiness({render:false});
  return state;
}

function markFinalReadinessStaleForPageMutation(affectedVolumes=[]){
  const key=finalReadinessKey();
  if(!key||!state)return;
  state.finalReadiness=state.finalReadiness||{};
  const cached=state.finalReadiness[key];
  const affected=new Set(asArray(affectedVolumes).map(volume=>String(volume||'')).filter(Boolean));
  if(cached?.volumes&&typeof cached.volumes==='object'){
    // Preserve page counts and the previous output path while the authoritative
    // server fingerprint is fetched.  Showing the fallback "0ページ / 未出力"
    // would be a misleading intermediate state on the final screen.
    for(const [volume,ready] of Object.entries(cached.volumes)){
      if(affected.size>0&&!affected.has(String(volume)))continue;
      if(!ready||typeof ready!=='object')continue;
      // 見開きは、読み直しが届くまで古い physicalPages の頁・左右を確定値として見せない。
      ready.physicalPagesPending=true;
      if(Number(ready.pageCount||0)<=0&&!ready.builtFingerprint&&!ready.outputPdf)continue;
      ready.status='needs-rebuild';
      ready.displayState='needs-rebuild';
      const reasons=asArray(ready.staleReasons);
      if(!reasons.some(reason=>String(reason?.type||'')==='fingerprint')){
        ready.staleReasons=[{type:'fingerprint',detail:'ページの並びが変更されました'}].concat(reasons).slice(0,10);
      }
    }
  }
}

function stampFinalReadinessReceived(key=finalReadinessKey()){
  const entry=key?state?.finalReadiness?.[key]:null;
  if(entry&&typeof entry==='object')entry.receivedAt=Date.now();
}
// サムネイルも「全N枚」を readiness から出すので描き直す。枚数が変わらなければ
// renderPages のシグネチャで止まる。ドラッグ中は盤面を作り直さない（保存後に描き直る）。
function renderSpreadBoardIfVisible(){
  if(activeView!=='pages')return;
  // 詳細表示も、使うページの範囲の間違いを行に出すために描き直す（入力中の値は残る）。
  if(isReadOnlyBoardView()||(pageBoardView==='thumbnail'&&!draggingRow)||(pageBoardView==='detail'&&!draggingRow))renderPages();
  // 横パネルは頁数表（readiness の physicalPages）が変わると枚数が変わる。詳細表示でも追従する。
  schedulePdfImagePaneRefresh();
}

function reloadFinalReadinessAfterPageMutation(){
  const packIdAtMutation=String(activePackId||'');
  const epoch=finalReadinessEpoch;
  const readinessKey=finalReadinessKey();
  const priorEntry=readinessKey?finalReadinessInFlight.get(readinessKey):null;
  const prior=priorEntry?.promise;
  const waitForPrior=prior?prior.then(()=>{
    // Keep the queued post-mutation read from accidentally reusing the old
    // promise if its finally-handler has not run yet in this microtask turn.
    const current=finalReadinessInFlight.get(readinessKey);
    if(current?.promise===prior)finalReadinessInFlight.delete(readinessKey);
  }):Promise.resolve();
  return waitForPrior.then(()=>{
    if(epoch!==finalReadinessEpoch||String(activePackId||'')!==packIdAtMutation)return;
    return loadFinalReadiness({render:false});
  }).then(()=>{
    if(epoch!==finalReadinessEpoch||String(activePackId||'')!==packIdAtMutation)return;
    renderGlobalHeader();renderNavBadges();renderStepBar();renderDashboardOverview();renderFinalOverview();renderVolumeLinks();
  }).catch(error=>log('ページの並び後の提出用PDF状態の確認でエラー',error?.detail||error?.message||error));
}

async function refresh(options) {
  options=options||{};
  try {
    // finalReadiness is filled in by loadFinalReadiness(), not by /api/state.
    // Replacing state wholesale dropped it, so the final screen painted
    // "0ページ / 出力できません" and corrected itself once the refetch landed -
    // a guaranteed wrong-then-right flash on every refresh.
    const carriedReadiness = state?.finalReadiness;
    const carriedKey=finalReadinessKey();
    const authoritativeReadiness=options.authoritativeReadiness===true;
    // Only conflict/restore/settings callers request an authoritative
    // readiness boundary.  Ordinary refresh keeps the previous card during
    // the state GET to avoid reintroducing a 0-page flash.
    // 引き継いだ readiness は表示のつなぎで、読み直さないと古いまま残る。PDF作成・登録・解除のあとも
    // 作成前の blocker（stale-content など）が残り、提出用PDFを開いた最初の描画だけ「出力先」が danger になっていた。
    // 描く呼び出しでは、区切り番号を進めて取り直し、届いてから描く（render:false の呼び出し元は自分で取り直す）。
    const revalidateReadiness=authoritativeReadiness||options.render!==false;
    if(revalidateReadiness)advanceFinalReadinessEpoch();
    state = normalizeStatePayload(await api('/api/state'));
    const serverReadinessKeys=Object.keys(state?.finalReadiness||{});
    if (carriedReadiness) {
      const retained=Object.assign({},carriedReadiness);
      // The active pack is the one whose page/fingerprint inputs just changed;
      // carrying its old custom key through refresh kept a stale "latest" card
      // alive and made a later load look optional.  Preserve other pack keys,
      // while letting a server-provided active key win below.
      if(authoritativeReadiness&&carriedKey)delete retained[carriedKey];
      state.finalReadiness = Object.assign({}, retained, state.finalReadiness || {});
    }
    serverReadinessKeys.forEach(key=>stampFinalReadinessReceived(key));
    if(revalidateReadiness) await loadFinalReadiness({render:false});
    const reloadHistory = activeView === 'history' && historyPanelsInitialized;
    snapshotHistoryResponseCache.clear();
    diffDetailResponseCache.clear();
    // render:false lets a caller fold several sequential loads into one paint.
    if (options.render !== false) renderAll();
    if (reloadHistory) void loadHistoryPanels({force:true});
    return state;
  } catch (e) {
    showMessage('danger', '状態を読み込めません', userFriendlyError(e.message), e.detail || e.stack || e.message);
    throw e;
  }
}
async function refreshAndLoad(btn) {
  await runBusy(btn, async () => {
    // 更新検知の失敗を握りつぶして「更新しました」と言うと、実際には古い判定のままなのに
    // 利用者は確認済みだと誤解する。読み込み自体は続けたうえで、確認できなかったことを伝える。
    let scanError = null;
    if (configured()) {
      try { await api('/api/scan-updates', {method:'POST', body:{force:false}}); }
      catch (e) { scanError = e; }
    }
    await refresh();
    if (configured()) await loadFiles(null);
    if (scanError) {
      showMessage('warn', '元原稿の更新を確認できませんでした',
        `${userFriendlyError(scanError.message)}\n登録状態は読み込み直しました。少し待ってからもう一度「フォルダー内を再確認」を押してください。`,
        scanError.detail || scanError.stack || scanError.message);
      return;
    }
    showMessage('ok', '画面を更新しました', '資料フォルダーと原稿の状態を読み込み直しました。');
  }, false);
}

async function refreshAll(btn=null) {
  await runBusy(btn, async () => {
    await refresh();
    if (configured()) await loadFiles(null);
    showMessage('ok', '更新しました', '最新の状態を読み込みました。');
  }, false);
}

async function scanAndRefresh(btn) {
  await runBusy(btn, async () => {
    if (!configured()) { await refresh(); return; }
    showMessage('', '原稿の更新を確認しています', '取り込んだ原稿の保存日時・サイズ・内容を確認します。数十秒かかることがあります。', null, [], 0);
    const r = await api('/api/scan-updates', {method:'POST', body:{force:true}});
    await replaceStatePayload(await api('/api/state'));
    if (configured()) await loadFiles(null);
    selectedWorkbooks.clear();
    lastWorkbookRangeAnchor = '';
    renderAll();
    // 確認は資料フォルダー全体で行うが、伝える件数はいま開いている一式の原稿だけにする。
    const own = workbooksForActivePreset(), ownIds = new Set(own.map(w => String(w?.workbookId || '')));
    const n = asArray(r.result?.changedWorkbookIds).filter(id => ownIds.has(String(id))).length;
    const scanned = Number(r.result?.scanned || 0) ? own.length : 0;
    const detail = n
      ? `${n}件の原稿が新しくなっています。「最新の内容でPDFを更新」を押してください。`
      : (scanned ? `${scanned}件を確認しました。` : 'フォルダーの中を確認しました。');
    showMessage(n ? 'warn' : 'ok', n ? '原稿に更新があります' : '更新はありません', detail, r.result || null);
  }, false);
}

function renderAll(options={}) {
  const preserve = !!options.preserveEditors && shouldPreserveEditorDom();
  const appTitle = $('app-title');
  if (appTitle) appTitle.textContent = 'ReportBinder';
  setActiveView(activeView, {noScroll:true});
  updatePresetTabs();
  renderPackRequiredState();
  renderPathInputs();
  renderGlobalHeader();
  renderStepBar();
  renderNavBadges();
  renderDashboardOverview();
  renderFolderOverview();
  renderPageOverview();
  renderFinalOverview();
  renderAutoStatus();
  renderVolumeLinks();
  updateBulkSelectionLabel();
  if (!preserve) {
    renderFileList(availableFiles);
    renderWorkbooks();
    renderPages();
    // renderPages rebuilds the lane DOM; refresh the numeric/manual badge
    // after that rebuild so a prior DOM order cannot leak into the new state.
    renderPageOverview();
  }
  if (state.structureLoadError) {
    showMessage('danger', '保存された作業内容を読み込めません', userFriendlyError(state.structureLoadError), state.structureLoadError);
    return;
  }
  // PDFにできなかった原稿は、その原稿の行だけに理由と直し方を出す。ここは通信断など全体のエラー専用。
  hideErrorPanel();
}

function renderPathInputs() {
  const submission = $('submissionDir'); if (submission && document.activeElement !== submission) submission.value = state?.paths?.submissionDir || '';
  const sourceFolder = $('source-folder-path'); if (sourceFolder) { sourceFolder.textContent=state?.paths?.submissionDir||'—';sourceFolder.title=state?.paths?.submissionDir||''; }
  const scan=$('scan-btn');if(scan)scan.disabled=!configured();
  // 取り込んだ原稿が無いうちは、作り直す対象が無いのでボタンごと出さない。
  $('render-all-btn')?.classList.toggle('hidden',!workbooksForActivePreset().some(w=>String(w?.lastRenderedAt||'').trim()));
  const data = $('dataDir'); if (data) data.textContent = state?.paths?.dataDir || '—';
  const output = $('outputDir'); if (output) output.textContent = state?.paths?.outputDir || '—';
}


function renderGlobalHeader() {
  const agg = aggregateFinalState();
  const el = $('global-final-status');
  const hasPack=!!activePackRecord();
  document.body.classList.toggle('has-active-pack',hasPack);
  document.body.classList.toggle('is-configured',configured());
  $('source-first-run')?.classList.toggle('hidden',configured());
  renderWelcomePacks();
  if (!el) return;
  // 残っている作業は「次にやること」で伝える。ここは全部できているときだけ出す。
  el.classList.toggle('hidden',!hasPack||!finalIsComplete());
  if(!hasPack){el.innerHTML='';el.removeAttribute('aria-label');return;}
  const unresolved=unresolvedPageCount();
  const statusText=unresolved?`出力先が決まっていないページ ${unresolved}`:agg.text;
  el.className = 'global-status';
  if (agg.state === 'blocked') el.classList.add('danger');
  else if (unresolved || ['needs-rebuild','output-missing'].includes(agg.state)) el.classList.add('attention');
  const dot = unresolved || ['blocked','needs-rebuild','output-missing'].includes(agg.state) ? '<span class="status-dot"></span>' : '';
  // Unassigned pages are a step-2 problem, so point the shortcut at step 2
  // instead of sending people to the final screen to be bounced back.
  const label = unresolved ? '順番とページ' : '提出用PDF';
  el.dataset.viewShortcut = unresolved ? 'pages' : 'final';
  el.innerHTML = `${dot}<span class="global-status-label">${label}</span>${escapeHtml(statusText.replace(/^提出用PDF(?:は|の)?/,'').trim())}`;
  el.setAttribute('aria-label',statusText.startsWith(label)?statusText:`${label} ${statusText}`);
}
// 前に作った一式が残っていれば、最初の画面から直接開けるようにする。
function renderWelcomePacks(){
  const box=$('welcome-packs');if(!box)return;
  const packs=configured()?[]:asArray(state?.packs).filter(pack=>pack?.packId&&pack.workflowAvailable&&!pack.archived).slice(0,5);
  box.classList.toggle('hidden',!packs.length);
  if(!setHtmlIfChanged(box,packs.length?`<h3>前に作った一式</h3>${packs.map(pack=>`<button class="pack-progress-row" type="button" data-welcome-pack="${escapeAttr(pack.packId)}"><span class="pack-progress-main"><strong>${escapeHtml(pack.displayName||pack.packId)}</strong></span>${iconUse('i-chevron-right')}</button>`).join('')}`:''))return;
  box.querySelectorAll('[data-welcome-pack]').forEach(button=>button.addEventListener('click',()=>applyPresetSelection(String(button.dataset.welcomePack||''))));
}
const PACK_FREE_VIEWS=['dashboard','excel'];
function renderPackRequiredState(){
  const hasPack=!!activePackRecord();
  document.querySelectorAll('[data-view-nav]').forEach(button=>{
    const view=String(button.dataset.viewNav||'');
    if(!VIEW_NAMES[view])return;
    const locked=!PACK_FREE_VIEWS.includes(view)&&!hasPack;
    // Left focusable on purpose: a real `disabled` button drops out of the tab
    // order and swallows its own title, so keyboard users saw a dimmed item
    // with no way to learn why it was unavailable.
    button.disabled=false;
    button.classList.toggle('nav-locked',locked);
    button.setAttribute('aria-disabled',String(locked));
    // 鍵の条件は「一式が無い」だけなのに、文言は常に原稿フォルダーの設定から要求していた。
    // フォルダーを選び終えた直後の人には、済ませた手順をもう一度やれと読める。
    button.title=locked?(configured()?'先に原稿を取り込んでください':'先に資料フォルダーを選んでください'):'';
  });
  if(!hasPack&&!PACK_FREE_VIEWS.includes(activeView))setActiveView('excel',{noScroll:true});
}
function explainPackRequired(){
  setActiveView('excel');
  // 案内も次の一手も、まだ済んでいない手順だけを指す。
  if(configured())showMessage('warn','先に原稿を取り込んでください','資料を取り込んでPDFにすると、次の手順に進めます。');
  else showMessage('warn','先に資料フォルダーを選んでください','まとめたい資料が入ったフォルダーを選ぶと、次の手順に進めます。',null,
    [{label:'資料フォルダーを選ぶ',primary:true,handler:()=>chooseSubmissionFolder($('welcome-start-btn'))}],0);
}
function setStepState(id, kind) {
  const el=$(id); if(!el) return;
  setClassIfChanged(el,`step-state ${kind || ''}`);
  // 色だけに頼らず、形（チェック・三角）で済み／残りを示す。
  setHtmlIfChanged(el, kind === 'complete' ? `${iconUse('i-check')}<span class="sr-only">できています</span>` : (kind === 'attention' ? `${iconUse('i-alert')}<span class="sr-only">作業が残っています</span>` : ''));
  el.hidden = !kind;
}
function stepSummaries() {
  const workbooks=workbooksForActivePreset(),needs=workbooks.filter(w=>!isLatestPdfWorkbook(w)).length;
  const assigned=pagesForActivePreset().filter(p=>!isUnassignedPage(p)).length;
  const waitingFiles=configured()?visibleUnregisteredFiles(availableFiles).length:0;
  const items=activeReadinessItems(),blocked=items.some(item=>asArray(item.ready.blockers).length>0),agg=aggregateFinalState();
  // 件数とページ数だけを静かに添える。残りの作業は横の件数が伝える。
  const excel=!configured()?'':workbooks.length?`${workbooks.length}件`:waitingFiles?`未取り込み ${waitingFiles}件`:'';
  const pages=assigned?`${assigned}ページ`:'';
  const final=!assigned||!items.length||blocked?'':finalIsComplete()?'作成済み':agg.state==='needs-rebuild'?'作り直しが必要':'';
  return {excel,pages,final};
}
function renderStepBar() {
  const workbooks=workbooksForActivePreset(); const pages=pagesForActivePreset();
  const needs=workbooks.filter(w=>!isLatestPdfWorkbook(w)).length;
  const summaries=stepSummaries();
  setTextIfChanged($('step-excel-summary'),summaries.excel);setTextIfChanged($('step-pages-summary'),summaries.pages);setTextIfChanged($('step-final-summary'),summaries.final);
  // 原稿0件は「まだ始めていない」だけで問題ではない。初回起動で注意の印を出すと壊れたように見える。
  setStepState('step-excel-state', configured()&&workbooks.length?(needs===0?'complete':'attention'):'');
  setStepState('step-pages-state', unresolvedPageCount()?'attention':(pages.some(p=>!isUnassignedPage(p))?'complete':''));
  // activeReadinessItems() counts targets that HAVE pages, not problems, so this
  // used to show "!" next to "出力準備が整っています". Warn only on real blockers.
  const finalBlockers=activeReadinessItems().flatMap(item=>asArray(item.ready.blockers)).length;
  setStepState('step-final-state', finalIsComplete()?'complete':(finalBlockers?'attention':''));
  document.querySelectorAll('[data-progress-view]').forEach(btn=>{
    const view=btn.dataset.progressView; btn.classList.toggle('current',view===activeView);
    if(view===activeView)btn.setAttribute('aria-current','step');else btn.removeAttribute('aria-current');
  });
  // ページ番号は readiness から逆引きするので、readiness・並びの更新と同じ場所で書き直す。
  refreshPageNumberBadges();
}
function renderNavBadges() {
  const needs=workbooksForActivePreset().filter(w=>!isLatestPdfWorkbook(w)).length;
  const unresolved=unresolvedPageCount();
  const excel=$('nav-excel-count'); if(excel){setTextIfChanged(excel,`未変換 ${needs}件`);excel.classList.toggle('hidden',needs===0);}
  const pages=$('nav-pages-count'); if(pages){setTextIfChanged(pages,`未振り分け ${unresolved}ページ`);pages.classList.toggle('hidden',unresolved===0);}
}

function renderDashboardOverview() {
  const workbooks=workbooksForActivePreset(); const pages=pagesForActivePreset();
  const needsPdf=workbooks.filter(w=>!isLatestPdfWorkbook(w)).length;
  const readiness=activeReadinessItems();
  const blockers=readiness.flatMap(x=>asArray(x.ready.blockers));
  const unassigned=unresolvedPageCount(); const agg=aggregateFinalState();
  const onboarding=$('dashboard-onboarding');if(onboarding)onboarding.classList.toggle('hidden',configured()&&!!activePackRecord()&&workbooks.length>0);
  const hasPack=!!activePackRecord();
  $('dashboard-pack-progress')?.classList.toggle('hidden',!hasPack);
  // 「次にやること」は、作業が残っているときだけ出す。
  $('dashboard-next')?.classList.toggle('hidden',hasPack&&workbooks.length>0&&finalIsComplete()&&!needsPdf&&!blockers.length&&!unassigned);
  const title=$('dashboard-next-title'), caption=$('dashboard-next-caption'), action=$('dashboard-action-btn');
  if(title&&caption&&action){
    const set=(heading,text,label,kind)=>{title.textContent=heading;caption.textContent=text;caption.hidden=!text;action.textContent=label;action.dataset.dashboardAction=kind;};
    if(!configured())set('まとめたい資料が入ったフォルダーを選びます','元の資料は書き換えません。','資料フォルダーを選んで始める','folder');
    else if(!hasPack||workbooks.length===0)set('まとめる資料を取り込みます',hasPack?`「${presetLabel()}」に入れる資料を選んで、PDFにします。`:'フォルダーの中の資料を選んで、PDFにします。','1. 原稿をそろえる へ','excel');
    else if(needsPdf>0)set(`${needsPdf}件の原稿がまだPDFになっていません`,'','1. 原稿をそろえる へ','excel');
    else if(blockers.length>0)set('提出用PDFをまだ作成できません',blockers[0]?.message||'原稿の状態を確認してください。','原因と直し方を見る','final');
    else if(unassigned>0)set(`出力先が決まっていないページが ${unassigned}ページあります`,'','2. 順番とページを整える へ','pages');
    else if(agg.state==='not-built')set('提出用PDFを作成できます','','3. 提出用PDFをつくる へ','final');
    else if(['needs-rebuild','output-missing'].includes(agg.state))set(agg.state==='output-missing'?'前に作った提出用PDFが見つかりません':'提出用PDFの作り直しが必要です',agg.state==='output-missing'?'移動または削除されています。もう一度作成してください。':'作成したあとに、原稿かページの順番が変わっています。','3. 提出用PDFをつくる へ','final');
    else set('提出用PDFはできあがっています','原稿もページの順番も、作成したときのままです。','完成したPDFを確かめる','final');
  }
  renderPackProgressDashboard();
}

function renderPackProgressDashboard(){
  const progress=state?.packProgress||{},summary=$('pack-progress-summary'),box=$('pack-progress-list'),toggle=$('pack-progress-attention-only');if(!box)return;if(toggle)toggle.checked=packProgressAttentionOnly;
  // 見出しの件数・「作業が残っているものだけ」・行の状態札は、必ず同じ判定から出す。別々に数えると「✓ 完了」の行の上に「完了 0件」と出る。
  // 開いている一式は手元の状態で補う: 外すと決めたページだけが残っていれば「振り分けが必要」と言わず、作ったPDFが無い・変わっているなら「完了」と言わない。
  const settle=pack=>{
    if(String(pack.packId||'')!==String(activePackId||''))return pack;
    if(String(pack.state)==='unassigned'&&!undecidedPages().length)return {...pack,state:finalIsComplete()?'complete':'needs-output',nextAction:'final',unassignedPageCount:0};
    if(String(pack.state)==='complete'&&['output-missing','needs-rebuild'].includes(aggregateFinalState().state))return {...pack,state:'needs-output',nextAction:'final'};
    return pack;
  };
  const packs=asArray(progress.packs).map(settle),completeCount=packs.filter(pack=>String(pack.state)==='complete').length;
  if(summary)summary.textContent=packs.length?[`全${packs.length}件`,...[['作業が残っている一式',packs.length-completeCount],['未提出の必須原稿',progress.missingRequiredCount],['期限を過ぎた原稿',progress.overdueRequiredCount],['期限が7日以内の原稿',progress.dueSoonRequiredCount]].filter(([,count])=>Number(count||0)>0).map(([label,count])=>`${label} ${Number(count)}件`)].join('・'):'';
  const priority={'overdue-source':0,blocked:1,'missing-source':2,'needs-render':3,unassigned:4,'needs-output':5,'review-stale':6,'review-changes':7,'review-draft':8,'in-review':9,'no-pages':10,'not-started':11,complete:12};let rows=packs;if(packProgressAttentionOnly)rows=rows.filter(pack=>String(pack.state)!=='complete');rows=[...rows].sort((a,b)=>(priority[String(a.state)]??13)-(priority[String(b.state)]??13)||String(a.displayName||'').localeCompare(String(b.displayName||''),'ja'));
  // 札は対処が必要なときだけ付ける。完了と未着手は一行の中身で分かる。
  const stateInfo=value=>({complete:null,'not-started':null,'overdue-source':['期限超過','danger'],'missing-source':['原稿が未提出','danger'],'needs-render':['未変換','attention'],unassigned:['未振り分け','attention'],blocked:['出力できません','danger'],'no-pages':['ページなし','attention'],'needs-output':['出力が必要','attention'],'review-stale':['確認が必要','attention'],'review-changes':['確認が必要','attention'],'review-draft':['確認が必要','attention'],'in-review':['確認が必要','attention']}[String(value)]);
  if(!rows.length){box.innerHTML=packProgressAttentionOnly?'<div class="empty-state">作業が残っている一式はありません。</div>':'<div class="empty-state">まだ一式がありません。</div>';return;}
  box.innerHTML=rows.map(pack=>{
    const exception=stateInfo(pack.state),state=String(pack.state||''),required=Number(pack.requiredSourceCount||0),missing=Math.max(0,required-Number(pack.submittedRequiredSourceCount||0)),overdue=Number(pack.overdueRequiredSourceCount||0),nearestDue=String(pack.nearestRequiredDueDate||''),sources=Number(pack.sourceCount||0),action=String(pack.nextAction||'excel');
    const composition=asArray(pack.targets).filter(target=>Number(target.pageCount||0)>0).map(target=>`${target.displayName||target.targetId} ${Number(target.pageCount)}ページ`).join('・')||(sources?`原稿 ${sources}件`:'原稿はまだありません');
    const line=state==='overdue-source'?`必須の原稿 ${overdue}件が期限を過ぎています`:state==='missing-source'?`必須の原稿があと ${missing}件${nearestDue?`（期限 ${formatDateOnly(nearestDue)}）`:''}`:state==='needs-render'?'変換PDFの更新が必要':state==='unassigned'?`${Number(pack.unassignedPageCount||0)}ページの出力先が未定`:composition;
    const current=String(pack.packId||'')===String(activePackId);
    return `<button class="pack-progress-row" type="button" data-pack-progress-open="${escapeAttr(pack.packId||'')}" data-pack-progress-action="${escapeAttr(action)}"><span class="pack-progress-main"><strong>${escapeHtml(pack.displayName||pack.packId||'一式')}</strong><span>${escapeHtml(line)}${current?'・現在の一式':''}</span></span>${exception?badge(...exception):''}${iconUse('i-chevron-right')}</button>`;
  }).join('');
  box.querySelectorAll('[data-pack-progress-open]').forEach(button=>button.addEventListener('click',async()=>{await applyPresetSelection(String(button.dataset.packProgressOpen||''));setActiveView(String(button.dataset.packProgressAction||'excel'));}));
}


function renderFolderOverview() {
  const count=$('folder-file-count'); if(count) count.textContent=`${availableFiles.length || state?.summary?.totalWorkbooks || 0}件`;
  const scan=$('folder-scan-time'); if(scan) scan.textContent=formatDateTime(state?.structure?.updatedAt||'');
  const result=$('folder-scan-result'); if(result){const errors=Number(state?.summary?.renderErrors||0);result.className=`badge ${errors?'danger':'neutral'}`;result.textContent=errors?'作成エラーあり':(configured()?'正常':'未設定');}
  renderDiagnosticsResult();
}

function formatCapacity(bytes){const value=Number(bytes);if(bytes===null||bytes===undefined||bytes===''||!Number.isFinite(value)||value<0)return'確認できません';if(value>=1024**3)return`${(value/1024**3).toFixed(value<10*1024**3?1:0)} GB`;return`${Math.round(value/1024**2)} MB`;}
function renderDiagnosticsResult(){
  const box=$('diagnostics-result');if(!box)return;if(!diagnosticsResult){box.innerHTML='';return;}
  const d=diagnosticsResult,office=d.office||{},runtime=d.runtime||{},storage=d.storage||{};
  const statusLabel=value=>({ready:'利用可能',limited:'一部利用可能',blocked:'修復が必要','not-installed':'未導入',unsupported:'非対応版',unavailable:'起動不可'})[String(value||'')]||'判定できません';
  const statusClass=value=>String(value)==='ready'?'neutral':String(value)==='blocked'?'danger':'attention';
  const appRow=app=>{const item=app||{},detail=item.available?`Version ${item.version||'16'}${item.build?` / Build ${item.build}`:''}`:(item.userAction||'利用できません。');return`<div class="diagnostic-row"><div><strong>${escapeHtml(item.displayName||'Office')}</strong><span>${escapeHtml(detail)}</span></div>${badge(statusLabel(item.status),statusClass(item.status))}</div>`;};
  // PDFの機能は、直し方が違う2つに分けて出す。読み取りと表示はWindowsの描画機能と画面表示用ファイル、分割と結合は同梱のPython。
  const winPdf=runtime.winPdf||{},python=runtime.python||{},pdfEngine=runtime.pdfEngine||{};
  const viewReady=!!(winPdf.ready&&runtime.pdfjs?.ready),pythonReady=!!python.ready;
  const withReason=(text,reason)=>{const cause=String(reason||'').replace(/\s+/g,' ').trim();return cause?`${text} 原因: ${cause.length>160?`${cause.slice(0,160)}…`:cause}`:text;};
  const pythonVersion=String(python.version||'').replace(/^Python\s*/i,'').trim();
  const viewDetail=viewReady?'Windows標準のPDF機能':winPdf.ready?'画面表示用のファイルが不足しています。':withReason('WindowsのPDF機能を使えません。',winPdf.error||pdfEngine.error);
  const pythonDetail=pythonReady?`同梱のPython${pythonVersion?` ${pythonVersion}`:''}`:withReason('同梱のPythonを使えません。',python.error||pdfEngine.error);
  const pdfRow=(name,ready,detail)=>`<div class="diagnostic-row"><div><strong>${name}</strong><span>${escapeHtml(detail)}</span></div>${badge(ready?'利用可能':'修復が必要',ready?'neutral':'danger')}</div>`;
  let html=`<div class="diagnostics-summary"><div><strong>${escapeHtml(statusLabel(d.status))}</strong><p>${escapeHtml(d.summary||'')}</p></div>${badge(statusLabel(d.status),statusClass(d.status))}</div><div class="diagnostic-list">${appRow(office.excel)}${appRow(office.word)}${appRow(office.powerPoint)}${pdfRow('PDFの読み取りと表示',viewReady,viewDetail)}${pdfRow('PDFの分割と結合',pythonReady,pythonDetail)}<div class="diagnostic-row"><div><strong>このPCの空き容量</strong><span>${storage.configured?`管理データの保存先 ${formatCapacity(storage.dataFreeBytes)} / 出力先 ${formatCapacity(storage.outputFreeBytes)}`:'フォルダー選択後に確認'}</span></div>${badge(storage.configured?'確認済み':'未設定',storage.configured?'neutral':'attention')}</div></div>`;
  const advice=d.advice&&d.advice.steps?d.advice:null;
  const adviceSteps=advice?advice.steps.map(step=>String(step||'')).filter(step=>step.trim()):[];
  const canOpenTools=!!(advice&&String(advice.kind)==='install-online'&&String(advice.toolsDir||'').trim()&&advice.hasToolsDir!==false);
  if(advice&&(String(advice.title||'').trim()||adviceSteps.length)){
    html+=`<div class="diagnostics-advice">${String(advice.title||'').trim()?`<strong>${escapeHtml(String(advice.title))}</strong>`:''}${adviceSteps.length?`<ul>${adviceSteps.map(step=>`<li>${escapeHtml(step)}</li>`).join('')}</ul>`:''}${canOpenTools?`<div class="disclosure-actions diagnostics-advice-open"><p>インストール用ファイルのあるフォルダーを開けます。</p><button class="btn secondary compact" type="button" data-diagnostics-open-tools>フォルダーを開く</button></div>`:''}</div>`;
  }
  html+=`<p class="caption diagnostics-time">診断日時 ${escapeHtml(formatDateTime(d.capturedAt))}</p>`;
  box.innerHTML=html;
  box.querySelector('[data-diagnostics-open-tools]')?.addEventListener('click',event=>runBusy(event.currentTarget,async()=>{try{await api('/api/diagnostics/open-tools',{method:'POST',body:{}});}catch(error){showMessage('danger','フォルダーを開けませんでした',userFriendlyError(error.message),error.detail||error.message);}}));
}

async function runSystemDiagnostics(btn){
  // 結果は「1. 原稿をそろえる」の折りたたみの中に出る。別の画面や閉じたままで押しても読めるようにする。
  if(activeView!=='excel')setActiveView('excel');
  document.querySelector('.source-diagnostics')?.setAttribute('open','');
  $('diagnostics-result')?.scrollIntoView({block:'nearest'});
  await runBusy(btn,async()=>{try{const response=await api('/api/diagnostics/run',{method:'POST',body:{}});diagnosticsResult=response.diagnostics||null;renderDiagnosticsResult();const limited=String(diagnosticsResult?.status||'')!=='ready';showMessage(limited?'warn':'ok',limited?'一部の機能に対応が必要です':'動作環境を確認しました',diagnosticsResult?.summary||'',limited?[diagnosticsResult?.office?.excel?.userAction,diagnosticsResult?.office?.word?.userAction,diagnosticsResult?.office?.powerPoint?.userAction].filter(Boolean):null);}catch(error){showMessage('danger','動作環境を診断できません',userFriendlyError(error.message),error.detail||error.stack||error.message);}});
}



function renderPageOverview(options={}) {
  const counts=pageCountsByVolume(); const strip=$('page-summary-strip');
  const summaryItems=[['未振り分け',counts.none,'attention'],...activeTargetDefinitions().map(target=>[`${target.displayName||target.targetId} PDF`,counts.volumes[targetVolume(target.targetId)]||0,''])];
  if(strip)strip.innerHTML=summaryItems.map(([label,n,cls])=>`<div class="page-summary-item ${cls&&n?'attention':''}"><div class="summary-label">${escapeHtml(label)}</div><div><span class="summary-value">${n}</span> ページ</div></div>`).join('');
  const manual=!numericSheetSequenceIsDefault(undefined,options.volumes||null); const label=$('sort-state-label'); if(label){label.textContent=manual?'手動順':'半角数字順';label.classList.toggle('manual',manual);}
  const sortButton=$('sort-by-sheet-btn'); if(sortButton){sortButton.disabled=pageMutationBusy||!manual;sortButton.setAttribute('aria-disabled',String(sortButton.disabled));sortButton.title=manual?'各レーンの半角数字シートを並べ直します':'すでに半角数字順です';}
  // Step 1 hands off to step 2 with a primary button; step 2 had no equivalent
  // and left people wondering whether the sorting work was finished.
  const assigned=pagesForActivePreset().some(p=>!isUnassignedPage(p));
  $('pages-next-action')?.classList.toggle('hidden',!assigned);
  // 出力先が決まっていないページがあるうちは、それを決めるボタンを主役にする。
  const next=$('pages-next-final');if(next)setClassIfChanged(next,`btn large ${unresolvedPageCount()?'secondary':'primary'}`);
  renderPagesRescue();
  updateBulkSelectionLabel();
}
// 出力先が決まっていないページだけを、先頭の出力先へまとめて入れる案内。意図して外したページは
// 件数だけを別に伝え、まとめて入れる対象にしない。
function renderPagesRescue(){
  const box=$('pages-rescue');if(!box)return;
  const undecided=undecidedPages(),excluded=excludedPages(),first=activeTargetDefinitions()[0];
  const names=[...new Set(undecided.map(page=>workbookDisplayName(getWorkbook(page.workbookId))).filter(Boolean))];
  const nameText=names.slice(0,3).join('、')+(names.length>3?`、ほか${names.length-3}件`:'');
  const target=String(first?.displayName||first?.targetId||'');
  const rescue=undecided.length&&first?`<div class="pages-rescue-main"><div><strong>まだ出力先が決まっていないページが ${undecided.length} ページあります</strong><span>${escapeHtml(nameText)}</span></div><button class="btn primary" type="button" data-assign-unassigned>${undecided.length}ページを＜${escapeHtml(target)}＞に追加する</button></div>`:'';
  const excludedNote=excluded.length?`<p class="pages-excluded-note">出力から除外中（${excluded.length}ページ）：提出用PDFには入りません。戻すときは「未振り分け」で選んで移動します。</p>`:'';
  box.classList.toggle('hidden',!rescue&&!excludedNote);
  box.classList.toggle('note-only',!rescue);
  if(setHtmlIfChanged(box,rescue+excludedNote))box.querySelector('[data-assign-unassigned]')?.addEventListener('click',event=>assignUndecidedPages(event.currentTarget));
}
function isUnknownApiRoute(error){return Number(error?.status||0)===404&&/unknown api route|not found/i.test(String(error?.message||''));}
async function assignUndecidedPages(btn){
  const ids=pagesInSourceOrder(undecidedPages()).map(resolvedPageId),first=activeTargetDefinitions()[0];
  if(!ids.length||!first)return;
  if(!(await waitForQueuedPageLayoutMutation()))return;
  const volume=targetVolume(first.targetId),name=String(first.displayName||first.targetId),beforeVolumes=pageVolumesFromState();
  let unsupported=false;
  await runBusy(btn,async()=>{
    pageMutationBusy=true;updateBulkSelectionLabel();setPageSaveStatus('saving','保存中');
    try{
      const response=await api('/api/v2/items/assign-unassigned',{method:'POST',body:pageApiBody({targetId:String(first.targetId),includeExcludedByUser:false})});
      const result=response?.result||response||{},snapshotId=String(result.snapshotId||'');
      const moved=Number(result.assignedCount??result.movedCount??(asArray(result.assignedPageIds).length||ids.length));
      if(!moved){unsupported=true;setPageSaveStatus('saved','保存済み');return;}
      applyPageMutationResult(response);await refresh({authoritativeReadiness:true});
      // 並べ替えとして戻すと「わざと外したページ」になってしまう。追加する直前のスナップショットを
      // 覚えておき、画面の「元に戻す」（Ctrl+Z）でも通知のボタンでも同じ状態へ戻す。
      const remembered=rememberPageLayoutUndo(`${moved}ページの追加`,beforeVolumes,pageVolumesFromState()),entry=remembered?pageLayoutUndoStack[pageLayoutUndoStack.length-1]:null;
      if(entry&&snapshotId){entry.snapshotId=snapshotId;entry.settings=pageSettingsSignature();}
      setPageSaveStatus('saved','保存済み');
      showMessage('ok',`${moved}ページを${name}に追加しました`,'番号順・原稿順の位置に入れました（手で並べた出力先では、うしろに入ります）。',null,entry||snapshotId?[{label:'元に戻す',handler:()=>entry&&pageLayoutUndoStack[pageLayoutUndoStack.length-1]===entry?undoLastPageLayout():restoreLayoutSnapshot(snapshotId)}]:[],12000);
    }catch(error){
      if(isUnknownApiRoute(error)){unsupported=true;setPageSaveStatus('saved','保存済み');return;}
      setPageSaveStatus('error','保存できません');throw error;
    }finally{pageMutationBusy=false;updateBulkSelectionLabel();}
  },false);
  // まとめて入れるAPIが無い（または1ページも動かなかった）ときは、並べ替えの保存と同じ経路で入れる。
  if(unsupported)await appendPagesToVolume(ids,volume,btn&&btn.isConnected?btn:null);
  renderPageOverview();
}
async function appendPagesToVolume(ids,volume,btn){
  await runBusy(btn,async()=>{
    const beforeVolumes=pageVolumesFromState(),moving=new Set(ids),volumes={};
    for(const key of new Set([...activeTargetVolumes(),'none',...Object.keys(beforeVolumes)]))volumes[key]=asArray(beforeVolumes[key]).filter(id=>!moving.has(String(id)));
    volumes[volume]=[...asArray(volumes[volume]),...ids];
    pageMutationBusy=true;updateBulkSelectionLabel();setPageSaveStatus('saving','保存中');
    try{
      applyPageMutationResult(await api('/api/v2/items/reorder',{method:'POST',body:pageApiBody({volumes})}));
      setPageSaveStatus('saved','保存済み');rememberPageLayoutUndo(`${ids.length}ページの追加`,beforeVolumes);
      lastPageBoardRenderSignature='';renderPages();
      showMessage('ok',`${ids.length}ページを${volumeLabel(volume)}に追加しました`,'元の資料の順に入れました。',null,[{label:'元に戻す',handler:()=>undoLastPageLayout()}],12000);
    }catch(error){setPageSaveStatus('error','保存できません');throw error;}
    finally{pageMutationBusy=false;updateBulkSelectionLabel();}
  },false);
}
function layoutSnapshotRestoreRequest(snapshotId){
  const custom=!activePackIsBuiltIn();
  return api(custom?'/api/v2/layout/restore':'/api/layout/restore',{method:'POST',body:custom?{packId:activePackId,snapshotId}:{category:activePreset,snapshotId}});
}
// スナップショットはページ名・範囲・番号も一緒に戻す。追加したあとにそれらを直していないかを見分ける。
function pageSettingsSignature(){
  return JSON.stringify(pagesForActivePreset().map(page=>[resolvedPageId(page),String(page.title||''),pageRangeText(page),page.numberingManual?String(page.numberingMode||''):'']).sort((a,b)=>a[0]<b[0]?-1:1));
}
async function restoreLayoutSnapshot(snapshotId){
  if(!(await waitForQueuedPageLayoutMutation()))return;
  pageMutationBusy=true;updateBulkSelectionLabel();setPageSaveStatus('saving','保存中');
  try{
    const response=await layoutSnapshotRestoreRequest(snapshotId);
    clearPageLayoutHistory();applyPageMutationResult(response);await refresh({authoritativeReadiness:true});
    setPageSaveStatus('saved','保存済み');showMessage('ok','追加する前の並びに戻しました','');
  }catch(error){setPageSaveStatus('error','保存できません');showMessage('danger','元に戻せませんでした',userFriendlyError(error.message),error.detail||error.message);}
  finally{pageMutationBusy=false;updateBulkSelectionLabel();renderPageOverview();}
}
function renderFinalOverview() {
  const settings=packForPreset()?.settings||{};
  // 5分ごとの自動更新でここが無条件に上書きされ、打ちかけの出力ファイル名が
  // 警告なく元に戻っていた。会議から戻った人は打ったつもりのまま保存を押す。
  // 触っている最中と、保存前の変更があるときは上書きしない。
  const setValue=(id,value)=>{
    const el=$(id); if(!el) return;
    const next=String(value??'');
    const dirty=el.dataset.savedValue!==undefined&&el.value!==el.dataset.savedValue;
    if(document.activeElement===el||dirty){el.dataset.savedValue=next;markUnsavedField(id);return;}
    el.value=next; el.dataset.savedValue=next; markUnsavedField(id);
  };
  const setChecked=(id,value)=>{const el=$(id);if(el)el.checked=!!value;};
  setValue('pack-output-pattern',settings.outputFileNamePattern||'{packName}_{targetName}_{yyyyMMdd}.pdf');
  const entries=activeTargetDefinitions().map(target=>({target,volume:targetVolume(target.targetId),ready:volumeReadiness(targetVolume(target.targetId))}));
  const preflight=renderFinalPreflight(entries);
  const visibleEntries=entries.filter(entry=>entry.target?.required!==false||targetItemCount(entry.ready)>0);
  const grid=$('final-target-grid');
  const plan=finalBuildPlan(entries);
  // Skip the rebuild when nothing changed. loadFinalPanels() repaints once after
  // its fetch, and blowing away innerHTML for an identical result made the cards
  // blink for no reason. Same signature trick renderPages() uses.
  const emptyEntries=entries.filter(entry=>!visibleEntries.includes(entry)&&!targetReadinessPending(entry.ready));
  const gridHtml=visibleEntries.map(({target,volume})=>`<section class="card final-card" data-final-volume="${escapeAttr(volume)}" aria-label="${escapeAttr(target.displayName||target.targetId)}の提出用PDF"><div class="final-card-body"><div class="final-verdict" data-final-state></div><div class="final-fix hidden" data-final-fix></div><p class="final-output-name hidden" data-final-name></p><div class="card-actions"><a class="btn ghost hidden" href="#" data-final-open>完成したPDFを開く</a><button class="btn secondary hidden" type="button" data-final-reveal>保存フォルダーを開く</button><button class="btn primary hero" type="button" data-final-build>提出用PDFを作成する</button><button class="btn secondary hidden" type="button" data-final-recheck>閉じたので、もう一度確かめる</button></div><div class="final-about hidden" data-final-about></div><div class="final-path hidden" data-final-path></div><details class="final-more hidden" data-final-more><summary>共有・変更点</summary><div class="final-more-actions"><button class="btn secondary hidden" type="button" data-final-publish>共有用フォルダーにコピー</button><button class="btn secondary hidden" type="button" data-final-changes>前回コピーしたときからの変更点を見る</button><p class="caption final-changes-note hidden" data-final-changes-note>はじめての出力なので、比べるものがありません。</p></div></details></div></section>`).join('')
    // 0ページの任意の出力先はカードにしない。使いみちと「何も出力しない」ことだけを畳んで残す。
    +(emptyEntries.length?`<details class="final-empty-targets"><summary>使っていない出力先：${escapeHtml(emptyEntries.map(({target})=>targetTitleText(target)).join('・'))}</summary>${emptyEntries.map(({target})=>`<p>${escapeHtml(target.displayName||target.targetId)}は別冊のPDFとして出力したい資料があるときだけ使います（現在 0 ページ・出力なし）</p>`).join('')}</details>`:'');
  const gridChanged=setHtmlIfChanged(grid,gridHtml);
  const renderFreshness=(ready,card)=>{
    const box=card?.querySelector('[data-final-state]'),btn=card?.querySelector('[data-final-build]'),fix=card?.querySelector('[data-final-fix]');if(!box)return;
    const volume=String(card.dataset.finalVolume||''),name=volumeLabel(volume);
    const locked=outputTargetLocked(volume,ready),blockers=asArray(ready.blockers).filter(blocker=>String(blocker?.code||'')!=='output-locked'),reasons=asArray(ready.staleReasons).slice(0,3);const display=String(ready.displayState||'not-built');
    const pending=targetReadinessPending(ready),empty=!pending&&!ready.readinessError&&targetItemCount(ready)===0;
    const pageTotal=Number(ready.pageCount||0);
    let verdict='すぐ作成できます',cls='ready',body='';
    if(pending){verdict='状態を確かめています';cls='pending';}
    else if(empty){verdict='入れるページがまだありません';cls='attention';body=`<p>「2. 順番とページを整える」で、${escapeHtml(name)}に入れるページを選んでください。</p><button class="btn primary large" type="button" data-blocker-action="pages">2. 順番とページを整える へ</button>`;}
    else if(blockers.length>0||(display==='blocked'&&!locked)){verdict='まだ作成できません';cls='danger';}
    else if(locked&&display!=='built'){verdict='PDFを閉じると作成できます';cls='attention';}
    else if(display==='needs-rebuild'){verdict='作り直しが必要です';cls='attention';body=reasons.length?`<ul class="reason-list">${reasons.map(r=>`<li><span>${escapeHtml(r.detail||'原稿かページの順番が変わりました')}</span><time>${escapeHtml(formatDateTime(r.at))}</time></li>`).join('')}</ul>`:'<p>作成したあとに、原稿かページの順番が変わっています。</p>';}
    else if(display==='output-missing'){verdict='前に作ったPDFが見つかりません';cls='attention';body='<p>移動または削除されています。もう一度作成してください。</p>';}
    else if(display==='built'){verdict='完成しています';cls='done';body=`<p>${escapeHtml(formatDateTime(ready.lastBuiltAt))} に作成しました。</p>`;}
    const mark=['ready','done','pending'].includes(cls)?'':iconUse('i-alert');
    const facts=!pending&&!empty&&!blockers.length?finalFactsHtml(volume,ready):'';
    const lockNote=locked&&!pending&&!empty&&!blockers.length?`<p class="final-lock-note">${iconUse('i-alert')}<span>${display==='built'?'このPDFがほかのアプリ（EdgeやAcrobatなど）で開かれている間は、作り直せません。':'前に作った提出用PDFが、ほかのアプリ（EdgeやAcrobatなど）で開かれています。閉じてから、下のボタンで確かめてください。'}</span></p>`:'';
    setHtmlIfChanged(box,`<h3 class="final-headline ${cls}"><span class="final-headline-count">${escapeHtml(name)}</span><span class="final-headline-verdict"><span class="sr-only"> — </span>${mark}${escapeHtml(verdict)}</span></h3>${body}${lockNote}`);
    // 押す前に、実際に保存される名前をボタンのすぐ上で見せる。ページ数は作成ボタンが示すので、作成済みのときだけ添える。
    const nameBox=card.querySelector('[data-final-name]');if(nameBox){const fileName=facts?finalFileName(ready):'';setHtmlIfChanged(nameBox,fileName?`<strong>${escapeHtml(fileName)}</strong>${display==='built'?`<span>${pageTotal}ページ</span>`:''}`:'');nameBox.classList.toggle('hidden',!fileName);}
    const about=card.querySelector('[data-final-about]');if(about){setHtmlIfChanged(about,facts);about.classList.toggle('hidden',!facts);}
    if(btn)btn.disabled=pending||empty||blockers.length>0||locked;
    if(fix)fix.classList.toggle('hidden',pending||empty||blockers.length===0);
    if(fix)setHtmlIfChanged(fix,!empty&&blockers.length?finalBlockerHtml(blockers):'');
  };
  // Bind only when the markup was actually replaced: re-running addEventListener
  // on surviving nodes would stack duplicate handlers and fire a second build.
  for(const entry of visibleEntries){const card=grid?.querySelector(`[data-final-volume="${CSS.escape(entry.volume)}"]`);renderFreshness(entry.ready,card);if(!gridChanged)continue;card?.querySelector('[data-final-build]')?.addEventListener('click',event=>buildVolume(entry.volume,event.currentTarget));card?.querySelector('[data-final-recheck]')?.addEventListener('click',event=>refreshFinalPreflight(event.currentTarget));card?.querySelector('[data-final-publish]')?.addEventListener('click',event=>publishFinalVolume(entry.volume,event.currentTarget));card?.querySelectorAll('[data-final-fix],[data-final-state]').forEach(box=>box.addEventListener('click',event=>{const button=event.target.closest('[data-blocker-action]');if(button)void runFinalBlockerAction(button);}));card?.querySelector('[data-final-reveal]')?.addEventListener('click',event=>revealFinalVolume(entry.volume,event.currentTarget));card?.querySelector('[data-final-open]')?.addEventListener('click',event=>{event.preventDefault();openFinalVolume(entry.volume,activePreset);});card?.querySelector('[data-final-changes]')?.addEventListener('click',event=>openPackChanges(entry.volume,event.currentTarget));}
  // まとめて作るボタンは、作る冊子が2つ以上あるときだけ出す。1冊ならカードの主ボタンで足りる。
  const allBtn=$('build-all-btn');if(allBtn){const hardProblems=Number(preflight?.hardProblemCount||0);allBtn.disabled=!plan.all||hardProblems>0||!!activeFinalJobId;setClassIfChanged(allBtn,`btn large ${activeFinalJobId?'primary busy':'primary'}${plan.all?'':' hidden'}`);setTextIfChanged(allBtn,`提出用PDFをまとめて作成する（${plan.waiting.length}冊）`);}
  const excluded=excludedPages().length,note=$('final-excluded-note');
  if(note){note.classList.toggle('hidden',!excluded);setTextIfChanged(note,excluded?`出力から除外中のページが ${excluded}ページあります。提出用PDFには入りません。変えるときは「2. 順番とページを整える」で行います。`:'');}
  const history=$('final-history');if(history){const rows=entries.filter(entry=>entry.ready.outputPdf||entry.ready.lastBuiltAt).map(entry=>({label:`${entry.target.displayName||entry.target.targetId} PDF`,r:entry.ready}));setHtmlIfChanged(history,rows.length?`<div class="history-row header"><span>出力日時</span><span>種類</span><span>ページ数</span><span>状態</span><span>ファイル</span></div>${rows.map(({label,r})=>`<div class="history-row"><span>${escapeHtml(formatDateTime(r.lastBuiltAt))}</span><span>${escapeHtml(label)}</span><span>${Number(r.pageCount||0)}ページ</span><span>${badge(r.displayState==='built'?'最新':r.displayState==='output-missing'?'ファイルなし':'作り直しが必要',r.displayState==='built'?'ok':'attention')}</span><span class="history-file">${escapeHtml(outputFileName(r.outputPdf))}</span></div>`).join('')}`:'<div class="empty-state">まだ作成していません。「提出用PDFを作成する」を押すと、ここに作成した日時が残ります。</div>');}
  renderPackReview();
  renderVolumeLinks();
}
// いま作る必要がある冊子（ページが入っていて、止める問題が無く、最新でないもの）。
function finalBuildPlan(entries){
  const waiting=entries.filter(({target,ready})=>!targetReadinessPending(ready)&&targetItemCount(ready)>0&&asArray(ready.blockers).length===0&&String(ready.displayState||'')!=='built'&&!outputTargetLocked(targetVolume(target?.targetId),ready));
  return {waiting,all:waiting.length>1};
}

function renderFinalPreflight(entries=[]) {
  const summary=$('final-preflight-summary'),list=$('final-preflight-list');if(!summary||!list)return {ready:false,problemCount:0,hardProblemCount:0,unassigned:0};
  const workbooks=workbooksForActivePreset(),requirements=activeSourceRequirements(),requiredRequirements=requirements.filter(item=>item?.required!==false);
  const requiredWorkbooks=workbooks.filter(workbook=>workbook?.required!==false);
  const missingRequired=requiredRequirements.filter(requirement=>!workbooks.some(workbook=>String(workbook?.requirementId||'')===String(requirement?.requirementId||'')&&String(workbook?.status||'')!=='missing'));
  const conversionPending=workbooks.filter(workbook=>!isLatestPdfWorkbook(workbook));
  const unassigned=unresolvedPageCount();
  // 必須原稿の問題は「必須原稿」「変換PDF」で数えるので、出力先の問題には重ねて数えない。
  const pendingTargets=entries.filter(entry=>targetReadinessPending(entry.ready)),loadedTargets=entries.filter(entry=>!targetReadinessPending(entry.ready));
  const requiredTargets=loadedTargets.filter(entry=>entry.target?.required!==false),emptyRequiredTargets=requiredTargets.filter(entry=>!entry.ready?.readinessError&&targetItemCount(entry.ready)===0);
  const targetBlocker=blocker=>{const code=String(blocker?.code||'');return code!=='no-pages'&&!code.startsWith('required-source-');};
  const blockedTargets=loadedTargets.filter(entry=>(entry.ready?.readinessError||targetItemCount(entry.ready)>0)&&asArray(entry.ready?.blockers).filter(targetBlocker).length>0);
  const settings=packForPreset()?.settings||{},pattern=String(settings.outputFileNamePattern||'{packName}_{targetName}_{yyyyMMdd}.pdf').trim();
  const checks=[];
  checks.push({label:'必須原稿',state:missingRequired.length?'danger':'ok',detail:requiredRequirements.length?(missingRequired.length?`${missingRequired.length}件が未提出です`:`必要原稿 ${requiredRequirements.length}件を提出済みです`):(requiredWorkbooks.length?`${requiredWorkbooks.length}件を必須原稿として管理しています`:'必須原稿の指定はありません'),view:'excel'});
  checks.push({label:'原稿のPDF',state:workbooks.length===0||conversionPending.length?'danger':'ok',detail:workbooks.length===0?'原稿がまだ取り込まれていません':conversionPending.length?`${conversionPending.length}件がまだPDFになっていません`:`${workbooks.length}件すべて最新です`,view:'excel'});
  checks.push({label:'ページの出力先',state:unassigned?'attention':'ok',detail:unassigned?`${unassigned}ページの出力先が決まっていません。このまま作ると入りません`:'すべて決まっています',view:'pages'});
  const targetProblems=emptyRequiredTargets.length+blockedTargets.length;
  // 取り直しても確認できなかった出力先は、件数に入れて出力も止めたうえで、確定した問題とは文言を分ける。
  const unreadableTargets=blockedTargets.length>0&&blockedTargets.every(entry=>entry.ready?.readinessError);
  // 止めている理由が「前のPDFを開いたまま」だけなら、直す場所はこの画面。原稿の画面へ送らない。
  const onlyLocked=blockedTargets.length>0&&blockedTargets.every(entry=>asArray(entry.ready?.blockers).length>0&&asArray(entry.ready?.blockers).every(blocker=>String(blocker?.code||'')==='output-locked'));
  // ページ範囲の間違いは、手順2のページ設定で直す。
  const onlyRange=blockedTargets.length>0&&blockedTargets.every(entry=>asArray(entry.ready?.blockers).filter(targetBlocker).every(blocker=>['invalid-page-range','page-range-out-of-bounds'].includes(String(blocker?.code||''))));
  // readiness が届く前は判定できないので確認中として出し、出力を止める問題には数えない。
  if(!targetProblems&&pendingTargets.length)checks.push({label:'出力先',state:'attention',pending:true,detail:'出力先の状態を確認しています',view:'final'});
  else checks.push({label:'出力先',state:targetProblems?'danger':'ok',detail:emptyRequiredTargets.length?`${emptyRequiredTargets.map(entry=>entry.target.displayName||entry.target.targetId).join('・')}にページがありません`:unreadableTargets?'出力先の状態を確認できませんでした（再確認）':blockedTargets.length?`${blockedTargets.length}件の出力先に解消が必要な問題があります`:'必須の出力先を出力できます',view:emptyRequiredTargets.length||onlyRange?'pages':unreadableTargets||onlyLocked?'final':'excel'});
  checks.push({label:'出力ファイル名',state:pattern?'ok':'danger',detail:pattern?'出力名を設定済み':'出力ファイル名を設定してください',view:'final',focus:'pack-output-pattern'});
  checks.push(...sourcePreflightChecks());
  const problems=checks.filter(check=>check.state!=='ok'),completed=checks.filter(check=>check.state==='ok');
  // 確認中（readiness 未到着）は問題の件数に入れない。数えると届く前の一瞬だけ「1項目を確認してください」になっていた。
  const checking=problems.filter(check=>check.pending);
  const problemCount=problems.length-checking.length,hardProblemCount=problems.filter(check=>check.label!=='ページの出力先'&&!check.pending&&!check.soft).length,ready=problemCount===0&&checking.length===0;
  const outcome=ready?'ready':problemCount===0?'checking':'attention';
  // The whole block is re-rendered by every renderAll(), so an aria-live region
  // here re-read the full preflight text on unrelated edits. Announce only when
  // the outcome actually changes.
  const announce=$('final-preflight-announce');
  if(announce){
    const key=`${outcome}:${problemCount}:${checking.length}`;
    if(announce.dataset.key!==key){
      announce.dataset.key=key;
      announce.textContent=outcome==='ready'?'出力前チェック：すべての確認項目を満たしています。':outcome==='checking'?'出力前チェック：出力先の状態を確認中です。':`出力前チェック：${problemCount}項目の確認が必要です。`;
    }
  }
  summary.className=`final-preflight-summary ${outcome}`;
  const headline={ready:'出力準備が整っています',checking:'出力前チェックを確認中',attention:'出力前に確認が必要です'}[outcome];
  const caption={ready:'すべての確認項目を満たしています。',checking:'出力先の状態を読み込んでいます。',attention:`${problemCount}項目を確認してください。`}[outcome];
  setHtmlIfChanged(summary,`<strong>${headline}</strong><span>${caption}</span>`);
  // 問題が無いとき・出力先のカードが同じ理由と直し方をもう出しているときは、この枠を出さない。
  const blockedSources=new Set(loadedTargets.flatMap(entry=>asArray(entry.ready?.blockers)).flatMap(blocker=>[String(blocker?.sourceId||''),String(blocker?.workbookName||'')]).filter(Boolean));
  const explained=check=>check.label==='出力先'?[...emptyRequiredTargets,...blockedTargets].every(entry=>entry.target?.required!==false||targetItemCount(entry.ready)>0)
    :check.label==='原稿のPDF'?conversionPending.length>0&&conversionPending.every(workbook=>blockedSources.has(String(workbook?.workbookId||''))||blockedSources.has(String(workbook?.fileName||'')))
    :check.label==='必須原稿'?missingRequired.every(requirement=>blockedSources.has(String(requirement?.displayName||'')))
    :check.label==='前に作ったPDF'&&check.state==='danger';
  $('final-preflight-card')?.classList.toggle('hidden',problemCount===0||problems.every(check=>check.pending||explained(check)));
  const refreshButton=$('final-preflight-refresh');if(refreshButton)refreshButton.title=finalPreflightCheckedAt&&!checking.length?`最終確認 ${formatDateTime(finalPreflightCheckedAt)}`:'';
  const row=check=>`<div class="final-preflight-row ${escapeAttr(check.state)}"><span class="final-preflight-mark" aria-hidden="true">${check.state==='ok'?'<svg class="icon"><use href="#i-check"/></svg>':'<svg class="icon"><use href="#i-alert"/></svg>'}</span><div><strong>${escapeHtml(check.label)}</strong><span>${escapeHtml(check.detail)}</span></div>${check.state==='ok'?'':check.recheck?'<button class="btn secondary compact" type="button" data-preflight-recheck>閉じたので、もう一度確かめる</button>':`<button class="btn secondary compact" type="button" data-preflight-view="${escapeAttr(check.view)}"${check.focus?` data-preflight-focus="${escapeAttr(check.focus)}"`:''} >${check.view==='pages'?'2. 順番とページを整える へ':check.view==='excel'?'1. 原稿をそろえる へ':`${check.label}を確かめる`}</button>`}</div>`;
  const listChanged=setHtmlIfChanged(list,problems.map(row).join('')+(completed.length?`<details class="preflight-complete"><summary>確認できた項目 ${completed.length}件</summary><div>${completed.map(row).join('')}</div></details>`:''));
  if(listChanged)list.querySelectorAll('[data-preflight-recheck]').forEach(button=>button.addEventListener('click',()=>refreshFinalPreflight(button)));
  if(listChanged)list.querySelectorAll('[data-preflight-view]').forEach(button=>button.addEventListener('click',()=>{
    setActiveView(String(button.dataset.preflightView||'final'));
    // Without this the "出力ファイル名を確認" button only scrolled to the top of
    // the screen it was already on, leaving the field shut inside its <details>.
    const targetId=String(button.dataset.preflightFocus||'');
    if(!targetId)return;
    const field=$(targetId);
    if(!field)return;
    field.closest('details')?.setAttribute('open','');
    field.scrollIntoView({block:'center'});
    field.focus();
  }));
  return {ready,problemCount,hardProblemCount,unassigned,checks};
}
// 印字される番号の要約。サーバーの physicalPages をそのまま読む（数え直さない）。
function printedNumbersText(ready){
  const entries=asArray(ready?.snapshot?.physicalPages);
  if(!entries.length||ready?.physicalPagesPending)return '更新中';
  const printed=entries.filter(entry=>String(entry?.numberingMode||'visible')!=='none').map(entry=>Number(entry?.outputPageNumber)||0),blank=entries.length-printed.length;
  if(!printed.length)return '番号なし';
  const range=printed.length===1?`- ${printed[0]} -`:`- ${printed[0]} - 〜 - ${printed[printed.length-1]} -`;
  return blank?`${range}（番号なし ${blank}ページ）`:range;
}
// 保存される（保存された）PDFの実際の名前。
function finalFileName(ready){
  const built=String(ready?.displayState||'')==='built'&&ready?.outputPdf;
  return built?outputFileName(ready.outputPdf):String(ready?.snapshot?.outputFileName||'');
}
function finalFactsHtml(volume,ready){
  const sources=new Set(pagesForActivePreset().filter(page=>!isUnassignedPage(page)&&assignedPageVolume(page)===volume).map(page=>String(page.workbookId||''))).size;
  const rows=[['原稿',`${sources}件`],['ページ番号',printedNumbersText(ready)],['仕上げ','とじ穴余白（奇数ページ左・偶数ページ右 +0.2cm）・通し番号・しおり']];
  if(!(ready?.outputPdf&&ready?.outputPdfExists))rows.push(['保存先',String(state?.paths?.outputDir||'')]);
  return `<dl class="final-facts">${rows.filter(([,value])=>value).map(([label,value])=>`<div><dt>${escapeHtml(label)}</dt><dd>${escapeHtml(value)}</dd></div>`).join('')}</dl>`;
}
// 出力を止めている理由ごとに、原因・直し方・その場で押せるボタンを決める。
function finalBlockerGuide(blocker){
  const code=String(blocker?.code||''),name=String(blocker?.workbookName||''),page=String(blocker?.pageTitle||'');
  const source=blocker?.sourceId?getWorkbook(blocker.sourceId):workbooksForActivePreset().find(w=>name&&(String(w.fileName||'')===name||String(w.displayName||'')===name||workbookDisplayName(w)===name));
  const id=String(source?.workbookId||''),label=name?`「${name}」`:'原稿';
  // 数字シートが無い原稿は、同じ条件で変換し直しても同じところで止まる。再変換ではなく、取り込むシートを変える。
  const noNumeric=isNoNumericSheetsSource(source),sheets=noNumeric?(sheetNameList(source.excludedVisibleSheets).length?sheetNameList(source.excludedVisibleSheets):sheetNameList(source.availableVisibleSheets)):[];
  const render=(cause,fix)=>noNumeric?{key:`all-visible:${id||name}`,cause:`${label}に半角数字名のシート（1, 2 など）がありません`,fix:`表示中の全シートなら取り込めます${sheets.length?`（シート：${sheets.slice(0,4).join('、')}${sheets.length>4?' ほか':''}）`:''}。一部だけ使うときは、Excelで使うシートの名前を半角数字に変えてください。`,action:id?'all-visible':'excel',button:id?'表示中の全シートで取り込む':'1. 原稿をそろえる へ',id}:({key:`render:${id||name}`,cause,fix,action:id?'render':'excel',button:id?'この原稿をPDFにする':'1. 原稿をそろえる へ',id});
  if(code==='output-locked')return {key:code,cause:'前に作った提出用PDFが、ほかのアプリで開かれています',fix:'開いているPDFを閉じてから、下のボタンを押してください。',action:'recheck',button:'閉じたので、もう一度確かめる',id:''};
  if(code==='required-source-unregistered')return {key:`${code}:${name}`,cause:`必須の原稿${label}がまだ取り込まれていません`,fix:'資料フォルダーに入れて、取り込んでください。',action:'excel',button:'1. 原稿をそろえる へ',id:''};
  if(code==='required-source-missing')return {key:`relink:${id||name}`,cause:`${label}のファイルが見つかりません`,fix:'名前を変えた・移したときは、いまのファイルに付け替えてください。',action:id?'relink':'excel',button:id?'ファイルを付け替える':'1. 原稿をそろえる へ',id};
  if(code==='required-source-failed')return render(`${label}をPDFにできませんでした`,'元のファイルを開いて確かめ、もう一度PDFにしてください。');
  if(['required-source-not-rendered','content-missing','content-file-missing'].includes(code))return render(`${label}がまだPDFになっていません`,'PDFにすると作成できます。');
  if(['required-source-stale','stale-content','sheet-changed','old-content'].includes(code))return render(`${label}の元のファイルが新しくなっています`,'最新の内容でPDFを作り直してください。');
  if(['invalid-page-range','page-range-out-of-bounds'].includes(code))return {key:`${code}:${name}:${page}:${String(blocker?.message||'')}`,cause:`「${page||name}」で使うページの範囲が合っていません`,fix:String(blocker?.message||'「設定」で範囲を直してください。'),action:'page-range',button:'2. 順番とページを整える で直す',id:resolvedPageId(pageForRangeBlocker(blocker))};
  if(code==='no-pages')return {key:code,cause:'入れるページがまだありません',fix:'入れるページを選んでください。',action:'pages',button:'2. 順番とページを整える へ',id:''};
  if(code.startsWith('readiness'))return {key:'readiness',cause:'状態を確かめられませんでした',fix:'少し待ってから、もう一度確かめてください。',action:'recheck',button:'もう一度確かめる',id:''};
  return {key:`${code}:${name}:${page}`,cause:splitTechnicalDetail(userFriendlyError(blocker?.message||'作成できない理由を確かめられませんでした')).main,fix:'直したら、もう一度確かめてください。',action:'recheck',button:'もう一度確かめる',id:''};
}
function finalBlockerHtml(blockers){
  const all=[...new Map(asArray(blockers).map(finalBlockerGuide).map(guide=>[guide.key,guide])).values()];
  // ファイルが見つからない原稿は、PDFにし直せない。付け替えだけを案内する。
  const lost=new Set(all.filter(guide=>guide.action==='relink').map(guide=>guide.id)),guides=all.filter(guide=>guide.action!=='render'||!lost.has(guide.id));
  const shown=guides.slice(0,4),renderIds=[...new Set(guides.filter(guide=>guide.action==='render').map(guide=>guide.id))],bulk=renderIds.length>1;
  const button=(guide,primary)=>`<button class="btn ${primary?'primary':'secondary'}" type="button" data-blocker-action="${escapeAttr(guide.action)}" data-blocker-source="${escapeAttr(guide.id)}">${escapeHtml(guide.button)}</button>`;
  return `<ul class="blocker-list">${shown.map((guide,index)=>`<li><div><strong>${escapeHtml(guide.cause)}</strong><span>${escapeHtml(guide.fix)}</span></div>${bulk&&guide.action==='render'?'':button(guide,index===0&&!bulk)}</li>`).join('')}</ul>${guides.length>shown.length?`<p class="caption">ほかに ${guides.length-shown.length}件あります。上から直すと順に出ます。</p>`:''}${bulk?`<button class="btn primary large" type="button" data-blocker-action="render" data-blocker-source="${escapeAttr(renderIds.join(' '))}">${renderIds.length}件の原稿をまとめてPDFにする</button>`:''}`;
}
async function runFinalBlockerAction(button){
  const action=String(button.dataset.blockerAction||''),ids=String(button.dataset.blockerSource||'').split(' ').filter(Boolean);
  if(action==='render'){await renderWorkbookIds(ids,button);return;}
  if(action==='all-visible'){await switchSourceSheetMode(ids,'all-visible',button);return;}
  if(action==='relink'){await openRelinkDialog(ids[0]||'',button);return;}
  if(action==='page-range'){openPageRangeSettings(String(button.dataset.blockerSource||''));return;}
  if(action==='pages'){setActiveView('pages');return;}
  if(action==='recheck'){await refreshFinalPreflight(button);return;}
  setActiveView('excel');
}

function renderPackReview(){
  const review=packReviewState,summary=$('pack-review-summary'),eventsBox=$('pack-review-events'),statusBadge=$('pack-review-status'),summaryLabel=$('pack-review-summary-label');
  const buttons={approve:$('pack-review-approve'),reopen:$('pack-review-reopen')};
  if(!summary||!eventsBox||!statusBadge)return;
  if(!review||String(review.packId||'')!==String(activePackRecord()?.packId||'')){
    if(summaryLabel)summaryLabel.textContent=activePackRecord()?.packId?'状態を確認中':'';
    statusBadge.className='badge neutral';statusBadge.textContent='状態取得中';summary.innerHTML='';eventsBox.innerHTML=skeletonHtml('確認の記録を読み込んでいます。');
    Object.values(buttons).forEach(button=>{if(button)button.disabled=true;});return;
  }
  if(review.loadFailed){
    if(summaryLabel)setTextIfChanged(summaryLabel,'状態を取得できませんでした');
    setClassIfChanged(statusBadge,'badge attention');setTextIfChanged(statusBadge,'取得できません');summary.innerHTML='';
    setHtmlIfChanged(eventsBox,'<div class="empty-state">確認の記録を読み込めませんでした。「最新状態を再確認」を押してください。</div>');
    Object.values(buttons).forEach(button=>{if(button)button.disabled=true;});return;
  }
  // This record lives only in the current user's local workspace and the actor is
  // always $env:USERNAME, so a submit / approve / send-back workflow could never
  // involve a second person. It is presented as a personal "checked it" note.
  const labels={draft:'未確認','in-review':'未確認',approved:'確認済み','changes-requested':'未確認',stale:'確認後に変更あり'};
  const classes={draft:'neutral','in-review':'neutral',approved:'ok','changes-requested':'neutral',stale:'attention'};
  const status=String(review.status||'draft');setClassIfChanged(statusBadge,`badge ${classes[status]||'neutral'}`);setTextIfChanged(statusBadge,labels[status]||status);
  if(summaryLabel)setTextIfChanged(summaryLabel,status==='approved'?`確認済み ${formatDateTime(review.approvedAt)}`:(status==='stale'?'確認後に変更あり':'自分用の確認メモ'));
  const targets=asArray(review.targetStates),readyCount=targets.filter(target=>target.ready).length;
  const details=[];
  if(status==='approved')details.push(`${formatDateTime(review.approvedAt)} に確認済みとして記録しました。`);
  if(status==='stale')details.push('確認したあとに原稿・ページの並び・出力が変わりました。出力し直して、もう一度確認してください。');
  if(review.note)details.push(`メモ：${review.note}`);
  const draftGuidance=review.canSubmit?'提出用PDFを開いて内容を確かめたら、「確認済みにする」で記録できます。':'必須の提出用PDFを最新にすると、確認済みとして記録できます。';
  setHtmlIfChanged(summary,`<div><strong>必須出力 ${readyCount} / ${targets.length}件が最新</strong><span>${escapeHtml(details.join(' ')||draftGuidance)}</span></div>`);
  if(buttons.approve)buttons.approve.disabled=!review.canSubmit||status==='approved';
  if(buttons.reopen)buttons.reopen.disabled=status!=='approved';
  const actionLabels={approve:'確認済みにしました',reopen:'確認を取り消しました'};
  // 'submit' is an internal step of 確認済みにする and 'request-changes' no longer
  // has a sender; neither means anything in a single-user record.
  const rows=asArray(review.events).filter(event=>['approve','reopen'].includes(String(event.action||''))).slice().reverse();
  setHtmlIfChanged(eventsBox,rows.length?rows.map(event=>`<div class="pack-review-event"><span class="pack-review-event-mark"></span><div><strong>${escapeHtml(actionLabels[String(event.action||'')]||event.action||'更新')}</strong><span>${event.note?escapeHtml(event.note):'メモなし'}</span></div><time>${escapeHtml(formatDateTimeWithSeconds(event.at))}</time></div>`).join(''):'<div class="empty-state">確認の記録はまだありません。「確認済みにする」を押すと、確認した日時がここに残ります。</div>');
}

async function performPackReviewAction(action,button){
  const pack=activePackRecord();if(!pack?.packId)return;
  const note=String($('pack-review-note')?.value||'').trim();
  await runBusy(button,async()=>{
    // The stored workflow still goes draft -> in-review -> approved. One press
    // means "I checked it", so walk both steps here rather than exposing a
    // submission step that has no recipient.
    if(action==='approve'&&String(packReviewState?.status||'draft')!=='in-review'){
      await api(`/api/v2/packs/${encodeURIComponent(pack.packId)}/review`,{method:'POST',body:{action:'submit',note:''}});
    }
    const response=await api(`/api/v2/packs/${encodeURIComponent(pack.packId)}/review`,{method:'POST',body:{action,note}});
    if(response.state)await replaceStatePayload(response.state);
    packReviewState=response.review||null;
    if($('pack-review-note'))$('pack-review-note').value='';
    renderAll();renderPackReview();
    const labels={approve:'確認済みとして記録しました',reopen:'確認の記録を取り消しました'};
    showMessage(action==='request-changes'?'warn':'ok',labels[action]||'レビュー状態を更新しました',pack.displayName||'一式');
  },false);
}

async function refreshFinalPreflight(btn) {
  await runBusy(btn,async()=>{
    // 保存日時・サイズが変わった原稿だけハッシュする。全件の読み直しは「原稿の更新を確認」(scanAndRefresh)で行う。
    if(configured())await api('/api/scan-updates',{method:'POST',body:{force:false}});
    // 差し替えから readiness の取得までに原稿一覧の読込を挟むと、その間に別の描画が
    // 未取得のまま描いてしまう。readiness を先に取り直してから原稿一覧を読む。
    advanceFinalReadinessEpoch();
    state=normalizeStatePayload(await api('/api/state'));
    await loadFinalPanels({force:true, render:false});
    if(configured())await loadFiles(null);
    finalPreflightCheckedAt=new Date().toLocaleString('sv-SE',{timeZone:'Asia/Tokyo'});
    renderAll();
    showMessage('ok','最新の状態を確かめました','原稿・PDF・ページの出力先・ファイル名を確認しました。');
  },false);
}


// 保存前の変更があることを、その場で見えるようにする。黙って元に戻すのも、
// 黙って保持するのも、どちらも「打ったはずなのに違う」を生む。
function markUnsavedField(id) {
  const el=$(id); if(!el) return;
  const dirty=el.dataset.savedValue!==undefined&&el.value!==el.dataset.savedValue;
  el.classList.toggle('has-unsaved',dirty);
  const note=document.getElementById(`${id}-unsaved`);
  if(note)note.classList.toggle('hidden',!dirty);
}
function updateBulkSelectionLabel() {
  const count = selectedPages.size;
  const el = $('bulk-selected-count');
  const visibleSelected=count?visiblePageSelectionValues().filter(id=>selectedPages.has(id)).length:0,hiddenSelected=Math.max(0,count-visibleSelected);
  if (el) el.textContent = count ? `${count}ページ選択中${hiddenSelected?`（表示外 ${hiddenSelected}）`:''}` : 'カードをクリックすると、移動や番号の操作が出ます';
  // 新しいページは既定で全部「未振り分け」に入る。1枚ずつクリックさせないために、
  // 何ページ選ぶことになるのかを書いたボタンを常に見える場所へ出す。
  // (以前は閉じた折りたたみ「表示・絞り込み・並び」の中にしか無かった)
  const selectAll = $('select-all-visible-pages-btn');
  if (selectAll) {
    const visible = visiblePageSelectionValues().length;
    const remaining = visiblePageSelectionValues().filter(id => !selectedPages.has(id)).length;
    selectAll.textContent = visible ? `表示中の${visible}ページをすべて選ぶ` : '選べるページがありません';
    selectAll.disabled = pageMutationBusy || remaining === 0;
  }
  const bar = $('page-command-bar');
  if (bar) bar.classList.toggle('has-selection', count > 0);
  document.querySelectorAll('[data-bulk-target],#bulk-none-btn,#clear-selected-pages-btn').forEach(button=>{
    const destination=button.matches('#bulk-none-btn')?'none':String(button.dataset.bulkTarget||'');
    // pageMutationBusy: a background re-render used to re-enable these mid-move,
    // letting a second destination be pressed with the same page ids in flight.
    const alreadyThere=destination&&[...selectedPages].every(id=>assignedPageVolume(getPage(id))===destination);
    button.disabled=pageMutationBusy||count===0||alreadyThere;
    // いま居る出力先への移動は選べない。先頭に残すと移動先と見間違えるので出さない。
    if(button.dataset.bulkTarget)button.classList.toggle('hidden',count>0&&alreadyThere);
  });
  const numbering=$('bulk-numbering-btn');
  if(numbering){numbering.disabled=pageMutationBusy||count===0;setTextIfChanged(numbering,selectedPagesNumberingTarget()==='none'?'ページ番号を付けない':'ページ番号を付ける');}
  const spreadMove=$('spread-move-btn');if(spreadMove)spreadMove.disabled=pageMutationBusy||count===0||!activeTargetVolumes().length;
  const undoEntry=pageLayoutUndoStack[pageLayoutUndoStack.length-1],redoEntry=pageLayoutRedoStack[pageLayoutRedoStack.length-1],undo=$('page-layout-undo-btn'),redo=$('page-layout-redo-btn');
  if(undo){undo.disabled=pageMutationBusy||pageLayoutHistoryBusy||!undoEntry;undo.title=undoEntry?`${undoEntry.label}を元に戻す（Ctrl+Z）`:'元に戻せるページの並び変更はありません';undo.setAttribute('aria-label',undo.title);}
  if(redo){redo.disabled=pageMutationBusy||pageLayoutHistoryBusy||!redoEntry;redo.title=redoEntry?`${redoEntry.label}をやり直す（Ctrl+Shift+Z）`:'やり直せるページの並び変更はありません';redo.setAttribute('aria-label',redo.title);}
}
// 選んだページのどれかに番号が付いていれば「付けない」、全部付いていなければ「付ける」。
function selectedPagesNumberingTarget(){
  return [...selectedPages].some(id=>String(getPage(id)?.numberingMode||'visible')!=='none')?'none':'visible';
}
async function applyPagesNumbering(changes){
  if(!(await waitForQueuedPageLayoutMutation()))return false;
  pageMutationBusy=true;updateBulkSelectionLabel();setPageSaveStatus('saving','保存中');
  try{
    for(const change of changes){
      const page=getPage(change.pageId);if(!page)continue;
      const response=await api('/api/pages/update',{method:'POST',body:pageSettingsBody(change.pageId,page.title||page.sheetName||'',change.numbering,pageRangeText(page))});
      applyPageMutationResult(response);
    }
    setPageSaveStatus('saved','保存済み');return true;
  }catch(error){
    setPageSaveStatus('error','保存できません');
    if(error.code==='structure-conflict'){await handlePageSettingsConflict();return false;}
    showMessage('danger','ページ番号の設定を保存できませんでした',userFriendlyError(error.message),error.detail||error.stack||error.message);return false;
  }finally{pageMutationBusy=false;updateBulkSelectionLabel();renderPageOverview();}
}
async function toggleSelectedPagesNumbering(btn){
  const ids=[...selectedPages].filter(id=>!!getPage(id));if(!ids.length||pageMutationBusy)return;
  const next=selectedPagesNumberingTarget(),before=ids.map(pageId=>({pageId,numbering:numberingSelectValue(getPage(pageId))}));
  await runBusy(btn,async()=>{
    if(!(await applyPagesNumbering(ids.map(pageId=>({pageId,numbering:next})))))return;
    selectedPages=new Set(ids);syncPageSelectionUi();
    showMessage('ok',next==='none'?`${ids.length}ページの番号を付けないようにしました`:`${ids.length}ページに番号を付けました`,'',null,[{label:'元に戻す',handler:()=>applyPagesNumbering(before)}],8000);
  },false);
  updateBulkSelectionLabel();
}
function setPageToolsOpen(open){
  const panel=$('page-tools-panel'),toggle=$('page-tools-toggle');if(!panel)return;
  panel.hidden=!open;toggle?.setAttribute('aria-expanded',String(!!open));
  if(open)$('page-search-input')?.focus({preventScroll:true});
}
function setPageSaveStatus(kind='saved',text='保存済み'){
  const el=$('page-save-status');if(!el)return;el.classList.toggle('saving',kind==='saving');el.classList.toggle('error',kind==='error');el.textContent=text;
}
// 並べ替えの保存を待つ。boardSavePromise は直列の待ち行列で、保存に失敗すると false で
// 解決したまま次の保存まで残る。保存が終わった後もそれを await すると、元に戻す・
// シート順の並べ替え・一式の切り替えが前回の失敗を理由に無言で止まり続ける（H-4）。
// 保存が進行中のときだけ待ち、その結果を返す。
function awaitBoardSave(){
  return (boardSaveMutationBusy||pendingBoardSaveVolumes)?boardSavePromise:Promise.resolve(true);
}
// 出力・共有コピーの前に、保留中のページ変更をすべて待つ（M-14）。並べ替えの保存だけを
// 待つと、「移動先」・元に戻す・やり直し・シート順の並べ替え・プレビューからの移動・
// ページ名や範囲の保存の直後に出力したとき、変更前の構成でPDFができる。これらは
// どれも pageMutationBusy（元に戻すは pageLayoutHistoryBusy も）を立てて送るので、
// 旗がすべて下りるまで待つ。並べ替えの保存が失敗したら false を返す。それ以外の
// 失敗は画面がサーバーの状態のまま残るので、出力はその状態で行ってよい。
async function awaitPageMutationsIdle(timeoutMs=120000){
  // ページ名の入力欄から出力ボタンへ移ると、focusout の保存が先に始まる。その旗が
  // 立つまで1回待つ。
  await sleep(0);
  const deadline=Date.now()+timeoutMs;
  for(;;){
    if(boardSaveMutationBusy||pendingBoardSaveVolumes){if(!(await awaitBoardSave()))return false;continue;}
    // 順番を待っているページ設定の保存（enqueuePageSettingsSave）も終わるまで待つ。
    const settingsWaiting=typeof pageSettingsSavesPending==='number'&&pageSettingsSavesPending>0;
    if(!pageMutationBusy&&!pageLayoutHistoryBusy&&!settingsWaiting)return true;
    if(Date.now()>deadline)return false;
    await sleep(50);
  }
}
async function waitForQueuedPageLayoutMutation(){
  // Only a pointer/keyboard board save is safely awaitable here. Other layout
  // mutations keep their existing busy guard and return without building a
  // request body against a moving state.
  if(!(await awaitBoardSave()))return false;
  return !pageMutationBusy;
}

async function savePackSettings(btn){
  const pack=packForPreset();if(!pack?.packId){showMessage('danger','一式設定を保存できません','対象の一式が見つかりません。');return;}
  const body={outputFileNamePattern:String($('pack-output-pattern')?.value||'').trim()};
  if(!body.outputFileNamePattern){showMessage('warn','出力ファイル名を入力してください','使用できる変数は {packName}・{targetName}・{yyyyMMdd} です。');$('pack-output-pattern')?.focus();return;}
  if(!body.outputFileNamePattern.includes('{targetName}')){showMessage('warn','出力ファイル名に {targetName} を含めてください','含めないと本体と補足が同じファイル名になり、互いに上書きされます。');$('pack-output-pattern')?.focus();return;}
  await runBusy(btn,async()=>{try{
    const response=await api(`/api/v2/packs/${encodeURIComponent(pack.packId)}`,{method:'PATCH',body});
    // Pack output settings are part of the final-input fingerprint.  Do not
    // leave a custom pack's cached readiness marked built after the settings
    // response replaces state; invalidate the old request and await the
    // authoritative readiness endpoint before repainting Home/final.
    advanceFinalReadinessEpoch();
    state=normalizeStatePayload(response.state||await api('/api/state'));
    await loadFinalReadiness({render:false});
    renderAll();
    showMessage('ok','資料の仕上げ設定を保存しました','次回の提出用PDF出力から反映されます。');
  }catch(error){showMessage('danger','資料の仕上げ設定を保存できません',userFriendlyError(error.message),error.detail||error.stack||error.message);}});
}
function requiredRenderProfileVersion(source) {
  if (sourceTypeValue(source) === 'pdf') {
    const v = Number(state?.pdfImportProfileVersion || 0);
    return Number.isFinite(v) && v > 0 ? v : CURRENT_PDF_IMPORT_PROFILE_VERSION;
  }
  if (sourceTypeValue(source) === 'word') {
    const v = Number(state?.wordRenderProfileVersion || 0);
    return Number.isFinite(v) && v > 0 ? v : CURRENT_WORD_RENDER_PROFILE_VERSION;
  }
  if (sourceTypeValue(source) === 'powerpoint') {
    const v = Number(state?.powerPointRenderProfileVersion || 0);
    return Number.isFinite(v) && v > 0 ? v : CURRENT_POWERPOINT_RENDER_PROFILE_VERSION;
  }
  return currentRenderProfileVersion();
}

function closeConfirmModal(accepted=false) {
  const modal=$('confirm-modal');
  if(!modal||modal.classList.contains('hidden'))return;
  modal.classList.add('hidden');
  const resolve=confirmResolver,focusTarget=confirmReturnFocus;
  confirmResolver=null;confirmReturnFocus=null;
  if(focusTarget?.isConnected&&typeof focusTarget.focus==='function')focusTarget.focus();
  if(resolve)resolve(accepted);
}
// ファイル名を変えた・移動した原稿を、ページの並び順や出力先の振り分けを保ったまま
// 別のファイルへ結び直す。登録解除→再登録はページを丸ごと消してしまうため。
let relinkSourceId='';
async function openRelinkDialog(sourceId, trigger=null) {
  if(!sourceId)return;
  await runBusy(trigger,async()=>{
    const res=await api(`/api/v2/sources/relink-candidates?sourceId=${encodeURIComponent(sourceId)}`);
    const info=res?.result||{};
    const candidates=asArray(info.candidates);
    const list=$('relink-candidate');
    if(!candidates.length){
      showMessage('warn','付け替えられるファイルがありません',`資料フォルダーの直下に、まだ取り込んでいない同じ種類のファイルが見つかりません。ファイルを別の場所へ移した場合は、元のフォルダーに戻してからもう一度お試しください。`);
      return;
    }
    relinkSourceId=sourceId;
    setTextIfChanged($('relink-message'),`「${info.fileName||sourceId}」が見つかりません。どのファイルに付け替えますか。`);
    const chosen=candidates.find(c=>c.sameContent)||candidates[0];
    list.innerHTML=candidates.map(c=>`<label class="relink-candidate-row"><input type="radio" name="relink-candidate" value="${escapeAttr(c.relativePath)}"${c===chosen?' checked':''}><span>${escapeHtml(c.fileName||c.relativePath)}</span>${c.sameContent?'<small>中身が同じ</small>':''}</label>`).join('');
    updateRelinkNote(candidates);
    list.onchange=()=>updateRelinkNote(candidates);
    hideMessage();
    relinkReturnFocus=trigger;$('relink-modal').classList.remove('hidden');
    list.querySelector('input:checked')?.focus();
  });
}
function chosenRelinkPath(){return String($('relink-candidate')?.querySelector('input:checked')?.value||'');}
function updateRelinkNote(candidates) {
  const chosen=asArray(candidates).find(c=>String(c.relativePath)===chosenRelinkPath());
  setTextIfChanged($('relink-note'),chosen?.sameContent
    ? '中身が同じファイルです。名前が変わっただけなので、変換PDFを作り直す必要はありません。'
    : '中身が異なるファイルです。付け替えたあと、変換PDFの作成と提出用PDFの再出力が必要になります。ページの並び順と出力先はそのまま残ります。');
}
// ファイル名が毎月変わる運用だと、登録済みが全部「ファイルなし」になる。
// 1件ずつだと30件で90〜120クリックになるので、対応表を一度に見せて1回で確定する。
// 自動では確定しない。誤った対応付けは、提出物の中身そのものを誤らせるため。
let relinkBulkRows=[];
function missingWorkbooks(){return workbooksForActivePreset().filter(w=>String(w?.status||'')==='missing');}
function updateRelinkAllButton(){
  const btn=$('relink-all-btn'); if(!btn) return;
  const count=missingWorkbooks().length;
  btn.classList.toggle('hidden',count<2);
  btn.textContent=`見つからない${count}件をまとめて付け替える`;
}
async function openRelinkBulkDialog(trigger=null){
  const targets=missingWorkbooks();
  if(!targets.length) return;
  await runBusy(trigger,async()=>{
    const rows=[];
    for(const w of targets){
      const id=String(w?.workbookId||'');
      const res=await api(`/api/v2/sources/relink-candidates?sourceId=${encodeURIComponent(id)}`);
      const info=res?.result||{};
      rows.push({sourceId:id,fileName:String(info.fileName||id),candidates:asArray(info.candidates)});
    }
    relinkBulkRows=rows;
    const withCandidates=rows.filter(r=>r.candidates.length);
    if(!withCandidates.length){
      showMessage('warn','付け替えられるファイルがありません','資料フォルダーの直下に、まだ取り込んでいない同じ種類のファイルが見つかりません。ファイルを別の場所へ移した場合は、元のフォルダーに戻してからお試しください。');
      return;
    }
    setTextIfChanged($('relink-bulk-message'),`${withCandidates.length}件の対応を確認してください。そのままでよければ、下のボタンで一度に付け替えます。`);
    $('relink-bulk-list').innerHTML=rows.map((row,index)=>{
      if(!row.candidates.length){
        return `<div class="relink-bulk-row"><span class="relink-from">${escapeHtml(row.fileName)}</span><span class="caption">候補が見つかりません（このまま残します）</span></div>`;
      }
      const same=row.candidates.find(c=>c.sameContent);
      const options=row.candidates.map(c=>`<option value="${escapeAttr(c.relativePath)}"${same&&c.relativePath===same.relativePath?' selected':''}>${escapeHtml(c.fileName||c.relativePath)}${c.sameContent?'（中身が同じ）':''}</option>`).join('');
      return `<label class="relink-bulk-row"><span class="relink-from">${escapeHtml(row.fileName)}</span><select data-relink-bulk="${index}">${options}</select>${same?'<span class="relink-same">中身が同じ</span>':'<span class="caption">中身が異なります</span>'}</label>`;
    }).join('');
    hideMessage();
    relinkReturnFocus=trigger;$('relink-bulk-modal').classList.remove('hidden');
    $('relink-bulk-list').querySelector('select')?.focus();
  });
}
function isRelinkOpen(){return ['relink-modal','relink-bulk-modal'].some(id=>$(id)&&!$(id).classList.contains('hidden'));}
let relinkReturnFocus=null;
function returnRelinkFocus(){const target=relinkReturnFocus;relinkReturnFocus=null;if(target?.isConnected)target.focus();}
function closeRelinkBulkDialog(){if($('relink-bulk-modal')?.classList.contains('hidden'))return;queueMicrotask(returnRelinkFocus);$('relink-bulk-modal')?.classList.add('hidden');relinkBulkRows=[];}
async function submitRelinkBulk(btn){
  const selects=[...document.querySelectorAll('[data-relink-bulk]')];
  const plan=selects.map(sel=>({row:relinkBulkRows[Number(sel.dataset.relinkBulk)],relativePath:String(sel.value||'')})).filter(x=>x.row&&x.relativePath);
  if(!plan.length){closeRelinkBulkDialog();return;}
  await runBusy(btn,async()=>{
    let done=0,failed=0;
    for(const item of plan){
      try{await api('/api/v2/sources/relink',{method:'POST',body:{sourceId:item.row.sourceId,relativePath:item.relativePath}});done++;}
      catch{failed++;}
    }
    closeRelinkBulkDialog();
    await refresh();
    if(failed)showMessage('warn','一部を付け替えられませんでした',`${done}件を付け替え、${failed}件は失敗しました。残った行は個別に付け替えてください。`);
    else showMessage('ok','まとめて付け替えました',`${done}件の参照先を差し替えました。ページの並び順と出力先はそのままです。`);
  });
}
function closeRelinkDialog() { if($('relink-modal')?.classList.contains('hidden'))return;queueMicrotask(returnRelinkFocus);$('relink-modal')?.classList.add('hidden'); relinkSourceId=''; }
async function submitRelink(btn) {
  const relativePath=chosenRelinkPath();
  if(!relinkSourceId||!relativePath)return;
  const sourceId=relinkSourceId;
  await runBusy(btn,async()=>{
    const res=await api('/api/v2/sources/relink',{method:'POST',body:{sourceId,relativePath}});
    closeRelinkDialog();
    await refresh();
    const r=res?.result||{};
    showMessage('ok','原稿を付け替えました',r.sameContent
      ? `${r.fileName} に付け替えました。中身は同じなので、変換PDFはそのまま使えます。`
      : `${r.fileName} に付け替えました。ページの並び順と出力先はそのままです。変換PDFを作成し直してください。`);
  });
}
// check={label,checked,confirmLabelChecked} を渡すとチェック欄を出す。押した後のチェックの状態は
// confirmCheckState() で読む。チェックで押す内容が変わるときは、ボタンの文言も合わせて変える。
function confirmAction({title='操作を実行しますか？',message='',detail='',confirmLabel='実行する',danger=false,check=null}={}) {
  if(isConfirmModalOpen())closeConfirmModal(false);
  confirmReturnFocus=document.activeElement;
  $('confirm-title').textContent=title;
  $('confirm-message').textContent=message;
  const detailBox=$('confirm-detail');
  detailBox.textContent=detail||'';
  detailBox.classList.toggle('hidden',!detail);
  const accept=$('confirm-accept');
  const checkBox=$('confirm-check');
  const acceptLabel=()=>check&&checkBox?.checked&&check.confirmLabelChecked?String(check.confirmLabelChecked):confirmLabel;
  $('confirm-check-wrap')?.classList.toggle('hidden',!check);
  if($('confirm-check-label'))$('confirm-check-label').textContent=check?String(check.label||''):'';
  if(checkBox){checkBox.checked=!!check&&check.checked!==false;checkBox.onchange=check?()=>{accept.textContent=acceptLabel();}:null;}
  accept.textContent=acceptLabel();
  accept.className=`btn ${danger?'danger':'primary'}`;
  $('confirm-modal').classList.remove('hidden');
  requestAnimationFrame(()=>$('confirm-cancel')?.focus());
  return new Promise(resolve=>{confirmResolver=resolve;});
}
function confirmCheckState(){
  const wrap=$('confirm-check-wrap');
  return !!wrap&&!wrap.classList.contains('hidden')&&!!$('confirm-check')?.checked;
}

function closeAppMenu(focusButton=false){
  const popover=$('app-menu-popover'),button=$('app-menu-button');
  if(!popover||popover.classList.contains('hidden'))return;
  popover.classList.add('hidden');button?.setAttribute('aria-expanded','false');
  if(focusButton)button?.focus();
}
function appHasActiveWork(){
  return renderJobActive||!!activeRenderJobId||!!document.querySelector('.btn.busy');
}
async function requestAppShutdown(button){
  closeAppMenu();
  if(appHasActiveWork()){
    showMessage('warn','PDFを作成中は終了できません','作成が終わるか、「中止」を押してから終了してください。');
    return;
  }
  const accepted=await confirmAction({title:'ReportBinderを終了しますか？',message:'作ったPDFとページの並びは保存されています。',detail:'もう一度使うときは「資料をPDFにまとめる.cmd」を開くと、続きから再開できます。入力の途中の欄があれば、先に保存してください。',confirmLabel:'終了する'});
  if(!accepted)return;
  if(appHasActiveWork()){
    showMessage('warn','処理が開始されたため終了できません','実行中の処理が完了してから、もう一度終了してください。');
    return;
  }
  if(button){button.disabled=true;button.classList.add('busy');}
  try{
    await api('/api/shutdown',{method:'POST',body:{reason:'user-menu'},keepalive:true});
    document.body.classList.add('app-ended');
    const screen=$('shutdown-screen');screen?.classList.remove('hidden');screen?.focus();
  }catch(error){
    showMessage('danger','ReportBinderを終了できませんでした',userFriendlyError(error.message),error.detail||error.message);
    if(button){button.disabled=false;button.classList.remove('busy');}
  }
}

function findPackForManagement(packId) {
  const id=String(packId||'');
  return packAdminPacks.find(pack=>String(pack?.packId||'')===id)
    || asArray(state?.packs).find(pack=>String(pack?.packId||'')===id)
    || null;
}
function updatePackTemplateDescription() {
  const templateId=String($('pack-editor-template')?.value||'');
  const template=asArray(state?.packTemplates).find(item=>String(item?.templateId||'')===templateId);
  const description=$('pack-editor-template-description');if(description)description.textContent=String(template?.description||'Excel・Word・PowerPoint・PDFをまとめる一式です。');
}
function openPackEditor(mode='create',packId='') {
  const modal=$('pack-editor-modal');if(!modal)return;
  if(mode!=='rename'&&!configured()){
    setActiveView('excel');
    showMessage('warn','先に資料フォルダーを選んでください','フォルダーを選ぶと、フォルダー名の一式を自動で用意します。');
    setTimeout(()=>$('welcome-start-btn')?.focus(),0);
    return;
  }
  const pack=findPackForManagement(packId);
  if(mode==='rename'&&!pack){showMessage('warn','一式が見つかりません','一覧を読み込み直してください。');return;}
  packEditorMode=mode==='rename'?'rename':'create';packEditorPackId=packEditorMode==='rename'?String(pack.packId||''):'';packEditorReturnFocus=$('pack-menu-button')||document.activeElement;
  $('pack-editor-title').textContent=packEditorMode==='rename'?'一式の名前を変更':'今回まとめる一式に名前を付ける';
  $('pack-editor-description').textContent=packEditorMode==='rename'?'登録した原稿やページの順番はそのまま、表示する名前だけを変更します。':'会議名や提出先など、あとで見つけやすい名前を付けます。';
  const name=$('pack-editor-name');if(name)name.value=packEditorMode==='rename'?String(pack.displayName||''):'';
  const select=$('pack-editor-template');
  const templates=asArray(state?.packTemplates);
  const field=$('pack-editor-template-field');field?.classList.toggle('hidden',packEditorMode==='rename'||templates.length<=1);
  if(select){
    select.innerHTML=templates.map(template=>`<option value="${escapeAttr(template.templateId||'')}">${escapeHtml(template.displayName||template.templateId||'ひな形')}</option>`).join('');
    select.value=packEditorMode==='rename'?String(pack?.templateId||''):String(templates.find(template=>String(template.templateId)==='builtin-generic-department-pack')?.templateId||templates[0]?.templateId||'');
  }
  $('pack-editor-save').textContent=packEditorMode==='rename'?'名前を変更':'作成';updatePackTemplateDescription();
  closePackMenu();modal.classList.remove('hidden');requestAnimationFrame(()=>name?.focus());
}
function closePackEditor(returnFocus=true) {
  const modal=$('pack-editor-modal');if(!modal||modal.classList.contains('hidden'))return;
  modal.classList.add('hidden');const focus=packEditorReturnFocus;packEditorReturnFocus=null;packEditorPackId='';
  if(returnFocus&&focus?.isConnected&&typeof focus.focus==='function')focus.focus();
}
async function refreshPacksAfterMutation() {
  packAdminPacks=[];await refresh();await loadPackAdminPacks();renderPackSwitcher();
}
async function submitPackEditor(btn) {
  const name=String($('pack-editor-name')?.value||'').trim();
  if(!name){showMessage('warn','一式名を入力してください','用途が分かる名前を入力してください。');$('pack-editor-name')?.focus();return;}
  await runBusy(btn,async()=>{
    let response;
    if(packEditorMode==='rename')response=await api(`/api/v2/packs/${encodeURIComponent(packEditorPackId)}`,{method:'PATCH',body:{displayName:name}});
    else response=await api('/api/v2/packs',{method:'POST',body:{displayName:name,templateId:String($('pack-editor-template')?.value||'builtin-generic-department-pack')}});
    const createdName=String(response?.result?.displayName||name),wasRename=packEditorMode==='rename';
    closePackEditor(false);await refreshPacksAfterMutation();
    if(!wasRename&&response?.result?.packId)await applyPresetSelection(String(response.result.packId));
    if(!wasRename){setActiveView('excel');if(!availableFiles.length)await loadFilesSilently();renderAll();}
    showMessage('ok',wasRename?'名前を変更しました':'一式を作成しました',wasRename?`${createdName}として表示します。`:`「${createdName}」に入れる資料を選んでください。`);
  },false);
}
const templateManagerFieldIds=['template-name','template-description','template-source-excel','template-source-word','template-source-powerpoint','template-source-pdf','template-new-destination','template-output-pattern','template-block-stale','template-block-failed'];
function newTemplateTarget(){return {targetId:`output_${Date.now().toString(16).slice(-8)}`,displayName:'',required:false};}
function collectTemplateTargets(){return [...document.querySelectorAll('[data-template-target]')].map(row=>({targetId:String(row.querySelector('[data-target-id]')?.value||'').trim().toLowerCase(),displayName:String(row.querySelector('[data-target-name]')?.value||'').trim(),required:!!row.querySelector('[data-target-required]')?.checked}));}
function templateTargetOptions(selected='unassigned'){return `<option value="unassigned" ${selected==='unassigned'?'selected':''}>未振り分け</option>${collectTemplateTargets().filter(target=>target.targetId).map(target=>`<option value="${escapeAttr(target.targetId)}" ${selected===target.targetId?'selected':''}>${escapeHtml(target.displayName||target.targetId)}</option>`).join('')}`;}
function renderTemplateTargets(targets=[],readOnly=false){
  const box=$('template-targets-list');if(!box)return;const items=asArray(targets).length?asArray(targets):[{targetId:'main',displayName:'本体',required:true},{targetId:'appendix',displayName:'補足',required:false}];box.innerHTML=items.map((target,index)=>`<div class="template-target-row" data-template-target><label><span>出力先ID</span><input data-target-id type="text" maxlength="48" pattern="[a-z0-9][a-z0-9_\\-]*" value="${escapeAttr(target.targetId||'')}" ${readOnly?'disabled':''}></label><label><span>表示名</span><input data-target-name type="text" maxlength="60" value="${escapeAttr(target.displayName||'')}" ${readOnly?'disabled':''}></label><label class="template-check"><input data-target-required type="checkbox" ${target.required?'checked':''} ${readOnly?'disabled':''}> 必須</label><button class="btn ghost compact" type="button" data-remove-target ${readOnly||items.length<=1?'disabled':''}>削除</button></div>`).join('');
  box.querySelectorAll('[data-remove-target]').forEach((button,index)=>button.addEventListener('click',()=>{const requirements=collectTemplateRequirements(),destination=String($('template-new-destination')?.value||'unassigned'),next=collectTemplateTargets().filter((_,itemIndex)=>itemIndex!==index);renderTemplateTargets(next,false);renderTemplateDestinationOptions(destination);renderTemplateRequirements(requirements,false);}));
  box.querySelectorAll('[data-target-id],[data-target-name]').forEach(input=>input.addEventListener('change',()=>{const requirements=collectTemplateRequirements(),destination=String($('template-new-destination')?.value||'unassigned');renderTemplateDestinationOptions(destination);renderTemplateRequirements(requirements,readOnly);}));
}
function renderTemplateDestinationOptions(selected='unassigned'){const select=$('template-new-destination');if(select)select.innerHTML=templateTargetOptions(selected);}
function newTemplateRequirement(){return {requirementId:`requirement_${Date.now().toString(16)}${Math.random().toString(16).slice(2,8)}`,displayName:'',ownerDepartment:'',required:true,acceptedSourceTypes:['excel','word','powerpoint','pdf'],defaultTargetId:'unassigned',dueDate:''};}
function collectTemplateRequirements(){return [...document.querySelectorAll('[data-template-requirement]')].map(row=>({requirementId:String(row.dataset.templateRequirement||''),displayName:String(row.querySelector('[data-requirement-name]')?.value||'').trim(),ownerDepartment:String(row.querySelector('[data-requirement-owner]')?.value||'').trim(),required:!!row.querySelector('[data-requirement-required]')?.checked,acceptedSourceTypes:[...row.querySelectorAll('[data-requirement-type]:checked')].map(input=>String(input.value||'')),defaultTargetId:String(row.querySelector('[data-requirement-target]')?.value||'unassigned'),dueDate:String(row.querySelector('[data-requirement-due]')?.value||'')}));}
function renderTemplateRequirements(requirements=[],readOnly=false){
  const box=$('template-requirements-list');if(!box)return;const items=asArray(requirements);box.innerHTML=items.length?items.map((r,index)=>{const types=asArray(r.acceptedSourceTypes).map(String),id=String(r.requirementId||newTemplateRequirement().requirementId);return `<div class="template-requirement-row" data-template-requirement="${escapeAttr(id)}"><div class="template-requirement-head"><strong>必要原稿 ${index+1}</strong><button class="btn ghost compact" type="button" data-remove-requirement ${readOnly?'disabled':''}>削除</button></div><div class="template-manager-grid"><label><span>原稿名</span><input type="text" maxlength="120" value="${escapeAttr(r.displayName||'')}" data-requirement-name ${readOnly?'disabled':''}></label><label><span>担当部署</span><input type="text" maxlength="120" value="${escapeAttr(r.ownerDepartment||'')}" data-requirement-owner ${readOnly?'disabled':''}></label><label><span>期限</span><input type="date" value="${escapeAttr(r.dueDate||'')}" data-requirement-due ${readOnly?'disabled':''}></label><label><span>新規ページの配置</span><select data-requirement-target ${readOnly?'disabled':''}>${templateTargetOptions(String(r.defaultTargetId||'unassigned'))}</select></label></div><div class="template-inline-options"><label><input type="checkbox" data-requirement-required ${r.required!==false?'checked':''} ${readOnly?'disabled':''}> 必須</label>${['excel','word','powerpoint','pdf'].map(type=>`<label><input type="checkbox" value="${type}" data-requirement-type ${types.includes(type)?'checked':''} ${readOnly?'disabled':''}> ${{excel:'Excel',word:'Word',powerpoint:'PowerPoint',pdf:'PDF'}[type]}</label>`).join('')}</div></div>`;}).join(''):'<div class="template-requirements-empty">必要原稿は未設定です。必要に応じて追加してください。</div>';
  box.querySelectorAll('[data-remove-requirement]').forEach(button=>button.addEventListener('click',()=>{const current=collectTemplateRequirements();const id=String(button.closest('[data-template-requirement]')?.dataset.templateRequirement||'');renderTemplateRequirements(current.filter(item=>item.requirementId!==id),false);}));
}
function templateManagerSelected(){const id=String($('template-manager-select')?.value||'');return asArray(state?.packTemplates).find(item=>String(item?.templateId||'')===id)||null;}
function renderTemplateManagerSelect(selectedId=''){
  const select=$('template-manager-select');if(!select)return;
  const templates=asArray(state?.packTemplates);select.innerHTML=`<option value="">＋ 新しいひな形</option>${templates.map(t=>`<option value="${escapeAttr(t.templateId||'')}">${escapeHtml(t.displayName||t.templateId||'ひな形')}${t.builtIn?'（組み込み）':''}</option>`).join('')}`;
  select.value=templates.some(t=>String(t.templateId||'')===String(selectedId||''))?String(selectedId):'';populateTemplateManager();
}
function populateTemplateManager(){
  const t=templateManagerSelected(),builtIn=!!t?.builtIn,targets=asArray(t?.targets),rules=t?.rules||{},output=t?.output||{},sourceTypes=asArray(t?.acceptedSourceTypes).map(String);
  const setValue=(id,value)=>{const el=$(id);if(el)el.value=String(value??'');},setChecked=(id,value)=>{const el=$(id);if(el)el.checked=!!value;};
  setValue('template-name',t?.displayName||'');setValue('template-description',t?.description||'');setChecked('template-source-excel',t?sourceTypes.includes('excel'):true);setChecked('template-source-word',t?sourceTypes.includes('word'):true);setChecked('template-source-powerpoint',t?sourceTypes.includes('powerpoint'):true);setChecked('template-source-pdf',t?sourceTypes.includes('pdf'):true);
  renderTemplateTargets(targets,builtIn);renderTemplateDestinationOptions(rules.newItemDestination||'unassigned');setValue('template-output-pattern',output.fileNamePattern||'{packName}_{targetName}_{yyyyMMdd}.pdf');setChecked('template-block-stale',t?rules.blockBuildWhenRequiredSourceIsStale:true);setChecked('template-block-failed',t?rules.blockBuildWhenRequiredSourceFailed:true);
  renderTemplateRequirements(t?.sourceRequirements||[],builtIn);
  templateManagerFieldIds.forEach(id=>{const el=$(id);if(el)el.disabled=builtIn;});const save=$('template-manager-save'),remove=$('template-manager-delete'),duplicate=$('template-manager-duplicate'),exportButton=$('template-manager-export'),stateText=$('template-manager-state'),usageCount=t?asArray(packAdminPacks.length?packAdminPacks:state?.packs).filter(pack=>String(pack?.templateId||'')===String(t.templateId||'')).length:0;if(save){save.disabled=builtIn;save.textContent=t?'このひな形を保存':'ひな形を作成';}if(remove)remove.classList.toggle('hidden',!t||builtIn);if(duplicate)duplicate.classList.toggle('hidden',!t);if(exportButton)exportButton.classList.toggle('hidden',!t);if(stateText)stateText.textContent=builtIn?`組み込みひな形・使用中 ${usageCount}件。内容を基にする場合は「複製」を選んでください。`:(t?`バージョン ${Number(t.templateVersion||1)}・使用中 ${usageCount}件・変更は新しく作る一式から反映されます。`:'新しいひな形を作成します。');
  const addRequirement=$('template-add-requirement'),addTarget=$('template-add-target');if(addRequirement)addRequirement.disabled=builtIn;if(addTarget)addTarget.disabled=builtIn;
}
function openTemplateManager(){const modal=$('template-manager-modal');if(!modal)return;templateManagerReturnFocus=$('manage-pack-templates-btn')||document.activeElement;closePackMenu();modal.classList.remove('hidden');renderTemplateManagerSelect('');requestAnimationFrame(()=>$('template-name')?.focus());}
function closeTemplateManager(returnFocus=true){const modal=$('template-manager-modal');if(!modal||modal.classList.contains('hidden'))return;modal.classList.add('hidden');const focus=templateManagerReturnFocus;templateManagerReturnFocus=null;if(returnFocus&&focus?.isConnected&&typeof focus.focus==='function')focus.focus();}
function templateManagerRequest(){
  const acceptedSourceTypes=[['template-source-excel','excel'],['template-source-word','word'],['template-source-powerpoint','powerpoint'],['template-source-pdf','pdf']].filter(([id])=>!!$(id)?.checked).map(([,type])=>type);
  return {displayName:String($('template-name')?.value||'').trim(),description:String($('template-description')?.value||'').trim(),acceptedSourceTypes,sourceRequirements:collectTemplateRequirements(),targets:collectTemplateTargets(),rules:{newItemDestination:String($('template-new-destination')?.value||'unassigned'),retainManualOrder:true,blockBuildWhenRequiredSourceIsStale:!!$('template-block-stale')?.checked,blockBuildWhenRequiredSourceFailed:!!$('template-block-failed')?.checked},output:{fileNamePattern:String($('template-output-pattern')?.value||'').trim(),pageNumbering:'continuous',bookmarks:'from-items'}};
}
async function submitTemplateManager(btn){
  const body=templateManagerRequest(),selected=templateManagerSelected();if(!body.displayName){showMessage('warn','ひな形名を入力してください','用途が分かる名前を入力してください。');$('template-name')?.focus();return;}if(!body.acceptedSourceTypes.length){showMessage('warn','原稿形式を選んでください','Excel・Word・PowerPoint・PDFから1つ以上選択してください。');return;}
  const invalidTarget=body.targets.find(target=>!target.targetId||!target.displayName||!/^[a-z0-9][a-z0-9_-]{0,47}$/.test(target.targetId));if(!body.targets.length||invalidTarget||new Set(body.targets.map(target=>target.targetId)).size!==body.targets.length){showMessage('warn','出力先の設定を確認してください','出力先IDは英小文字・数字・ハイフン・アンダースコアで重複なく入力し、表示名も設定してください。');return;}const invalidRequirement=body.sourceRequirements.find(item=>!item.displayName||!item.acceptedSourceTypes.length);if(invalidRequirement){showMessage('warn','必要原稿の設定を確認してください','原稿名を入力し、扱う形式を1つ以上選択してください。');return;}
  await runBusy(btn,async()=>{const response=await api(selected?`/api/v2/pack-templates/${encodeURIComponent(selected.templateId)}`:'/api/v2/pack-templates',{method:selected?'PATCH':'POST',body});state.packTemplates=asArray(response.packTemplates);renderTemplateManagerSelect(String(response?.result?.templateId||''));showMessage('ok',selected?'ひな形を更新しました':'ひな形を作成しました','新しく作る一式で選択できます。');},false);
}
async function deleteManagedTemplate(btn){const selected=templateManagerSelected();if(!selected||selected.builtIn)return;const accepted=await confirmAction({title:'このひな形を削除しますか？',message:`「${selected.displayName||'ひな形'}」を削除します。`,detail:'このひな形からすでに作った一式は、そのまま使えます（原稿・ページの並び・出力先の設定は残ります）。削除すると、今後の一式作成でこのひな形を選べなくなり、必要原稿リストと出力条件の設定は元に戻せません。',confirmLabel:'削除',danger:true});if(!accepted)return;await runBusy(btn,async()=>{const response=await api(`/api/v2/pack-templates/${encodeURIComponent(selected.templateId)}`,{method:'DELETE'});state.packTemplates=asArray(response.packTemplates);renderTemplateManagerSelect('');showMessage('ok','ひな形を削除しました','一式作成時の一覧から削除しました。');},false);}
async function duplicateManagedTemplate(btn){const selected=templateManagerSelected();if(!selected)return;const body=templateManagerRequest();body.displayName=`${body.displayName||selected.displayName||'ひな形'}（コピー）`;await runBusy(btn,async()=>{const response=await api('/api/v2/pack-templates',{method:'POST',body});state.packTemplates=asArray(response.packTemplates);renderTemplateManagerSelect(String(response?.result?.templateId||''));showMessage('ok','ひな形を複製しました','用途に合わせて名前や必要原稿を編集できます。');},false);}
function exportManagedTemplate(){const selected=templateManagerSelected();if(!selected)return;const data=templateManagerRequest();data.templateSchemaVersion=1;const blob=new Blob([JSON.stringify(data,null,2)],{type:'application/json'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=`ReportBinder-template-${String(selected.displayName||'template').replace(/[\\/:*?"<>|]/g,'_')}.json`;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);showMessage('ok','ひな形をファイルに書き出しました','別のPCや利用者へ渡して読み込めます。');}
async function importManagedTemplateFile(file,btn){if(!file)return;try{const body=JSON.parse(await file.text());delete body.templateId;delete body.templateVersion;const response=await api('/api/v2/pack-templates',{method:'POST',body});state.packTemplates=asArray(response.packTemplates);renderTemplateManagerSelect(String(response?.result?.templateId||''));showMessage('ok','ひな形をファイルから読み込みました','内容を確認してから一式を作成してください。');}catch(error){showMessage('danger','ひな形を読み込めません',userFriendlyError(error.message),error.detail||error.message);}finally{if(btn)btn.value='';}}
async function duplicatePack(packId,btn) {
  const pack=findPackForManagement(packId);if(!pack)return;
  closePackMenu();
  // 複製されるのは設定だけで、登録した原稿もページの並びも引き継がない（仕様）。
  // 「先月と同じ体裁で今月分を」と考えて押すと、登録もページの振り分けも
  // 全部やり直しになる。押す前に、正しい進め方を示す。
  const accepted=await confirmAction({
    title:'設定だけを複製しますか？',
    message:`「${pack.displayName||'一式'}」の設定（必要な原稿の種類・出力先・ファイル名の付け方）だけをコピーした、空の一式を作ります。`,
    detail:'登録した原稿とページの並び順は引き継ぎません。毎月同じ資料をまとめるなら、複製せずに同じ一式を使い続けてください。ファイル名が変わった原稿は「別のファイルに付け替える」で差し替えると、ページの並びが残ります。',
    confirmLabel:'設定だけ複製する'});
  if(!accepted) return;
  await runBusy(btn,async()=>{const response=await api(`/api/v2/packs/${encodeURIComponent(packId)}/duplicate`,{method:'POST',body:{}});await refreshPacksAfterMutation();showMessage('ok','設定だけを複製しました',`${response?.result?.displayName||pack.displayName}を新しい一式として作成しました。原稿とページの並びは入っていません。`);},false);
}
async function archivePack(packId) {
  const pack=findPackForManagement(packId);if(!pack)return;
  closePackMenu();
  const accepted=await confirmAction({title:'一式をアーカイブしますか？',message:`「${pack.displayName||'一式'}」を通常の一覧から隠します。`,detail:'登録情報は削除されず、アーカイブ済み一覧から復元できます。',confirmLabel:'アーカイブ',danger:true});
  if(!accepted)return;
  await runBusy(null,async()=>{await api(`/api/v2/packs/${encodeURIComponent(packId)}/archive`,{method:'POST',body:{}});await refreshPacksAfterMutation();showMessage('ok','一式をアーカイブしました','必要になったら一式一覧から復元できます。');},false);
}
async function restorePack(packId,btn) {
  const pack=findPackForManagement(packId);if(!pack)return;
  closePackMenu();
  await runBusy(btn,async()=>{await api(`/api/v2/packs/${encodeURIComponent(packId)}/restore`,{method:'POST',body:{}});await refreshPacksAfterMutation();showMessage('ok','一式を復元しました',`${pack.displayName||'一式'}を通常の一覧へ戻しました。`);},false);
}
async function deletePack(packId,btn) {
  const pack=findPackForManagement(packId);if(!pack||!pack.archived)return;
  closePackMenu();
  const accepted=await confirmAction({title:'この一式を削除しますか？',message:`「${pack.displayName||'一式'}」の登録情報とページの並びを削除します。`,detail:'元のExcel・Word・PowerPoint・PDFと、提出フォルダーへ出力済みのPDFは削除しません。ReportBinder内の原稿登録、ページの並び、出力状態は元に戻せません。',confirmLabel:'一式を削除',danger:true});
  if(!accepted)return;
  await runBusy(btn,async()=>{const response=await api(`/api/v2/packs/${encodeURIComponent(packId)}`,{method:'DELETE'});packAdminPacks=[];await replaceStatePayload(response.state||await api('/api/state'));await loadPackAdminPacks();renderAll();const removed=response?.result||{};showMessage('ok','一式を削除しました',`登録原稿 ${Number(removed.removedWorkbookCount||0)}件、ページ ${Number(removed.removedPageCount||0)}件を一覧から削除しました。元ファイルは残っています。`);},false);
}
async function upgradePackTemplate(packId,btn){
  closePackMenu();
  try{
    const response=await api(`/api/v2/packs/${encodeURIComponent(packId)}/template-upgrade`),preview=response.preview||{},changes=asArray(preview.changes);
    if(!preview.updateAvailable){showMessage('ok','ひな形は最新です','この一式に適用できる更新はありません。');return;}
    const accepted=await confirmAction({title:'新しいひな形を適用しますか？',message:`${preview.packName||'一式'}を v${Number(preview.fromVersion||1)} から v${Number(preview.toVersion||1)} へ更新します。`,detail:[...changes.map(item=>`・${item}`),'','既存原稿とページの並びは保持され、提出用PDFは再出力が必要になります。'].join('\n'),confirmLabel:'ひな形を更新'});
    if(!accepted)return;
    await runBusy(btn,async()=>{await api(`/api/v2/packs/${encodeURIComponent(packId)}/template-upgrade`,{method:'POST',body:{}});await refreshPacksAfterMutation();showMessage('ok','ひな形を更新しました','必要原稿リストと出力条件を更新しました。既存の原稿・ページの並びは保持しています。');},false);
  }catch(error){showMessage('danger','ひな形を更新できません',userFriendlyError(error.message),error.detail||error.message);}
}
function handlePackMenuAction(event) {
  const select=event.target.closest('[data-pack-select]');if(select){void applyPresetSelection(select.dataset.packSelect);closePackMenu();return;}
  const unavailable=event.target.closest('[data-pack-unavailable]');if(unavailable){showMessage('warn','この一式は利用できません','アーカイブ済みの場合は復元してから選択してください。');return;}
  const action=event.target.closest('[data-pack-action]');if(!action)return;
  const packId=String(action.dataset.packId||'');
  if(action.dataset.packAction==='rename')openPackEditor('rename',packId);
  else if(action.dataset.packAction==='duplicate')void duplicatePack(packId,action);
  else if(action.dataset.packAction==='archive')void archivePack(packId);
  else if(action.dataset.packAction==='restore')void restorePack(packId,action);
  else if(action.dataset.packAction==='delete')void deletePack(packId,action);
  else if(action.dataset.packAction==='template-upgrade')void upgradePackTemplate(packId,action);
}

function syncPageBoardViewControls() {
  const thumbnail = $('page-view-thumbnail-btn');
  const detail = $('page-view-detail-btn');
  const spread = $('page-view-spread-btn');
  const pdf = $('page-view-pdf-btn');
  if (thumbnail) { thumbnail.classList.toggle('active', pageBoardView === 'thumbnail'); thumbnail.setAttribute('aria-pressed', String(pageBoardView === 'thumbnail')); }
  if (detail) { detail.classList.toggle('active', pageBoardView === 'detail'); detail.setAttribute('aria-pressed', String(pageBoardView === 'detail')); }
  if (spread) { spread.classList.toggle('active', pageBoardView === 'spread'); spread.setAttribute('aria-pressed', String(pageBoardView === 'spread')); }
  if (pdf) { pdf.classList.toggle('active', pageBoardView === 'pdf'); pdf.setAttribute('aria-pressed', String(pageBoardView === 'pdf')); }
  // 見開きでは、同じスライダーをマス1つの幅として使う。PDFイメージでは紙の幅として使う。
  const sizeControl = $('page-thumbnail-size-control');
  if (sizeControl) sizeControl.classList.toggle('hidden', pageBoardView === 'detail');
  applyPageThumbnailSize();
  syncPdfImagePaneControls();
}

function applyPageThumbnailSize(value=pageThumbnailSize) {
  pageThumbnailSize = Math.min(260,Math.max(150,Number(value)||190));
  document.documentElement.style.setProperty('--page-thumbnail-min',`${pageThumbnailSize}px`);
  const input=$('page-thumbnail-size'),label=$('page-thumbnail-size-label');
  if(input&&Number(input.value)!==pageThumbnailSize)input.value=String(pageThumbnailSize);
  if(label)label.textContent=pageThumbnailSize<=165?'小':pageThumbnailSize>=225?'大':'標準';
}

// 見るだけの表示（見開き・PDFイメージ）。ドラッグと Alt+矢印の並べ替えを止め、
// 並びは状態から読む。移動は「位置を指定して移動」（M）で行う。
function isReadOnlyBoardView(view=pageBoardView){return view==='spread'||view==='pdf';}
function setPageBoardView(view) {
  const next = view === 'detail' || view === 'spread' || view === 'pdf' ? view : 'thumbnail';
  if (pageBoardView === next) return;
  pageBoardView = next;
  try { sessionStorage.setItem('ReportBinderPageBoardView', pageBoardView); } catch {}
  lastPageBoardRenderSignature = '';
  syncPageBoardViewControls();
  renderPages();
}

function clonePageVolumes(volumes){return Object.fromEntries(Object.entries(volumes||{}).map(([key,ids])=>[key,[...asArray(ids).map(String)]]));}
function pageVolumeSnapshotsEqual(a,b){const left=clonePageVolumes(a),right=clonePageVolumes(b),keys=[...new Set([...Object.keys(left),...Object.keys(right)])].sort();return keys.every(key=>JSON.stringify(left[key]||[])===JSON.stringify(right[key]||[]));}
function trimPageLayoutHistory(stack){if(stack.length>PAGE_LAYOUT_HISTORY_LIMIT)stack.splice(0,stack.length-PAGE_LAYOUT_HISTORY_LIMIT);}
function clearPageLayoutHistory(){pageLayoutUndoStack=[];pageLayoutRedoStack=[];pageLayoutHistoryBusy=false;pendingPageLayoutUndo=null;pendingBoardSaveVolumes=null;if(boardSaveTimer){clearTimeout(boardSaveTimer);boardSaveTimer=null;}updateBulkSelectionLabel();}
function rememberPageLayoutUndo(label,volumes=null,afterVolumes=null){
  const before=clonePageVolumes(volumes||collectBoardVolumes()),after=clonePageVolumes(afterVolumes||collectBoardVolumes());if(!Object.values(before).some(ids=>ids.length)||pageVolumeSnapshotsEqual(before,after))return false;pageLayoutUndoStack.push({label:String(label||'ページの並びの変更'),before,after});trimPageLayoutHistory(pageLayoutUndoStack);pageLayoutRedoStack=[];updateBulkSelectionLabel();return true;
}
async function applyPageLayoutHistory(direction,btn=null){
  if(pageLayoutHistoryBusy||pageMutationBusy)return;
  pageLayoutHistoryBusy=true;pageMutationBusy=true;updateBulkSelectionLabel();
  let button=btn;
  try{
    if(pendingPageLayoutUndo){if(boardSaveTimer){clearTimeout(boardSaveTimer);boardSaveTimer=null;}const saved=await saveBoardOrder();if(!saved)return;}
    const savedBeforeHistory=await awaitBoardSave();if(!savedBeforeHistory)return;
    const redo=direction==='redo',source=redo?pageLayoutRedoStack:pageLayoutUndoStack,target=redo?pageLayoutUndoStack:pageLayoutRedoStack,entry=source[source.length-1];if(!entry)return;
    button=btn||$(redo?'page-layout-redo-btn':'page-layout-undo-btn');if(button){button.disabled=true;button.classList.add('busy');}
    setPageSaveStatus('saving','保存中');
    // まとめて追加した分は、直前のスナップショットへ戻す。そのあとページ名などを直していたら、それを消さないよう並びだけを戻す。
    const snapshotId=!redo&&entry.snapshotId&&entry.settings===pageSettingsSignature()?entry.snapshotId:'';
    try{const response=snapshotId?await layoutSnapshotRestoreRequest(snapshotId):await api('/api/v2/items/reorder',{method:'POST',body:pageApiBody({volumes:redo?entry.after:entry.before})});source.pop();target.push(entry);trimPageLayoutHistory(target);applyPageMutationResult(response);if(snapshotId)await refresh({authoritativeReadiness:true});setPageSaveStatus('saved','保存済み');selectedPages.clear();lastPageRangeAnchor='';syncPageSelectionUi();showMessage('ok',redo?'ページの並びをやり直しました':'ページの並びを元に戻しました',entry.label,null,[{label:redo?'元に戻す':'やり直す',handler:()=>redo?undoLastPageLayout():redoLastPageLayout()}],8000);}
    catch(error){setPageSaveStatus('error','保存できません');showMessage('danger',redo?'ページの並びをやり直せません':'ページの並びを元に戻せません',userFriendlyError(error.message),error.detail||error.stack||error.message);}
  }finally{pageLayoutHistoryBusy=false;pageMutationBusy=false;if(button)button.classList.remove('busy');updateBulkSelectionLabel();renderPageOverview();}
}
async function undoLastPageLayout(btn=null){return applyPageLayoutHistory('undo',btn);}
async function redoLastPageLayout(btn=null){return applyPageLayoutHistory('redo',btn);}

function renderVolumeLinks() {
  document.querySelectorAll('[data-final-volume]').forEach(card=>{
    const volume=String(card.dataset.finalVolume||''),a=card.querySelector('[data-final-open]'),publish=card.querySelector('[data-final-publish]'),r=volumeReadiness(volume);
    const available=!!(r.outputPdf && r.outputPdfExists);
    const publishable=available&&String(r.displayState||'')==='built';
    // Three equal-weight buttons side by side gave no clue what to do next.
    // Once the PDF exists, checking it is the next step, so it becomes the
    // primary action and moves to the front; re-outputting drops to tertiary.
    const fresh=available&&String(r.displayState||'')==='built';
    if(a){
      if(available){a.href='#';a.dataset.category=activePreset;setTextIfChanged(a,fresh?'完成したPDFを開く':'前に作ったPDFを開く');setClassIfChanged(a,fresh?'btn primary hero':'btn ghost');a.classList.remove('hidden');}
      else{a.removeAttribute('href');a.classList.add('hidden');}
    }
    const buildBtn=card.querySelector('[data-final-build]');
    // 止める問題があるカードでは、直すボタンだけを出す。押せない作成ボタンは並べない。
    // 前に作ったPDFを開いたままのときだけは、押せないことと、閉じたあとの確かめ直しを並べて見せる。
    const locked=!targetReadinessPending(r)&&targetItemCount(r)>0&&outputTargetLocked(volume,r)&&!asArray(r.blockers).some(blocker=>String(blocker?.code||'')!=='output-locked');
    const blocked=!locked&&!targetReadinessPending(r)&&(asArray(r.blockers).length>0||targetItemCount(r)===0),plan=activeTargetDefinitions().map(target=>({target,ready:volumeReadiness(targetVolume(target.targetId))})),together=finalBuildPlan(plan).all;
    // 作る冊子が1つなら、名前も「だけ」も付けない。何冊かあるときだけ、どの冊子かを名乗る。
    const several=plan.filter(entry=>targetItemCount(entry.ready)>0).length>1,pageTotal=Number(r.pageCount||0),pagesText=pageTotal?`（全 ${pageTotal} ページ）`:'';
    const building=!!buildBtn?.classList.contains('busy');
    if(buildBtn)setClassIfChanged(buildBtn,`${fresh?'btn ghost':together||locked?'btn secondary':'btn primary hero'}${blocked&&!building?' hidden':''}${building?' busy':''}`);
    setTextIfChanged(buildBtn,building&&activeFinalJobId?'作成しています':fresh?'作り直す':`${several?volumeLabel(volume):'提出用PDF'}を作成する${pagesText}`);
    if(buildBtn&&locked&&!building)buildBtn.disabled=true;
    const recheck=card.querySelector('[data-final-recheck]');if(recheck)setClassIfChanged(recheck,`btn ${fresh?'secondary':'primary'}${locked?'':' hidden'}${recheck.classList.contains('busy')?' busy':''}`);
    if(publish){publish.disabled=!publishable||!!activeFinalJobId;setClassIfChanged(publish,`btn secondary${publishable?'':' hidden'}`);}
    // 出力したPDFは別タブで見るだけでは掴めない。メールに添付する・共有フォルダーへ
    // 置くには実体が要るので、保存先そのものを画面に出し、フォルダーを開けるようにする。
    const pathBox=card.querySelector('[data-final-path]'),reveal=card.querySelector('[data-final-reveal]');
    if(pathBox){
      if(available){setHtmlIfChanged(pathBox,`<span class="final-path-label">保存先</span><span class="final-path-value" title="${escapeAttr(String(r.outputPdf||''))}">${escapeHtml(String(r.outputPdf||''))}</span>`);pathBox.classList.remove('hidden');}
      else{pathBox.classList.add('hidden');}
    }
    if(reveal){setClassIfChanged(reveal,`btn ${fresh?'secondary':'ghost'}${available?'':' hidden'}`);}
    // 変更点の入口。比べる版が2つ以上あるときだけ出し、1つだけなら理由を小さく出す。
    const changes=card.querySelector('[data-final-changes]'),changesNote=card.querySelector('[data-final-changes-note]');
    const entry=packChangeEntryState(volume,r,activePackIsBuiltIn(),finalArchivesState,String(activePackId||''));
    if(changes){changes.classList.toggle('hidden',!entry.show);setTextIfChanged(changes,entry.label);}
    if(changesNote)changesNote.classList.toggle('hidden',!entry.note);
    card.querySelector('[data-final-more]')?.classList.toggle('hidden',!publishable&&!entry.show);
    card.classList.toggle('has-output',fresh);
  });
  // まとめてコピーは、ページの入っている出力先がすべて最新で出力済みのときだけ出す。
  // 1冊でも古いまま混ぜると、共有側では新旧の組み合わせを見分けられない。
  const publishAll=$('publish-all-btn');
  if(publishAll){
    const withPages=activeTargetDefinitions().map(target=>volumeReadiness(targetVolume(target.targetId))).filter(r=>Number(r?.pageCount||0)>0);
    const ready=withPages.length>0&&withPages.every(r=>!!(r.outputPdf&&r.outputPdfExists)&&String(r.displayState||'')==='built');
    publishAll.disabled=!ready||!!activeFinalJobId;
    setClassIfChanged(publishAll,`btn secondary${ready?'':' hidden'}`);
    $('final-publish-disclosure')?.classList.toggle('hidden',!ready);
  }
}


function normalizeCategoryValue(value, name='') {
  const cat = String(value || '').trim().toLowerCase();
  if (['ecm','bod','dmm'].includes(cat)) return cat;
  const n = String(name || '').toUpperCase();
  if (n.includes('ECM')) return 'ecm';
  if (n.includes('BOD')) return 'bod';
  if (n.includes('DMM')) return 'dmm';
  return '';
}
function workbookCategoryValue(w) {
  return normalizeCategoryValue(w?.category, w?.fileName || w?.displayName || w?.relativePath || w?.workbookId || '');
}
function registeredCategoryPathKey(relativePath, category) {
  return `${normPath(relativePath)}|${String(category || '').toLowerCase()}`;
}
function getRegisteredByRelativePath() {
  const map = new Map();
  for (const w of asArray(state?.structure?.workbooks)) {
    const cat = workbookCategoryValue(w);
    if (cat) map.set(registeredCategoryPathKey(w.relativePath, cat), w);
  }
  return map;
}
function isXlsxFile(file) {
  const name = String(file?.fileName || file?.relativePath || '').toLowerCase();
  return name.endsWith('.xlsx') || name.endsWith('.xlsm');
}
function categoryMatchesName(name, preset = activePreset) {
  const n = String(name || '').toUpperCase();
  if (preset === 'ecm') return n.includes('ECM');
  if (preset === 'bod') return n.includes('BOD');
  if (preset === 'dmm') return n.includes('DMM');
  return false;
}
function presetMatches(file, preset) {
  const accepted = asArray(packForPreset(preset)?.acceptedSourceTypes).map(x => String(x || '').toLowerCase());
  return (accepted.length ? accepted : ['excel','word','powerpoint','pdf']).includes(sourceTypeValue(file));
}
function workbookMatchesPreset(w, preset = activePreset) {
  if(activePackId){
    const explicit=String(w?.packId||'');
    if(explicit)return explicit===String(activePackId);
    const active=activePackRecord();
    if(active?.category)return workbookCategoryValue(w)===String(active.category).toLowerCase();
  }
  const category = workbookCategoryValue(w);
  if (['ecm','bod','dmm'].includes(category)) return category === preset;
  return categoryMatchesName(w?.fileName || w?.displayName || w?.relativePath || w?.workbookId, preset);
}
function packForPreset(preset = activePreset) {
  const category = String(preset || '').toLowerCase();
  const packs = asArray(state?.packs);
  if (category === String(activePreset || '').toLowerCase() && activePackId) {
    const selected = packs.find(pack => String(pack?.packId || '') === activePackId);
    if (selected) return selected;
  }
  return packs.find(pack => String(pack?.category || '').toLowerCase() === category)
    || asArray(state?.packs).find(pack => String(pack?.packId || '').toLowerCase() === `pack_${category}`)
    || null;
}
function activePackRecord() { return packForPreset(activePreset); }
function activePackIsBuiltIn(){return !!String(activePackRecord()?.category||'');}
function pageApiBody(extra={}){
  const pack=activePackRecord();
  const packId=String(pack?.packId||activePackId||'');
  // 並べ替えAPIは画面全体の並びを絶対値で送るため、読み込んだ時点の配置指紋を
  // 添えてサーバーに照合させる。他のタブが先に保存していれば409で拒否される。
  const body=Object.assign({packId},extra);
  const base=activeLayoutFingerprint(packId);
  if(base)body.baseLayout=base;
  return body;
}
function activeLayoutFingerprint(packId){
  return String(state?.layoutFingerprints?.[String(packId||'')]||'');
}
function rememberLayoutFingerprint(packId,fingerprint){
  const id=String(packId||''),value=String(fingerprint||'');
  if(!id||!value||!state)return;
  if(!state.layoutFingerprints)state.layoutFingerprints={};
  state.layoutFingerprints[id]=value;
}
function reconcileActivePackSelection() {
  const workflowPacks = asArray(state?.packs).filter(pack => pack?.workflowAvailable && !pack?.archived);
  let selected = workflowPacks.find(pack => String(pack?.packId || '') === activePackId)
    || workflowPacks.find(pack => String(pack?.category || '').toLowerCase() === String(activePreset || '').toLowerCase())
    // 覚えていた一式が無いときは、作成順の先頭（＝最も古い）ではなく、最後に更新された
    // ものを選ぶ。古い一式に今月の原稿を積んでしまう事故を避けるため。
    || packsByRecency(workflowPacks)[0]
    || null;
  if (!selected) {
    activePackId='';activePreset='';
    rememberActivePack('');
    try { sessionStorage.removeItem('ReportBinderCategory'); } catch {}
    return null;
  }
  activePackId = String(selected.packId || '');
  activePreset = String(selected.category||'').toLowerCase();
  rememberActivePack(activePackId);
  try { sessionStorage.setItem('ReportBinderCategory', activePreset); } catch {}
  return selected;
}
function presetLabel(preset = activePreset) {
  return String(packForPreset(preset)?.displayName || '一式未作成');
}
function sourceTypeValue(source) {
  const explicit = String(source?.sourceType || '').trim().toLowerCase();
  if (explicit) return explicit;
  const path = String(source?.relativePath || source?.fileName || '').toLowerCase();
  if (path.endsWith('.xlsx') || path.endsWith('.xlsm') || path.endsWith('.xls')) return 'excel';
  if (path.endsWith('.docx') || path.endsWith('.doc')) return 'word';
  if (path.endsWith('.pptx')) return 'powerpoint';
  if (path.endsWith('.pdf')) return 'pdf';
  return 'file';
}
function sourceTypeLabel(source) {
  return ({excel:'Excel', word:'Word', powerpoint:'PowerPoint', pdf:'PDF', file:'ファイル'})[sourceTypeValue(source)] || 'ファイル';
}
function sourceTypeBadge(source) {
  const type = sourceTypeValue(source);
  return `<span class="source-type-badge ${escapeAttr(type)}">${escapeHtml(sourceTypeLabel(source))}</span>`;
}
function sourceIconId(source) { return ({excel:'i-file-excel',word:'i-file-word',powerpoint:'i-file-powerpoint',pdf:'i-file-pdf'})[sourceTypeValue(source)] || 'i-file-pdf'; }
function sourceUnitLabel(source) { return sourceTypeValue(source) === 'excel' ? 'シート' : sourceTypeValue(source)==='powerpoint'?'スライド':'ページ'; }
function sourceUnitReference(source, key) {
  const value = String(key || '');
  return sourceTypeValue(source) === 'excel' ? `シート ${value}` : sourceTypeValue(source)==='powerpoint'?`スライド ${value.replace(/^Slide\s+/i,'')}`:`ページ ${value.replace(/^Page\s+/i, '')}`;
}
function filesForActivePreset(files) {
  return asArray(files).filter(f => presetMatches(f, activePreset));
}
function workbooksForActivePreset(list = state?.structure?.workbooks) {
  return asArray(list).filter(w => workbookMatchesPreset(w, activePreset));
}
function pagesForActivePreset(list = state?.structure?.pages) {
  return asArray(list).filter(p => {
    const wb = getWorkbook(p.workbookId);
    return wb ? workbookMatchesPreset(wb, activePreset) : categoryMatchesName(p.workbookId || p.title || '', activePreset);
  });
}
function sheetNumberValue(sheetName) {
  const s = String(sheetName ?? '').trim();
  return /^\d+$/.test(s) ? Number(s) : Number.MAX_SAFE_INTEGER;
}
function fileOrderValue(name) {
  const m = String(name || '').match(/_(\d{1,4})_/);
  return m ? Number(m[1]) : Number.MAX_SAFE_INTEGER;
}
function strictNumericSheetName(name) { const raw=String(name ?? ''); return raw.length>0 && /^[0-9]+$/.test(raw) && !/[\r\n]/.test(raw); }
function numericSheetPageInfo(page) {
  const workbook=getWorkbook(page?.workbookId);
  if(sourceTypeValue(workbook)!=='excel')return {excel:false,numeric:false};
  const raw=String(page?.sheetName ?? '');
  return {excel:true,numeric:strictNumericSheetName(raw)&&page?.sheetHidden!==true,raw,canonical:raw.replace(/^0+/,'')||'0'};
}
function compareAsciiNumericText(left,right){
  if(left.length!==right.length)return left.length-right.length;
  if(left===right)return 0;
  return left<right?-1:1;
}
function compareNumericSheetPages(left,right){
  const a=numericSheetPageInfo(left),b=numericSheetPageInfo(right);
  const canonical=compareAsciiNumericText(a.canonical||'0',b.canonical||'0');
  if(canonical)return canonical;
  const af=fileOrderValue(getWorkbook(left?.workbookId)?.fileName||getWorkbook(left?.workbookId)?.displayName||left?.workbookId),bf=fileOrderValue(getWorkbook(right?.workbookId)?.fileName||getWorkbook(right?.workbookId)?.displayName||right?.workbookId);
  if(af!==bf)return af-bf;
  const file=String(getWorkbook(left?.workbookId)?.fileName||'').localeCompare(String(getWorkbook(right?.workbookId)?.fileName||''),'ja',{sensitivity:'base'});
  if(file)return file;
  const ai=Number(left?.sheetIndex),bi=Number(right?.sheetIndex);
  if(Number.isFinite(ai)&&Number.isFinite(bi)&&ai!==bi)return ai-bi;
  return resolvedPageId(left).localeCompare(resolvedPageId(right));
}
function fillExcelPageSlots(current,replacements){
  const pages=asArray(current),incoming=asArray(replacements),excelSlotIndexes=pages.map((page,index)=>({page,index})).filter(item=>numericSheetPageInfo(item.page).excel).map(item=>item.index),lastExcelSlot=excelSlotIndexes.length?excelSlotIndexes[excelSlotIndexes.length-1]:-1,result=[];
  let replacementIndex=0;
  pages.forEach((page,index)=>{
    if(numericSheetPageInfo(page).excel){
      if(replacementIndex<incoming.length)result.push(incoming[replacementIndex++]);
      if(index===lastExcelSlot)while(replacementIndex<incoming.length)result.push(incoming[replacementIndex++]);
    }else result.push(page);
  });
  if(lastExcelSlot<0)result.push(...incoming);
  return result;
}
function updateCategoryLabels() { /* category is always visible in the global header */ }

function updatePresetTabs() {
  reconcileActivePackSelection();
  renderPackSwitcher();
  updateCategoryLabels();
}
// 新しく使ったものから並べる。12か月分たまると、名前だけの同じ見た目の行が
// 12本並び、どれが今月のものか分からなくなる。
function packRecencyValue(pack){
  const raw=String(pack?.updatedAt||pack?.createdAt||'');
  const t=raw?Date.parse(raw):NaN;
  return Number.isFinite(t)?t:0;
}
function packsByRecency(packs){return asArray(packs).slice().sort((a,b)=>packRecencyValue(b)-packRecencyValue(a));}
function packMenuRow(pack, archived=false) {
  const id=String(pack?.packId||''),name=String(pack?.displayName||'名称未設定'),workflow=!!pack?.workflowAvailable;
  const active=!archived&&workflow&&id===activePackId;
  const when=packRecencyValue(pack)?`・最終更新 ${formatDateTime(pack?.updatedAt||pack?.createdAt)}`:'';
  const status=(archived?'アーカイブ済み':(workflow?(active?'利用中':'選択して使用'):'現在は利用できません'))+when;
  const selectAttrs=archived?'disabled':(workflow?`data-pack-select="${escapeAttr(id)}"`:`data-pack-unavailable="${escapeAttr(id)}"`);
  const archiveAction=!archived&&pack?.archivable?`<button class="danger" type="button" data-pack-action="archive" data-pack-id="${escapeAttr(id)}">アーカイブ</button>`:'';
  const restoreAction=archived?`<button type="button" data-pack-action="restore" data-pack-id="${escapeAttr(id)}">復元</button><button class="danger" type="button" data-pack-action="delete" data-pack-id="${escapeAttr(id)}">削除</button>`:'';
  const templateUpgrade=!archived&&pack?.templateUpdateAvailable?`<button class="attention" type="button" data-pack-action="template-upgrade" data-pack-id="${escapeAttr(id)}">ひな形更新</button>`:'';
  return `<div class="pack-menu-row" data-pack-row="${escapeAttr(id)}"><button class="pack-option${active?' active':''}" type="button" ${selectAttrs} ${active?'aria-current="true"':''}><span class="pack-option-marker" aria-hidden="true"></span><span class="pack-option-copy"><strong>${escapeHtml(name)}</strong><small>${escapeHtml(status)}${pack?.templateUpdateAvailable?`・ひな形 v${Number(pack.availableTemplateVersion||1)}あり`:''}</small></span></button><div class="pack-row-actions">${restoreAction}${templateUpgrade}<button type="button" data-pack-action="duplicate" data-pack-id="${escapeAttr(id)}">設定だけ複製</button><button type="button" data-pack-action="rename" data-pack-id="${escapeAttr(id)}">名前を変更</button>${archiveAction}</div></div>`;
}
function renderPackSwitcher() {
  const selected=activePackRecord();
  const label=$('active-pack-name'),button=$('pack-menu-button');
  if(label)label.textContent=String(selected?.displayName||(configured()?'名前を付ける':'未作成'));
  if(button)button.title=selected?String(selected.displayName||''):'';
  // フォルダーを選ぶ前は切り替える相手が無い。名札ごと出さない。
  document.querySelector('.pack-switcher')?.classList.toggle('hidden',!configured()&&!selected);
  if(button){button.disabled=!configured()&&!selected;button.classList.toggle('empty',!selected);button.setAttribute('aria-label',selected?`一式「${String(selected.displayName||'名称未設定')}」を切り替え・管理`:(configured()?'今回まとめる一式に名前を付ける':'資料フォルダーを選ぶと一式を用意します'));button.setAttribute('aria-haspopup',selected?'dialog':'true');}
  const all=packAdminPacks.length?packAdminPacks:asArray(state?.packs);
  // 新しく使ったものを上に。作成順のままだと、毎月増えるほど今月の一式が下へ沈む。
  const active=packsByRecency(all.filter(pack=>!pack?.archived)),archived=packsByRecency(all.filter(pack=>!!pack?.archived));
  const list=$('pack-menu-list');if(list)list.innerHTML=active.length?active.map(pack=>packMenuRow(pack,false)).join(''):'<div class="pack-menu-empty">使用できる一式がありません。</div>';
  const toggle=$('toggle-archived-packs');
  if(toggle){toggle.classList.toggle('hidden',archived.length===0);toggle.textContent=`アーカイブ済み（${archived.length}件）${archivedPacksExpanded?'を閉じる':'を表示'}`;toggle.setAttribute('aria-expanded',String(archivedPacksExpanded));}
  const archivedList=$('archived-pack-list');
  if(archivedList){archivedList.classList.toggle('hidden',!archivedPacksExpanded||archived.length===0);archivedList.innerHTML=archived.map(pack=>packMenuRow(pack,true)).join('');}
}
// Non-modal popovers must not linger behind the focus ring: if Tab (or a click)
// takes focus out of them, close them the same way an outside click does.
function closePopoverOnFocusOut(container, close){
  if(!container||container.dataset.focusOutBound==='1')return;
  container.dataset.focusOutBound='1';
  container.addEventListener('focusout',event=>{
    if(container.classList.contains('hidden'))return;
    const next=event.relatedTarget;
    if(next&&(container.contains(next)||next.getAttribute?.('aria-controls')===container.id))return;
    if(next===null)return; // focus left the document entirely; keep it open
    close(false);
  });
}
function focusFirstIn(container){
  if(!container)return;
  const target=container.querySelector('a[href],button:not([disabled]),input:not([disabled]),select:not([disabled]),[tabindex]:not([tabindex="-1"])');
  target?.focus();
}
function closePackMenu(returnFocus=false) {
  const menu=$('pack-menu'),button=$('pack-menu-button');if(!menu)return;
  menu.classList.add('hidden');button?.setAttribute('aria-expanded','false');
  if(returnFocus)button?.focus();
}
async function loadPackAdminPacks() {
  const response=await api('/api/v2/packs?includeArchived=true');
  packAdminPacks=asArray(response.packs);
  renderPackSwitcher();
  return packAdminPacks;
}
async function togglePackMenu() {
  const menu=$('pack-menu'),button=$('pack-menu-button');if(!menu||!button)return;
  if(!configured()){setActiveView('excel');setTimeout(()=>$('welcome-start-btn')?.focus(),0);return;}
  if(!activePackRecord()&&!asArray(state?.packs).length){openPackEditor('create');return;}
  if(!menu.classList.contains('hidden')){closePackMenu(true);return;}
  menu.classList.remove('hidden');button.setAttribute('aria-expanded','true');renderPackSwitcher();
  try{await loadPackAdminPacks();}catch(error){showMessage('danger','一式一覧を読み込めません',userFriendlyError(error.message),error.detail||error.message);}
  // role="dialog" + aria-modal announces "dialog" but focus stayed on the
  // trigger, so Tab walked straight past the menu into the page behind it.
  // Must run after loadPackAdminPacks(), which rebuilds the list innerHTML.
  if(!menu.classList.contains('hidden')){closePopoverOnFocusOut(menu,closePackMenu);focusFirstIn(menu);}
}
// サーバーは relativePath の文字列順（PowerShell の Sort-Object。「資料10」が「資料2」より前）で
// 返す。画面・検索の結果・Shift の範囲選択がどれもこの並びを使うので、ここで表示名の
// ふつうの名前順（ページ構成と同じ ja・数字は数として）にそろえる。選択の絞り込みが
// 選択1件ごとにこの関数を呼ぶので、options 付きの localeCompare（呼ぶたびに照合器を作る。
// 300件で約30倍遅い）ではなく照合器を1つ使い回す。
const unregisteredFileCollator=new Intl.Collator('ja',{numeric:true,sensitivity:'base'});
function compareUnregisteredFiles(a, b) {
  return unregisteredFileCollator.compare(fileDisplayName(a),fileDisplayName(b))
    || unregisteredFileCollator.compare(String(a?.relativePath||''),String(b?.relativePath||''))
    || String(a?.relativePath||'').localeCompare(String(b?.relativePath||''));
}
function visibleUnregisteredFiles(files) {
  const registered=new Set(workbooksForActivePreset().map(w=>String(w.relativePath||'').replace(/\\/g,'/').toLowerCase()));
  return filesForActivePreset(files).filter(f => !registered.has(String(f.relativePath||'').replace(/\\/g,'/').toLowerCase())).sort(compareUnregisteredFiles);
}

function capturePageBoardScroll() {
  const focusedRow=document.activeElement?.closest?.('.page-row');
  const focusedSpread=document.activeElement?.closest?.('#page-board .spread-cell,#page-board .pdf-image-sheet');
  const snap = {view: activeView, windowX: window.scrollX || 0, windowY: window.scrollY || 0, focusPageId:String(focusedRow?.dataset?.pageId||''), focusSpreadPageId:String(focusedSpread?.dataset?.pageId||''), focusSpreadPosition:String(focusedSpread?.dataset?.spreadPosition||focusedSpread?.dataset?.pdfImagePosition||''), wraps: {}};
  pageBoardLanes().forEach(tbody => {
    const volume = tbody.getAttribute('data-volume') || '';
    const wrap = tbody.closest('.table-wrap,.thumbnail-wrap');
    if (volume && wrap) snap.wraps[volume] = {top: wrap.scrollTop || 0, left: wrap.scrollLeft || 0};
  });
  return snap;
}
function restorePageBoardScroll(snap) {
  if (!snap) return;
  requestAnimationFrame(() => {
    // 描き直しを待つ間に別の手順へ移ったら、前の画面の位置を持ち込まない。
    if (snap.view !== activeView) return;
    for (const [volume, pos] of Object.entries(snap.wraps || {})) {
      const tbody = [...pageBoardLanes()].find(t => t.getAttribute('data-volume') === volume);
      const wrap = tbody?.closest?.('.table-wrap,.thumbnail-wrap');
      if (wrap) { wrap.scrollTop = pos.top || 0; wrap.scrollLeft = pos.left || 0; }
    }
    if (Number.isFinite(snap.windowY)) window.scrollTo(snap.windowX || 0, snap.windowY || 0);
    if(snap.focusSpreadPageId){const cells=[...document.querySelectorAll('#page-board .spread-cell,#page-board .pdf-image-sheet')].filter(cell=>String(cell.dataset.pageId||'')===snap.focusSpreadPageId);const focused=cells.find(cell=>String(cell.dataset.spreadPosition||cell.dataset.pdfImagePosition||'')===snap.focusSpreadPosition)||cells[0];if(focused){syncPageRovingTabIndex(focused);focused.focus({preventScroll:true});}}
    if(snap.focusPageId){const focused=[...document.querySelectorAll('.page-row')].find(row=>String(row.dataset.pageId||'')===snap.focusPageId&&!row.classList.contains('page-filter-hidden'));if(focused){syncPageRovingTabIndex(focused);focused.focus({preventScroll:true});}}
  });
}
function updateSelectionRange(values, selectedSet, clickedValue, checked, shiftKey, anchorValue) {
  const list = values.map(v => String(v || '')).filter(Boolean);
  const clicked = String(clickedValue || '');
  const currentIndex = list.indexOf(clicked);
  if (currentIndex >= 0 && shiftKey && anchorValue) {
    const anchorIndex = list.indexOf(String(anchorValue || ''));
    if (anchorIndex >= 0) {
      const from = Math.min(anchorIndex, currentIndex);
      const to = Math.max(anchorIndex, currentIndex);
      for (let i = from; i <= to; i++) {
        if (checked) selectedSet.add(list[i]); else selectedSet.delete(list[i]);
      }
      return clicked;
    }
  }
  if (checked) selectedSet.add(clicked); else selectedSet.delete(clicked);
  return clicked;
}
function syncTableSelectionUi(box, checkboxSelector, selectAllSelector, selectedSet, values) {
  if (!box) return;
  const list = values.map(v => String(v || '')).filter(Boolean);
  const allSelected = list.length > 0 && list.every(id => selectedSet.has(id));
  const someSelected = list.some(id => selectedSet.has(id));
  const selectAll = box.querySelector(selectAllSelector);
  if (selectAll) {
    selectAll.checked = allSelected;
    selectAll.indeterminate = someSelected && !allSelected;
  }
  box.querySelectorAll(checkboxSelector).forEach(ch => {
    const checked = selectedSet.has(String(ch.value || ''));
    ch.checked = checked;
    ch.closest('tr')?.classList.toggle('selected-row', checked);
  });
}
function visibleFileSelectionValues(files=availableFiles) {
  return visibleUnregisteredFiles(files).map(f => String(f.relativePath || '')).filter(Boolean);
}
function syncFileSelectionUi(files=availableFiles) {
  syncTableSelectionUi($('file-list'), '[data-file-check]', '[data-select-all-files]', selectedFiles, visibleFileSelectionValues(files));
  const count=selectedFiles.size,bar=$('file-context-bar'),label=$('file-context-count'),register=$('register-selected-btn'),clear=$('clear-selected-files-btn');
  if(bar)bar.classList.toggle('has-selection',count>0);
  if(label)label.textContent=`${count}件を選択中`;
  if(register){
    const busy=register.classList.contains('busy');
    register.disabled=count===0||renderJobActive||busy;
    setTextIfChanged(register,busy?(renderJobActive?renderJobProgressText():`資料を取り込み中（${registeringFileCount}件）`):count?`選んだ資料を取り込んでPDF化する（${count}件）`:'取り込む資料を選んでください');
  }
  if(clear)clear.disabled=count===0;
  // Excelが混じっているときだけ、どのシートを取り込むかを主ボタンの上で先に選べるようにする。
  const hasExcel=visibleUnregisteredFiles(files).some(f=>sourceTypeValue(f)==='excel');
  $('register-sheet-mode-field')?.classList.toggle('hidden',!hasExcel);
  syncIntakePrimaryButtons();
}
// 1画面に青い主ボタンは1つ。取り込む資料を選んでいる間は「取り込む」、無ければ
// PDFにしていない原稿の変換、それも済んでいれば「次へ」を主役にする。
function syncIntakePrimaryButtons(){
  // 主ボタンは1つだけ。直さないと進めない原稿があれば、その行のボタンが主役になる。
  const sources=workbooksForActivePreset(),recovering=sources.some(w=>String(w?.status||'')==='missing'||isNoNumericSheetsSource(w));
  const importing=configured()&&selectedFiles.size>0&&visibleUnregisteredFiles(availableFiles).length>0;
  const needsPdf=getWorkbookRenderTargetInfo().mode!=='none';
  setIntakeButtonRank($('register-selected-btn'),'large',!recovering&&(importing||!sources.length));
  setIntakeButtonRank($('render-selected-btn'),'',!recovering&&!importing&&needsPdf);
  setIntakeButtonRank($('source-next-pages'),'large',!recovering&&!importing&&!needsPdf);
}
function setIntakeButtonRank(button,size,primary){
  if(!button)return;
  button.classList.toggle('primary',primary);button.classList.toggle('secondary',!primary);
  if(size)button.classList.add(size);
}
function handleFileCheckboxToggle(ch, shiftKey=false) {
  lastFileRangeAnchor = updateSelectionRange(visibleFileSelectionValues(), selectedFiles, ch.value, ch.checked, shiftKey, lastFileRangeAnchor);
  syncFileSelectionUi();
}
function visibleWorkbookSelectionValues() {
  return workbooksForActivePreset().map(w => String(w.workbookId || '')).filter(Boolean);
}
function syncWorkbookSelectionUi() {
  syncTableSelectionUi($('workbook-list'), '[data-workbook-check]', '[data-select-all-workbooks]', selectedWorkbooks, visibleWorkbookSelectionValues());
  const count=selectedWorkbooks.size,bar=$('workbook-context-bar'),label=$('workbook-context-count'),render=$('render-selected-btn'),clear=$('clear-selected-workbooks-btn'),unregister=$('unregister-selected-btn');
  if(bar)bar.classList.toggle('has-selection',count>0);
  if(label)label.textContent=`${count}件を選択中`;
  if(render)render.disabled=count===0;
  if(clear)clear.disabled=count===0;
  if(unregister)unregister.disabled=count===0;
  if(count===0)bar?.querySelector('details')?.removeAttribute('open');
  updateRenderTargetUi();
}
function handleWorkbookCheckboxToggle(ch, shiftKey=false) {
  lastWorkbookRangeAnchor = updateSelectionRange(visibleWorkbookSelectionValues(), selectedWorkbooks, ch.value, ch.checked, shiftKey, lastWorkbookRangeAnchor);
  syncWorkbookSelectionUi();
}
function visiblePageSelectionValues() {
  // In focus mode every lane stays in the DOM so collectBoardVolumes() can
  // persist a complete order. Do not let "表示中をすべて選ぶ" select those
  // hidden lanes as well.
  // 見開きのマス・PDFイメージの紙は1シートが複数になるので、重ねて数えない。
  return [...new Set([...document.querySelectorAll('.page-row:not(.page-filter-hidden),#page-board .spread-cell:not(.spread-cell-dimmed),#page-board .pdf-image-sheet:not(.pdf-image-dimmed)')]
    .filter(row => !row.closest('.volume-panel.inactive-volume'))
    .map(row => String(row.getAttribute('data-page-id') || '')).filter(Boolean))];
}
function pageSelectionValuesForCard(card) {
  const volume=String(card?.closest?.('[data-volume]')?.getAttribute('data-volume')||'');
  if(!volume)return visiblePageSelectionValues();
  const lane=[...pageBoardLanes()].find(element=>String(element.getAttribute('data-volume')||'')===volume);
  return [...(lane?.querySelectorAll('.page-row:not(.page-filter-hidden)')||[]) ]
    .filter(row=>row.offsetParent!==null)
    .map(row=>String(row.getAttribute('data-page-id')||'')).filter(Boolean);
}
function syncPageSelectionUi() {
  updateBulkSelectionLabel();
  // 見開きのマスは1ページ（シート）が複数マスになる。同じシートのマスをまとめて選択表示する。
  document.querySelectorAll('#page-board .spread-cell,#page-board .pdf-image-sheet').forEach(cell => {
    const checked = selectedPages.has(String(cell.getAttribute('data-page-id') || ''));
    cell.classList.toggle('selected-row', checked);
    cell.setAttribute('aria-selected', String(checked));
  });
  document.querySelectorAll('.page-row').forEach(row => {
    const id = String(row.getAttribute('data-page-id') || '');
    const checked = selectedPages.has(id);
    row.classList.toggle('selected-row', checked);
    // サムネイルは role=option、詳細は表の行。どちらもフォーカス中に
    // Spaceで変わった選択状態を支援技術へ公開する。
    if(row.matches('tr,[role="option"]'))row.setAttribute('aria-selected',String(checked));
    else row.removeAttribute('aria-selected');
    const ch = row.querySelector('[data-page-check]');
    if (ch) ch.checked = checked;
  });
  document.querySelectorAll('[data-select-all-pages]').forEach(ch => {
    const volumeName = String(ch.dataset.selectAllPages || '');
    const tbody = [...document.querySelectorAll('tbody[data-volume]')].find(t => t.getAttribute('data-volume') === volumeName);
    const ids = tbody ? [...tbody.querySelectorAll('.page-row')].map(r => String(r.getAttribute('data-page-id') || '')).filter(Boolean) : [];
    const allSelected = ids.length > 0 && ids.every(id => selectedPages.has(id));
    const someSelected = ids.some(id => selectedPages.has(id));
    ch.checked = allSelected;
    ch.indeterminate = someSelected && !allSelected;
  });
  // 横パネルの選択強調（「全体」では最後に選んだページの出力先を出すので、出力先も変わりうる）。
  schedulePdfImagePaneRefresh();
}
function handlePageCheckboxToggle(ch, shiftKey=false) {
  lastPageRangeAnchor = updateSelectionRange(visiblePageSelectionValues(), selectedPages, ch.value, ch.checked, shiftKey, lastPageRangeAnchor);
  syncPageSelectionUi();
}
// Page cards follow the familiar Explorer/Finder selection model.  A plain
// click replaces the selection, Ctrl/Cmd toggles one item, and Shift extends
// from the last anchor.  Keep this separate from the detail-table checkbox
// path so the thumbnail itself is a large, forgiving target rather than a
// collection of tiny controls.
function handlePageCardSelection(card, event={}) {
  const id=String(card?.dataset?.pageId||'');
  if(!id)return;
  const values=pageSelectionValuesForCard(card);
  if(event.shiftKey){
    // File managers reserve Shift+click for range selection. Prevent the
    // browser from extending a native text range across card labels at the
    // same time, including a range that was started before this click.
    event.preventDefault?.();
    try{window.getSelection?.()?.removeAllRanges();}catch{}
    // Shift selects the range inclusively.  A missing anchor falls back to a
    // single selection instead of selecting an arbitrary first page.
    const anchor=lastPageRangeAnchor||id;
    const list=values.map(String),from=list.indexOf(anchor),to=list.indexOf(id);
    const anchorRow=[...document.querySelectorAll('.page-row')].find(row=>String(row.getAttribute('data-page-id')||'')===anchor&&row.offsetParent!==null);
    const sameLane=anchorRow&&card.closest('[data-volume]')===anchorRow.closest('[data-volume]');
    if(from>=0&&to>=0&&sameLane){
      selectedPages.clear();
      for(let i=Math.min(from,to);i<=Math.max(from,to);i++)selectedPages.add(list[i]);
      lastPageRangeAnchor=id;
    }else{selectedPages.clear();selectedPages.add(id);lastPageRangeAnchor=id;}
  }else if(event.ctrlKey||event.metaKey){
    if(selectedPages.has(id))selectedPages.delete(id);else selectedPages.add(id);
    lastPageRangeAnchor=id;
  }else{
    selectedPages.clear();selectedPages.add(id);lastPageRangeAnchor=id;
  }
  syncPageSelectionUi();
  // File-list clicks move both selection and keyboard focus. Otherwise Enter
  // or F2 would still act on the previously focused card.
  syncPageRovingTabIndex(card);
  try{card.focus({preventScroll:true});}catch{card.focus?.();}
}
function currentFilteredFileSelectionValues() {
  const query = String(fileFilterText || '').trim().toLowerCase();
  return visibleUnregisteredFiles(availableFiles)
    .filter(f => !query || `${fileDisplayName(f)} ${f.relativePath || ''}`.toLowerCase().includes(query))
    .map(f => String(f.relativePath || ''))
    .filter(Boolean);
}
function selectVisibleFiles() {
  const values = currentFilteredFileSelectionValues();
  values.forEach(id => selectedFiles.add(id));
  lastFileRangeAnchor = values[values.length - 1] || '';
  syncFileSelectionUi();
  renderFileList(availableFiles);
}
function clearVisibleFilesSelection() {
  currentFilteredFileSelectionValues().forEach(id => selectedFiles.delete(id));
  lastFileRangeAnchor = '';
  syncFileSelectionUi();
  renderFileList(availableFiles);
}
function clearWorkbookSelection() {
  selectedWorkbooks.clear();
  lastWorkbookRangeAnchor = '';
  syncWorkbookSelectionUi();
}
function checkedWorkbookIdsFromUi() {
  const visible = new Set(visibleWorkbookSelectionValues());
  return [...document.querySelectorAll('#workbook-list [data-workbook-check]:checked')]
    .map(ch => String(ch.value || '').trim())
    .filter(id => id && visible.has(id));
}
function normalizeWorkbookIdListForActivePreset(ids) {
  const visible = new Set(visibleWorkbookSelectionValues());
  const out = [];
  const seen = new Set();
  for (const raw of asArray(ids)) {
    const id = String(raw || '').trim();
    if (!id || seen.has(id) || !visible.has(id)) continue;
    seen.add(id);
    out.push(id);
  }
  return out;
}
function selectAllActivePages() {
  const ids = visiblePageSelectionValues();
  ids.forEach(id => selectedPages.add(id));
  lastPageRangeAnchor = ids[ids.length - 1] || '';
  syncPageSelectionUi();
  if (!ids.length) showMessage('warn', 'ページがありません', '資料を取り込んでPDFにすると、ページが並びます。');
}
function clearActivePageSelection() {
  pagesForActivePreset().map(p => resolvedPageId(p)).filter(Boolean).forEach(id => selectedPages.delete(id));
  lastPageRangeAnchor = '';
  syncPageSelectionUi();renderPageOverview();
}

async function moveSelectedPagesToVolume(volume, btn) {
  await movePageIdsToVolume([...selectedPages], volume, btn);
}
// Shared by the 移動先 buttons and by dropping a drag onto a volume tab, so both
// routes produce the same reorder request, undo entry and toast.
async function movePageIdsToVolume(pageIds, volume, btn, position=null) {
  const target=String(volume||'');const ids=asArray(pageIds).map(String).filter(id=>!!getPage(id));
  if(!ids.length){showMessage('warn','ページを選択してください','移動するカードをクリックして選んでください。');return;}
  if(!(await waitForQueuedPageLayoutMutation()))return;
  pageMutationBusy=true;
  updateBulkSelectionLabel();
  try{
  await runBusy(btn,async()=>{
    // 見開きのマス・PDFイメージの紙は並びの読み取り元ではない。Undo の before は状態から読む。
    const beforeVolumes=isReadOnlyBoardView()?pageVolumesFromState():collectBoardVolumes();
    const first=activeTargetVolumes()[0]||mainVolume();let volumes=Object.fromEntries([...activeTargetVolumes(),'none'].map(key=>[key,[]]));
    const activePages=pagesForActivePreset();
    for(const p of [...activePages].sort(compositionPageComparator(activePages))){const id=resolvedPageId(p);if(!id)continue;const v=(p.enabled===false||String(p.volume||first)==='none')?'none':String(p.volume||first);if(!volumes[v])volumes[v]=[];volumes[v].push(id);}
    const plan=planPageMove(volumes,ids,target,position);
    if(!plan.ok){showMessage('warn','移動先の位置を指定し直してください',plan.maxPosition?`${assignmentVolumeLabel(target)}の1〜${plan.maxPosition}番目を指定してください。`:'移動先がありません。');return;}
    volumes=plan.volumes;ids.splice(0,ids.length,...plan.movedIds);
    setPageSaveStatus('saving','保存中');
    try{
      const response=await api('/api/v2/items/reorder',{method:'POST',body:pageApiBody({volumes})});
      applyPageMutationResult(response);setPageSaveStatus('saved','保存済み');rememberPageLayoutUndo(`${ids.length}ページの移動`,beforeVolumes);
      // Moving files to another folder shows that destination. Do the same for
      // a focused lane so the moved cards remain visible (and are the only
      // selected cards) without reviving any hidden selection.
      if(activePageVolume!=='all'&&target!==activePageVolume){activePageVolume=target;pageVolumeAutoPicked=true;try{sessionStorage.setItem('ReportBinderActivePageVolume',activePageVolume);}catch{}}
      selectedPages=new Set(ids);lastPageRangeAnchor=ids[ids.length-1]||'';lastPageBoardRenderSignature='';renderPages();syncPageSelectionUi();
      const movedRow=[...document.querySelectorAll('.page-row:not(.page-filter-hidden)')].find(row=>ids.includes(String(row.dataset.pageId||''))&&row.offsetParent!==null);
      if(movedRow){syncPageRovingTabIndex(movedRow);try{movedRow.focus({preventScroll:true});}catch{movedRow.focus?.();}}
    }catch(error){setPageSaveStatus('error','保存できません');throw error;}
    showMessage('ok','ページの並びを保存しました',`${ids.length}ページを${assignmentVolumeLabel(target)}へ移動しました。`,null,[{label:'元に戻す',handler:()=>undoLastPageLayout()},{label:'次へ：提出用PDFをつくる',view:'final'}],8000);
  });
  }finally{pageMutationBusy=false;updateBulkSelectionLabel();}
  syncPageSelectionUi();renderPageOverview();
}

async function loadFiles(btn) {
  if (!configured()) {
    showMessage('warn', '資料フォルダーを選んでください', 'フォルダーを選ぶと、中の資料が並びます。');
    return [];
  }
  await runBusy(btn, async () => {
    const data = await api('/api/submission-files');
    availableFiles = asArray(data.files);
    availableFilesScannedAt = String(data.scannedAt || '');
    selectedFiles = new Set([...selectedFiles].filter(r => visibleUnregisteredFiles(availableFiles).some(f => normPath(f.relativePath) === normPath(r))));
    renderFileList(availableFiles);
    renderFolderOverview();
    renderDashboardOverview();
    showMessage(availableFiles.length ? 'ok' : 'warn', availableFiles.length ? '資料の一覧を更新しました' : '取り込める資料が見つかりません', '資料フォルダーの直下にあるExcel・Word・PowerPoint・PDFを表示しています。');
  }, false);
  return availableFiles;
}
function syncSourcePanelDensity() {
  const grid=document.querySelector('.excel-grid'),unregisteredCard=document.querySelector('.unregistered-card'),registeredCard=document.querySelector('.registered-card');
  if(!grid||!unregisteredCard||!registeredCard)return;
  const unregisteredCount=configured()?visibleUnregisteredFiles(availableFiles).length:0;
  const registeredCount=workbooksForActivePreset().length;
  const showUnregistered=unregisteredCount>0||registeredCount===0;
  const showRegistered=registeredCount>0;
  unregisteredCard.classList.toggle('hidden',!showUnregistered);
  registeredCard.classList.toggle('hidden',!showRegistered);
  grid.classList.toggle('single-panel',showUnregistered!==showRegistered);
  // 読める資料が1件も無いときは、押せない主ボタンや空の絞り込み欄を出さない。
  unregisteredCard.classList.toggle('nothing-to-import',unregisteredCount===0);
  updateRelinkAllButton();
  const needsPdf=workbooksForActivePreset().some(workbook=>!isLatestPdfWorkbook(workbook));
  $('source-next-action')?.classList.toggle('hidden',registeredCount===0||needsPdf);
  syncIntakePrimaryButtons();
}
// 初めて見えた資料は、すべて選んだ状態で出す。利用者が外したチェックは、同じ一式・同じ
// フォルダーを見ている間は戻さない。
let seenFileScope='';
let seenFileChoices=new Set();
let autoSelectedFiles=new Set();
function selectNewlySeenFiles(selectable){
  const scope=`${activePackId}|${state?.paths?.submissionDir||''}`;
  if(scope!==seenFileScope){seenFileScope=scope;seenFileChoices=new Set();autoSelectedFiles=new Set();}
  // 見つからない原稿があるときは、名前を変えただけのファイルを別の原稿として取り込みやすい。自動では選ばない。
  if(missingWorkbooks().length)return;
  for(const f of selectable){
    const rel=String(f.relativePath||'');if(!rel)continue;
    // 読み取れないファイルは自動で選ばない。見たことにもせず、使用中でなくなったら選ぶ。
    // 本人が付けたチェックは外さない。
    if(String(f.lockStatus||'')==='locked'){
      if(autoSelectedFiles.delete(rel)&&selectedFiles.delete(rel))seenFileChoices.delete(rel);
      continue;
    }
    if(seenFileChoices.has(rel))continue;
    seenFileChoices.add(rel);autoSelectedFiles.add(rel);selectedFiles.add(rel);
  }
}
let registerSheetMode='numeric-only';
let registeringFileCount=0;
function formatFileSize(bytes){
  const size=Number(bytes);if(!Number.isFinite(size)||size<=0)return '';
  return size>=1024*1024?`${(size/1024/1024).toFixed(1)} MB`:`${Math.max(1,Math.round(size/1024))} KB`;
}
function lockHintHtml(entry){
  const lock=String(entry?.lockStatus||'');
  if(!['open-in-app','locked'].includes(lock))return '';
  const hint=String(entry?.humanHint||'')||(lock==='locked'?'ほかの人が使用中のため、いまは読み取れません。閉じてもらってから取り込んでください。':'アプリで開かれています。保存して閉じると、最新の内容で取り込めます。');
  return `<div class="lock-hint">${badge(lock==='locked'?'ロック中':'使用中','attention')}<span>${escapeHtml(hint)}</span></div>`;
}
function renderFileList(files) {
  queueMicrotask(syncSourcePanelDensity);
  const box = $('file-list');
  if (!box) return;
  updatePresetTabs();
  if (!configured()) {
    box.className = 'table-shell empty-state';
    box.textContent = '先に資料フォルダーを選んでください。';
    setFileSelectionSummary(0, 0);
    return;
  }
  const query = String(fileFilterText || '').trim().toLowerCase();
  const allSelectable = visibleUnregisteredFiles(files);
  selectNewlySeenFiles(allSelectable);
  const selectable = query
    ? allSelectable.filter(f => `${fileDisplayName(f)} ${f.relativePath || ''}`.toLowerCase().includes(query))
    : allSelectable;
  const selectedCount = () => [...selectedFiles].filter(id => allSelectable.some(f => String(f.relativePath || '') === id)).length;
  if (!selectable.length) {
    box.className = 'table-shell empty-state';
    // 「未登録の原稿はありません。」は3つの別の状況で出ていた: 全部登録済み、
    // フォルダー直下に対応形式が無い、一式の受け入れ形式で弾かれた。
    // どれも「作業完了」と読めるため、原因に気付けず黙って先へ進んでしまう。
    // files.length をそのまま数えると、壊れた応答の1件を「フォルダーには1件あります」と
    // 言ってしまい、0件のときだけ出る案内へ行けない。実体のある行だけを数える。
    const foundCount = asArray(files).filter(f => String(f?.relativePath || '').trim()).length;
    box.innerHTML = allSelectable.length
      ? '<div><strong>絞り込みに合う資料はありません。</strong></div><div class="subtext">ファイル名の一部だけにするか、入力を消してください。</div>'
      : (foundCount
        ? `<div><strong>この一式に取り込める資料はありません。</strong></div><div class="subtext">フォルダーの直下には ${foundCount} 件ありますが、すべて取り込み済みか、この一式が受け付けない形式です。対応する形式は .xlsx / .xlsm / .docx / .pptx / .pdf です。サブフォルダーの中は探しません。</div>`
        : '<div><strong>このフォルダーの直下に、取り込める資料が見つかりません。</strong></div><div class="subtext">対応する形式は .xlsx / .xlsm / .docx / .pptx / .pdf です。サブフォルダーの中は探しません。資料をこのフォルダーに入れて「フォルダー内を再確認」を押すか、「フォルダーを変更」で選び直してください。</div>');
    if (!allSelectable.length) { selectedFiles.clear(); lastFileRangeAnchor = ''; }
    setFileSelectionSummary(allSelectable.length, selectedCount());
    syncFileSelectionUi(files);
    return;
  }
  selectedFiles = new Set([...selectedFiles].filter(id => allSelectable.some(f => String(f.relativePath || '') === id)));
  const allSelected = selectable.length > 0 && selectable.every(f => selectedFiles.has(String(f.relativePath || '')));
  const someSelected = selectable.some(f => selectedFiles.has(String(f.relativePath || '')));
  box.className = 'table-shell';
  box.innerHTML = `<table class="data-table file-table">
    <thead><tr><th class="check-col"><label class="check-tap"><input type="checkbox" data-select-all-files ${allSelected ? 'checked' : ''} aria-label="表示中の資料をすべて選択"></label></th><th>すべて選ぶ</th></tr></thead>
    <tbody>${selectable.map(f => {
      const rel = String(f.relativePath || '');
      const checked = selectedFiles.has(rel);
      const displayName = fileDisplayName(f);
      const detail = normPath(rel) !== normPath(displayName) ? `<div class="subtext">${escapeHtml(rel)}</div>` : '';
      const modified = formatSubmissionFileModifiedAt(f);
      return `<tr data-file-row class="${checked ? 'selected-row' : ''}">
        <td class="check-col"><input type="checkbox" data-file-check value="${escapeAttr(rel)}" ${checked ? 'checked' : ''} aria-label="${escapeAttr(displayName)}を選択"></td>
        <td><div class="source-name-line"><strong title="${escapeAttr(displayName)}">${escapeHtml(displayName)}</strong></div>${detail}<div class="file-meta" title="原稿ファイルの最終保存日時：${escapeAttr(modified)}">${sourceTypeBadge(f)}${formatFileSize(f.size)?` · ${escapeHtml(formatFileSize(f.size))}`:''}</div>${lockHintHtml(f)}</td>
      </tr>`;
    }).join('')}</tbody>
  </table>`;
  setFileSelectionSummary(allSelectable.length, selectedCount());
  syncFileSelectionUi(files);
  const selectAll = box.querySelector('[data-select-all-files]');
  if (selectAll) {
    selectAll.indeterminate = someSelected && !allSelected;
    selectAll.addEventListener('change', (e) => {
      if (e.target.checked) {
        for (const f of selectable) selectedFiles.add(String(f.relativePath || ''));
      } else {
        for (const f of selectable) selectedFiles.delete(String(f.relativePath || ''));
      }
      lastFileRangeAnchor = '';
      syncFileSelectionUi(files);
      renderFileList(files);
    });
  }
  box.querySelectorAll('[data-file-check]').forEach(ch => ch.addEventListener('click', (e) => {
    e.stopPropagation();
    handleFileCheckboxToggle(ch, e.shiftKey);
    renderFileList(files);
  }));
  box.querySelectorAll('[data-file-row]').forEach(row => row.addEventListener('click', (e) => {
    if (e.target.closest('input, button, a, select, textarea')) return;
    const ch = row.querySelector('[data-file-check]');
    if (!ch) return;
    ch.checked = !ch.checked;
    handleFileCheckboxToggle(ch, e.shiftKey);
    renderFileList(files);
  }));
}
async function applyPresetSelection(presetOrButton) {
  // Switching packs mid-job made the finishing job apply its results (selection,
  // highlights, progress counts) to whichever pack happened to be active.
  if(renderJobActive||activeFinalJobId){showMessage('warn','処理中は一式を切り替えられません','PDFの作成が終わってから切り替えてください。中止する場合は進捗パネルの「中止」を押してください。');return;}
  const requested=typeof presetOrButton==='string'?presetOrButton:(presetOrButton?.dataset?.packSelect||presetOrButton?.dataset?.preset||activePackId||activePreset);
  const pack=asArray(state?.packs).find(item=>String(item?.packId||'')===String(requested))
    || asArray(state?.packs).find(item=>String(item?.category||'').toLowerCase()===String(requested||'').toLowerCase());
  if(!pack?.workflowAvailable){showMessage('warn','この一式は利用できません','アーカイブ済みの場合は復元してから選択してください。');return;}
  const preset=String(pack.category||'').toLowerCase();
  const nextPackId=String(pack.packId||'');const presetChanged=preset!==activePreset||nextPackId!==activePackId;
  if(presetChanged){
    // A queued save belongs to the currently active pack. Do not switch the
    // state container while that response can still arrive and be applied.
    if(pendingPageLayoutUndo||pendingBoardSaveVolumes){if(boardSaveTimer){clearTimeout(boardSaveTimer);boardSaveTimer=null;}if(!(await saveBoardOrder())){showMessage('warn','一式を切り替えられません','ページの並びを保存できなかったため、内容を確認してからもう一度切り替えてください。');return;}}
    const saved=await awaitBoardSave();
    if(!saved){showMessage('warn','一式を切り替えられません','ページの並びを保存できなかったため、内容を確認してからもう一度切り替えてください。');return;}
  }
  activePreset=preset;activePackId=nextPackId;rememberActivePack(activePackId);try{sessionStorage.setItem('ReportBinderCategory',activePreset);}catch{}
  seenFileScope='';selectedFiles.clear();selectedWorkbooks.clear();selectedPages.clear();lastFileRangeAnchor='';lastWorkbookRangeAnchor='';lastPageRangeAnchor='';lastPageBoardRenderSignature='';
  if(presetChanged){clearPageLayoutHistory();clearPageDocumentCache();}else updateBulkSelectionLabel();pageVolumeCollapseOverrides.clear();
  if(configured()&&!availableFiles.length)await loadFilesSilently();
  if(activeView==='history'){
    historyPanelsInitialized=false;
    snapshotHistoryLoadSerial++;
  }
  if(activeView==='final'&&presetChanged){packReviewState=null;void loadPackReview();}
  renderAll();
}

async function registerSelected(btn) {
  const rels=[...selectedFiles];if(!rels.length){showMessage('warn','原稿を選択してください','取り込むExcel・Word・PowerPoint・PDFにチェックを入れてください。');return;}
  const sheetMode=registerSheetMode;
  let startedJob=null,registeredIds=[],reasons='',errors=[],deferred='';
  await runBusy(btn,async()=>{
    registeringFileCount=rels.length;syncFileSelectionUi();
    showMessage('working','資料を取り込んでいます',`${rels.length}件を取り込み、続けてPDFに変換します。`,null,[],0);
    // 一式がまだ無いときは、名前を聞いて足止めせず、フォルダー名で用意してから取り込む。
    if(!activePackRecord())await ensurePackForCurrentFolder();
    const data=await api('/api/v2/sources/register-batch',{method:'POST',body:{packId:activePackId,relativePaths:rels,autoFallbackToFirstTarget:true,autoStartRender:true,excelSheetSelectionMode:sheetMode}});const result=data.result||{},registered=asArray(result.registered);errors=asArray(result.errors);
    deferred=deferredRenderMessage(data);
    // 始められなかったときの jobId は、先に動いている別の作成のもの。自分の変換として待たない。
    startedJob=deferred?null:startedRenderJobFrom(data);
    // 登録APIのstateは汎用V2ドメインで、旧UIが参照するworkbooks/pagesを含まない。
    // 互換viewを持つ正規stateを取り直し、登録直後に0件へ見える状態ずれを防ぐ。
    selectedFiles.clear();lastFileRangeAnchor='';await refresh();
    registeredIds=registered.map(x=>String(x.workbookId||x.sourceId||'')).filter(Boolean);
    // シートの選び方を受け取らないサーバーでは、変換を始める前に原稿ごとの設定として保存する。
    if(!startedJob)for(const id of registeredIds){
      const source=getWorkbook(id);
      if(source&&sourceTypeValue(source)==='excel'&&String(source.excelSheetSelectionMode||'all-visible')!==sheetMode)await api(`/api/v2/sources/${encodeURIComponent(id)}`,{method:'PATCH',body:{excelSheetSelectionMode:sheetMode}});
    }
    selectedWorkbooks.clear();lastWorkbookRangeAnchor='';renderAll();await loadFiles(null);
    // 失敗したファイルは選んだまま残す。やり直すたびに選び直させない。
    const failedRels=new Set(errors.map(e=>String(e?.relativePath||'')).filter(r=>rels.includes(r)));
    if(failedRels.size){selectedFiles=new Set([...failedRels].filter(r=>visibleFileSelectionValues().includes(r)));syncFileSelectionUi();}
    reasons=registerErrorSummary(errors);
    if(!registered.length)showMessage('warn','取り込めませんでした',reasons||'資料フォルダーの中にファイルが残っているか確かめてから、もう一度取り込んでください。',errors.length?errors:result,[],0);
  },false);
  if(registeredIds.length){
    if(deferred)showMessage('warn',`${registeredIds.length}件を取り込みました。PDFはまだ作っていません`,errors.length?`${deferred}\n取り込めなかった資料 ${errors.length}件\n${reasons}`:deferred,errors.length?errors:null,[{label:'原稿を確認',view:'excel'}],0);
    else{
    await renderWorkbookIds(registeredIds,btn,{startedJob,startMessage:`${registeredIds.length}件の資料を取り込み、PDFにしています。`});
    if(errors.length)showMessage('warn',`${errors.length}件は取り込めませんでした`,`${registeredIds.length}件は取り込みました。\n${reasons}`,errors,[],0);
    }
  }
  // runBusy は終わりにボタンを無条件で有効へ戻す。選択0件なら押せない状態へ揃え直す。
  syncFileSelectionUi();syncWorkbookSelectionUi();
}
// 取り込みやシートの切り替えと同時に始まった変換ジョブ。応答に無ければ null（こちらから始める）。
function startedRenderJobFrom(data){
  for(const source of [data?.renderJob,data?.job,data?.result?.renderJob,data?.result?.job,data?.result,data]){
    const jobId=normalizeRenderJobId(source?.jobId||source?.renderJobId);
    if(jobId)return Object.assign({},typeof source==='object'?source:{},{jobId});
  }
  return null;
}
// 変換を続けて始められなかった（別の作成が動いている等）ときの理由。始めた・作るものが無いときは空。
function deferredRenderMessage(data){return data&&data.renderStarted===false?String(data.renderMessage||''):'';}
// 登録の失敗理由を画面に出す形へまとめる。以前は「詳細を確認」と促すだけで、
// 詳細は非表示のログ(#log)にしか書いていなかったため、利用者には理由を知る手段が無かった。
// 同じ理由はまとめ（同梱Pythonが使えないときなどは全件同じ）、違う理由はファイル名つきで3件まで。
function registerErrorSummary(errors){
  const byReason=new Map();
  for(const e of asArray(errors)){
    const reason=userFriendlyError(String(e?.userError||e?.error||e?.message||e?.detail||'').trim()||'登録できませんでした。');
    const name=String(e?.relativePath||e?.fileName||'').split(/[\\/]/).pop();
    if(!byReason.has(reason))byReason.set(reason,[]);
    if(name)byReason.get(reason).push(name);
  }
  if(!byReason.size)return '';
  if(byReason.size===1){const [reason,names]=[...byReason][0];return names.length>1?`${names.length}件とも同じ理由です。\n${reason}`:(names.length?`${names[0]}：${reason}`:reason);}
  const lines=[...byReason].flatMap(([reason,names])=>(names.length?names:['']).map(n=>n?`${n}：${reason}`:reason));
  return lines.slice(0,3).join('\n')+(lines.length>3?`\nほか${lines.length-3}件`:'');
}


async function unregisterSelected(btn) {
  const ids = [...selectedWorkbooks];
  if (!ids.length) { showMessage('warn', '原稿を選択してください', '一覧から外す原稿にチェックを入れてください。'); return; }
  function pagesForWorkbooks(workbookIds){const set=new Set(workbookIds.map(String));return asArray(state?.structure?.pages??state?.pages).filter(p=>set.has(String(p?.workbookId||''))).length;}
  // 消えるのはページ構成のほうなのに、以前の文言は「変換PDFと元ファイルは削除され
  // ません」としか言わず、逆の安心を与えていた。何が失われるかを先に伝える。
  const losingPages=pagesForWorkbooks(ids);
  const accepted=await confirmAction({
    title:'原稿の登録を解除しますか？',
    message:losingPages
      ? `選択した${ids.length}件と、その${losingPages}ページの並び順・出力先・ページ名が削除されます。`
      : `選択した${ids.length}件をReportBinderの管理対象から外します。`,
    detail:losingPages
      ? 'ファイル名を変えた・移動しただけなら、「別のファイルに付け替える」を使うと、ページの並びを保ったまま差し替えられます。元の原稿ファイルと作成済みの変換PDFは削除されません。'
      : '元の原稿ファイルと作成済みの変換PDFは削除されません。',
    confirmLabel:losingPages?`登録を解除（${losingPages}ページを削除）`:'登録を解除',
    danger:true});
  if (!accepted) return;
  await runBusy(btn, async () => {
    for (const workbookId of ids) await api('/api/workbooks/unregister', {method:'POST', body:{workbookId}});
    selectedWorkbooks.clear();
    selectedPages.clear();
    lastWorkbookRangeAnchor = '';
    lastPageRangeAnchor = '';
    await refresh();
    await loadFiles(null);
    showMessage('ok', '登録を解除しました', `${ids.length}件を解除しました。`);
  });
}

// ---- V5: シート単位の変更表示 ----
// 表現は「見落としなし」ではなく「提出用PDFの見た目を基準とした高精度な判定」。
let showChangedOnly = false;
function changeSummaryFor(workbookId){
  const map = state?.changeSummaries;
  if (!map) return null;
  const cs = map[String(workbookId||'')] || null;
  if (!cs) return null;
  // 要約はPDF作成時に structure へ書く。いまの変換PDF（lastRendered*）の比較でなければ、
  // 前回の「見た目変更 N」や「変更あり」を出さない（ID の無い旧形式の要約も同じ）。
  const w = getWorkbook(workbookId);
  if (!w) return null;
  const snapshotId = String(w.lastRenderedSnapshotId||''), versionId = String(w.lastRenderedVersionId||'');
  if (!snapshotId || !versionId) return null;
  if (String(cs.currentSnapshotId||'') !== snapshotId || String(cs.currentVersionId||'') !== versionId) return null;
  return cs;
}
function changedSheetSet(workbookId){
  return new Set(asArray(changeSummaryFor(workbookId)?.changedSheets).map(String));
}
function addedSheetSet(workbookId){
  return new Set(asArray(changeSummaryFor(workbookId)?.addedSheets).map(String));
}
function unknownSheetSet(workbookId){
  return new Set(asArray(changeSummaryFor(workbookId)?.unknownSheets).map(String));
}
function comparisonSummaryForWorkbook(w){
  if (!state?.inputHistoryEnabled) return '';
  const cs = changeSummaryFor(w?.workbookId);
  if (!cs) return '';
  // はじめて変換した直後は、比べる前の版がまだ無いだけ。できなかったようには書かない。
  if (String(cs.status||'') !== 'complete') return /前回の比較基準がありません/.test(String(cs.message||'')) ? '' : '見た目を比較できません';
  const addedNames=new Set(asArray(cs.addedSheets).map(String));
  const removedNames=new Set(asArray(cs.removedSheets).map(String));
  const unknownNames=new Set(asArray(cs.unknownSheets).map(String));
  const changed = asArray(cs.changedSheets).map(String).filter(name=>!addedNames.has(name)&&!removedNames.has(name)&&!unknownNames.has(name)).length;
  const added = addedNames.size;
  const unknown = unknownNames.size;
  // Added and removed sheets are changes too. Keep them visible in the workbook
  // summary even though only a current (added) sheet can have a page row.
  const removed = removedNames.size;
  const affected=changed+added+removed;
  if (affected > 0) return `見た目変更 ${affected}${sourceUnitLabel(w)}`;
  if (unknown > 0) return `見た目を判定できません ${unknown}${sourceUnitLabel(w)}`;
  return '見た目変更なし';
}
// 半角数字名のシートが無いだけの原稿。失敗ではなく「どのシートを使うか」を選べば進める。
function isNoNumericSheetsText(value){return /半角数字だけの表示シートがありません|半角数字名のシート.*見つかりません/.test(String(value||''));}
function isNoNumericSheetsSource(w){
  if(!w||['missing','rendering','excel-updated','source-updated'].includes(String(w.status||'')))return false;
  if(String(w.excelSheetSelectionMode||'')==='all-visible')return false;
  return String(w.lastRenderErrorCode||'')==='no-numeric-sheets'||(!!String(w.lastError||'')&&isNoNumericSheetsText(w.lastError));
}
function isNoNumericSheetsError(entry){
  if(String(entry?.lastRenderErrorCode||entry?.errorCode||entry?.code||'')==='no-numeric-sheets')return true;
  return isNoNumericSheetsText([entry?.error,entry?.lastError,entry?.message,entry?.userError].join(' '));
}
function sheetNameList(value){return asArray(value).map(item=>String(typeof item==='string'?item:(item?.sheetName||item?.name||''))).filter(Boolean);}
function sheetNamesText(names,limit=3){return names.slice(0,limit).map(name=>`『${name}』`).join('')+(names.length>limit?'など':'');}
// 数字名でないシートを外して取り込んだことを、その行で知らせる。気づかないまま抜けるのを防ぐ。
function excludedSheetsNoteHtml(w){
  const excluded=sheetNameList(w?.excludedVisibleSheets);
  if(!excluded.length||String(w?.excelSheetSelectionMode||'')==='all-visible')return '';
  const included=asArray(state?.structure?.pages).filter(p=>String(p?.workbookId||'')===String(w?.workbookId||'')).length;
  return `<div class="sheet-note"><span>数字シート ${included}枚を取り込み（${escapeHtml(sheetNamesText(excluded,2))}${excluded.length>2?'':'の'} ${excluded.length}枚は除外）</span><button class="btn ghost compact" type="button" data-include-all-sheets="${escapeAttr(w?.workbookId||'')}">全シートを含める</button></div>`;
}
function workbookPdfStatusCell(w){
  const status = String(w?.status || '');
  const detail = latestPdfDetailForWorkbook(w);
  if (isNoNumericSheetsSource(w)) {
    const sheets = sheetNameList(w?.excludedVisibleSheets).length ? sheetNameList(w.excludedVisibleSheets) : sheetNameList(w?.availableVisibleSheets);
    return `<div class="pdf-status-stack"><div class="pdf-status-line">${badge('シート未一致','attention')}</div><div class="pdf-status-detail">半角数字名のシート（1, 2 など）がありませんでした。表示中の全シートなら取り込めます${sheets.length?`（シート：${escapeHtml(sheets.slice(0,4).join('、'))}${sheets.length>4?' ほか':''}）`:''}</div><div class="pdf-status-actions"><button class="btn primary" type="button" data-include-all-sheets="${escapeAttr(w?.workbookId||'')}">表示中の全シートで取り込む</button></div></div>`;
  }
  if (status === 'render-error') {
    return `<div class="pdf-status-stack"><div class="pdf-status-line">${badge('PDFにできませんでした','danger')}</div><div class="pdf-status-detail">${escapeHtml(splitTechnicalDetail(detail).main || '原稿を開いて保存し直してから、もう一度お試しください')}</div><div class="pdf-status-actions"><button class="btn secondary" type="button" data-render-source="${escapeAttr(w?.workbookId||'')}">もう一度PDFにする</button><button class="btn ghost" type="button" data-run-diagnostics>動作環境を診断</button></div></div>`;
  }
  if (status === 'missing') {
    // ファイルが見つからない原稿を「原稿更新あり／PDFを再作成してください」と
    // 案内していた。その指示どおり押しても、対象の絞り込みが missing を外すため
    // 何も起きず、同時にヒントは「すべての変換PDFは最新です。」と出ていた。
    return `<div class="pdf-status-stack"><div class="pdf-status-line">${badge('ファイル欠損','danger')}</div><div class="pdf-status-detail">資料フォルダーに見つかりません。名前を変えたか移動したときは、いまのファイルに付け替えてください。</div><div class="pdf-status-actions"><button class="btn primary" type="button" data-relink-source="${escapeAttr(w?.workbookId||'')}">ファイルを付け替える</button></div></div>`;
  }
  if (status === 'rendering' || (renderJobActive && !isLatestPdfWorkbook(w) && status !== 'render-error')) {
    return `<div class="pdf-status-stack"><div class="pdf-status-line">PDF作成中</div></div>`;
  }
  // 一度もPDFにしていない原稿を「原稿更新あり／PDFを再作成して更新を反映して
  // ください」と案内していた。登録した直後の全件がこれになるため、はじめて使う人は
  // 身に覚えのない更新と、存在しないPDFの再作成を指示される。作成日時の欄は「—」、
  // 押すボタンは「変換PDFを作成」なので、画面の中でも食い違っていた。
  if (!String(w?.lastRenderedAt || '').trim()) {
    return `<div class="pdf-status-stack"><div class="pdf-status-line">${badge('未変換','attention')}</div></div>`;
  }
  if (!isLatestPdfWorkbook(w)) {
    return `<div class="pdf-status-stack"><div class="pdf-status-line">${badge('原稿更新あり','attention')}</div><div class="pdf-status-actions"><button class="btn secondary" type="button" data-render-source="${escapeAttr(w?.workbookId||'')}">最新の内容でPDFを更新</button></div></div>`;
  }
  const change = comparisonSummaryForWorkbook(w);
  const canCompare=String(changeSummaryFor(w?.workbookId)?.status||'')==='complete';
  const comparisonLine=change?(canCompare?`<button class="pdf-comparison-link" type="button" data-open-history="${escapeAttr(w?.workbookId||'')}" aria-label="${escapeAttr(`${workbookDisplayName(w)}、${change}、詳細を見る`)}"><span>${escapeHtml(change)}</span><strong>詳細を見る</strong></button>`:`<div class="pdf-status-detail">${escapeHtml(change)}</div>`):'';
  return `<div class="pdf-status-stack"><span class="sr-only">変換PDFは最新</span>${comparisonLine}${excludedSheetsNoteHtml(w)}</div>`;
}

function openWorkbookComparisonHistory(workbookId){
  const id=String(workbookId||'');if(!id)return;
  snapshotHistoryState.workbookId=id;
  snapshotHistoryState.snapshots=[];
  snapshotHistoryState.fromId='';
  snapshotHistoryState.toId='';
  try{sessionStorage.setItem('ReportBinderSnapshotWorkbook',id);}catch{}
  setActiveView('history',{reloadPanels:true});
}
// Keep comparison state available in the compact detail table and for the
// changed-only filter. Thumbnail cards intentionally omit these chips: the
// card already carries title/source/actions, and the extra tag was visual
// noise in the primary arranging view.
function pageChangeBadge(p){
  if (!state?.inputHistoryEnabled) return '';
  const cs = changeSummaryFor(p?.workbookId);
  if (!cs || String(cs.status||'') !== 'complete') return '';
  const name = String(p?.sheetName||'');
  if (changedSheetSet(p.workbookId).has(name)) return badge('変更あり','attention');
  if (addedSheetSet(p.workbookId).has(name)) return badge('追加','attention');
  if (unknownSheetSet(p.workbookId).has(name)) return badge('見比べできません','neutral');
  return '';
}
function pageIsChanged(p){
  const cs = changeSummaryFor(p?.workbookId);
  if (!cs || String(cs.status||'') !== 'complete') return true;
  const name = String(p?.sheetName||'');
  return changedSheetSet(p.workbookId).has(name) || addedSheetSet(p.workbookId).has(name) || unknownSheetSet(p.workbookId).has(name);
}

// ---- 形式共通の差分詳細ダイアログ ----
function isDiffModalOpen(){
  const modal=$('diff-modal');
  return !!modal&&!modal.classList.contains('hidden');
}
function diffKindMeta(kind){
  const map={
    modified:{label:'変更',mark:'M'},
    added:{label:'追加',mark:'A'},
    removed:{label:'削除',mark:'D'},
    unknown:{label:'見比べできません',mark:'?'},
    unchanged:{label:'変更なし',mark:'—'}
  };
  return map[String(kind||'')]||map.unknown;
}
function diffFilteredSheets(){
  const sheets=asArray(diffViewState.detail?.sheets);
  let filtered=diffViewState.filter==='all'?sheets:diffViewState.filter==='confirmed'?sheets.filter(s=>!!s.confirmed):sheets.filter(s=>String(s.kind||'')===diffViewState.filter);
  if(diffViewState.unreviewedOnly)filtered=filtered.filter(s=>!s.confirmed);
  return filtered;
}

async function loadPackReview(options = {}){
  const pack=activePackRecord();if(!state||!configured()||!pack?.packId)return;
  const packId=String(pack.packId);
  // 一式を切り替えた直後は、前の一式の応答を待たずに取り直す（待つと「状態を確認中」のまま残る）。
  if(packReviewInFlight?.packId===packId)return packReviewInFlight.promise;
  const request={packId,promise:null};packReviewInFlight=request;
  request.promise=api(`/api/v2/packs/${encodeURIComponent(packId)}/review`).then(response=>{
    if(String(activePackRecord()?.packId||'')!==packId)return;
    packReviewState=Object.assign({},response.review,{packId});if(options.render!==false)renderPackReview();
  }).catch(error=>{
    log('レビュー状態の確認でエラー',error.detail||error.message);
    if(String(activePackRecord()?.packId||'')!==packId||String(packReviewState?.packId||'')===packId)return;
    packReviewState={packId,loadFailed:true};if(options.render!==false)renderPackReview();
  }).finally(()=>{if(packReviewInFlight===request)packReviewInFlight=null;});
  return request.promise;
}
function diffCurrentSheet(){
  const sheets=asArray(diffViewState.detail?.sheets);
  return sheets.find(s=>String(s.sheetKey||'')===diffViewState.selectedSheetKey)||null;
}
function diffSource(){
  return getWorkbook(diffViewState.workbookId)||{sourceType:diffViewState.detail?.sourceType||'excel'};
}
function diffUnitDisplayName(sheet){
  const source=diffSource();
  const before=String(sheet?.beforeSheetName||'');
  const after=String(sheet?.afterSheetName||'');
  const beforeLabel=before?sourceUnitReference(source,before):'';
  const afterLabel=after?sourceUnitReference(source,after):'';
  if(beforeLabel&&afterLabel&&before!==after)return `${beforeLabel}から${afterLabel}`;
  return afterLabel||beforeLabel||String(sheet?.sheetName||'項目');
}
function diffMatchConfidenceLabel(sheet){
  const kind=String(sheet?.kind||'unknown');
  if(kind==='added'||kind==='removed')return '対応対象なし';
  const confidence=Math.max(0,Math.min(1,Number(sheet?.matchConfidence??1)));
  if(kind==='unknown'||confidence<.5)return `対応不確実 ${Math.round(confidence*100)}%`;
  if(confidence<.999)return `対応推定 ${Math.round(confidence*100)}%`;
  return '対応確実';
}
function diffCsvCell(value){
  const text=String(value??'').replace(/\r?\n/g,' ').replace(/"/g,'""');
  return `"${text}"`;
}
function buildDiffSummaryCsv(detail,workbookName){
  const cmp=detail?.comparison||{},scope=String(cmp.scope||'')==='history'?'任意2版':'自動比較';
  const headers=['原稿','比較種別','比較元日時','比較先日時','比較元項目','比較先項目','判定','確認状態','対応確信度','対応方法','比較元ページ数','比較先ページ数','詳細'];
  const rows=asArray(detail?.sheets).map(sheet=>{
    const kind=String(sheet?.kind||'unknown'),confidence=(kind==='added'||kind==='removed')?'':`${Math.round(Math.max(0,Math.min(1,Number(sheet?.matchConfidence??1)))*100)}%`;
    return [workbookName,scope,formatDateTime(cmp.baselineAt),formatDateTime(cmp.currentAt),String(sheet?.beforeSheetName||''),String(sheet?.afterSheetName||''),diffKindMeta(kind).label,sheet?.confirmed?'確認済み':'未確認',confidence,String(sheet?.matchMethod||''),Number(sheet?.beforePages||0),Number(sheet?.afterPages||0),String(sheet?.message||'')];
  });
  return [headers,...rows].map(row=>row.map(diffCsvCell).join(',')).join('\r\n');
}
function exportDiffSummary(){
  const detail=diffViewState.detail,sheets=asArray(detail?.sheets);if(!detail||!sheets.length)return;
  const workbookName=String(detail?.workbookName||getWorkbook(diffViewState.workbookId)?.displayName||'source');
  const csv=buildDiffSummaryCsv(detail,workbookName),blob=new Blob(['\uFEFF',csv],{type:'text/csv;charset=utf-8'}),url=URL.createObjectURL(blob),a=document.createElement('a');
  const stamp=new Date().toISOString().replace(/[-:]/g,'').replace('T','-').slice(0,15),stem=workbookName.replace(/[\\/:*?"<>|]/g,'_').slice(0,80)||'source';
  a.href=url;a.download=`ReportBinder-diff-${stem}-${stamp}.csv`;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);
  const button=$('diff-export-summary');if(button){button.textContent='CSVを出力しました';setTimeout(()=>{if(button.isConnected)button.textContent='差分レポートCSV';},1800);}
}
function ensureDiffPdfJs(){
  if(diffPdfJsPromise)return diffPdfJsPromise;
  diffPdfJsPromise=(async()=>{
    let lib=null;
    if(String(state?.pdfjsMode||'')==='classic'){
      if(!window.pdfjsLib){
        await new Promise((resolve,reject)=>{
          const script=document.createElement('script');
          script.src=new URL('pdfjs/pdf.min.js',location.href).href;
          script.onload=resolve;
          script.onerror=()=>reject(new Error('PDF.jsを読み込めませんでした。'));
          document.head.appendChild(script);
        });
      }
      lib=window.pdfjsLib;
      if(lib?.GlobalWorkerOptions)lib.GlobalWorkerOptions.workerSrc=new URL('pdfjs/pdf.worker.min.js',location.href).href;
    }else{
      lib=await import(new URL('pdfjs/pdf.min.mjs',location.href).href);
      if(lib?.GlobalWorkerOptions)lib.GlobalWorkerOptions.workerSrc=new URL('pdfjs/pdf.worker.min.mjs',location.href).href;
    }
    if(!lib?.getDocument)throw new Error('PDF.jsを利用できません。外部ライブラリを再配置してください。');
    // 日本語フォントを埋め込んでいないPDFは、文字コード表と標準フォントが無いと文字が描かれず白紙になる。
    // getDocument を呼ぶ側は、必ず ...lib.fontOptions を渡す。
    return {...lib,fontOptions:{cMapUrl:new URL('pdfjs/cmaps/',location.href).href,cMapPacked:true,standardFontDataUrl:new URL('pdfjs/standard_fonts/',location.href).href}};
  })().catch(error=>{diffPdfJsPromise=null;throw error;});
  return diffPdfJsPromise;
}
function diffComputeIdentity(workbookId,cmp){
  return [String(workbookId||''),cmp?.scope||'automatic',cmp?.baselineSnapshotId||'',cmp?.baselineVersionId||'',cmp?.currentSnapshotId||'',cmp?.currentVersionId||''].join('|');
}
function diffComparisonIdentity(){
  return diffComputeIdentity(diffViewState.workbookId,diffViewState.detail?.comparison||{});
}
// 「くわしく見る」の1ページの計算が読むもの（どの原稿のどの2版か、PDF・文字のキャッシュ、描画中の
// タスク、画素比較）。画面は差分画面の状態とキャッシュを使い、変更点PDF用の収集は自分専用のものを使う
// （差分画面を開き直す・閉じるときの後片付けで、収集中の計算が止まらないように）。
function newDiffComputeSource({workbookId,comparison,documentCache,textDocumentCache,renderTasks,analyze}={}){
  return {workbookId:String(workbookId||''),comparison:comparison||{},documentCache:documentCache||new Map(),textDocumentCache:textDocumentCache||new Map(),renderTasks:renderTasks||new Set(),analyze:analyze||analyzeDiffCanvases};
}
function diffViewComputeSource(){
  return newDiffComputeSource({workbookId:diffViewState.workbookId,comparison:diffViewState.detail?.comparison||{},documentCache:diffPdfDocumentCache,textDocumentCache:diffPdfTextDocumentCache,renderTasks:diffActiveRenderTasks});
}
function diffSheetPageCount(sheet){
  return Math.max(0,Number(sheet?.pageCount||0),Number(sheet?.beforePages||0),Number(sheet?.afterPages||0),asArray(sheet?.pages).length);
}
function preferredDiffPageIndex(sheet){
  const pageCount=diffSheetPageCount(sheet);
  if(String(sheet?.kind||'')!=='modified'||pageCount<=1)return 0;
  const mappedPages=asArray(sheet?.pages);
  if(mappedPages.length){
    const changed=mappedPages.findIndex(page=>String(page?.comparisonKind||'modified')!=='unchanged');
    if(changed>=0)return changed;
  }
  const unchanged=new Set(asArray(sheet?.unchangedPageNumbers).map(Number).filter(Number.isFinite));
  for(let pageNumber=1;pageNumber<=pageCount;pageNumber++)if(!unchanged.has(pageNumber))return pageNumber-1;
  return 0;
}
function diffBrowserPageKey(sheet,pageIndex){
  return `${diffComparisonIdentity()}|${String(sheet?.sheetKey||'')}|${Number(pageIndex||0)}`;
}
function diffCurrentPage(){
  const sheet=diffCurrentSheet();
  return sheet?(diffBrowserPageCache.get(diffBrowserPageKey(sheet,diffViewState.pageIndex))?.page||null):null;
}
function diffPdfDocumentKey(side,sheet,source=diffViewComputeSource()){
  return `${diffComputeIdentity(source.workbookId,source.comparison)}|${side}|${String(sheet?.sheetKey||'')}`;
}
function diffHistoryPdfParams(side,sheet,source=diffViewComputeSource()){
  const cmp=source.comparison||{};
  const before=side==='before';
  const sideName=before?String(sheet?.beforeSheetName||sheet?.sheetName||''):String(sheet?.afterSheetName||sheet?.sheetName||'');
  return {workbookId:source.workbookId,snapshotId:String(before?cmp.baselineSnapshotId||'':cmp.currentSnapshotId||''),versionId:String(before?cmp.baselineVersionId||'':cmp.currentVersionId||''),sheetName:sideName};
}
async function fetchDiffPdfDocument(side,sheet,source=diffViewComputeSource()){
  const cache=source.documentCache,key=diffPdfDocumentKey(side,sheet,source);
  if(cache.has(key)){
    const cached=cache.get(key);
    cache.delete(key);cache.set(key,cached);
    return cached;
  }
  const promise=(async()=>{
    const lib=await ensureDiffPdfJs();
    const loadingTask=lib.getDocument({
      url:apiUrl('/api/history/content-pdf',diffHistoryPdfParams(side,sheet,source)),
      httpHeaders:{'X-ReportBinder-Token':token,'Accept':'application/pdf'},
      disableRange:false,
      disableStream:false,
      ...lib.fontOptions
    });
    try{return await loadingTask.promise;}
    catch(error){throw new Error('PDFを取得できませんでした。'+String(error?.message||''));}
  })();
  cache.set(key,promise);
  while(cache.size>DIFF_PDF_CACHE_LIMIT){
    const oldest=cache.keys().next().value;
    if(oldest===key)break;
    const oldPromise=cache.get(oldest);
    cache.delete(oldest);
    Promise.resolve(oldPromise).then(doc=>doc?.destroy?.()).catch(()=>{});
  }
  try{return await promise;}catch(error){cache.delete(key);throw error;}
}

function beginDiffBrowserRender(){
  diffBrowserRenderSerial++;
  for(const task of diffActiveRenderTasks){try{task.cancel();}catch{}}
  diffActiveRenderTasks.clear();
  return diffBrowserRenderSerial;
}
function clearDiffCanvas(id){
  const canvas=$(id);if(!canvas)return;
  canvas.style.visibility='hidden';canvas.style.opacity='';
  canvas.width=1;canvas.height=1;
  canvas.getContext('2d')?.clearRect(0,0,1,1);
}
function copyDiffCanvas(id,source){
  const canvas=$(id);if(!canvas||!source)return;
  canvas.width=source.width;canvas.height=source.height;
  const context=canvas.getContext('2d',{alpha:false});
  context.fillStyle='#fff';context.fillRect(0,0,canvas.width,canvas.height);context.drawImage(source,0,0);
  canvas.style.visibility='';
}
function createWhiteDiffCanvas(width,height){
  const canvas=document.createElement('canvas');
  canvas.width=Math.max(1,width);canvas.height=Math.max(1,height);
  const context=canvas.getContext('2d',{alpha:false});
  context.fillStyle='#fff';context.fillRect(0,0,canvas.width,canvas.height);
  return canvas;
}
// isStale() が true になったら（表示するページを切り替えた・収集を打ち切ったなど）結果を捨てる。
async function renderDiffPdfPage(side,sheet,pageNumber,isStale,source=diffViewComputeSource()){
  const configuredPages=Number(side==='before'?sheet?.beforePages||0:sheet?.afterPages||0);
  if(configuredPages>0&&pageNumber>configuredPages)return null;
  const doc=await fetchDiffPdfDocument(side,sheet,source);
  if(isStale()||pageNumber>doc.numPages)return null;
  const page=await doc.getPage(pageNumber);
  if(isStale())return null;
  const viewport=page.getViewport({scale:DIFF_RENDER_SCALE});
  const canvas=createWhiteDiffCanvas(Math.ceil(viewport.width),Math.ceil(viewport.height));
  const task=page.render({canvasContext:canvas.getContext('2d',{alpha:false}),viewport,background:'rgb(255,255,255)'});
  source.renderTasks.add(task);
  try{await task.promise;}finally{source.renderTasks.delete(task);}
  return isStale()?null:{canvas,page,viewport};
}
function normalizeDiffPdfText(value){
  return String(value||'').normalize('NFKC').replace(/\s+/g,' ').trim();
}
function mapDiffPdfTextContentItems(content,viewport){
  const scale=Math.abs(Number(viewport?.scale||DIFF_RENDER_SCALE))||DIFF_RENDER_SCALE;
  return asArray(content?.items).map(item=>{
    const text=normalizeDiffPdfText(item?.str);if(!text||!Array.isArray(item?.transform))return null;
    const point=viewport.convertToViewportPoint(Number(item.transform[4]||0),Number(item.transform[5]||0));
    const height=Math.max(1,Math.abs(Number(item.height||Math.hypot(Number(item.transform[2]||0),Number(item.transform[3]||0))))*scale);
    return {text,x:Number(point[0]||0),y:Number(point[1]||0)-height,width:Math.max(1,Math.abs(Number(item.width||0))*scale),height};
  }).filter(Boolean);
}
async function extractDiffPdfTextItems(rendered,isStale){
  if(!rendered?.page||!rendered?.viewport)return [];
  const content=await rendered.page.getTextContent();
  if(isStale())return [];
  return mapDiffPdfTextContentItems(content,rendered.viewport);
}
async function extractDiffPdfDocumentTextPages(side,sheet,source=diffViewComputeSource()){
  const cache=source.textDocumentCache,key=`${diffPdfDocumentKey(side,sheet,source)}|text-v1`;
  if(cache.has(key))return cache.get(key);
  const promise=(async()=>{
    const doc=await fetchDiffPdfDocument(side,sheet,source),pages=[];
    for(let pageNumber=1;pageNumber<=doc.numPages;pageNumber++){
      const page=await doc.getPage(pageNumber),viewport=page.getViewport({scale:DIFF_RENDER_SCALE});
      pages.push(mapDiffPdfTextContentItems(await page.getTextContent(),viewport));
    }
    return pages;
  })();
  cache.set(key,promise);
  while(cache.size>DIFF_PDF_CACHE_LIMIT)cache.delete(cache.keys().next().value);
  try{return await promise;}catch(error){cache.delete(key);throw error;}
}
function diffPdfNumericFragments(value){
  const text=normalizeDiffPdfText(value),pattern=/[△▲▼+\-−]?\(?\d[\d,]*(?:\.\d+)?(?:[%％])?\)?/g,fragments=[];
  for(const match of text.matchAll(pattern))fragments.push({text:match[0],signature:match[0].replace(/[\s,]/g,'').replace(/％/g,'%'),offset:Number(match.index||0)});
  return fragments;
}
function diffPdfNumericSignature(value){
  return diffPdfNumericFragments(value).map(item=>item.signature).join('|');
}
function isDiffNumericText(value){
  return !!diffPdfNumericSignature(value);
}
function diffPdfTextTemplate(value){
  return normalizeDiffPdfText(value)
    .replace(/[△▲▼+\-−]?\(?\d[\d,]*(?:\.\d+)?(?:[%％])?\)?/g,'#')
    .replace(/\s+/g,' ').trim();
}
function diffPdfTextTemplatesMatch(beforeItems,afterItems){
  const counts=items=>{
    const map=new Map();
    for(const item of items){
      const key=diffPdfTextTemplate(item.text);if(!key)continue;
      map.set(key,(map.get(key)||0)+1);
    }
    return map;
  };
  const before=counts(beforeItems),after=counts(afterItems);
  if(before.size!==after.size)return false;
  for(const [key,count] of before)if(after.get(key)!==count)return false;
  return true;
}
function diffPdfNonNumericFingerprint(items){
  const sorted=[...items].sort((a,b)=>{
    const ay=Number(a.y||0)+Number(a.height||0)/2,by=Number(b.y||0)+Number(b.height||0)/2;
    return Math.abs(ay-by)>4?ay-by:Number(a.x||0)-Number(b.x||0);
  });
  return sorted.map(item=>normalizeDiffPdfText(item.text)
    .replace(/[△▲▼+\-−]?\(?\d[\d,]*(?:\.\d+)?(?:[%％])?\)?/g,'')
    .replace(/\s+/g,'')).filter(Boolean).join('');
}
function diffPdfTextLayoutFingerprint(items){
  return [...items].sort((a,b)=>Number(a.y||0)-Number(b.y||0)||Number(a.x||0)-Number(b.x||0)).map(item=>{
    const q=value=>Math.round(Number(value||0)/2);
    return `${normalizeDiffPdfText(item.text)}@${q(item.x)},${q(item.y)},${q(item.width)},${q(item.height)}`;
  }).join('\n');
}
function diffRegionOverlapsPdfText(region,items,width,height){
  const box=region?.after||region?.before||region,left=Number(box?.x||0)*width,top=Number(box?.y||0)*height;
  const right=left+Number(box?.width||0)*width,bottom=top+Number(box?.height||0)*height;
  return items.some(item=>Math.min(right,Number(item.x||0)+Number(item.width||0))-Math.max(left,Number(item.x||0))>1&&
    Math.min(bottom,Number(item.y||0)+Number(item.height||0))-Math.max(top,Number(item.y||0))>1);
}
function shouldSuppressDiffRasterNoise(beforeItems,afterItems,analysis,regions,width,height){
  if(!beforeItems.length||!afterItems.length||!regions.length||regions.length>24||analysis?.alignmentAdjusted||analysis?.fallbackUsed)return false;
  if(diffPdfTextLayoutFingerprint(beforeItems)!==diffPdfTextLayoutFingerprint(afterItems))return false;
  const changedRatio=Number(analysis?.changedRatio||0);
  if(changedRatio>=.001)return false;
  return regions.every(region=>{
    const box=region?.after||region?.before||region,rw=Math.max(1,Number(box?.width||0)*width),rh=Math.max(1,Number(box?.height||0)*height);
    const area=rw*rh,density=Number(region?.pixelCount||0)/Math.max(1,area),aspect=Math.max(rw/rh,rh/rw);
    if(rw>=width*.15||rh>=height*.1||aspect>=8)return false;
    const overlapsText=diffRegionOverlapsPdfText(region,beforeItems,width,height)||diffRegionOverlapsPdfText(region,afterItems,width,height);
    if(overlapsText)return changedRatio<.00045&&density<.035&&Number(region?.pixelCount||0)<80;
    return changedRatio<.00055&&density<.12;
  });
}
function diffPdfNumericItems(items){
  const fragments=items.flatMap((item,parentIndex)=>diffPdfNumericFragments(item.text).map((fragment,fragmentIndex)=>{
    const text=normalizeDiffPdfText(item.text),total=Math.max(1,[...text].length);
    const start=[...text.slice(0,fragment.offset)].length/total,length=Math.max(1,[...fragment.text].length)/total;
    return {...item,text:fragment.text,x:Number(item.x||0)+Number(item.width||0)*start,width:Math.max(1,Number(item.width||0)*length),parentIndex,fragmentIndex,signature:fragment.signature};
  }));
  // PDF.js may expose the same Excel glyph run twice on nearly identical baselines.
  // Treat those as one number without collapsing legitimate repeats in adjacent rows.
  const unique=[];
  for(const fragment of fragments){
    const duplicate=unique.some(previous=>{
      if(previous.signature!==fragment.signature)return false;
      const dx=Math.abs((previous.x+previous.width/2)-(fragment.x+fragment.width/2));
      const dy=Math.abs((previous.y+previous.height/2)-(fragment.y+fragment.height/2));
      return dx<=Math.max(3,Math.min(previous.width,fragment.width)*.35)&&
        dy<=Math.max(4,Math.max(previous.height,fragment.height)*1.35);
    });
    if(!duplicate)unique.push(fragment);
  }
  return unique;
}
function diffPdfNumericCenterDistance(before,after,width,height){
  const beforeX=before.x+before.width/2,afterX=after.x+after.width/2;
  const beforeY=before.y+before.height/2,afterY=after.y+after.height/2;
  const dx=Math.abs(beforeX-afterX)/Math.max(1,width),dy=Math.abs(beforeY-afterY)/Math.max(1,height);
  return {dx,dy,score:dy*6+dx};
}
function unmatchedDiffPdfNumericItems(beforeItems,afterItems,width,height){
  const before=diffPdfNumericItems(beforeItems),after=diffPdfNumericItems(afterItems);
  const beforeUsed=new Uint8Array(before.length),afterUsed=new Uint8Array(after.length),bySignature=new Map();
  for(let index=0;index<after.length;index++){
    const bucket=bySignature.get(after[index].signature)||[];bucket.push(index);bySignature.set(after[index].signature,bucket);
  }
  const candidates=[];
  for(let beforeIndex=0;beforeIndex<before.length;beforeIndex++)for(const afterIndex of bySignature.get(before[beforeIndex].signature)||[]){
    candidates.push({beforeIndex,afterIndex,...diffPdfNumericCenterDistance(before[beforeIndex],after[afterIndex],width,height)});
  }
  candidates.sort((a,b)=>a.score-b.score);
  for(const candidate of candidates){
    if(beforeUsed[candidate.beforeIndex]||afterUsed[candidate.afterIndex])continue;
    beforeUsed[candidate.beforeIndex]=1;afterUsed[candidate.afterIndex]=1;
  }
  return {
    before:before.filter((item,index)=>!beforeUsed[index]),
    after:after.filter((item,index)=>!afterUsed[index])
  };
}
function pairChangedDiffPdfNumbers(beforeItems,afterItems,width,height){
  const unmatched=unmatchedDiffPdfNumericItems(beforeItems,afterItems,width,height),candidates=[];
  for(let beforeIndex=0;beforeIndex<unmatched.before.length;beforeIndex++)for(let afterIndex=0;afterIndex<unmatched.after.length;afterIndex++){
    const distance=diffPdfNumericCenterDistance(unmatched.before[beforeIndex],unmatched.after[afterIndex],width,height);
    const rowTolerance=Math.max(.012,(unmatched.before[beforeIndex].height+unmatched.after[afterIndex].height)*1.5/Math.max(1,height));
    const columnTolerance=Math.max(.04,(unmatched.before[beforeIndex].width+unmatched.after[afterIndex].width)*2/Math.max(1,width));
    if(distance.dy<=rowTolerance&&distance.dx<=Math.min(.12,columnTolerance))candidates.push({beforeIndex,afterIndex,...distance});
  }
  candidates.sort((a,b)=>a.score-b.score);
  const beforeUsed=new Uint8Array(unmatched.before.length),afterUsed=new Uint8Array(unmatched.after.length),pairs=[];
  for(const candidate of candidates){
    if(beforeUsed[candidate.beforeIndex]||afterUsed[candidate.afterIndex])continue;
    beforeUsed[candidate.beforeIndex]=1;afterUsed[candidate.afterIndex]=1;
    pairs.push({before:unmatched.before[candidate.beforeIndex],after:unmatched.after[candidate.afterIndex]});
  }
  return {pairs,unmatchedBefore:unmatched.before.length,unmatchedAfter:unmatched.after.length};
}
function diffPdfTextPixelBox(items,padding,width,height){
  if(!items.length)return null;
  const minX=Math.max(0,Math.min(...items.map(item=>item.x))-padding),minY=Math.max(0,Math.min(...items.map(item=>item.y))-padding);
  const maxX=Math.min(width,Math.max(...items.map(item=>item.x+item.width))+padding),maxY=Math.min(height,Math.max(...items.map(item=>item.y+item.height))+padding);
  return {x:minX/width,y:minY/height,width:Math.max(1,maxX-minX)/width,height:Math.max(1,maxY-minY)/height};
}
function diffPdfTextBoxUnion(boxes){
  const valid=boxes.filter(Boolean);if(!valid.length)return null;
  const minX=Math.min(...valid.map(box=>Number(box.x||0))),minY=Math.min(...valid.map(box=>Number(box.y||0)));
  const maxX=Math.max(...valid.map(box=>Number(box.x||0)+Number(box.width||0)));
  const maxY=Math.max(...valid.map(box=>Number(box.y||0)+Number(box.height||0)));
  return {x:minX,y:minY,width:Math.max(.000001,maxX-minX),height:Math.max(.000001,maxY-minY)};
}
function mergeAdjacentDiffTextRegions(regions){
  const merged=[];
  for(const region of [...regions].sort((a,b)=>Number(a.y||0)-Number(b.y||0)||Number(a.x||0)-Number(b.x||0))){
    const previous=merged[merged.length-1],changedBox=value=>value?.kind==='removed'?(value?.before||value?.after||value):(value?.after||value?.before||value);
    const a=changedBox(previous),b=changedBox(region);
    if(previous&&previous.kind===region.kind){
      const gap=Number(b.y||0)-(Number(a.y||0)+Number(a.height||0));
      const overlap=Math.min(Number(a.x||0)+Number(a.width||0),Number(b.x||0)+Number(b.width||0))-Math.max(Number(a.x||0),Number(b.x||0));
      const horizontalRatio=overlap/Math.max(.000001,Math.min(Number(a.width||0),Number(b.width||0)));
      const near=gap>=-.01&&gap<=Math.max(.018,Number(a.height||0)*1.25,Number(b.height||0)*1.25);
      if(near&&(horizontalRatio>=.25||Math.abs(Number(a.x||0)-Number(b.x||0))<=.035)){
        const before=diffPdfTextBoxUnion([previous.before,region.before]),after=diffPdfTextBoxUnion([previous.after,region.after]);
        const combined=diffPdfTextBoxUnion([previous,region,before,after]);
        Object.assign(previous,combined,{before:before||after||combined,after:after||before||combined});
        continue;
      }
    }
    merged.push({...region,before:region.before?{...region.before}:region.before,after:region.after?{...region.after}:region.after});
  }
  return merged;
}
// 同一テキストどうしだけが重複候補になるので、正規化文字列でバケットに分けてから
// 近接判定する。総当たりだと巻全体の比較(数万項目)で数分単位のフリーズになる。
// 正規化(NFKC)も項目ごとに1回だけ行う。
function dedupeDiffPdfRowItems(items){
  const unique=[],buckets=new Map();
  const prepared=items.map(item=>({
    item,
    text:normalizeDiffPdfText(item.text),
    centerX:Number(item.x||0)+Number(item.width||0)/2,
    centerY:Number(item.y||0)+Number(item.height||0)/2,
    width:Number(item.width||0),
    height:Number(item.height||0)
  }));
  prepared.sort((a,b)=>Number(a.item.y||0)-Number(b.item.y||0)||Number(a.item.x||0)-Number(b.item.x||0));
  for(const entry of prepared){
    let bucket=buckets.get(entry.text);
    if(!bucket){bucket=[];buckets.set(entry.text,bucket);}
    const duplicate=bucket.some(previous=>{
      const height=Math.max(previous.height,entry.height);
      return Math.abs(entry.centerX-previous.centerX)<=Math.max(3,Math.min(previous.width,entry.width)*.12)&&
        Math.abs(entry.centerY-previous.centerY)<=Math.max(4,height*.9);
    });
    if(!duplicate){bucket.push(entry);unique.push(entry.item);}
  }
  return unique;
}
function groupDiffPdfTextRows(items){
  const rows=[];
  for(const item of dedupeDiffPdfRowItems(items).sort((a,b)=>(Number(a.y||0)+Number(a.height||0)/2)-(Number(b.y||0)+Number(b.height||0)/2)||Number(a.x||0)-Number(b.x||0))){
    const center=Number(item.y||0)+Number(item.height||0)/2,last=rows[rows.length-1],tolerance=Math.max(3,Math.min(12,Number(item.height||0)*.7));
    if(!last||Math.abs(center-last.center)>Math.max(tolerance,last.tolerance)){rows.push({items:[item],center,tolerance});continue;}
    last.items.push(item);last.center=(last.center*(last.items.length-1)+center)/last.items.length;last.tolerance=Math.max(last.tolerance,tolerance);
  }
  return rows.map(row=>{
    row.items.sort((a,b)=>Number(a.x||0)-Number(b.x||0));
    row.signature=diffPdfTextTemplate(row.items.map(item=>item.text).join(' ')).replace(/\s+/g,'');
    return row;
  }).filter(row=>row.signature);
}
function matchDiffPdfTextRows(beforeRows,afterRows){
  const n=beforeRows.length,m=afterRows.length,stride=m+1,dp=new Uint16Array((n+1)*(m+1));
  for(let i=n-1;i>=0;i--)for(let j=m-1;j>=0;j--)dp[i*stride+j]=beforeRows[i].signature===afterRows[j].signature?dp[(i+1)*stride+j+1]+1:Math.max(dp[(i+1)*stride+j],dp[i*stride+j+1]);
  const matches=[];let i=0,j=0;
  while(i<n&&j<m){
    if(beforeRows[i].signature===afterRows[j].signature){matches.push([i,j]);i++;j++;}
    else if(dp[(i+1)*stride+j]>=dp[i*stride+j+1])i++;else j++;
  }
  return matches;
}
function buildTextRowStructureDiffResult(beforeItems,afterItems,width,height){
  const empty={regions:[],confident:false};
  // 兄弟の判定器と同じく規模で打ち切る。ここは巻全体を平坦化した配列も受け取るため、
  // 上限が無いと行グループ化と行マッチングが実用時間を超える。
  if(beforeItems.length>DIFF_TEXT_ROW_ITEM_LIMIT||afterItems.length>DIFF_TEXT_ROW_ITEM_LIMIT)return empty;
  const beforeRows=groupDiffPdfTextRows(beforeItems),afterRows=groupDiffPdfTextRows(afterItems);
  const delta=afterRows.length-beforeRows.length;
  if(!delta||Math.abs(delta)>6||beforeRows.length<3||afterRows.length<3)return empty;
  const matches=matchDiffPdfTextRows(beforeRows,afterRows),beforeMatched=new Set(matches.map(pair=>pair[0])),afterMatched=new Set(matches.map(pair=>pair[1]));
  let beforeMissing=beforeRows.map((row,index)=>({row,index})).filter(item=>!beforeMatched.has(item.index));
  let afterMissing=afterRows.map((row,index)=>({row,index})).filter(item=>!afterMatched.has(item.index));
  // Repagination can move a heading across otherwise matched rows. Cancel exact
  // unmatched signatures on both sides before deciding what was truly added.
  const movedAfter=new Set(),movedBefore=new Set();
  for(let beforeIndex=0;beforeIndex<beforeMissing.length;beforeIndex++){
    const afterIndex=afterMissing.findIndex((entry,index)=>!movedAfter.has(index)&&entry.row.signature===beforeMissing[beforeIndex].row.signature);
    if(afterIndex>=0){movedBefore.add(beforeIndex);movedAfter.add(afterIndex);}
  }
  beforeMissing=beforeMissing.filter((entry,index)=>!movedBefore.has(index));
  afterMissing=afterMissing.filter((entry,index)=>!movedAfter.has(index));
  if(delta>0&&(beforeMissing.length||afterMissing.length!==delta)||delta<0&&(afterMissing.length||beforeMissing.length!==-delta))return empty;
  const missing=delta>0?afterMissing:beforeMissing,kind=delta>0?'added':'removed',regions=[];
  for(const entry of missing){
    const changedBox=diffPdfTextPixelBox(entry.row.items,5,width,height);if(!changedBox)continue;
    const otherRows=delta>0?beforeRows:afterRows,insertionIndex=matches.filter(pair=>(delta>0?pair[1]:pair[0])<entry.index).length;
    const anchorRow=otherRows[Math.min(insertionIndex,otherRows.length-1)]||otherRows[otherRows.length-1],anchorBox=anchorRow?diffPdfTextPixelBox(anchorRow.items,5,width,height):changedBox;
    const beforeBox=delta>0?{...anchorBox,x:changedBox.x,width:changedBox.width}:changedBox;
    const afterBox=delta>0?changedBox:{...anchorBox,x:changedBox.x,width:changedBox.width};
    regions.push({regionId:'',kind,...changedBox,before:beforeBox,after:afterBox,confidence:1,pixelCount:0,source:'pdf-row'});
  }
  const confident=regions.length===Math.abs(delta);
  return {regions:confident?mergeAdjacentDiffTextRegions(regions):regions,confident};
}
function findDiffPdfTextColumnSplit(beforeItems,afterItems,width){
  const usable=[...beforeItems,...afterItems].filter(item=>Number(item.width||0)<width*.58);
  if(usable.length<12)return null;
  const centers=usable.map(item=>Number(item.x||0)+Number(item.width||0)/2).sort((a,b)=>a-b),candidates=[];
  for(let index=1;index<centers.length;index++){
    const gap=centers[index]-centers[index-1],split=(centers[index]+centers[index-1])/2;
    if(gap<width*.12||split<width*.28||split>width*.72)continue;
    const sideCounts=items=>items.reduce((counts,item)=>{(Number(item.x||0)+Number(item.width||0)/2)<split?counts[0]++:counts[1]++;return counts;},[0,0]);
    const beforeCounts=sideCounts(beforeItems),afterCounts=sideCounts(afterItems);
    if(Math.min(...beforeCounts,...afterCounts)<3)continue;
    const crossing=usable.filter(item=>Number(item.x||0)<split&&Number(item.x||0)+Number(item.width||0)>split).length;
    if(crossing>Math.max(2,usable.length*.08))continue;
    candidates.push({split,score:gap-crossing*width*.04});
  }
  return candidates.sort((a,b)=>b.score-a.score)[0]?.split||null;
}
function buildColumnTextRowStructureDiffResult(beforeItems,afterItems,width,height){
  const empty={regions:[],confident:false},split=findDiffPdfTextColumnSplit(beforeItems,afterItems,width);if(!split)return empty;
  const side=(items,left)=>items.filter(item=>((Number(item.x||0)+Number(item.width||0)/2)<split)===left),results=[];
  for(const left of [true,false]){
    const result=buildTextRowStructureDiffResult(side(beforeItems,left),side(afterItems,left),width,height);
    if(result.confident)results.push(result);
  }
  return results.length===1?results[0]:empty;
}
function buildDocumentTextRowStructureDiffResult(beforePages,afterPages,width,height,beforePageNumber,afterPageNumber=beforePageNumber){
  const empty={regions:[],confident:false,documentChanged:false};
  if(!Array.isArray(beforePages)||!Array.isArray(afterPages)||Math.max(beforePages.length,afterPages.length)<2)return empty;
  const stride=height+20,pageCount=Math.max(beforePages.length,afterPages.length),totalHeight=stride*pageCount;
  // Repeated running headers/footers interrupt the reading order when text that
  // merely repaginates crosses a page boundary. Exclude only the outer 5% from
  // the document-wide LCS; page-local comparison still checks that furniture.
  const flatten=pages=>pages.flatMap((items,index)=>items.filter(item=>{
    const center=Number(item.y||0)+Number(item.height||0)/2;return center>=height*.05&&center<=height*.95;
  }).map(item=>({...item,y:Number(item.y||0)+index*stride})));
  const result=buildTextRowStructureDiffResult(flatten(beforePages),flatten(afterPages),width,totalHeight);
  if(!result.confident)return empty;
  const localBox=(box,pageNumber)=>{
    if(!box)return null;
    const target=Math.max(0,Number(pageNumber||1)-1);
    const absoluteY=Number(box.y||0)*totalHeight,index=Math.max(0,Math.min(pageCount-1,Math.floor(absoluteY/stride)));
    if(index!==target)return null;
    return {...box,y:Math.max(0,(absoluteY-index*stride)/height),height:Math.min(1,Number(box.height||0)*totalHeight/height)};
  };
  const regions=[];
  for(const region of result.regions){
    let before=localBox(region.before,beforePageNumber),after=localBox(region.after,afterPageNumber);
    // Row diff gives an added/removed row a synthetic box on the opposite side
    // for overlay display. That box has no document-page identity, so decide
    // membership from the side on which the row actually exists.
    if(region.kind==='added'&&!after)continue;
    if(region.kind==='removed'&&!before)continue;
    if(!before&&!after)continue;
    if(region.kind==='added'&&!before)before=after;
    if(region.kind==='removed'&&!after)after=before;
    const combined=diffPdfTextBoxUnion([before,after]);
    regions.push({...region,...combined,before:before||after||combined,after:after||before||combined,source:'pdf-document-row'});
  }
  return {regions:mergeAdjacentDiffTextRegions(regions),confident:true,documentChanged:result.regions.length>0};
}
function buildTextLayoutShiftDiffResult(beforeItems,afterItems,width,height){
  const empty={regions:[],confident:false},bodyRows=items=>groupDiffPdfTextRows(items).filter(row=>row.center>=height*.05&&row.center<=height*.95);
  const beforeRows=bodyRows(beforeItems),afterRows=bodyRows(afterItems);
  if(beforeRows.length<4||beforeRows.length!==afterRows.length||beforeRows.length>500)return empty;
  if(beforeRows.some((row,index)=>row.signature!==afterRows[index].signature))return empty;
  const offsets=beforeRows.map((row,index)=>afterRows[index].center-row.center);
  const rowHeight=Math.max(1,...beforeRows.flatMap(row=>row.items.map(item=>Number(item.height||0))));
  const threshold=Math.max(1.5,rowHeight*.14),jumps=[];
  for(let index=1;index<offsets.length;index++)if(Math.abs(offsets[index]-offsets[index-1])>=threshold)jumps.push(index);
  if(!jumps.length||jumps.length>6)return empty;
  const start=Math.max(0,jumps[0]-1),end=Math.min(beforeRows.length-1,jumps[jumps.length-1]);
  const beforeBox=diffPdfTextPixelBox(beforeRows.slice(start,end+1).flatMap(row=>row.items),5,width,height);
  const afterBox=diffPdfTextPixelBox(afterRows.slice(start,end+1).flatMap(row=>row.items),5,width,height);
  const combined=diffPdfTextBoxUnion([beforeBox,afterBox]);if(!combined)return empty;
  return {regions:[{regionId:'',kind:'modified',...combined,before:beforeBox||combined,after:afterBox||combined,confidence:1,pixelCount:0,source:'pdf-layout'}],confident:true};
}
function diffPdfTextItemsInBand(items,band,width,height){
  if(!band)return [];
  const left=Number(band.x||0)*width,top=Number(band.y||0)*height;
  const right=left+Number(band.width||0)*width,bottom=top+Number(band.height||0)*height;
  return items.filter(item=>{
    const centerX=Number(item.x||0)+Number(item.width||0)/2,centerY=Number(item.y||0)+Number(item.height||0)/2;
    return centerX>=left&&centerX<=right&&centerY>=top&&centerY<=bottom;
  });
}
function buildLocalizedTextRowStructureDiffResult(beforeItems,afterItems,width,height,analysis){
  if(!analysis?.tableRowStructureDetected||!analysis?.tableRowStructureBand)return {regions:[],confident:false};
  return buildTextRowStructureDiffResult(
    diffPdfTextItemsInBand(beforeItems,analysis.tableRowStructureBand,width,height),
    diffPdfTextItemsInBand(afterItems,analysis.tableRowStructureBand,width,height),width,height);
}
function buildNumericTextDiffResult(beforeItems,afterItems,width,height){
  const empty={regions:[],changedGroupCount:0,numericGroupCount:0,numericOnly:false};
  if(beforeItems.length>1500||afterItems.length>1500)return empty;
  const matched=pairChangedDiffPdfNumbers(beforeItems,afterItems,width,height);
  // A small semantic edit should yield only a few spatial pairs. Reject a noisy
  // extraction-order/layout cascade instead of flooding the page with highlights.
  if(!matched.pairs.length||matched.pairs.length>8)return {...empty,changedGroupCount:matched.unmatchedBefore+matched.unmatchedAfter};
  const regions=[];
  for(const pair of matched.pairs){
    const beforeBox=diffPdfTextPixelBox([pair.before],4,width,height),afterBox=diffPdfTextPixelBox([pair.after],4,width,height);
    const combined=diffPdfTextPixelBox([pair.before,pair.after],4,width,height);
    if(!combined)continue;
    regions.push({regionId:'',kind:'modified',...combined,before:beforeBox||afterBox||combined,after:afterBox||beforeBox||combined,confidence:1,pixelCount:0,source:'pdf-text',
      beforeText:diffRegionText(pair.before?.text),afterText:diffRegionText(pair.after?.text)});
  }
  const sameNonNumericContent=diffPdfTextTemplatesMatch(beforeItems,afterItems)||
    diffPdfNonNumericFingerprint(beforeItems)===diffPdfNonNumericFingerprint(afterItems);
  const numericOnly=regions.length>0&&matched.unmatchedBefore===regions.length&&matched.unmatchedAfter===regions.length&&sameNonNumericContent;
  return {regions,changedGroupCount:matched.unmatchedBefore+matched.unmatchedAfter,numericGroupCount:regions.length,numericOnly};
}
function buildNumericTextDiffRegions(beforeItems,afterItems,width,height){
  return buildNumericTextDiffResult(beforeItems,afterItems,width,height).regions;
}
// 枠に添える変更前後の文字。表示には使わず、変更点PDF用に集めるときだけ読む。
function diffRegionText(value){
  return normalizeDiffPdfText(value).slice(0,DIFF_REGION_TEXT_LIMIT);
}
// 文字の付いていない枠（行の増減・ずれ・画素だけの枠・ページ全体の枠）に、枠の中の文字を添える。
// 増えた枠は今回の文字、なくなった枠は前回の文字。変更・不明の枠は、前後で同じ文字（ずれただけ）を
// 除いた残りだけを読む順に並べる（残りが無ければ添えない）。変更点PDF用で、表示には使わない。
function attachDiffRegionChangedText(regions,beforeItems,afterItems,width,height){
  const inBox=(items,box)=>box?dedupeDiffPdfRowItems(diffPdfTextItemsInBand(items,box,width,height)):[];
  const readingOrder=items=>[...items].sort((a,b)=>{
    const ay=Number(a.y||0)+Number(a.height||0)/2,by=Number(b.y||0)+Number(b.height||0)/2;
    return Math.abs(ay-by)>Math.max(3,Math.min(Number(a.height||0),Number(b.height||0))*.5)?ay-by:Number(a.x||0)-Number(b.x||0);
  });
  const join=items=>diffRegionText(readingOrder(items).map(item=>item.text).join(' '));
  return regions.map(region=>{
    if(!region||region.beforeText||region.afterText)return region;
    const kind=String(region.kind||'');
    const before=kind==='added'?[]:inBox(beforeItems,region.before||region);
    const after=kind==='removed'?[]:inBox(afterItems,region.after||region);
    if(kind==='added'||kind==='removed')return {...region,beforeText:join(before),afterText:join(after)};
    const counts=new Map();
    for(const item of before){const key=normalizeDiffPdfText(item.text);counts.set(key,(counts.get(key)||0)+1);}
    const afterOnly=[];
    for(const item of after){const key=normalizeDiffPdfText(item.text),count=counts.get(key)||0;if(count>0)counts.set(key,count-1);else afterOnly.push(item);}
    const beforeOnly=[];
    for(const item of readingOrder(before)){const key=normalizeDiffPdfText(item.text),count=counts.get(key)||0;if(count>0){counts.set(key,count-1);beforeOnly.push(item);}}
    return {...region,beforeText:join(beforeOnly),afterText:join(afterOnly)};
  });
}
function diffPdfTextItemDistance(before,after,width,height){
  const beforeX=Number(before.x||0)+Number(before.width||0)/2,afterX=Number(after.x||0)+Number(after.width||0)/2;
  const beforeY=Number(before.y||0)+Number(before.height||0)/2,afterY=Number(after.y||0)+Number(after.height||0)/2;
  const dx=Math.abs(beforeX-afterX)/Math.max(1,width),dy=Math.abs(beforeY-afterY)/Math.max(1,height);
  return {dx,dy,score:dy*6+dx};
}
function buildTextFragmentDiffResult(beforeItems,afterItems,width,height){
  const empty={regions:[],confident:false};
  if(beforeItems.length>1500||afterItems.length>1500)return empty;
  const clean=items=>dedupeDiffPdfRowItems(items).map(item=>({...item,signature:normalizeDiffPdfText(item.text)})).filter(item=>item.signature);
  const before=clean(beforeItems),after=clean(afterItems),beforeUsed=new Uint8Array(before.length),afterUsed=new Uint8Array(after.length),exact=[];
  for(let beforeIndex=0;beforeIndex<before.length;beforeIndex++)for(let afterIndex=0;afterIndex<after.length;afterIndex++){
    if(before[beforeIndex].signature!==after[afterIndex].signature)continue;
    exact.push({beforeIndex,afterIndex,...diffPdfTextItemDistance(before[beforeIndex],after[afterIndex],width,height)});
  }
  exact.sort((a,b)=>a.score-b.score);
  for(const candidate of exact){
    if(beforeUsed[candidate.beforeIndex]||afterUsed[candidate.afterIndex])continue;
    beforeUsed[candidate.beforeIndex]=1;afterUsed[candidate.afterIndex]=1;
  }
  const unmatchedBefore=before.map((item,index)=>({item,index})).filter(entry=>!beforeUsed[entry.index]);
  const unmatchedAfter=after.map((item,index)=>({item,index})).filter(entry=>!afterUsed[entry.index]);
  if(!unmatchedBefore.length&&!unmatchedAfter.length)return empty;
  if(unmatchedBefore.length+unmatchedAfter.length>24)return empty;
  const changedCandidates=[];
  for(let beforeIndex=0;beforeIndex<unmatchedBefore.length;beforeIndex++)for(let afterIndex=0;afterIndex<unmatchedAfter.length;afterIndex++){
    const a=unmatchedBefore[beforeIndex].item,b=unmatchedAfter[afterIndex].item,distance=diffPdfTextItemDistance(a,b,width,height);
    const rowTolerance=Math.max(.014,(Number(a.height||0)+Number(b.height||0))*1.6/Math.max(1,height));
    const columnTolerance=Math.max(.035,(Number(a.width||0)+Number(b.width||0))*1.5/Math.max(1,width));
    if(distance.dy<=rowTolerance&&distance.dx<=Math.min(.16,columnTolerance))changedCandidates.push({beforeIndex,afterIndex,...distance});
  }
  changedCandidates.sort((a,b)=>a.score-b.score);
  const pairedBefore=new Uint8Array(unmatchedBefore.length),pairedAfter=new Uint8Array(unmatchedAfter.length),regions=[];
  for(const candidate of changedCandidates){
    if(pairedBefore[candidate.beforeIndex]||pairedAfter[candidate.afterIndex])continue;
    pairedBefore[candidate.beforeIndex]=1;pairedAfter[candidate.afterIndex]=1;
    const a=unmatchedBefore[candidate.beforeIndex].item,b=unmatchedAfter[candidate.afterIndex].item;
    const beforeBox=diffPdfTextPixelBox([a],4,width,height),afterBox=diffPdfTextPixelBox([b],4,width,height),combined=diffPdfTextBoxUnion([beforeBox,afterBox]);
    if(combined)regions.push({regionId:'',kind:'modified',...combined,before:beforeBox||combined,after:afterBox||combined,confidence:1,pixelCount:0,source:'pdf-fragment',beforeText:diffRegionText(a.text),afterText:diffRegionText(b.text)});
  }
  for(let index=0;index<unmatchedBefore.length;index++)if(!pairedBefore[index]){
    const item=unmatchedBefore[index].item,box=diffPdfTextPixelBox([item],4,width,height);if(box)regions.push({regionId:'',kind:'removed',...box,before:box,after:box,confidence:1,pixelCount:0,source:'pdf-fragment',beforeText:diffRegionText(item.text),afterText:''});
  }
  for(let index=0;index<unmatchedAfter.length;index++)if(!pairedAfter[index]){
    const item=unmatchedAfter[index].item,box=diffPdfTextPixelBox([item],4,width,height);if(box)regions.push({regionId:'',kind:'added',...box,before:box,after:box,confidence:1,pixelCount:0,source:'pdf-fragment',beforeText:'',afterText:diffRegionText(item.text)});
  }
  return {regions,confident:regions.length>0&&regions.length<=12};
}
function diffRegionsOverlap(first,second){
  const a=first?.after||first?.before||first,b=second?.after||second?.before||second;
  const left=Math.max(Number(a?.x||0),Number(b?.x||0)),top=Math.max(Number(a?.y||0),Number(b?.y||0));
  const right=Math.min(Number(a?.x||0)+Number(a?.width||0),Number(b?.x||0)+Number(b?.width||0));
  const bottom=Math.min(Number(a?.y||0)+Number(a?.height||0),Number(b?.y||0)+Number(b?.height||0));
  if(right<=left||bottom<=top)return false;
  const intersection=(right-left)*(bottom-top),smaller=Math.max(.0000001,Math.min(Number(a?.width||0)*Number(a?.height||0),Number(b?.width||0)*Number(b?.height||0)));
  return intersection/smaller>=.2;
}
function diffRegionsShareTextRow(imageRegion,textRegion){
  for(const side of ['before','after']){
    const image=imageRegion?.[side]||imageRegion,text=textRegion?.[side]||textRegion;
    const imageTop=Number(image?.y||0),imageHeight=Number(image?.height||0),textTop=Number(text?.y||0),textHeight=Number(text?.height||0);
    const overlap=Math.min(imageTop+imageHeight,textTop+textHeight)-Math.max(imageTop,textTop);
    const verticalRatio=overlap/Math.max(.0000001,Math.min(imageHeight,textHeight));
    const rowLike=Number(image?.width||0)>=Math.max(.18,Number(text?.width||0)*2.5)&&imageHeight<=Math.max(.12,textHeight*4);
    if(verticalRatio>=.55&&rowLike)return true;
  }
  return false;
}
function mergeDiffRegionsWithText(imageRegions,textRegions){
  const merged=[...textRegions];
  for(const region of imageRegions)if(!textRegions.some(textRegion=>diffRegionsOverlap(region,textRegion)||diffRegionsShareTextRow(region,textRegion)))merged.push(region);
  merged.sort((a,b)=>Number(a?.y||0)-Number(b?.y||0)||Number(a?.x||0)-Number(b?.x||0));
  return merged.map((region,index)=>({...region,regionId:`browser-r${String(index+1).padStart(4,'0')}`}));
}
function diffHasLocalizedRowSignal(analysis,imageRegions,rowRegions){
  if(analysis?.rowStructureAdjusted||analysis?.tableRowStructureDetected)return true;
  if(analysis?.fallbackUsed||!imageRegions.length||!rowRegions.length)return false;
  return rowRegions.every(textRegion=>imageRegions.some(imageRegion=>{
    for(const side of ['before','after']){
      const image=imageRegion?.[side]||imageRegion,text=textRegion?.[side]||textRegion;
      const imageTop=Number(image?.y||0),imageHeight=Number(image?.height||0),textTop=Number(text?.y||0),textHeight=Number(text?.height||0);
      const overlap=Math.min(imageTop+imageHeight,textTop+textHeight)-Math.max(imageTop,textTop);
      const imageWidth=Number(image?.width||0),textWidth=Number(text?.width||0);
      if(overlap/Math.max(.0000001,Math.min(imageHeight,textHeight))>=.45&&
        imageWidth>=Math.max(.12,textWidth*.65)&&imageHeight<=Math.max(.1,textHeight*4.5))return true;
    }
    return false;
  }));
}
function selectDiffSemanticResult(beforeItems,afterItems,width,height,analysis,imageRegions,documentRowDiff=null){
  const textDiff=buildNumericTextDiffResult(beforeItems,afterItems,width,height),textRegions=textDiff.regions;
  // A small numeric-only edit is stronger evidence than PDF.js row grouping. Excel
  // PDFs sometimes duplicate a glyph run on a nearby baseline and fake an extra row.
  if(textDiff.numericOnly&&textRegions.length>0&&textRegions.length<=8){
    return {mode:'numeric',regions:mergeDiffRegionsWithText([],textRegions),message:''};
  }
  if(documentRowDiff?.confident&&documentRowDiff.documentChanged){
    if(documentRowDiff.regions.length)return {mode:'row',regions:mergeDiffRegionsWithText([],documentRowDiff.regions),message:''};
    return {mode:'document-reflow',regions:[],suppressRaster:true,message:'このページの変更は別のページにあります（改ページで移動しただけです）。'};
  }
  const pageRowDiff=buildTextRowStructureDiffResult(beforeItems,afterItems,width,height);
  const tableRowDiff=pageRowDiff.confident?pageRowDiff:buildLocalizedTextRowStructureDiffResult(beforeItems,afterItems,width,height,analysis);
  const rowDiff=tableRowDiff.confident?tableRowDiff:buildColumnTextRowStructureDiffResult(beforeItems,afterItems,width,height);
  // Text-row LCS alone is not enough. Require an independent raster row-shift signal
  // so harmless PDF text fragmentation cannot replace a valid numeric result.
  if(rowDiff.confident&&diffHasLocalizedRowSignal(analysis,imageRegions,rowDiff.regions)){
    return {mode:'row',regions:mergeDiffRegionsWithText([],rowDiff.regions),message:''};
  }
  const layoutDiff=buildTextLayoutShiftDiffResult(beforeItems,afterItems,width,height);
  if(layoutDiff.confident&&diffHasLocalizedRowSignal(analysis,imageRegions,layoutDiff.regions)){
    return {mode:'layout',regions:mergeDiffRegionsWithText([],layoutDiff.regions),message:''};
  }
  const fragmentDiff=buildTextFragmentDiffResult(beforeItems,afterItems,width,height);
  if(fragmentDiff.confident){
    // Preserve high-confidence structural bands, but replace low-confidence raster
    // fragments with exact PDF text boxes. This keeps cumulative cell edits visible
    // without exposing every antialiasing fragment produced by a simultaneous resize.
    const structuralRegions=imageRegions.filter(region=>region?.before&&region?.after||Number(region?.confidence||0)>=.9);
    return {mode:'text-fragment',regions:mergeDiffRegionsWithText(structuralRegions,fragmentDiff.regions),message:''};
  }
  if(textRegions.length){
    return {mode:'numeric-supplement',regions:mergeDiffRegionsWithText(imageRegions,textRegions),message:''};
  }
  return {mode:'image',regions:imageRegions,message:''};
}
function getDiffAnalysisWorker(){
  if(diffAnalysisWorker)return diffAnalysisWorker;
  diffAnalysisWorker=new Worker(new URL('diff-worker.js?v=20260808_v23',location.href));
  diffAnalysisWorker.onmessage=event=>{
    const payload=event.data||{},pending=diffAnalysisPending.get(payload.id);
    if(!pending)return;
    diffAnalysisPending.delete(payload.id);
    if(payload.error)pending.reject(new Error(payload.error));else pending.resolve(payload);
  };
  diffAnalysisWorker.onerror=event=>{
    const error=new Error(event.message||'ブラウザ内の差分解析に失敗しました。');
    for(const pending of diffAnalysisPending.values())pending.reject(error);
    diffAnalysisPending.clear();
    try{diffAnalysisWorker.terminate();}catch{}
    diffAnalysisWorker=null;
  };
  return diffAnalysisWorker;
}
function analyzeDiffCanvases(beforeCanvas,afterCanvas,width,height){
  const before=beforeCanvas.getContext('2d',{willReadFrequently:true}).getImageData(0,0,width,height);
  const after=afterCanvas.getContext('2d',{willReadFrequently:true}).getImageData(0,0,width,height);
  const id=++diffAnalysisRequestSerial;
  return new Promise((resolve,reject)=>{
    diffAnalysisPending.set(id,{resolve,reject});
    try{getDiffAnalysisWorker().postMessage({id,width,height,before:before.data.buffer,after:after.data.buffer},[before.data.buffer,after.data.buffer]);}
    catch(error){diffAnalysisPending.delete(id);reject(error);}
  });
}
// 差分画面とは別の Worker で画素比較する（変更点PDF用の収集）。差分画面の clearDiffBrowserResources が
// 待ち中の解析を打ち切っても、収集中の計算は巻き込まれない。使い終わったら close() で Worker を止める。
function createDiffAnalysisSession(){
  let worker=null,serial=0;
  const pending=new Map();
  const fail=error=>{
    for(const item of pending.values())item.reject(error);
    pending.clear();
    if(worker){try{worker.terminate();}catch{}worker=null;}
  };
  const analyze=(beforeCanvas,afterCanvas,width,height)=>{
    const before=beforeCanvas.getContext('2d',{willReadFrequently:true}).getImageData(0,0,width,height);
    const after=afterCanvas.getContext('2d',{willReadFrequently:true}).getImageData(0,0,width,height);
    const id=++serial;
    return new Promise((resolve,reject)=>{
      pending.set(id,{resolve,reject});
      try{
        if(!worker){
          worker=new Worker(new URL('diff-worker.js?v=20260808_v23',location.href));
          worker.onmessage=event=>{
            const payload=event.data||{},item=pending.get(payload.id);if(!item)return;
            pending.delete(payload.id);
            if(payload.error)item.reject(new Error(payload.error));else item.resolve(payload);
          };
          worker.onerror=event=>fail(new Error(event.message||'ブラウザ内の差分解析に失敗しました。'));
        }
        worker.postMessage({id,width,height,before:before.data.buffer,after:after.data.buffer},[before.data.buffer,after.data.buffer]);
      }catch(error){pending.delete(id);reject(error);}
    });
  };
  return {analyze,close:()=>fail(new Error('変更点の比較を終えました。'))};
}
function fullDiffRegion(kind,width,height){
  const inset=Math.max(6,Math.floor(Math.min(width,height)/250));
  return {regionId:'browser-r0001',kind,x:inset/width,y:inset/height,width:Math.max(1,width-inset*2)/width,height:Math.max(1,height-inset*2)/height,confidence:1,pixelCount:width*height};
}
function cacheDiffBrowserPage(key,result){
  if(diffBrowserPageCache.has(key))diffBrowserPageCache.delete(key);
  diffBrowserPageCache.set(key,result);
  while(diffBrowserPageCache.size>DIFF_PAGE_CACHE_LIMIT)diffBrowserPageCache.delete(diffBrowserPageCache.keys().next().value);
}
function setDiffBrowserProgress(active,message='',percent=0){
  const box=$('diff-progress');
  box?.classList.toggle('hidden',!active);
  if($('diff-progress-text'))$('diff-progress-text').textContent=message||'表示ページを比較しています。';
  if($('diff-progress-fill'))$('diff-progress-fill').style.width=`${Math.max(0,Math.min(100,Number(percent)||0))}%`;
}
function clearDiffBrowserResources(dropDocuments=false){
  beginDiffBrowserRender();
  for(const pending of diffAnalysisPending.values())pending.reject(new Error('比較画面を切り替えました。'));
  diffAnalysisPending.clear();
  if(dropDocuments){
    if(diffAnalysisWorker){try{diffAnalysisWorker.terminate();}catch{}diffAnalysisWorker=null;}
    for(const promise of diffPdfDocumentCache.values())Promise.resolve(promise).then(doc=>doc?.destroy?.()).catch(()=>{});
    diffPdfDocumentCache.clear();
    diffPdfTextDocumentCache.clear();
  }
  diffBrowserPageCache.clear();setDiffBrowserProgress(false);
  for(const id of ['diff-before-base','diff-after-underlay','diff-after-base'])clearDiffCanvas(id);
}
// 「くわしく見る」の1ページの計算（PDF.js の描画 → diff-worker.js の画素比較 → PDF.js の文字照合）。
// 画面には触らない。進み具合は onProgress(message,percent) で返し、isStale() が true になったら null を返す。
// 差分画面（buildDiffBrowserPage）と変更点PDF用の収集（collectPackChangeReportDetails）が同じ計算を使う。
async function computeDiffPageResult(sheet,pageIndex,{isStale=()=>false,onProgress=null,source=diffViewComputeSource()}={}){
  const progress=(message,percent)=>{if(onProgress)onProgress(message,percent);};
  const pageNumber=pageIndex+1,mappedPage=asArray(sheet?.pages)[pageIndex]||null,kind=String(mappedPage?.comparisonKind||sheet?.kind||'modified');
  const beforePageNumber=mappedPage&&Object.hasOwn(mappedPage,'beforePageNumber')?Number(mappedPage.beforePageNumber||0):pageNumber;
  const afterPageNumber=mappedPage&&Object.hasOwn(mappedPage,'afterPageNumber')?Number(mappedPage.afterPageNumber||0):pageNumber;
  const needBefore=kind!=='added'&&beforePageNumber>0&&beforePageNumber<=Math.max(Number(sheet?.beforePages||0),1);
  const needAfter=kind!=='removed'&&afterPageNumber>0&&afterPageNumber<=Math.max(Number(sheet?.afterPages||0),1);
  progress('PDFを表示用に描画しています。',25);
  const [beforeRaw,afterRaw]=await Promise.all([needBefore?renderDiffPdfPage('before',sheet,beforePageNumber,isStale,source):Promise.resolve(null),needAfter?renderDiffPdfPage('after',sheet,afterPageNumber,isStale,source):Promise.resolve(null)]);
  if(isStale())return null;
  const width=Math.max(beforeRaw?.canvas?.width||0,afterRaw?.canvas?.width||0),height=Math.max(beforeRaw?.canvas?.height||0,afterRaw?.canvas?.height||0);
  if(!width||!height)throw new Error('表示できるPDFページがありません。');
  const normalizeCanvas=rendered=>{
    const raw=rendered?.canvas||null;
    if(raw&&raw.width===width&&raw.height===height)return raw;
    const canvas=createWhiteDiffCanvas(width,height);
    if(raw)canvas.getContext('2d',{alpha:false}).drawImage(raw,0,0);
    return canvas;
  };
  // 通常は前後PDFが同じ寸法なので、描画済みCanvasをそのまま解析・表示し、
  // 同じ全面Canvasの再作成とdrawImageを2回分省略する。
  const beforeCanvas=normalizeCanvas(beforeRaw),afterCanvas=normalizeCanvas(afterRaw);
  let regions=[],status='ready',message=String(mappedPage?.mappingMessage||''),analysis=null,noiseSuppressed=false,analysisFailed=false,textPair=null;
  const exactSame=kind==='unchanged'||(!mappedPage&&asArray(sheet?.unchangedPageNumbers).map(Number).includes(pageNumber));
  if(kind==='added')regions=[fullDiffRegion('added',width,height)];
  else if(kind==='removed')regions=[fullDiffRegion('removed',width,height)];
  else if(kind==='unknown'){regions=[fullDiffRegion('unknown',width,height)];status='unknown';message=message||'信頼できる差分領域を判定できません。';}
  else if(kind!=='unchanged'&&!exactSame){
    progress('表示ページの違いを解析しています。',70);
    try{
      // 画像側が位置ずれを差分として拾っても数値照合を省略しない。PDF文字抽出は
      // ワーカー解析と並行して開始し、変更ページの待ち時間増加を抑える。
      const textPromise=beforeRaw&&afterRaw
        ?Promise.all([extractDiffPdfTextItems(beforeRaw,isStale),extractDiffPdfTextItems(afterRaw,isStale)]).catch(()=>null)
        :Promise.resolve(null);
      const documentTextPromise=beforeRaw&&afterRaw&&diffSheetPageCount(sheet)>1
        ?Promise.all([extractDiffPdfDocumentTextPages('before',sheet,source),extractDiffPdfDocumentTextPages('after',sheet,source)]).catch(()=>null)
        :Promise.resolve(null);
      analysis=await source.analyze(beforeCanvas,afterCanvas,width,height);if(isStale())return null;regions=asArray(analysis.regions);
      progress('PDF内の文字を照合しています。',85);
      textPair=await textPromise;
      const documentTextPair=await documentTextPromise;
      if(isStale())return null;
      if(textPair){
        const documentRowDiff=documentTextPair?buildDocumentTextRowStructureDiffResult(documentTextPair[0],documentTextPair[1],width,height,beforePageNumber,afterPageNumber):null;
        const semantic=selectDiffSemanticResult(textPair[0],textPair[1],width,height,analysis,regions,documentRowDiff);
        regions=semantic.regions;
        if(semantic.message)message=semantic.message;
        if(semantic.suppressRaster)noiseSuppressed=true;
        if(semantic.mode!=='row'&&shouldSuppressDiffRasterNoise(textPair[0],textPair[1],analysis,regions,width,height)){
          regions=[];noiseSuppressed=true;message='このページに目に見える変更はありません。';
        }
      }
      if(!regions.length&&!noiseSuppressed){regions=[fullDiffRegion('modified',width,height)];status='unknown';message='変更は検出されましたが位置を絞り込めないため、ページ全体を強調しています。';}
      if(textPair)regions=attachDiffRegionChangedText(regions,textPair[0],textPair[1],width,height);
    }
    catch(error){regions=[fullDiffRegion('unknown',width,height)];status='unknown';message=userFriendlyError(error.message);analysisFailed=true;}
  }else if(kind==='modified'&&exactSame)message='このページに変更はありません。同じ原稿内の別ページに変更があります。';
  const page={pageNumber,beforePageNumber:needBefore?beforePageNumber:0,afterPageNumber:needAfter?afterPageNumber:0,comparisonKind:kind,width,height,pageSizeChanged:!!beforeRaw&&!!afterRaw&&(beforeRaw.canvas.width!==afterRaw.canvas.width||beforeRaw.canvas.height!==afterRaw.canvas.height),status,message,confidence:status==='unknown'?0:1,changedRatio:Number(analysis?.changedRatio||0),regionCount:regions.length,alignmentAdjusted:!!analysis?.alignmentAdjusted,analysisFailed,regions};
  return {sheetKey:String(sheet?.sheetKey||''),pageIndex,page,beforeCanvas,afterCanvas};
}
// 差分画面の1ページ。計算は computeDiffPageResult に任せ、ここは表示の通し番号と進み具合の帯だけを受け持つ。
async function buildDiffBrowserPage(sheet,pageIndex,serial){
  const isStale=()=>serial!==diffBrowserRenderSerial;
  return computeDiffPageResult(sheet,pageIndex,{isStale,onProgress:(message,percent)=>{if(!isStale())setDiffBrowserProgress(true,message,percent);},source:diffViewComputeSource()});
}
function paintDiffBrowserPage(result){
  if(!result)return;
  copyDiffCanvas('diff-before-base',result.beforeCanvas);copyDiffCanvas('diff-after-underlay',result.beforeCanvas);copyDiffCanvas('diff-after-base',result.afterCanvas);
  const page=result.page;
  renderDiffRegionLayer('before',page.regions);renderDiffRegionLayer('after',page.regions);
  if(diffViewState.regionIndex>=page.regions.length)diffViewState.regionIndex=-1;
  if($('diff-region-count'))$('diff-region-count').textContent=page.regions.length?(diffViewState.regionIndex>=0?`${diffViewState.regionIndex+1} / ${page.regions.length}件`:`${page.regions.length}件`):'0件';
  $('diff-prev-region').disabled=!diffRegionTargets().length;$('diff-next-region').disabled=!diffRegionTargets().length;
  setDiffPaneEmpty('before',page.comparisonKind==='added'?'前回版には存在しません':'');
  setDiffPaneEmpty('after',page.comparisonKind==='removed'?'現在版では削除されています':'');
  applyDiffHighlightSettings();applyDiffMode();updateDiffStageScale();
}
// 版（fromVersionId／toVersionId）は履歴の2版と両方そろったときだけ送る。送るとサーバーはその版どうしだけを比べる。
function diffDetailPath(workbookId,range={}){
  const params=new URLSearchParams({workbookId:String(workbookId||'')});
  const fromSnapshotId=String(range?.fromSnapshotId||''),toSnapshotId=String(range?.toSnapshotId||'');
  if(fromSnapshotId&&toSnapshotId){
    params.set('fromSnapshotId',fromSnapshotId);
    params.set('toSnapshotId',toSnapshotId);
    const fromVersionId=String(range?.fromVersionId||''),toVersionId=String(range?.toVersionId||'');
    if(fromVersionId&&toVersionId){params.set('fromVersionId',fromVersionId);params.set('toVersionId',toVersionId);}
  }
  return `/api/history/diff-detail?${params.toString()}`;
}
function diffDetailRequestPath(){
  return diffDetailPath(diffViewState.workbookId,diffViewState);
}
function prefetchAutomaticDiffDetail(workbookId){
  const id=String(workbookId||'');if(!id)return;
  const path='/api/history/diff-detail?'+new URLSearchParams({workbookId:id}).toString();
  void fetchDiffDetailResponse(path,id).catch(()=>{});
}

async function fetchDiffDetailResponse(path,workbookId){
  const workbook=getWorkbook(workbookId)||{};
  const key=path+'|'+String(workbook.lastRenderedSnapshotId||'')+'|'+String(workbook.lastRenderedVersionId||'');
  if(diffDetailResponseCache.has(key)){
    const cached=diffDetailResponseCache.get(key);
    diffDetailResponseCache.delete(key);diffDetailResponseCache.set(key,cached);
    return cached;
  }
  const promise=(async()=>{
    let lastError=null;
    for(let attempt=0;attempt<2;attempt++){
      const controller=new AbortController();
      const timer=setTimeout(()=>controller.abort(),DIFF_DETAIL_TIMEOUT_MS);
      try{return await api(path,{signal:controller.signal});}
      catch(error){
        lastError=error;
        if(error?.name!=='AbortError')throw error;
        if(attempt===0){
          if(isDiffModalOpen()&&diffViewState.workbookId===String(workbookId||'')&&$('diff-subtitle')){
            $('diff-subtitle').textContent='共有フォルダーの応答を再確認しています。';
          }
          await sleep(250);
          continue;
        }
      }finally{clearTimeout(timer);}
    }
    const error=new Error('共有フォルダーから比較情報を取得できませんでした。比較画面を閉じて、もう一度開いてください。');
    error.cause=lastError;throw error;
  })();
  diffDetailResponseCache.set(key,promise);
  while(diffDetailResponseCache.size>DIFF_DETAIL_CACHE_LIMIT)diffDetailResponseCache.delete(diffDetailResponseCache.keys().next().value);
  let loaded;
  try{loaded=await promise;}catch(error){if(diffDetailResponseCache.get(key)===promise)diffDetailResponseCache.delete(key);throw error;}
  // 「比較できない」などの一時的な応答は持ち続けない。開き直したときに取り直す。
  if(String(loaded?.detail?.status||'')!=='ready'&&diffDetailResponseCache.get(key)===promise)diffDetailResponseCache.delete(key);
  return loaded;
}

function updateDiffProgress(generation={}){
  const box=$('diff-progress');
  const status=String(generation.status||'');
  const active=!['','idle','completed','failed'].includes(status);
  box?.classList.toggle('hidden',!active);
  const percent=Math.max(0,Math.min(100,Number(generation.percent||0)));
  if($('diff-progress-text'))$('diff-progress-text').textContent=String(generation.message||'差分画像を準備しています。');
  if($('diff-progress-fill'))$('diff-progress-fill').style.width=`${percent}%`;
}
function renderDiffSummary(){
  const box=$('diff-summary');if(!box)return;
  const summary=diffViewState.detail?.summary||{};
  const definitions=[
    ['all','すべて',asArray(diffViewState.detail?.sheets).length],
    ['modified','変更',Number(summary.changed||0)],
    ['added','追加',Number(summary.added||0)],
    ['removed','削除',Number(summary.removed||0)],
    ['unknown','見比べできません',Number(summary.unknown||0)],
    ['unchanged','変更なし',Number(summary.unchanged||0)],
    ['confirmed','確認済み',Number(summary.confirmed||0)]
  ];
  box.innerHTML=definitions.map(([key,label,count])=>`<button class="${escapeAttr(key)} ${diffViewState.filter===key?'active':''}" type="button" data-diff-filter="${escapeAttr(key)}">${escapeHtml(label)} ${count}</button>`).join('');
  box.querySelectorAll('[data-diff-filter]').forEach(btn=>btn.addEventListener('click',()=>{
    diffViewState.filter=btn.dataset.diffFilter||'all';
    if(diffViewState.filter==='confirmed'){
      diffViewState.unreviewedOnly=false;
      if($('diff-unreviewed-only'))$('diff-unreviewed-only').checked=false;
    }
    const visible=diffFilteredSheets();
    if(!visible.some(s=>String(s.sheetKey||'')===diffViewState.selectedSheetKey)){
      diffViewState.selectedSheetKey=String(visible[0]?.sheetKey||'');
      diffViewState.pageIndex=preferredDiffPageIndex(visible[0]);diffViewState.regionIndex=-1;
    }
    renderDiffSummary();renderDiffSheetList();renderDiffPage();
  }));
}
function renderDiffSheetList(){
  const box=$('diff-sheet-list');if(!box)return;
  const sheets=diffFilteredSheets();
  if(!sheets.length){box.innerHTML='<div class="empty-state">比較対象のページ項目はありません。</div>';return;}
  box.innerHTML=sheets.map(sheet=>{
    const meta=diffKindMeta(sheet.kind);
    const pages=Math.max(Number(sheet.beforePages||0),Number(sheet.afterPages||0),asArray(sheet.pages).length);
    const sheetStatus=String(sheet.status||'');
    const cached=[...diffBrowserPageCache.values()].filter(item=>item.sheetKey===String(sheet.sheetKey||'')).length;
    const confidence=diffMatchConfidenceLabel(sheet);
    const browserDetail=sourceTypeValue(diffSource())==='excel'?`${pages}ページ・ブラウザ比較${cached?`済 ${cached}`:'（表示時）'}`:`ブラウザ比較${cached?'済':'（表示時）'}`;
    const detail=sheetStatus==='unknown'?(sheet.message||'対応を確定できないため目視確認が必要です。'):browserDetail;
    const displayName=diffUnitDisplayName(sheet);
    return `<button class="diff-sheet-item ${sheet.confirmed?'confirmed':''} ${String(sheet.sheetKey||'')===diffViewState.selectedSheetKey?'active':''}" type="button" data-diff-sheet="${escapeAttr(sheet.sheetKey||'')}" title="${escapeAttr(`${displayName}・${confidence}${sheet.confirmed?'・確認済み':''}`)}"><span class="diff-sheet-kind ${escapeAttr(sheet.kind||'unknown')}">${escapeHtml(meta.mark)}</span><span class="diff-sheet-copy"><strong>${escapeHtml(displayName)}</strong><small>${escapeHtml(meta.label)}・${escapeHtml(confidence)}・${escapeHtml(detail)}</small></span><span class="diff-sheet-reviewed" aria-label="${sheet.confirmed?'確認済み':'未確認'}">${sheet.confirmed?'✓':''}</span></button>`;
  }).join('');
  box.querySelectorAll('[data-diff-sheet]').forEach(btn=>{
    btn.addEventListener('click',()=>selectDiffSheet(btn.dataset.diffSheet||''));
    btn.addEventListener('keydown',e=>{
      if(!['ArrowDown','ArrowUp'].includes(e.key))return;
      e.preventDefault();
      const buttons=[...box.querySelectorAll('[data-diff-sheet]')];
      const index=buttons.indexOf(btn);
      const next=buttons[Math.max(0,Math.min(buttons.length-1,index+(e.key==='ArrowDown'?1:-1)))];
      if(!next)return;
      // selectDiffSheet re-renders this list, destroying the node we just
      // focused, so focus has to be re-applied to its replacement afterwards.
      const nextKey=next.dataset.diffSheet||'';
      selectDiffSheet(nextKey,false);
      box.querySelector(`[data-diff-sheet="${CSS.escape(nextKey)}"]`)?.focus();
    });
  });
}
function selectDiffSheet(sheetKey,focusList=true){
  const sheet=asArray(diffViewState.detail?.sheets).find(s=>String(s.sheetKey||'')===String(sheetKey||''));
  if(!sheet)return;
  diffViewState.selectedSheetKey=String(sheet.sheetKey||'');diffViewState.pageIndex=preferredDiffPageIndex(sheet);diffViewState.regionIndex=-1;
  renderDiffSheetList();renderDiffPage();
  if(focusList)$('diff-before-viewport')?.focus();
}
function renderDiffReviewControl(){
  const button=$('diff-confirm-sheet'),sheet=diffCurrentSheet();if(!button)return;
  button.disabled=!sheet;
  button.classList.toggle('active',!!sheet?.confirmed);
  button.textContent=sheet?.confirmed?'確認済みを解除':'この項目を確認済みにする';
  button.setAttribute('aria-pressed',String(!!sheet?.confirmed));
}
async function toggleDiffSheetReviewed(button=$('diff-confirm-sheet')){
  const sheet=diffCurrentSheet(),detail=diffViewState.detail,cmp=detail?.comparison||{};if(!sheet||!detail)return;
  const confirmed=!sheet.confirmed;
  await runBusy(button,async()=>{
    const response=await api('/api/history/diff-review',{method:'POST',body:{
      workbookId:diffViewState.workbookId,fromSnapshotId:diffViewState.fromSnapshotId,toSnapshotId:diffViewState.toSnapshotId,
      fromVersionId:diffViewState.fromVersionId,toVersionId:diffViewState.toVersionId,
      baselineVersionId:String(cmp.baselineVersionId||''),currentVersionId:String(cmp.currentVersionId||''),sheetKey:String(sheet.sheetKey||''),confirmed
    }});
    diffDetailResponseCache.clear();
    // 応答待ちの間に別の比較へ切り替わっていたら、その画面へは書き込まない。
    if(diffViewState.detail!==detail)return;
    const confirmedKeys=new Set(asArray(response.review?.confirmedSheetKeys).map(String));
    for(const item of asArray(detail.sheets))item.confirmed=confirmedKeys.has(String(item.sheetKey||''));
    detail.review=response.review||null;
    if(detail.summary)detail.summary.confirmed=confirmedKeys.size;
    const visible=diffFilteredSheets();
    if(!visible.some(item=>String(item.sheetKey||'')===diffViewState.selectedSheetKey)){
      diffViewState.selectedSheetKey=String(visible[0]?.sheetKey||'');diffViewState.pageIndex=preferredDiffPageIndex(visible[0]);diffViewState.regionIndex=-1;
    }
    renderDiffSummary();renderDiffSheetList();renderDiffPage();
  },false);
}
function setDiffPaneEmpty(side,message,loading=false){
  const stage=$(`diff-${side}-stage`),empty=$(`diff-${side}-empty`);
  stage?.classList.toggle('hidden',!!message);
  empty?.classList.toggle('hidden',!message);
  if(empty){empty.textContent=message||'';empty.classList.toggle('ui-skeleton',!!message&&loading);}
}
function updateDiffStageScale(){
  if(!isDiffModalOpen())return;
  const page=diffCurrentPage();if(!page)return;
  const width=Math.max(1,Number(page.width||1)),height=Math.max(1,Number(page.height||1));
  const zoom=String($('diff-zoom')?.value||'fit-width');
  const visibleViewports=[$('diff-before-viewport'),$('diff-after-viewport')].filter(v=>v&&v.offsetParent!==null);
  let scale=1;
  if(zoom==='fit-width'){
    const available=Math.max(160,Math.min(...visibleViewports.map(v=>v.clientWidth||160))-40);
    scale=available/width;
  }else if(zoom==='fit-page'){
    const availableWidth=Math.max(160,Math.min(...visibleViewports.map(v=>v.clientWidth||160))-40);
    const availableHeight=Math.max(180,Math.min(...visibleViewports.map(v=>v.clientHeight||180))-40);
    scale=Math.min(availableWidth/width,availableHeight/height);
  }else{
    scale=Math.max(.25,Math.min(3,Number(zoom)||1));
  }
  for(const id of ['diff-before-stage','diff-after-stage']){
    const stage=$(id);if(!stage)continue;
    stage.style.width=`${Math.max(1,Math.round(width*scale))}px`;
    stage.style.height=`${Math.max(1,Math.round(height*scale))}px`;
  }
  requestAnimationFrame(focusCurrentDiffRegion);
}
function applyDiffHighlightSettings(){
  const enabled=!!$('diff-highlight')?.checked;
  const opacity=Number($('diff-density')?.value||.25);
  document.querySelectorAll('#diff-modal .diff-region-layer').forEach(el=>{
    el.style.display=enabled?'block':'none';
    el.style.setProperty('--diff-region-opacity',String(opacity));
  });
}
function renderDiffRegionLayer(side,regions){
  const layer=$(`diff-${side}-regions`);if(!layer)return;
  layer.replaceChildren();
  const visible=asArray(regions).filter(region=>{
    const kind=String(region?.kind||'modified');
    return kind==='modified'||kind==='unknown'||(kind==='added'&&side==='after')||(kind==='removed'&&side==='before');
  });
  // 以前は領域が13個以上のとき modified のタグを省いていた。するとその状態では
  // 「琥珀の実線枠」と「青の実線枠」を色だけで見分けることになり、加齢による
  // 青と黄の識別低下と正面衝突する。常に文字を出し、密集分は枠の内側に置く。
  const denseRegions=visible.length>12;
  for(const region of visible){
    const kind=['modified','added','removed','unknown'].includes(String(region?.kind||''))?String(region.kind):'modified';
    const geometry=region?.[side]||region;
    const box=document.createElement('span');
    box.className=`diff-region-box ${kind}`;
    const x=Math.max(0,Math.min(1,Number(geometry?.x||0)));
    const y=Math.max(0,Math.min(1,Number(geometry?.y||0)));
    const width=Math.max(0,Math.min(1-x,Number(geometry?.width||0)));
    const height=Math.max(0,Math.min(1-y,Number(geometry?.height||0)));
    box.style.left=`${x*100}%`;box.style.top=`${y*100}%`;box.style.width=`${width*100}%`;box.style.height=`${height*100}%`;
    if(y<.018||denseRegions)box.classList.add('tag-inside');
    {
      const tag=document.createElement('span');
      tag.className='diff-region-tag';
      tag.textContent=kind==='added'?'A':kind==='removed'?'D':kind==='unknown'?'?':'M';
      box.appendChild(tag);
    }
    layer.appendChild(box);
  }
}
function applyDiffMode(){
  const overlay=diffViewState.mode==='overlay';
  $('diff-viewers')?.classList.toggle('overlay-mode',overlay);
  $('diff-mobile-tabs')?.classList.toggle('hidden',overlay);
  $('diff-mode-side')?.classList.toggle('active',!overlay);
  $('diff-mode-overlay')?.classList.toggle('active',overlay);
  $('diff-mode-side')?.setAttribute('aria-pressed',String(!overlay));
  $('diff-mode-overlay')?.setAttribute('aria-pressed',String(overlay));
  $('diff-opacity-wrap')?.classList.toggle('hidden',!overlay);
  $('diff-after-underlay')?.classList.toggle('hidden',!overlay);
  const opacity=Math.max(0,Math.min(100,Number($('diff-opacity')?.value||50)));
  if($('diff-after-base'))$('diff-after-base').style.opacity=overlay?String(opacity/100):'1';
  if($('diff-opacity-value'))$('diff-opacity-value').textContent=`${opacity}%`;
  requestAnimationFrame(updateDiffStageScale);
}
function renderDiffPage(){
  const sheet=diffCurrentSheet();
  renderDiffReviewControl();
  const historical=String(diffViewState.detail?.comparison?.scope||'')==='history';
  const beforeLabel=historical?'比較元':'前回版',afterLabel=historical?'比較先':'現在版';
  const messageBox=$('diff-state-message'),serial=beginDiffBrowserRender();
  for(const id of ['diff-before-base','diff-after-underlay','diff-after-base'])clearDiffCanvas(id);
  renderDiffRegionLayer('before',[]);renderDiffRegionLayer('after',[]);
  if(!sheet){
    setDiffBrowserProgress(false);
    if(messageBox){messageBox.textContent=diffViewState.detail?.message||'比較対象のページ項目がありません。';messageBox.classList.remove('hidden');}
    setDiffPaneEmpty('before','比較するページがありません。');setDiffPaneEmpty('after','比較するページがありません。');return;
  }
  const pageTotal=diffSheetPageCount(sheet);
  diffViewState.pageIndex=Math.max(0,Math.min(diffViewState.pageIndex,Math.max(0,pageTotal-1)));
  const pageNumber=diffViewState.pageIndex+1,mappedPage=asArray(sheet?.pages)[diffViewState.pageIndex]||null;
  const beforePageNumber=mappedPage&&Object.hasOwn(mappedPage,'beforePageNumber')?Number(mappedPage.beforePageNumber||0):pageNumber;
  const afterPageNumber=mappedPage&&Object.hasOwn(mappedPage,'afterPageNumber')?Number(mappedPage.afterPageNumber||0):pageNumber;
  if($('diff-before-page-label'))$('diff-before-page-label').textContent=beforePageNumber?`${beforePageNumber} / ${Number(sheet?.beforePages||pageTotal)}ページ`:'—';
  if($('diff-after-page-label'))$('diff-after-page-label').textContent=afterPageNumber?`${afterPageNumber} / ${Number(sheet?.afterPages||pageTotal)}ページ`:'—';
  if($('diff-page-count'))$('diff-page-count').textContent=`${pageNumber} / ${pageTotal}件`;
  $('diff-prev-page').disabled=diffViewState.pageIndex<=0;$('diff-next-page').disabled=diffViewState.pageIndex>=pageTotal-1;
  diffViewState.regionIndex=-1;if($('diff-region-count'))$('diff-region-count').textContent='0件';
  $('diff-prev-region').disabled=true;$('diff-next-region').disabled=true;
  if(messageBox){messageBox.textContent='';messageBox.classList.add('hidden');}
  if(!pageTotal){
    setDiffBrowserProgress(false);
    setDiffPaneEmpty('before',sheet.kind==='added'?`${beforeLabel}には存在しません`:'表示できるPDFページがありません。');
    setDiffPaneEmpty('after',sheet.kind==='removed'?`${afterLabel}では削除されています`:'表示できるPDFページがありません。');return;
  }
  const key=diffBrowserPageKey(sheet,diffViewState.pageIndex),cached=diffBrowserPageCache.get(key);
  if(cached){
    diffBrowserPageCache.delete(key);diffBrowserPageCache.set(key,cached);
    setDiffBrowserProgress(false);paintDiffBrowserPage(cached);renderDiffSheetList();return;
  }
  setDiffPaneEmpty('before',sheet.kind==='added'?`${beforeLabel}には存在しません`:'PDFを読み込んでいます',sheet.kind!=='added');
  setDiffPaneEmpty('after',sheet.kind==='removed'?`${afterLabel}では削除されています`:'PDFを読み込んでいます',sheet.kind!=='removed');
  void buildDiffBrowserPage(sheet,diffViewState.pageIndex,serial).then(result=>{
    if(!result||serial!==diffBrowserRenderSerial||!isDiffModalOpen())return;
    cacheDiffBrowserPage(key,result);setDiffBrowserProgress(false);paintDiffBrowserPage(result);renderDiffSheetList();
    const messages=[result.page.message,result.page.pageSizeChanged?'ページサイズが異なるため、左上を基準に揃えて表示しています。':''].filter(Boolean);
    if(messageBox){messageBox.textContent=messages.join(' ');messageBox.classList.toggle('hidden',!messages.length);}
  }).catch(error=>{
    if(serial!==diffBrowserRenderSerial||!isDiffModalOpen())return;
    setDiffBrowserProgress(false);setDiffPaneEmpty('before','PDFを表示できませんでした。');setDiffPaneEmpty('after','PDFを表示できませんでした。');
    if(messageBox){messageBox.textContent=userFriendlyError(error.message);messageBox.classList.remove('hidden');}
  });
}
function focusCurrentDiffRegion(){
  const page=diffCurrentPage(),region=asArray(page?.regions)[diffViewState.regionIndex]||null;
  for(const side of ['before','after']){
    const focus=$(`diff-${side}-focus`);
    if(!focus)continue;
    focus.classList.toggle('hidden',!region);
    if(!region)continue;
    const geometry=region?.[side]||region;
    focus.style.left=`${Number(geometry.x||0)*100}%`;
    focus.style.top=`${Number(geometry.y||0)*100}%`;
    focus.style.width=`${Number(geometry.width||0)*100}%`;
    focus.style.height=`${Number(geometry.height||0)*100}%`;
    const stage=$(`diff-${side}-stage`),viewport=$(`diff-${side}-viewport`);
    if(stage&&viewport&&viewport.offsetParent!==null){
      const centerX=(Number(geometry.x||0)+Number(geometry.width||0)/2)*stage.offsetWidth;
      const centerY=(Number(geometry.y||0)+Number(geometry.height||0)/2)*stage.offsetHeight;
      viewport.scrollTo({left:Math.max(0,centerX-viewport.clientWidth/2),top:Math.max(0,centerY-viewport.clientHeight/2),behavior:'smooth'});
    }
  }
}
function diffRegionTargets(){
  const order=new Map(asArray(diffViewState.detail?.sheets).map((sheet,index)=>[String(sheet.sheetKey||''),index]));
  const visibleSheetKeys=new Set(diffFilteredSheets().map(sheet=>String(sheet.sheetKey||'')));
  const targets=[];
  for(const item of diffBrowserPageCache.values())if(visibleSheetKeys.has(String(item.sheetKey||'')))asArray(item.page?.regions).forEach((region,regionIndex)=>targets.push({sheetKey:item.sheetKey,pageIndex:item.pageIndex,regionIndex,region}));
  return targets.sort((x,y)=>(order.get(x.sheetKey)||0)-(order.get(y.sheetKey)||0)||x.pageIndex-y.pageIndex||x.regionIndex-y.regionIndex);
}
function moveDiffRegion(direction){
  const targets=diffRegionTargets();if(!targets.length)return;
  let index=targets.findIndex(t=>t.sheetKey===diffViewState.selectedSheetKey&&t.pageIndex===diffViewState.pageIndex&&t.regionIndex===diffViewState.regionIndex);
  if(index<0)index=direction>0?-1:targets.length;
  index=Math.max(0,Math.min(targets.length-1,index+direction));
  const target=targets[index];
  diffViewState.selectedSheetKey=target.sheetKey;
  diffViewState.pageIndex=target.pageIndex;
  diffViewState.regionIndex=target.regionIndex;
  renderDiffSheetList();renderDiffPage();
  setTimeout(focusCurrentDiffRegion,80);
}
function setDiffPage(index){
  const count=diffSheetPageCount(diffCurrentSheet());if(!count)return;
  diffViewState.pageIndex=Math.max(0,Math.min(count-1,index));diffViewState.regionIndex=-1;renderDiffPage();
}
function renderDiffDetail(detail){
  diffViewState.detail=detail||null;
  const stateBox=$('diff-state-message');
  if(stateBox){stateBox.textContent='';stateBox.classList.add('hidden');}
  const workbookName=String(detail?.workbookName||getWorkbook(diffViewState.workbookId)?.displayName||'Excel');
  if($('diff-title'))$('diff-title').textContent=`差分詳細：${workbookName}`;
  const cmp=detail?.comparison||{},historical=String(cmp.scope||'')==='history';
  if($('diff-subtitle'))$('diff-subtitle').textContent=`${historical?'比較元':'前回版'} ${formatDateTime(cmp.baselineAt)}、${historical?'比較先':'現在版'} ${formatDateTime(cmp.currentAt)} ・ 表示ページをブラウザで比較`;
  if($('diff-before-label'))$('diff-before-label').textContent=historical?'比較元':'前回版';
  if($('diff-after-label'))$('diff-after-label').textContent=historical?'比較先':'現在版';
  const tabs=$('diff-mobile-tabs')?.querySelectorAll('button');
  if(tabs?.[0])tabs[0].textContent=historical?'比較元':'前回版';
  if(tabs?.[1])tabs[1].textContent=historical?'比較先':'現在版';
  setDiffBrowserProgress(false);
  const sheets=asArray(detail?.sheets);
  if($('diff-export-summary'))$('diff-export-summary').disabled=!sheets.length;
  if(!sheets.some(s=>String(s.sheetKey||'')===diffViewState.selectedSheetKey)){
    const preferred=sheets.find(s=>['modified','added','removed','unknown'].includes(String(s.kind||'')))||sheets[0];
    diffViewState.selectedSheetKey=String(preferred?.sheetKey||'');diffViewState.pageIndex=preferredDiffPageIndex(preferred);diffViewState.regionIndex=-1;
  }
  renderDiffSummary();renderDiffSheetList();renderDiffPage();
  if(['unavailable','failed'].includes(String(detail?.status||''))&&stateBox){stateBox.textContent=detail?.message||'差分詳細を表示できません。';stateBox.classList.remove('hidden');}
}
async function openDiffDetail(workbookId,opener,historyRange=null){
  const id=String(workbookId||'');if(!id)return;
  // 同じ原稿で比較ペアを切り替えたとき、前のペアの応答で画面を上書きしない。
  const serial=++diffDetailOpenSerial;
  diffReturnFocus=opener||document.activeElement;clearDiffBrowserResources();
  diffViewState.workbookId=id;diffViewState.fromSnapshotId=String(historyRange?.fromSnapshotId||'');diffViewState.toSnapshotId=String(historyRange?.toSnapshotId||'');
  diffViewState.fromVersionId=String(historyRange?.fromVersionId||'');diffViewState.toVersionId=String(historyRange?.toVersionId||'');
  diffViewState.detail=null;diffViewState.selectedSheetKey='';diffViewState.pageIndex=0;diffViewState.regionIndex=-1;diffViewState.filter='all';diffViewState.unreviewedOnly=false;diffViewState.mode='side';diffViewState.mobileTab='before';
  if($('diff-unreviewed-only'))$('diff-unreviewed-only').checked=false;
  if($('diff-export-summary'))$('diff-export-summary').disabled=true;
  $('diff-modal')?.classList.remove('hidden');document.body.style.overflow='hidden';
  if($('diff-title'))$('diff-title').textContent='差分詳細：'+workbookDisplayName(getWorkbook(id));
  if($('diff-subtitle'))$('diff-subtitle').textContent='比較情報を読み込んでいます。';
  if($('diff-sheet-list'))$('diff-sheet-list').innerHTML=skeletonHtml('ページの一覧を読み込んでいます。');
  setDiffPaneEmpty('before','比較情報を読み込んでいます。',true);setDiffPaneEmpty('after','比較情報を読み込んでいます。',true);$('diff-close')?.focus();
  const requestPath=diffDetailRequestPath();
  // 比較情報の取得と並行してPDF.js・差分Workerを準備し、初回ページの開始待ちを短くする。
  const detailRequest=fetchDiffDetailResponse(requestPath,id);
  void ensureDiffPdfJs().catch(()=>{});
  try{getDiffAnalysisWorker();}catch{}
  const stale=()=>serial!==diffDetailOpenSerial||!isDiffModalOpen()||diffViewState.workbookId!==id||diffDetailRequestPath()!==requestPath;
  try{const loaded=await detailRequest;if(stale())return;renderDiffDetail(loaded.detail);}
  // 成功側と同じ古さガードを掛ける。これが無いと、閉じた後や別の原稿・別のペアへ切り替えた後に
  // 届いた失敗応答が、いま表示している比較画面を上書きしてしまう。
  catch(error){if(stale())return;renderDiffDetail({status:'failed',message:userFriendlyError(error.message),workbookName:workbookDisplayName(getWorkbook(id)),sheets:[],summary:{},generation:{status:'failed'}});}
}

function closeDiffDetail(){
  if(!isDiffModalOpen())return;
  diffPollToken++;clearDiffBrowserResources();$('diff-modal')?.classList.add('hidden');document.body.style.overflow='';
  if($('diff-subtitle'))$('diff-subtitle').textContent='';$('diff-state-message')?.classList.add('hidden');
  const historyBox=$('snapshot-history-diff');if(historyBox?.querySelector('[data-diff-preparing]'))renderSnapshotHistorySelectionHint();
  let target=diffReturnFocus;
  if(!target?.isConnected){const workbookId=String(diffViewState.workbookId||'');target=[...document.querySelectorAll('[data-open-diff]')].find(el=>String(el.dataset.openDiff||'')===workbookId)||null;}
  diffReturnFocus=null;if(target&&typeof target.focus==='function')target.focus();
}

async function saveSourceMetadata(sourceId, patch, control) {
  const id=String(sourceId||'');if(!id)return;
  if(control)control.disabled=true;
  try{
    const response=await api(`/api/v2/sources/${encodeURIComponent(id)}`,{method:'PATCH',body:patch});
    await replaceStatePayload(response.state||await api('/api/state'));
    if(control)control.disabled=false;
    renderAll({preserveEditors:true});
    const savedDetail=Object.prototype.hasOwnProperty.call(patch,'excelSheetSelectionMode')?`${workbookDisplayName(getWorkbook(id))}の取り込むシートを変えました。次にPDFを作るときから反映します。`:`${workbookDisplayName(getWorkbook(id))}の担当情報を更新しました。`;
    showMessage('ok','原稿設定を保存しました',savedDetail,null,null,3500);
  }catch(error){
    if(control)control.disabled=false;renderWorkbooks();
    showMessage('danger','原稿設定を保存できません',userFriendlyError(error.message),error.detail||null);
  }
}
function activeSourceRequirements(){return asArray(activePackRecord()?.sourceRequirements);}
function renderSourceRequirementStatus(workbooks=workbooksForActivePreset()){
  const box=$('source-requirement-status');if(!box)return;const requirements=activeSourceRequirements();box.classList.toggle('hidden',requirements.length===0);if(!requirements.length){box.innerHTML='';return;}
  const rows=requirements.map(requirement=>{const assigned=asArray(workbooks).find(w=>String(w?.requirementId||'')===String(requirement?.requirementId||''));let stateLabel='未提出',stateClass=requirement?.required===false?'neutral':'danger';if(assigned){if(String(assigned.status||'')==='missing'){stateLabel='ファイル欠損';stateClass='danger';}else if(isLatestPdfWorkbook(assigned)){stateLabel='提出・変換済み';stateClass='ok';}else{stateLabel='提出済み・変換待ち';stateClass='attention';}}const details=[requirement.ownerDepartment||'',requirement.dueDate?`期限 ${formatDateOnly(requirement.dueDate)}`:'',requirement.required===false?'任意':'必須'].filter(Boolean).join('・');return `<div class="source-requirement-item ${assigned?'assigned':'unassigned'}"><div><strong>${escapeHtml(requirement.displayName||'必要原稿')}</strong><span>${escapeHtml(details)}</span></div><div><span class="badge ${stateClass}">${escapeHtml(stateLabel)}</span><small>${escapeHtml(assigned?workbookDisplayName(assigned):'登録後、原稿設定から割り当てます')}</small></div></div>`;});
  const complete=rows.length&&requirements.every(requirement=>requirement.required===false||asArray(workbooks).some(w=>String(w?.requirementId||'')===String(requirement?.requirementId||'')&&String(w?.status||'')!=='missing'));
  box.innerHTML=`<div class="source-requirement-title"><strong>必要原稿</strong><span>${complete?'必須原稿はすべて提出済みです':'未提出の必須原稿があります'}</span></div><div class="source-requirement-list">${rows.join('')}</div>`;
}
function sourceSettingsHtml(w){
  const id=String(w?.workbookId||''),owner=String(w?.ownerDepartment||''),required=w?.required!==false,defaultTarget=String(w?.defaultTargetId||'unassigned');
  const sourceType=sourceTypeValue(w),requirements=activeSourceRequirements().filter(item=>asArray(item?.acceptedSourceTypes).map(String).includes(sourceType)),assignedElsewhere=new Map(workbooksForActivePreset().filter(item=>String(item?.workbookId||'')!==id&&item?.requirementId).map(item=>[String(item.requirementId),workbookDisplayName(item)])),requirementId=String(w?.requirementId||'');
  const requirementSelect=requirements.length?`<label class="source-requirement-label">必要原稿<select class="source-requirement-select" data-source-requirement="${escapeAttr(id)}" aria-label="${escapeAttr(workbookDisplayName(w))}の必要原稿"><option value="">割り当てなし</option>${requirements.map(item=>{const rid=String(item.requirementId||''),occupied=assignedElsewhere.get(rid);return `<option value="${escapeAttr(rid)}" ${rid===requirementId?'selected':''} ${occupied?'disabled':''}>${escapeHtml(item.displayName||'必要原稿')}${item.required===false?'（任意）':'（必須）'}${occupied?`・${escapeHtml(occupied)}へ割当済み`:''}</option>`;}).join('')}</select></label>`:'';
  const targetOptions=activeTargetDefinitions().map(target=>`<option value="${escapeAttr(target.targetId)}" ${defaultTarget===String(target.targetId)?'selected':''}>${escapeHtml(target.displayName||target.targetId)}</option>`).join('');
  const sheetSelection=sourceType==='excel'?String(w?.excelSheetSelectionMode||'all-visible'):'all-visible';
  const sheetSelectionControl=sourceType==='excel'?`<label class="source-sheet-selection-label"><span>ExcelシートのPDF化対象</span><select class="source-sheet-selection" data-source-sheet-selection="${escapeAttr(id)}" aria-label="${escapeAttr(workbookDisplayName(w))}のExcelシートPDF化対象"><option value="numeric-only" ${sheetSelection==='numeric-only'?'selected':''}>半角数字だけの表示シート（既定）</option><option value="all-visible" ${sheetSelection==='all-visible'?'selected':''}>表示中の全シート</option></select></label>`:'';
  return `<details class="source-advanced-settings" data-source-settings-details="${escapeAttr(id)}" ${expandedSourceSettings.has(id)?'open':''}><summary>原稿の扱いを変更</summary><div class="source-settings" aria-label="原稿の詳細設定">${requirementSelect}${sheetSelectionControl}<label class="source-owner-label"><span>担当部署（任意）</span><input class="source-owner-input" type="text" maxlength="120" value="${escapeAttr(owner)}" placeholder="例：営業部" data-source-owner="${escapeAttr(id)}" aria-label="${escapeAttr(workbookDisplayName(w))}の担当部署"></label><label class="source-required-label"><input type="checkbox" data-source-required="${escapeAttr(id)}" ${required?'checked':''}><span>提出用PDFに必須<small>未作成・更新あり・エラーの間は提出用PDFを出力しません</small></span></label><label class="source-default-target-label"><span>更新で増えたページの追加先<small>既に並べたページは移動しません</small></span><select class="source-default-target" data-source-default-target="${escapeAttr(id)}" aria-label="${escapeAttr(workbookDisplayName(w))}の追加ページ配置"><option value="unassigned" ${defaultTarget==='unassigned'?'selected':''}>一式の既定：${escapeHtml(activePackDefaultTargetLabel())}</option>${targetOptions}</select></label></div></details>`;
}
function syncDiffScroll(source,target){
  if(diffSyncingScroll||diffViewState.mode!=='side'||!source||!target)return;
  diffSyncingScroll=true;
  const maxX=Math.max(1,source.scrollWidth-source.clientWidth),maxY=Math.max(1,source.scrollHeight-source.clientHeight);
  const targetMaxX=Math.max(0,target.scrollWidth-target.clientWidth),targetMaxY=Math.max(0,target.scrollHeight-target.clientHeight);
  target.scrollLeft=(source.scrollLeft/maxX)*targetMaxX;
  target.scrollTop=(source.scrollTop/maxY)*targetMaxY;
  requestAnimationFrame(()=>{diffSyncingScroll=false;});
}

// 原稿1件の中身を短く表す。まだPDFにしていない原稿は、枚数が分からないので種類だけにする。
function sourceContentText(w){
  const pages=asArray(state?.structure?.pages).filter(p=>String(p?.workbookId||'')===String(w?.workbookId||''));
  if(!pages.length)return '';
  if(sourceTypeValue(w)!=='excel')return ` · ${pages.length}ページ`;
  const sheets=new Set(pages.map(p=>String(p?.sheetName||p?.pageId||''))).size;
  return ` · ${String(w?.excelSheetSelectionMode||'all-visible')==='numeric-only'?'数字シート':'全シート'} ${sheets}枚`;
}
function renderWorkbooks() {
  queueMicrotask(syncSourcePanelDensity);
  const list=workbooksForActivePreset();const box=$('workbook-list');if(!box)return;const summary=$('workbook-selection-summary');
  renderSourceRequirementStatus(list);
  if(!list.length){box.className='table-shell empty-state';box.textContent='取り込んだ原稿はまだありません。';selectedWorkbooks.clear();lastWorkbookRangeAnchor='';if(summary)summary.textContent='0件';syncWorkbookSelectionUi();return;}
  selectedWorkbooks=new Set([...selectedWorkbooks].filter(id=>list.some(w=>String(w.workbookId)===String(id))));const allSelected=list.every(w=>selectedWorkbooks.has(String(w.workbookId||''))),someSelected=list.some(w=>selectedWorkbooks.has(String(w.workbookId||'')));
  box.className='table-shell';box.innerHTML=`<table class="data-table workbook-table"><thead><tr><th class="check-col"><label class="check-tap"><input type="checkbox" data-select-all-workbooks ${allSelected?'checked':''} aria-label="取り込んだ原稿をすべて選択"></label></th><th>原稿ファイル</th><th class="pdf-status-col">変換PDFの状態</th></tr></thead><tbody>${list.map(w=>{const id=String(w.workbookId||''),checked=selectedWorkbooks.has(id),renderedAt=formatDateTime(w.lastRenderedAt||'');return `<tr data-workbook-row class="${checked?'selected-row':''} ${w.status==='render-error'?'error-row':''}"><td class="check-col"><input type="checkbox" data-workbook-check value="${escapeAttr(id)}" ${checked?'checked':''} aria-label="${escapeAttr(workbookDisplayName(w))}を選択"></td><td><div class="source-file-detail"><div class="source-name-line"><strong title="${escapeAttr(workbookDisplayName(w))}">${escapeHtml(workbookDisplayName(w))}</strong></div><div class="file-meta" title="変換PDF作成日時：${escapeAttr(renderedAt)}">${sourceTypeBadge(w)}${escapeHtml(sourceContentText(w))}</div>${lockHintHtml(w)}${sourceSettingsHtml(w)}</div></td><td class="pdf-status-col">${workbookPdfStatusCell(w)}</td></tr>`;}).join('')}</tbody></table>`;
  if(summary)summary.textContent=`${list.length}件`;const selectAll=box.querySelector('[data-select-all-workbooks]');if(selectAll){selectAll.indeterminate=someSelected&&!allSelected;selectAll.addEventListener('change',e=>{selectedWorkbooks=e.target.checked?new Set(list.map(w=>String(w.workbookId||'')).filter(Boolean)):new Set();lastWorkbookRangeAnchor='';syncWorkbookSelectionUi();renderWorkbooks();});}
  box.querySelectorAll('[data-workbook-check]').forEach(ch=>ch.addEventListener('click',e=>{e.stopPropagation();handleWorkbookCheckboxToggle(ch,e.shiftKey);renderWorkbooks();}));box.querySelectorAll('[data-open-history]').forEach(btn=>btn.addEventListener('click',e=>{e.stopPropagation();openWorkbookComparisonHistory(btn.dataset.openHistory||'');}));
  box.querySelectorAll('[data-relink-source]').forEach(btn=>btn.addEventListener('click',e=>{e.stopPropagation();openRelinkDialog(btn.dataset.relinkSource||'',btn);}));
  box.querySelectorAll('[data-render-source]').forEach(btn=>btn.addEventListener('click',e=>{e.stopPropagation();void renderWorkbookIds([btn.dataset.renderSource||''],btn);}));
  box.querySelectorAll('[data-run-diagnostics]').forEach(btn=>btn.addEventListener('click',e=>{e.stopPropagation();void runSystemDiagnostics(btn);}));
  box.querySelectorAll('[data-include-all-sheets]').forEach(btn=>btn.addEventListener('click',e=>{e.stopPropagation();void switchSourceSheetMode([btn.dataset.includeAllSheets||''],'all-visible',btn);}));
  box.querySelectorAll('[data-source-owner]').forEach(input=>input.addEventListener('change',()=>saveSourceMetadata(input.dataset.sourceOwner,{ownerDepartment:input.value},input)));
  box.querySelectorAll('[data-source-required]').forEach(input=>input.addEventListener('change',()=>saveSourceMetadata(input.dataset.sourceRequired,{required:input.checked},input)));
  box.querySelectorAll('[data-source-default-target]').forEach(select=>select.addEventListener('change',()=>saveSourceMetadata(select.dataset.sourceDefaultTarget,{defaultTargetId:select.value},select)));
  box.querySelectorAll('[data-source-requirement]').forEach(select=>select.addEventListener('change',()=>saveSourceMetadata(select.dataset.sourceRequirement,{requirementId:select.value},select)));
  box.querySelectorAll('[data-source-sheet-selection]').forEach(select=>select.addEventListener('change',()=>saveSourceMetadata(select.dataset.sourceSheetSelection,{excelSheetSelectionMode:select.value},select)));
  box.querySelectorAll('[data-source-settings-details]').forEach(details=>details.addEventListener('toggle',()=>{const id=String(details.dataset.sourceSettingsDetails||'');if(!id)return;if(details.open)expandedSourceSettings.add(id);else expandedSourceSettings.delete(id);}));
  box.querySelectorAll('[data-workbook-row]').forEach(row=>row.addEventListener('click',e=>{if(e.target.closest('input,button,a,select,textarea,label,summary,details'))return;const ch=row.querySelector('[data-workbook-check]');if(!ch)return;ch.checked=!ch.checked;handleWorkbookCheckboxToggle(ch,e.shiftKey);renderWorkbooks();}));syncWorkbookSelectionUi();
}
// 取り込むシートの選び方を変えて、そのまま変換し直す。
async function switchSourceSheetMode(ids,mode,btn=null){
  const sourceIds=asArray(ids).map(String).filter(Boolean);if(!sourceIds.length)return;
  if(renderJobActive){showMessage('warn','PDFを作成中です','いまの作成が終わってから、もう一度押してください。');return;}
  let startedJob=null,ready=false,deferred='';
  await runBusy(btn,async()=>{
    let switched=false;
    if(sourceIds.length===1){
      try{
        const data=await api('/api/v2/sources/switch-sheet-mode',{method:'POST',body:{packId:activePackId,sourceId:sourceIds[0],workbookId:sourceIds[0],excelSheetSelectionMode:mode,autoStartRender:true}});
        deferred=deferredRenderMessage(data);startedJob=deferred?null:startedRenderJobFrom(data);switched=true;
      }catch(error){if(!isUnknownApiRoute(error))throw error;}
    }
    if(!switched)for(const id of sourceIds)await api(`/api/v2/sources/${encodeURIComponent(id)}`,{method:'PATCH',body:{excelSheetSelectionMode:mode}});
    await refresh();ready=true;
  });
  if(!ready)return;
  if(deferred){showMessage('warn','シートの選び方を変えました。PDFはまだ作り直していません',deferred,null,[{label:'原稿を確認',view:'excel'}],0);return;}
  await renderWorkbookIds(sourceIds,btn&&btn.isConnected?btn:null,{startedJob,startMessage:'選んだシートでPDFを作り直しています。'});
}

function summarizeRenderResults(results) {
  const list = results || [];
  const errors = list.filter(r => r.ok === false || r.error);
  const warnings = [];
  for (const r of list) {
    const wbName = getWorkbook(r.workbookId)?.displayName || getWorkbook(r.workbookId)?.fileName || '';
    const prefix = wbName ? wbName + '：' : '';
    for (const w of r.warnings || []) if (!/縮尺例外|Zoom|倍率例外/.test(String(w))) warnings.push(prefix + w);
    for (const p of r.rendered || []) for (const w of p.warnings || []) if (!/縮尺例外|Zoom|倍率例外/.test(String(w))) warnings.push(prefix + (p.sheetName ? '[' + p.sheetName + '] ' : '') + w);
  }
  if (errors.length) {
    const names = errors.map(e => getWorkbook(e.workbookId)?.displayName || getWorkbook(e.workbookId)?.fileName || e.workbookId).filter(Boolean).slice(0, 2).join('、');
    const first = userFriendlyError(errors[0].userError || errors[0].error || errors[0].message || 'PDF化できませんでした。');
    return {kind:'danger', title:'PDFにできない原稿があります', message:names ? `${names}：${first}` : first, detail:list};
  }
  if (warnings.length) {
    const shown = warnings.slice(0, 6).join('\n');
    const more = warnings.length > 6 ? `\nほか ${warnings.length - 6}件。「1. 原稿をそろえる」の「取り込んだ原稿」で、対象の行を確かめてください` : '';
    return {kind:'warn', title:'原稿をPDFに変換しました。気になる点があります', message: shown + more, detail:list};
  }
  if (list.length) return {kind:'ok', title:'原稿の取り込みが完了しました', message:`${list.length}件の原稿をPDFに変換しました。次は順番とページを整えます。`, detail:list};
  return {kind:'ok', title:'PDF作成は不要です', message:'対象はありません。', detail:null};
}
function focusWorkbookRow(workbookId){
  setActiveView('excel');
  const row=document.querySelector(`[data-workbook-check][value="${CSS.escape(String(workbookId||''))}"]`)?.closest('tr');if(!row)return;
  row.scrollIntoView({block:'center'});row.querySelector('.pdf-status-actions button')?.focus({preventScroll:true});
}
async function renderWorkbookIds(ids, btn, options={}) {
  let workbookIds=normalizeWorkbookIdListForActivePreset(ids);let onlyUpdated=!!options.onlyUpdated&&!workbookIds.length;const activeWorkbooks=workbooksForActivePreset().filter(w=>String(w.status||'')!=='missing');
  if(onlyUpdated){workbookIds=defaultPdfTargetWorkbookIds();onlyUpdated=false;}
  if(!workbookIds.length&&!onlyUpdated){hideProgressPanel();showMessage(activeWorkbooks.length?'ok':'warn',activeWorkbooks.length?'変換PDF作成が必要な原稿はありません':'取り込んだ原稿がありません',activeWorkbooks.length?'取り込んだ原稿の変換PDFは最新です。':'先に資料を取り込んでください。');return;}
  renderJobActive=true;activeRenderJobId='';activeRenderCancelRequested=false;activeRenderJobStatus=null;const estimateTotal=workbookIds.length||defaultPdfTargetWorkbookIds().length||(onlyUpdated?activeWorkbooks.length:0);const startMessage=options.startMessage||(onlyUpdated?'PDF作成対象を確認しています。':`${workbookIds.length}件の原稿をPDF変換します。`);
  updateProgressPanel({status:'queued',total:estimateTotal,completed:0,failed:0,percent:0,message:startMessage});updateRenderTargetUi();
  try{await runBusy(btn,async()=>{hideErrorPanel();hideMessage();const body={packId:activePackId};if(workbookIds.length)body.sourceIds=workbookIds;if(onlyUpdated)body.onlyUpdated=true;
    const started=options.startedJob||await api('/api/v2/sources/render/start',{method:'POST',body});const job=normalizeRenderJobFromStart(started);const jobId=assertJobId(job,started);activeRenderJobId=jobId;updateProgressPanel(Object.assign({total:estimateTotal,completed:0,failed:0},job));const finished=await waitForRenderJob(jobId);const appendedIds=asArray(finished.results).flatMap(r=>asArray(r?.sheetSync?.insertedAtEndPageIds)).map(String).filter(Boolean);setHighlightedPages(appendedIds);await refresh();selectedWorkbooks.clear();lastWorkbookRangeAnchor='';renderAll();await loadFiles(null);
    const msg=summarizeRenderResults(finished.results||[]);const hasErrors=finished.status==='failed'||finished.status==='completed-with-errors'||asArray(finished.errors).length>0;
    // 原稿ごとの失敗は、その行に理由と直すボタンを出す。同じ内容を上の帯で繰り返さない。
    const rowErrorIds=asArray(finished.errors).map(e=>String(e?.workbookId||'')).filter(id=>getWorkbook(id));
    if(finished.status==='cancelled'){showMessage('warn','原稿のPDF変換を中止しました',finished.message||'未処理の原稿を残して停止しました。',finished.results||finished);setTimeout(hideProgressPanel,2400);}
    else if(rowErrorIds.length){hideMessage();hideProgressPanel();focusWorkbookRow(rowErrorIds[0]);}
    else if(finished.status==='failed')showMessage('danger','PDF作成が停止しました',userFriendlyError(finished.message||'PDF作成を完了できませんでした。'),finished.errors||finished);
    else if(asArray(finished.errors).length)showMessage('danger','PDFにできない原稿があります',`${finished.failed||asArray(finished.errors).length}件の原稿をPDFにできませんでした。`,finished.errors);
    else{const placed=pagesForActivePreset().some(p=>!isUnassignedPage(p)),endCount=placed?asArray(finished.results).reduce((n,r)=>n+Number(r?.sheetSync?.insertedAtEndCount||0),0):0;const suffix=endCount?`\n新しい${endCount}ページを末尾に追加しました。`:'';const actions=[{label:'次へ：順番とページを整える',primary:true,view:'pages',handler:endCount?scrollToHighlightedPages:null}];if(endCount)actions.push({label:'半角数字順に並べ直す',view:'pages',handler:sortPagesByNumericSheet});showMessage(msg.kind,msg.title,msg.message+suffix,msg.detail,actions,0);setTimeout(hideProgressPanel,1800);}
    if(hasErrors&&!rowErrorIds.length)updateProgressPanel(finished);
  },false);}finally{renderJobActive=false;activeRenderJobId='';activeRenderCancelRequested=false;activeRenderJobStatus=null;const cancel=$('progress-cancel');if(cancel)cancel.hidden=true;updateRenderTargetUi();}
}

function defaultPdfTargetWorkbookIds() {
  return workbooksForActivePreset()
    .filter(w => String(w.status || '') !== 'missing' && !isLatestPdfWorkbook(w) && !isNoNumericSheetsSource(w))
    .map(w => w.workbookId)
    .filter(Boolean);
}
function getWorkbookRenderTargetInfo() {
  const checkedIds = checkedWorkbookIdsFromUi();
  if (checkedIds.length) return {mode:'selected', ids:checkedIds, count:checkedIds.length};
  const selectedIds = normalizeWorkbookIdListForActivePreset([...selectedWorkbooks]);
  if (selectedIds.length) return {mode:'selected', ids:selectedIds, count:selectedIds.length};
  const neededIds = defaultPdfTargetWorkbookIds();
  if (neededIds.length) return {mode:'needed', ids:neededIds, count:neededIds.length};
  return {mode:'none', ids:[], count:0};
}
function renderTargetStartMessage(info) {
  const count = Number(info?.count || 0);
  if (info?.mode === 'selected') return `選んだ原稿 ${count}件をPDFにします。`;
  if (info?.mode === 'needed') return `まだPDFになっていない原稿 ${count}件をまとめて処理します。`;
  return '変換PDF作成が必要な原稿はありません。';
}
function updateRenderTargetUi() {
  const hint = $('render-target-hint');
  const btn = $('render-selected-btn');
  if (!hint && !btn) return;
  const info = getWorkbookRenderTargetInfo();
  const activeCount = workbooksForActivePreset().filter(w => String(w.status || '') !== 'missing').length;
  const missingCount = workbooksForActivePreset().filter(w => String(w.status || '') === 'missing').length;
  if (btn) {
    btn.disabled = info.mode === 'none' || renderJobActive;
    if (info.mode === 'selected') btn.textContent = `選択した${info.count}件の変換PDFを作成`;
    else if (info.mode === 'needed') btn.textContent = `必要な${info.count}件の変換PDFを作成`;
    else btn.textContent = '変換PDFを作成';
    // 変換中に「必要なN件…」のままだと、まだ押していないように見える。
    if (renderJobActive) btn.textContent = renderJobProgressText();
    // 作るものが無いときは、押せないボタンを置いたままにしない。
    btn.classList.toggle('hidden', info.mode === 'none' && !renderJobActive);
  }
  syncIntakePrimaryButtons();
  if (hint) {
    // 件数はボタンが、理由は各行が示す。対象が1件も無いときだけ伝える。
    hint.textContent = activeCount || missingCount ? '' : '取り込んだ原稿はまだありません。';
  }
}
async function renderSelectedWorkbooks(btn) {
  const info = getWorkbookRenderTargetInfo();
  if (info.mode === 'selected') {
    selectedWorkbooks = new Set(info.ids.map(id => String(id || '')).filter(Boolean));
    syncWorkbookSelectionUi();
    await renderWorkbookIds(info.ids, btn, {targetMode:'selected', startMessage:renderTargetStartMessage(info)});
    return;
  }
  if (info.mode === 'needed') {
    // Do not begin with a full update scan when the user presses PDF作成.
    // The scan can make the progress bar sit at 0% before Excel rendering starts.
    // Use the current screen state and start rendering the needed workbooks immediately.
    await renderWorkbookIds(info.ids, btn, {targetMode:'needed', startMessage:renderTargetStartMessage(info)});
    return;
  }
  hideProgressPanel();
  updateRenderTargetUi();
  showMessage('ok', '変換PDF作成が必要な原稿はありません', '取り込んだ原稿の変換PDFは最新です。');
}
async function renderUpdated(btn) {
  const neededIds = defaultPdfTargetWorkbookIds();
  if (!neededIds.length) {
    hideProgressPanel();
    showMessage('ok', '変換PDF作成が必要な原稿はありません', '取り込んだ原稿の変換PDFは最新です。');
    return;
  }
  const info = {mode:'needed', count:neededIds.length};
  await renderWorkbookIds(neededIds, btn, {targetMode:'needed', startMessage:renderTargetStartMessage(info)});
}
async function renderAllWorkbooks(btn) {
  const ids = workbooksForActivePreset().map(w => w.workbookId);
  if (!ids.length) { showMessage('warn','取り込んだ原稿がありません','先に資料を取り込んでください。'); return; }
  // Every other destructive action here confirms first. This one re-runs Office
  // for every file and knocks all finished 提出用PDF back to "要再出力".
  const accepted = await confirmAction({
    title:`取り込んだ原稿 ${ids.length}件のPDFをすべて作り直しますか？`,
    message:'更新のない原稿も含めて、変換PDFをすべて作り直します。',
    detail:'完了までに時間がかかり、作成済みの提出用PDFはすべて作り直しが必要になります。更新された原稿だけでよい場合は「フォルダー内を再確認」を使ってください。',
    confirmLabel:'すべて作り直す',
    danger:true
  });
  if (!accepted) return;
  await renderWorkbookIds(ids, btn, {targetMode:'all', startMessage:`取り込んだ原稿 ${ids.length}件の変換PDFを作成します。`});
}
async function renderSelectedPages(btn) {
  const pageIds = [...selectedPages];
  if (!pageIds.length) { showMessage('warn', 'ページを選択してください', 'PDF作成するカードをクリックして選んでください。'); return; }
  const ids = [...new Set(pageIds.map(pid => getPage(pid)?.workbookId).filter(Boolean))];
  await renderWorkbookIds(ids, btn);
}


function pageSort(a,b) {
  const ao=Number(a.order),bo=Number(b.order);
  if(Number.isFinite(ao)&&Number.isFinite(bo)&&ao!==bo)return ao-bo;
  const aw=getWorkbook(a.workbookId),bw=getWorkbook(b.workbookId);
  const af=fileOrderValue(aw?.fileName||aw?.displayName||a.workbookId),bf=fileOrderValue(bw?.fileName||bw?.displayName||b.workbookId);
  if(af!==bf)return af-bf;
  const fileCompare=String(aw?.fileName||'').localeCompare(String(bw?.fileName||''),'ja',{numeric:true,sensitivity:'base'});
  if(fileCompare)return fileCompare;
  const ai=Number(a.sheetIndex),bi=Number(b.sheetIndex);
  if(Number.isFinite(ai)&&Number.isFinite(bi)&&ai!==bi)return ai-bi;
  const sheetCompare=String(a.sheetName||'').localeCompare(String(b.sheetName||''),'ja',{numeric:true,sensitivity:'base'});
  if(sheetCompare)return sheetCompare;
  return resolvedPageId(a).localeCompare(resolvedPageId(b));
}
function compareDefaultNumericPageOrder(left,right) {
  const a=numericSheetPageInfo(left),b=numericSheetPageInfo(right);
  if(a.numeric&&b.numeric){const numeric=compareNumericSheetPages(left,right);if(numeric)return numeric;}
  // Keep non-Excel/non-target pages as anchors. Numeric pages are reordered
  // against one another, while an anchor continues to follow its persisted
  // lane slot instead of being pulled to the front or back of the board.
  return pageSort(left,right);
}
function compositionPageComparator(pages=pagesForActivePreset()) {
  // The server persists the numeric default during inspection and owns the
  // explicit re-sort transaction. Rendering must always respect persisted
  // lane slots; mixing anchor and numeric comparators in Array.sort is not
  // transitive and can produce different orders across browsers.
  return pageSort;
}
function pageVolumesFromState(pages=pagesForActivePreset()) {
  const volumes=Object.fromEntries([...activeTargetVolumes(),'none'].map(volume=>[volume,[]]));
  for(const page of [...asArray(pages)].sort(pageSort)){
    const volume=assignedPageVolume(page);
    if(!volumes[volume])volumes[volume]=[];
    volumes[volume].push(resolvedPageId(page));
  }
  return volumes;
}
// 位置を指定した移動の並びを作る純粋関数。volumes（出力先ごとのページIDの並び）は変えずに
// 写しを返す。position は移動先の何番目に置くか（1から数え、動かすページを抜いた後の並びで
// 数える）。省略・null・'end' は末尾。動かすページは今の並び順のまま1かたまりで入れ、並びに
// 無いIDは指定順で後ろに付ける。範囲外の位置や移動先の無い指定は ok:false で拒否する。
function planPageMove(volumes, pageIds, target, position=null) {
  const lanes={};
  for(const [key,ids] of Object.entries(volumes||{}))lanes[key]=Array.isArray(ids)?ids.map(String):[];
  const targetKey=String(target??'');
  if(!targetKey)return {ok:false,error:'target-missing',volumes:lanes};
  const wanted=[...new Set((Array.isArray(pageIds)?pageIds:[]).map(String).filter(Boolean))];
  if(!wanted.length)return {ok:false,error:'no-pages',volumes:lanes};
  const wantedSet=new Set(wanted),found=new Set();
  for(const ids of Object.values(lanes))for(const id of ids)if(wantedSet.has(id))found.add(id);
  const moved=[...found,...wanted.filter(id=>!found.has(id))];
  const next={};
  for(const [key,ids] of Object.entries(lanes))next[key]=ids.filter(id=>!wantedSet.has(id));
  if(!next[targetKey])next[targetKey]=[];
  const lane=next[targetKey];
  let index=lane.length;
  if(position!==null&&position!==undefined&&position!=='end'){
    const n=typeof position==='number'?position:(/^\s*\d+\s*$/.test(String(position))?Number(position):NaN);
    if(!Number.isInteger(n)||n<1||n>lane.length+1)return {ok:false,error:'position-out-of-range',volumes:lanes,maxPosition:lane.length+1};
    index=n-1;
  }
  lane.splice(index,0,...moved);
  return {ok:true,volumes:next,movedIds:moved,target:targetKey,index};
}
function numericSheetSequenceIsDefault(pages=pagesForActivePreset(), volumeSnapshot=null) {
  // The persisted page state is authoritative for normal renders, API
  // responses, and pack switches.  A caller may pass an explicit optimistic
  // snapshot only while a local pointer/keyboard reorder is waiting to save;
  // never infer state from stale DOM lanes during an unrelated refresh.
  const source=volumeSnapshot?clonePageVolumes(volumeSnapshot):pageVolumesFromState(pages);
  const pageMap=new Map(asArray(pages).map(page=>[resolvedPageId(page),page]));
  for(const ids of Object.values(source)){
    const lane=asArray(ids).map(id=>pageMap.get(String(id))).filter(Boolean);
    const numeric=lane.filter(page=>numericSheetPageInfo(page).numeric);
    const expected=[...numeric].sort(compareNumericSheetPages);
    if(numeric.map(resolvedPageId).join('\n')!==expected.map(resolvedPageId).join('\n'))return false;
  }
  return true;
}
function numberingSelectValue(page) { return page.numberingManual ? (page.numberingMode || 'visible') : 'auto'; }
function pageRangeText(page) {
  const range=page?.pageRange;if(!range)return'';const start=Number(range.start||0),end=Number(range.end||start);if(start<1)return'';return start===end?String(start):`${start}-${end}`;
}
// 使うページの範囲。全角の数字や記号もそのまま受け取る。
function normalizePageRangeText(value){return String(value||'').normalize('NFKC').replace(/\s*[-\u2010-\u2015\u2212~\u301c\u30fc]\s*/g,'-').trim();}
// 間違いがあれば理由を返す。total（変換PDFの枚数）が分からないときは、書き方だけを見る。
function pageRangeProblem(value,total=0){
  const text=normalizePageRangeText(value);if(!text)return '';
  const match=/^(\d+)(?:-(\d+))?$/.exec(text);
  if(!match)return '「2」または「2-5」のように、数字で入力してください。';
  const start=Number(match[1]),end=Number(match[2]||match[1]);
  if(start<1)return 'ページは1から数えて入力してください。';
  if(end<start)return '終わりのページは、始まりのページ以上にしてください。';
  if(total>0&&end>total)return total===1?'この原稿は1ページだけです。範囲は空のままにしてください。':`この原稿は全${total}ページです。1〜${total}の範囲で入力してください。`;
  return '';
}
function isPageRangeBlocker(blocker){return ['invalid-page-range','page-range-out-of-bounds'].includes(String(blocker?.code||''));}
// 出力前チェックの範囲の問題はページIDを持たないので、原稿名・ページ名・いまの範囲で突き合わせる。
function rangeBlockerMatchesPage(blocker,page){
  if(String(blocker?.pageTitle||'')!==String(String(page?.title||'').trim()?page.title:page?.sheetName||''))return false;
  if(String(blocker?.workbookName||'')!==String(getWorkbook(page?.workbookId)?.fileName||''))return false;
  if(String(blocker?.code||'')==='invalid-page-range')return true;
  const range=page?.pageRange;return !!range&&String(blocker?.message||'').includes(`ページ範囲 ${Number(range.start||0)}-${Number(range.end||range.start||0)} `);
}
function pageForRangeBlocker(blocker){return pagesForActivePreset().find(page=>!isUnassignedPage(page)&&rangeBlockerMatchesPage(blocker,page))||null;}
// 保存済みの範囲が、いまの変換PDFに合っていないときの理由（原稿の枚数が減ったときなど）。
function storedPageRangeError(page){
  if(!page?.pageRange||isUnassignedPage(page))return '';
  const blocker=asArray(volumeReadiness(assignedPageVolume(page)).blockers).find(item=>isPageRangeBlocker(item)&&rangeBlockerMatchesPage(item,page));
  if(!blocker)return '';
  const total=Number((/変換PDF（(\d+) ページ）/.exec(String(blocker.message||''))||[])[1])||0;
  return pageRangeProblem(pageRangeText(page),total)||String(blocker.message||'');
}
function numberingText(page, indexInVolume) {
  if (!page.numberingManual) return indexInVolume === 0 ? '自動（表示なし）' : '自動（表示）';
  return page.numberingMode === 'none' ? '表示なし' : '表示';
}
function setHighlightedPages(ids) {
  highlightedPageIds = new Set(asArray(ids).map(String).filter(Boolean));
  if (pageHighlightTimer) { clearTimeout(pageHighlightTimer); pageHighlightTimer = null; }
  if (!highlightedPageIds.size) return;
  lastPageBoardRenderSignature = '';
  pageHighlightTimer = setTimeout(() => {
    highlightedPageIds.clear();
    document.querySelectorAll('.new-page-row').forEach(row => row.classList.remove('new-page-row'));
  }, 12000);
}
function scrollToHighlightedPages() {
  const first = document.querySelector('.new-page-row');
  if (first) { first.scrollIntoView({block:'center',behavior:'smooth'}); first.focus({preventScroll:true}); }
}

function pageMatchesSearch(page){
  const query=String(pageFilterText||'').trim().toLocaleLowerCase('ja');if(!query)return true;
  const wb=getWorkbook(page?.workbookId);const haystack=[page?.title,page?.sheetName,wb?.displayName,wb?.fileName,wb?.relativePath].map(value=>String(value||'')).join(' ').toLocaleLowerCase('ja');
  return haystack.includes(query);
}
function applyPageFilters(pages){
  return pages.filter(page=>(!showChangedOnly||!state?.inputHistoryEnabled||pageIsChanged(page))&&pageMatchesSearch(page));
}

function renderPageTargetControls(){
  const targets=activeTargetDefinitions(),bulk=$('bulk-target-buttons'),preview=$('preview-target-buttons');
  if(bulk){bulk.innerHTML=targets.map(target=>`<button class="btn secondary" type="button" data-bulk-target="${escapeAttr(targetVolume(target.targetId))}" disabled>${escapeHtml(target.displayName||target.targetId)}へ移動</button>`).join('');bulk.querySelectorAll('[data-bulk-target]').forEach(button=>button.addEventListener('click',()=>moveSelectedPagesToVolume(button.dataset.bulkTarget,button)));}
  if(preview){preview.innerHTML=targets.map(target=>`<button class="btn secondary compact" type="button" data-preview-target="${escapeAttr(targetVolume(target.targetId))}">${escapeHtml(target.displayName||target.targetId)}へ</button>`).join('');preview.querySelectorAll('[data-preview-target]').forEach(button=>button.addEventListener('click',()=>moveCurrentPreviewPageToVolume(button.dataset.previewTarget,button)));}
  const numericTarget=$('numeric-sheet-target');
  if(numericTarget){
    const previous=String(numericTarget.value||'');
    numericTarget.innerHTML=targets.map(target=>`<option value="${escapeAttr(targetVolume(target.targetId))}">${escapeHtml(target.displayName||target.targetId)}</option>`).join('');
    if(targets.length)numericTarget.value=targets.some(target=>targetVolume(target.targetId)===previous)?previous:targetVolume(targets[0].targetId);
    numericTarget.disabled=!targets.length;
    numericTarget.title=targets.length?'出力先を選択してください':'利用できる出力先がありません';
  }
}

function renderPages() {
  const box=$('page-board');if(!box)return;renderPageTargetControls();const rawPages=pagesForActivePreset();const sourcePages=[...rawPages].sort(compositionPageComparator(rawPages));const visiblePages=applyPageFilters(sourcePages);const visibleIds=new Set(visiblePages.map(resolvedPageId));const allPages=sourcePages;
  const needsPdf=workbooksForActivePreset().filter(w=>!isLatestPdfWorkbook(w));const agg=aggregateFinalState();
  const targetSignature=activeTargetDefinitions().map(target=>[target.targetId,target.displayName,target.required,target.order]);
  pageThumbnailPartCounts=pageBoardView==='detail'?new Map():pagePartCountsFromPhysicalPages(allPages,activeTargetVolumes().map(volume=>volumeReadiness(volume)?.snapshot?.physicalPages));
  // PDFイメージは頁数表と今の並びから組む。並べ替え直後でも readiness の再計算を待たない。
  pdfImagePageCounts=pageBoardView==='pdf'?collectPdfImagePageCounts(activeTargetVolumes().map(volume=>volumeReadiness(volume)),pdfImageObservedPageCounts,allPages):new Map();
  const signature=JSON.stringify([pageBoardView,activePageVolume,pageFilterText,showChangedOnly,[...pageVolumeCollapseOverrides.entries()],targetSignature,allPages.map(p=>{const w=getWorkbook(p.workbookId),cs=changeSummaryFor(p.workbookId);return[resolvedPageId(p),p.order,p.volume,p.enabled,p.title,pageRangeText(p),storedPageRangeError(p),p.numberingMode,p.numberingManual,p.orderManual,p.status,p.contentPdf,p.sheetIndex,cs?.status,asArray(cs?.changedSheets),asArray(cs?.addedSheets),asArray(cs?.removedSheets),asArray(cs?.unknownSheets),asArray(p.warnings),w?.displayName,w?.fileName,w?.relativePath,w?.lastRenderedSnapshotId,w?.lastRenderedVersionId];}),needsPdf.map(w=>w.workbookId),agg.state,isReadOnlyBoardView()?spreadReadinessSignature():null,[...pageThumbnailPartCounts],pageBoardView==='pdf'?pdfImageCountsSignature(pdfImagePageCounts):null]);
  if(lastPageBoardRenderSignature===signature&&box.childElementCount)return;lastPageBoardRenderSignature=signature;
  const scrollSnap=capturePageBoardScroll();selectedPages=new Set([...selectedPages].filter(id=>allPages.some(p=>resolvedPageId(p)===id)));
  // 出力先が決まっていないページの案内は、盤面の外の renderPagesRescue() が出す。
  const banners=[];
  if(needsPdf.length&&allPages.length)banners.push(`<div class="page-status-banner"><div><strong>まだPDFになっていない原稿が ${needsPdf.length}件あります</strong></div><button class="btn secondary compact" type="button" data-page-go-source>1. 原稿をそろえる へ</button></div>`);
  const firstTargetName=String(activeTargetDefinitions()[0]?.displayName||'本体');
  const panels=[{volume:'none',title:'未振り分け（出力しない）',description:'出力先へ移したページだけが、提出用PDFに入ります。'},...activeTargetDefinitions().map(target=>({volume:targetVolume(target.targetId),title:targetTitleText(target),description:targetIsSeparateBook(target)?`「${firstTargetName}」とは別のPDFになります。巻末には付きません。`:'上から順に綴じます。'}))];
  if(activePageVolume!=='all'&&!panels.some(panel=>panel.volume===activePageVolume))activePageVolume='all';
  // はじめは、ページが入っている主な出力先（ふつうは「本体」）を広く見せる。まだどこにも入れて
  // いなければ全体を並べる。一度でもタブを選んだら、その選択を守る。
  const pageCountFor=volume=>allPages.filter(page=>volume==='none'?(String(page.volume)==='none'||page.enabled===false):(String(page.volume||activeTargetVolumes()[0]||mainVolume())===volume&&page.enabled!==false)).length;
  if(!pageVolumeAutoPicked&&allPages.length){
    const populated=panels.find(panel=>panel.volume!=='none'&&pageCountFor(panel.volume)>0);
    activePageVolume=populated?populated.volume:'all';
    pageVolumeAutoPicked=true;
  }
  const tabs=$('page-volume-tabs');if(tabs){const total=allPages.length;const overview=`<button class="page-volume-tab overview ${activePageVolume==='all'?'active':''}" type="button" aria-pressed="${activePageVolume==='all'}" data-page-volume-tab="all"><span>全体<span class="page-volume-tab-hint">（列で並べる）</span></span><b>${total}ページ</b></button>`;tabs.innerHTML=overview+panels.map(panel=>{const count=allPages.filter(page=>panel.volume==='none'?(String(page.volume)==='none'||page.enabled===false):(String(page.volume||activeTargetVolumes()[0]||mainVolume())===panel.volume&&page.enabled!==false)).length;const selected=panel.volume===activePageVolume,target=panel.volume==='none'?null:activeTargetDefinitions().find(item=>targetVolume(item.targetId)===panel.volume),optionalEmpty=target?.required===false&&count===0&&!selected,label=panel.volume==='none'?'未振り分け':optionalEmpty?`＋ ${panel.title}を使う`:panel.title;return `<button class="page-volume-tab ${selected?'active':''} ${optionalEmpty?'optional-empty':''}" type="button" aria-pressed="${selected}" data-page-volume-tab="${escapeAttr(panel.volume)}"><span>${escapeHtml(label)}</span>${optionalEmpty?'':`<b>${count}ページ</b>`}</button>`;}).join('');tabs.querySelectorAll('[data-page-volume-tab]').forEach(button=>button.addEventListener('click',()=>{activePageVolume=String(button.dataset.pageVolumeTab||'all');pageVolumeAutoPicked=true;try{sessionStorage.setItem('ReportBinderActivePageVolume',activePageVolume);}catch{}lastPageBoardRenderSignature='';renderPages();}));}
  if(sourcePages.length>0&&visiblePages.length===0){const searching=!!String(pageFilterText||'').trim();const title=searching?'一致するページがありません':'変更されたページはありません';const hint=searching?'検索語を短くするか、条件を解除してください。':'「変更のあったページだけ表示」を外すと、すべてのページを表示できます。';banners.push(`<div class="page-filter-empty"><div><strong>${title}</strong><span>${hint}</span></div><button class="btn secondary" type="button" data-clear-page-filters>絞り込みを解除</button></div>`);}
  const boardContent=allPages.length?panels.map(panel=>dynamicVolumePanelHtml(panel,allPages,visibleIds)).join(''):'<div class="page-board-empty"><strong>ページがまだありません</strong><span>資料を取り込んでPDFにすると、ここで順番を整えられます。</span><button class="btn primary" type="button" data-page-go-source>1. 原稿をそろえる へ</button></div>';
  // 全体表示では、0ページの列を細くして、ページのある列に幅を渡す（置き場所としては残す）。
  const emptyLanes=panels.map(panel=>pageCountFor(panel.volume)===0),slimLanes=pageBoardView==='thumbnail'&&activePageVolume==='all'&&panels.length<=3&&emptyLanes.some(Boolean)&&!emptyLanes.every(Boolean);
  if(slimLanes)box.style.setProperty('--lane-columns',emptyLanes.map(empty=>empty?'176px':'minmax(0,1fr)').join(' '));else box.style.removeProperty('--lane-columns');
  const drafts=capturePageEditorDrafts(box);
  box.className=`board ${slimLanes?'slim-lanes ':''}${pageBoardView==='thumbnail'?'thumbnail-board':pageBoardView==='spread'?'spread-board':pageBoardView==='pdf'?'pdf-image-board':'detail-board'} ${activePageVolume==='all'?'overview-board':'focused-board'}`;box.innerHTML=banners.join('')+boardContent;
  // Tabs and filters behave like changing folders in Explorer/Finder: cards
  // no longer visible must not remain a hidden bulk-move target.
  const visibleSelection=new Set([...box.querySelectorAll('.active-volume .page-row:not(.page-filter-hidden),.active-volume .spread-cell:not(.spread-cell-dimmed),.active-volume .pdf-image-sheet:not(.pdf-image-dimmed)')].map(row=>String(row.dataset.pageId||'')).filter(Boolean));
  selectedPages=new Set([...selectedPages].filter(id=>visibleSelection.has(String(id))));
  if(lastPageRangeAnchor&&!visibleSelection.has(String(lastPageRangeAnchor)))lastPageRangeAnchor='';
  refreshPageNumberBadges();attachBoardEvents();preparePageThumbnails();if(restorePageEditorDrafts(box,drafts)&&scrollSnap)scrollSnap.focusPageId='';restorePageBoardScroll(scrollSnap);syncPageBoardViewControls();syncPageSelectionUi();
  schedulePdfImagePaneRefresh();
}
// 任意の出力先（標準では「補足」）は、同じPDFの巻末ではなく別のPDFになる。名前だけで分かるようにする。
function targetIsSeparateBook(target){return !!target&&String(target.targetId||'')!==String(activeTargetDefinitions()[0]?.targetId||'')&&(target.required===false||String(target.targetId||'')==='appendix');}
function targetTitleText(target){const name=String(target?.displayName||target?.targetId||'');return targetIsSeparateBook(target)&&!/別冊/.test(name)?`${name}（別冊PDF）`:name;}
function dynamicVolumePanelHtml(panel,allPages,visibleIds){
  const volume=panel.volume,first=activeTargetVolumes()[0]||mainVolume(),pages=allPages.filter(page=>volume==='none'?(String(page.volume)==='none'||page.enabled===false):(String(page.volume||first)===volume&&page.enabled!==false)),visibleCount=pages.filter(page=>visibleIds.has(resolvedPageId(page))).length,collapsed=pageVolumeCollapseOverrides.has(volume)?!!pageVolumeCollapseOverrides.get(volume):(pageBoardView==='detail'&&pages.length===0),filtering=(showChangedOnly&&state?.inputHistoryEnabled)||!!String(pageFilterText||'').trim(),countText=filtering?`${visibleCount} / ${pages.length}ページ`:`${pages.length}ページ`;
  const emptyThumbnail=allPages.length?'<div class="empty-row page-empty-drop"><strong>ページはありません</strong><span>ここへドラッグするか、ページを選んで移動先を押します。</span></div>':'<div class="empty-row page-empty-drop"><strong>ページがまだありません</strong><span>資料を取り込んでPDFにすると、ここに並びます。</span><button class="btn secondary compact" type="button" data-page-go-source>1. 原稿をそろえる へ</button></div>';
  const active=activePageVolume==='all'||volume===activePageVolume;
  // PDFイメージでは、未振り分けは紙として出さない（どのPDFにも入らない）。1行の帯だけにする。
  if(pageBoardView==='pdf'&&volume==='none')return `<section class="volume-panel inbox pdf-image-unassigned ${active?'active-volume':'inactive-volume'}" data-volume-panel="none">${pdfImageUnassignedStripHtml(panel,pages)}</section>`;
  // 見開きは出力先だけ。未振り分けは提出用PDFに入らないので、サムネイル格子のまま出す。
  const content=pageBoardView==='pdf'?pdfImageVolumeContentHtml(panel,pages,visibleIds):pageBoardView==='spread'&&volume!=='none'?spreadVolumeContentHtml(panel,pages,visibleIds):pageBoardView!=='detail'?`<div class="thumbnail-wrap volume-content"><div class="thumbnail-grid" role="listbox" aria-label="${escapeAttr(panel.title)}" aria-multiselectable="true" data-volume="${escapeAttr(volume)}">${pages.map((page,index)=>pageThumbnailHtml(page,index,!visibleIds.has(resolvedPageId(page)))).join('')||emptyThumbnail}</div></div>`:`<div class="table-wrap volume-content"><table class="page-table"><thead><tr><th class="seq-col">順</th><th>ページ名</th><th>PDF</th><th>番号</th></tr></thead><tbody data-volume="${escapeAttr(volume)}">${pages.map((page,index)=>pageRowHtml(page,index,!visibleIds.has(resolvedPageId(page)))).join('')||'<tr class="empty-row"><td colspan="4">ここへドロップ</td></tr>'}</tbody></table></div>`;
  return `<section class="volume-panel ${volume==='none'?'inbox':''} ${pages.length?'':'lane-empty'} ${active?'active-volume':'inactive-volume'} ${collapsed?'collapsed':''}" data-volume-panel="${escapeAttr(volume)}"><button class="volume-head" type="button" data-toggle-volume="${escapeAttr(volume)}" aria-expanded="${collapsed?'false':'true'}"><div><h3>${escapeHtml(panel.title)}</h3><p>${escapeHtml(panel.description)}</p></div><span class="volume-head-meta"><b>${escapeHtml(countText)}</b><svg class="icon"><use href="#i-chevron-down"/></svg></span></button>${content}</section>`;
}
// 絞り込みで隠れるページは、中身を作らず data-page-id だけの器にする。
// 器を残すのは collectBoardVolumes() が並び順をDOMから絶対値で読み取るため。
// 完全に消すと、絞り込み中のドラッグが隠れたページを欠いた並びを送ってしまう。
function filteredOutPageHtml(pid,isRow){
  return isRow
    ? `<tr class="page-row page-filter-hidden" data-page-id="${escapeAttr(pid)}" aria-hidden="true"></tr>`
    : `<article class="page-row page-filter-hidden" data-page-id="${escapeAttr(pid)}" aria-hidden="true"></article>`;
}
// 見開き（2D）の台紙を組む。頁・左右はサーバーの physicalPages（提出用PDFの作成と同じ
// 計算。出力先ごとに1頁＝右）から取り、クライアントでは確定値として数え直さない。
// laneIds はボードの並び（状態から読んだ出力先の順）。physicalPages に出てこないページ
// （PDF未作成など）は1マスの「頁数未確定」とし、それより後ろは未確定として返す。
// 並びと physicalPages の頁が食い違うとき（並べ替え直後で読み直し前）も未確定にする。
function buildSpreadLayout(laneIds, physicalPages, options={}){
  const groups=new Map();
  for(const entry of (Array.isArray(physicalPages)?physicalPages:[])){
    const id=String(entry?.pageId||'');if(!id)continue;
    if(!groups.has(id))groups.set(id,[]);
    groups.get(id).push(entry);
  }
  const ids=(Array.isArray(laneIds)?laneIds:[]).map(id=>String(id||'')).filter(Boolean),laneSet=new Set(ids);
  const cells=[],unknownPageIds=[];
  let position=0,uncertainFrom=options.pending?1:0,uncertainReason=options.pending?'pending':'';
  const markUncertain=reason=>{if(!uncertainFrom){uncertainFrom=position;uncertainReason=reason;}};
  const placeOnly=cell=>{cell.outputPageNumber=0;cell.side=cell.position%2===1?'right':'left';cell.spreadIndex=Math.floor(cell.position/2);cell.uncertain=true;return cell;};
  ids.forEach((pageId,laneIndex)=>{
    const parts=groups.get(pageId)||[];
    if(!parts.length){
      position++;unknownPageIds.push(pageId);markUncertain('unknown');
      cells.push(placeOnly({pageId,laneIndex,position,partIndex:1,partCount:1,sourcePdfPageNumber:0,title:'',unknown:true}));
      return;
    }
    parts.forEach((entry,index)=>{
      position++;
      const serverNumber=Number(entry?.outputPageNumber)||0;
      if(serverNumber!==position)markUncertain('stale');
      const cell={
        pageId,laneIndex,position,
        partIndex:Number(entry?.pagePartIndex)||index+1,
        partCount:Number(entry?.pagePartCount)||parts.length,
        sourcePdfPageNumber:Number(entry?.sourcePdfPageNumber)||index+1,
        title:String(entry?.title||''),
        // 確定しているマスはサーバーの値をそのまま出す。未確定のマスは置き場所だけを決める。
        outputPageNumber:serverNumber,
        side:String(entry?.side||(serverNumber%2===1?'right':'left')),
        spreadIndex:Number.isFinite(Number(entry?.spreadIndex))?Number(entry.spreadIndex):Math.floor(serverNumber/2),
        unknown:false,uncertain:false
      };
      cells.push(uncertainFrom?placeOnly(cell):cell);
    });
  });
  // physicalPages にあって並びに無いページ（外した・移したページ）が残っていれば、古い値。
  const orphanPageIds=[...groups.keys()].filter(id=>!laneSet.has(id));
  if(orphanPageIds.length&&!uncertainFrom&&cells.length){uncertainFrom=1;uncertainReason='stale';cells.forEach(placeOnly);}
  const spreads=[];
  for(const cell of cells){
    const index=Math.floor(cell.position/2),slot=cell.position%2===1?'right':'left';
    while(spreads.length<=index)spreads.push({index:spreads.length,left:null,right:null});
    spreads[index][slot]=cell;
  }
  return {cells,spreads,pageCount:position,unknownPageIds,orphanPageIds,uncertainFrom,uncertainReason};
}
// 各ページの「仕上がりのページ番号」。数えて推測せず、サーバーが出した physicalPages（実際の
// 出力と同じ計算）を逆引きする。並びが変わって読み直しを待つ間は番号を出さず「更新中」とする。
// 戻り値: pageId → {text, state}。state は printed / none / pending / unknown。
function buildPageNumberBadges(laneIds, physicalPages, options={}){
  const modes=new Map((Array.isArray(physicalPages)?physicalPages:[]).map(entry=>[Number(entry?.outputPageNumber)||0,String(entry?.numberingMode||'visible')]));
  const layout=buildSpreadLayout(laneIds,physicalPages,options),groups=new Map(),badges=new Map();
  for(const cell of layout.cells){if(!groups.has(cell.pageId))groups.set(cell.pageId,[]);groups.get(cell.pageId).push(cell);}
  for(const [pageId,cells] of groups){
    if(cells.some(cell=>cell.unknown||cell.uncertain)){
      const unknown=cells.some(cell=>cell.unknown)||layout.uncertainReason==='unknown';
      badges.set(pageId,unknown&&!options.pending?{text:'番号はPDFの作成後',state:'unknown'}:{text:'更新中',state:'pending'});
      continue;
    }
    const printed=cells.map(cell=>cell.outputPageNumber).filter(number=>modes.get(number)!=='none');
    if(!printed.length)badges.set(pageId,{text:'番号なし',state:'none'});
    else if(printed.length===1)badges.set(pageId,{text:`- ${printed[0]} -`,state:'printed'});
    else badges.set(pageId,{text:`- ${printed[0]} - 〜 - ${printed[printed.length-1]} -`,state:'printed'});
  }
  return badges;
}
function refreshPageNumberBadges(){
  const nodes=[...document.querySelectorAll('#page-board [data-number-badge]')];if(!nodes.length)return;
  const volumes=pageVolumesFromState(),badges=new Map(),saving=boardSaveMutationBusy||!!pendingBoardSaveVolumes;
  for(const volume of activeTargetVolumes()){
    const ready=volumeReadiness(volume),pending=saving||targetReadinessPending(ready)||!!ready.physicalPagesPending;
    for(const [pageId,badge] of buildPageNumberBadges(volumes[volume]||[],asArray(ready?.snapshot?.physicalPages),{pending}))badges.set(pageId,badge);
  }
  for(const node of nodes){
    const badge=badges.get(String(node.closest('[data-page-id]')?.dataset.pageId||''));
    node.hidden=!badge;if(!badge)continue;
    setClassIfChanged(node,`page-number-badge ${badge.state}`);
    if(setTextIfChanged(node,badge.text))node.title=badge.state==='printed'?'提出用PDFに印字されるページ番号':badge.state==='none'?'このページには番号を印字しません':'並びが確定すると番号が出ます';
  }
}
// 使用ページ範囲の終わり（範囲なし・終わりなしは0＝変換PDFの最後まで）。
function pageLastSourcePage(page){
  const range=page?.pageRange;if(!range)return 0;
  const end=typeof range==='string'?Number((/-\s*(\d+)\s*$/.exec(range)||/^\s*(\d+)\s*$/.exec(range)||[])[1]):Number(range?.end||range?.start);
  return Number.isFinite(end)&&end>=1?Math.floor(end):0;
}
// PDFイメージ表示の頁数表（pageId → {start,count,source,stale,clamped}）。並べ替えでは頁数が
// 変わらないので、この表と並びだけで物理ページの並びを組める（readiness の再計算を待たない）。
// 優先順: 1) readiness の physicalPages（全出力先。範囲反映済み） 2) 開いた変換PDFの頁数
// （observedCounts: pageId → numPages）と使用ページ範囲 3) 不明（1枚分。count=1）。
// readinessVolumes は physicalPages の配列か readiness（snapshot.physicalPages）の配列。
// physicalPages は範囲の開始が今の設定と違う・範囲より多い・出力先の間で食い違うときは使わない
// （範囲を変えた直後で読み直し前）。範囲の終わりが変換PDFの頁数を超えるときは、頁数が
// 分かっていれば存在する頁までにする（clamped）。stale は変換PDFが原稿より古い（
// isLatestPdfWorkbook が false）。頁・左右はここでは扱わない（見開きはサーバー値のまま）。
function collectPdfImagePageCounts(readinessVolumes, observedCounts, pages){
  const found=new Map(),conflicts=new Set();
  for(const volume of (Array.isArray(readinessVolumes)?readinessVolumes:[])){
    const list=Array.isArray(volume)?volume:(Array.isArray(volume?.snapshot?.physicalPages)?volume.snapshot.physicalPages:[]);
    const groups=new Map();
    for(const entry of list){
      const id=String(entry?.pageId||'');if(!id)continue;
      const number=Number(entry?.sourcePdfPageNumber)||0,group=groups.get(id)||{start:0,count:0,entries:0};
      if(number>0&&(!group.start||number<group.start))group.start=number;
      group.count=Math.max(group.count,Number(entry?.pagePartCount)||0);group.entries++;
      groups.set(id,group);
    }
    for(const [id,group] of groups){
      const count=Math.max(group.count,group.entries),previous=found.get(id);
      if(previous&&(previous.start!==group.start||previous.count!==count))conflicts.add(id);
      found.set(id,{start:group.start,count});
    }
  }
  const observed=observedCounts instanceof Map?observedCounts:new Map();
  const counts=new Map();
  for(const page of (Array.isArray(pages)?pages:[])){
    const id=resolvedPageId(page);if(!id)continue;
    const workbook=getWorkbook(page?.workbookId),stale=!!(workbook&&!isLatestPdfWorkbook(workbook));
    const start=pageFirstSourcePage(page),end=pageLastSourcePage(page),numPages=Math.floor(Number(observed.get(id))||0);
    const clamp=(count,source)=>{
      if(numPages>0&&start+count-1>numPages)return {start,count:Math.max(0,numPages-start+1),source,stale,clamped:true};
      return {start,count,source,stale,clamped:false};
    };
    if(!page?.contentPdf){counts.set(id,{start,count:1,source:'unknown',stale,clamped:false});continue;}
    const server=found.get(id);
    if(server&&server.count>0&&!conflicts.has(id)&&server.start===start&&!(end&&server.count>end-start+1)){counts.set(id,clamp(server.count,'server'));continue;}
    if(numPages>0){counts.set(id,clamp(end?Math.max(0,end-start+1):Math.max(0,numPages-start+1),'observed'));continue;}
    counts.set(id,{start,count:1,source:'unknown',stale,clamped:false});
  }
  return counts;
}
// PDFイメージ表示の並び（1出力先＝1つのPDF）。laneIds は出力先の並び（未振り分けは渡さない）、
// counts は collectPdfImagePageCounts の結果。頁数の分からないページは1枚分の場所を取り、
// 不明・古い変換PDF・readiness 待ち（options.pending）があれば approximate（「約 N ページ」）。
// 頁・左右は持たない（buildSpreadLayout のサーバー確定値の契約には触れない）。
function buildPdfImageLayout(laneIds, counts, options={}){
  const table=counts instanceof Map?counts:new Map();
  const ids=(Array.isArray(laneIds)?laneIds:[]).map(id=>String(id||'')).filter(Boolean);
  const sheets=[],unknownPageIds=[],stalePageIds=[],clampedPageIds=[];
  ids.forEach((pageId,laneIndex)=>{
    const entry=table.get(pageId),stale=!!entry?.stale;
    if(stale)stalePageIds.push(pageId);
    if(!entry||entry.source==='unknown'){
      unknownPageIds.push(pageId);
      sheets.push({pageId,laneIndex,partIndex:1,partCount:1,sourcePdfPageNumber:Math.max(1,Number(entry?.start)||1),unknown:true,stale});
      return;
    }
    if(entry.clamped)clampedPageIds.push(pageId);
    const start=Math.max(1,Number(entry.start)||1),count=Math.max(0,Math.floor(Number(entry.count)||0));
    for(let index=0;index<count;index++)sheets.push({pageId,laneIndex,partIndex:index+1,partCount:count,sourcePdfPageNumber:start+index,unknown:false,stale});
  });
  return {sheets,pageCount:sheets.length,approximate:!!(unknownPageIds.length||stalePageIds.length||options.pending),unknownPageIds,stalePageIds,clampedPageIds};
}
function spreadReadinessSignature(){
  return activeTargetVolumes().map(volume=>{
    const ready=volumeReadiness(volume),snapshot=ready?.snapshot||{};
    return [volume,!!ready?.physicalPagesPending,asArray(snapshot.physicalPages).map(entry=>[entry?.pageId,entry?.outputPageNumber,entry?.sourcePdfPageNumber,entry?.side,entry?.pagePartCount,entry?.title]),asArray(ready?.blockers).map(blocker=>[blocker?.code,blocker?.sourceId])];
  }).concat([[state?.finalReadiness?.[finalReadinessKey()]?.receivedAt||0]]);
}
function spreadReadinessTimeText(){
  const receivedAt=Number(state?.finalReadiness?.[finalReadinessKey()]?.receivedAt||0);
  if(!receivedAt)return '';
  try{return new Date(receivedAt).toLocaleTimeString('ja-JP',{hour:'2-digit',minute:'2-digit',timeZone:'Asia/Tokyo'});}catch{return '';}
}
function spreadCellHtml(cell,panel,page,visible){
  const pid=cell.pageId,selected=selectedPages.has(pid),highlighted=highlightedPageIds.has(pid);
  const displayTitle=page?.title||page?.sheetName||cell.title||'ページ',wb=getWorkbook(page?.workbookId);
  const sideText=cell.side==='left'?'左':'右';
  const pageText=cell.unknown?'頁数未確定':cell.uncertain?`頁未確定（${sideText}？）`:`${cell.outputPageNumber} ${sideText}`;
  const seqText=`${panel.title}${cell.laneIndex+1}`;
  const partText=cell.partCount>1?`${cell.partIndex}/${cell.partCount}`:'';
  const source=`${wb?.displayName||wb?.fileName||''} › ${sourceUnitReference(wb,page?.sheetName)}`;
  const blocked=asArray(volumeReadiness(panel.volume)?.blockers).some(blocker=>String(blocker?.sourceId||'')&&String(blocker.sourceId)===String(page?.workbookId||''));
  const band=cell.partCount>1?(cell.partIndex===1?'band-start':cell.partIndex===cell.partCount?'band-end':'band-mid'):'';
  const continues=cell.partCount>1&&cell.partIndex<cell.partCount&&cell.position%2===1;
  const label=`${pageText}、${seqText}、${displayTitle}${partText?` ${partText}`:''}。クリックで選択、Enterでプレビュー`;
  const paper=cell.unknown
    ?`<div class="page-thumb-paper spread-paper spread-paper-unknown" aria-hidden="true"><span class="page-thumb-placeholder ${pagePreviewAvailable(page)?'ui-skeleton':''}">${pagePreviewAvailable(page)?'頁数を確認中':'PDF未作成'}</span></div>`
    :`<div class="page-thumb-paper spread-paper" aria-hidden="true"><canvas data-page-thumbnail="${escapeAttr(pid)}" data-thumbnail-page="${escapeAttr(cell.sourcePdfPageNumber)}"></canvas><span class="page-thumb-placeholder ${pagePreviewAvailable(page)?'ui-skeleton':''}">${pagePreviewAvailable(page)?'読み込み中':'PDF未作成'}</span></div>`;
  return `<div role="option" tabindex="-1" aria-selected="${selected}" class="spread-cell spread-${cell.position%2===1?'right':'left'} ${band} ${cell.unknown?'spread-cell-unknown':''} ${cell.uncertain?'spread-cell-uncertain':''} ${visible?'':'spread-cell-dimmed'} ${selected?'selected-row':''} ${highlighted?'new-page-row':''}" data-page-id="${escapeAttr(pid)}" data-spread-position="${escapeAttr(cell.position)}" aria-label="${escapeAttr(label)}" title="${escapeAttr(`${displayTitle}\n${source}`)}">${paper}<div class="spread-cell-head"><b>${escapeHtml(pageText)}</b><span>${escapeHtml(seqText)}</span></div><div class="spread-cell-name"><strong>${escapeHtml(displayTitle)}</strong>${partText?`<span class="spread-part">${escapeHtml(partText)}</span>`:''}${blocked?'<span class="spread-warning" title="直すところがあります">まだ作成できません</span>':''}</div><div class="spread-cell-source">${escapeHtml(source)}</div>${continues?'<div class="spread-continues">次の見開きへ続く</div>':''}</div>`;
}
function spreadVolumeContentHtml(panel,pages,visibleIds){
  const volume=panel.volume,ready=volumeReadiness(volume),laneIds=pages.map(resolvedPageId);
  // 並びの読み取り（collectBoardVolumes）は、見開きのマスではなくこの器から行う。
  // 台紙に data-volume を付けると、1シートが複数マスになって並びが重複する。
  const index=`<div class="spread-lane-index" data-volume="${escapeAttr(volume)}" hidden>${laneIds.map(id=>filteredOutPageHtml(id,false)).join('')}</div>`;
  if(!pages.length)return `<div class="spread-wrap volume-content">${index}<div class="empty-row page-empty-drop"><strong>ページはありません</strong><span>サムネイル表示か詳細表示で、ページをここへ移してください。</span></div></div>`;
  const layout=buildSpreadLayout(laneIds,asArray(ready?.snapshot?.physicalPages),{pending:!!ready?.physicalPagesPending});
  const pageMap=new Map(pages.map(page=>[resolvedPageId(page),page]));
  const time=spreadReadinessTimeText();
  const fresh=layout.uncertainReason==='pending'||layout.uncertainReason==='stale'?'<span class="spread-freshness pending">頁・左右を更新中</span>':time?`<span class="spread-freshness">頁・左右は ${escapeHtml(time)} 時点</span>`:'';
  const notes=[];
  if(layout.unknownPageIds.length){const first=layout.cells.find(cell=>cell.unknown);notes.push(`<div class="spread-note">頁数がわからないページが ${layout.unknownPageIds.length}件あります（PDF未作成など）。${escapeHtml(`${panel.title}${(first?.laneIndex??0)+1}`)} から後ろの頁・左右は未確定です。</div>`);}
  else if(layout.uncertainFrom)notes.push('<div class="spread-note">並びの変更を反映しています。読み直しが終わるまで、頁・左右は未確定です。</div>');
  const empty='<div class="spread-slot-empty" aria-hidden="true"><span>（空き）</span></div>';
  const sheets=layout.spreads.map(spread=>{
    const cellHtml=cell=>cell?spreadCellHtml(cell,panel,pageMap.get(cell.pageId),visibleIds.has(cell.pageId)):empty;
    const range=[spread.left,spread.right].filter(Boolean).map(cell=>cell.uncertain?'?':String(cell.outputPageNumber));
    return `<div class="spread-sheet" role="group" aria-label="${escapeAttr(`見開き ${spread.index+1}（${range.join('・')}頁）`)}" data-spread-sheet="${escapeAttr(spread.index)}">${cellHtml(spread.left)}<span class="spread-gutter" aria-hidden="true"></span>${cellHtml(spread.right)}</div>`;
  }).join('');
  const summary=`${panel.title}（${layout.uncertainFrom?'約':''}${layout.pageCount}頁・${layout.spreads.length}見開き）`;
  return `<div class="spread-wrap volume-content">${index}<div class="spread-summary"><strong>${escapeHtml(summary)}</strong>${fresh}</div>${notes.join('')}<div class="spread-list" role="listbox" aria-label="${escapeAttr(`${panel.title}の見開き`)}" aria-multiselectable="true">${sheets}</div></div>`;
}
// ---- PDFイメージ（見るだけ） ----
// 出力先ごとに1つのPDFとして、物理ページを1枚ずつ縦に並べる。並びは今の並び（状態）と頁数表
// （pdfImagePageCounts）から組むので、並べ替え直後でも readiness の読み直しを待たない。
// 頁・左右は出さない（見開きの役割。buildSpreadLayout のサーバー確定値の契約には触れない）。
function pdfImageCountsSignature(counts){
  return [...(counts instanceof Map?counts:new Map())].map(([id,entry])=>[id,entry?.start,entry?.count,entry?.source,!!entry?.stale,!!entry?.clamped]);
}
function rememberPdfImagePaperRatio(key,ratio){
  pdfImagePaperRatios.delete(key);pdfImagePaperRatios.set(key,ratio);
  while(pdfImagePaperRatios.size>PDF_IMAGE_PAPER_RATIO_LIMIT)pdfImagePaperRatios.delete(pdfImagePaperRatios.keys().next().value);
}
// 開いた変換PDFの頁数が分かって頁数表が変わったら、次のフレームで1回だけ描き直す（紙の数が変わる）。
// 頁数表が変わらなければ renderPages のシグネチャで止まる。
function schedulePdfImageCountRefresh(){
  if(pageBoardView!=='pdf'||pdfImageCountRefreshFrame)return;
  pdfImageCountRefreshFrame=requestAnimationFrame(()=>{pdfImageCountRefreshFrame=0;if(activeView==='pages'&&pageBoardView==='pdf'&&!draggingRow)renderPages();});
}
function pdfImageUnassignedStripHtml(panel,pages){
  const volume=panel.volume,ids=pages.map(resolvedPageId);
  // 並びの読み取り（collectBoardVolumes）用の器だけは残す。未振り分けを欠いた並びを保存しないため。
  const index=`<div class="spread-lane-index" data-volume="${escapeAttr(volume)}" hidden>${ids.map(id=>filteredOutPageHtml(id,false)).join('')}</div>`;
  const text=pages.length?`<strong>未振り分け ${pages.length}ページ</strong><span>（どのPDFにも入りません）</span>`:'<strong>未振り分けのページはありません</strong>';
  return `${index}<div class="pdf-image-unassigned-strip" role="note">${text}${pages.length?'<button class="btn secondary compact" type="button" data-set-page-board-view="thumbnail">サムネイルで振り分ける</button>':''}</div>`;
}
function pdfImageSheetHtml(entry,position,panel,page,visible,clampedEnd=false){
  const pid=entry.pageId,selected=selectedPages.has(pid),highlighted=highlightedPageIds.has(pid);
  const wb=getWorkbook(page?.workbookId),displayTitle=page?.title||page?.sheetName||'ページ';
  const partText=entry.partCount>1?`（${entry.partIndex}/${entry.partCount}）`:'';
  const caption=`${panel.title} ${entry.laneIndex+1}番目・${displayTitle}${partText}`;
  const source=`${wb?.displayName||wb?.fileName||''} › ${sourceUnitReference(wb,page?.sheetName)}`;
  const hasPdf=!!page?.contentPdf,error=page?.status==='render-error',stale=hasPdf&&!!entry.stale;
  const errorBadge=error?'<span class="pdf-image-error">作成エラー</span>':'';
  let paper;
  if(!hasPdf){
    paper=`<div class="page-thumb-paper pdf-image-paper pdf-image-paper-missing" aria-hidden="true"><span class="pdf-image-missing">${errorBadge}<strong>PDF未作成（頁数不明）</strong><span>${escapeHtml(source)}</span></span></div>`;
  }else{
    // 古い変換PDF（原稿更新後に未再変換）も描く。白紙より実際に近く、並びの確認には使える。
    const allowStale=!pagePreviewAvailable(page)?' data-thumbnail-allow-stale="1"':'';
    const ratio=pdfImagePaperRatios.get(pageThumbnailCacheKey(page,entry.sourcePdfPageNumber));
    paper=`<div class="page-thumb-paper pdf-image-paper" aria-hidden="true"${ratio?` style="aspect-ratio:${escapeAttr(ratio)}"`:''}><canvas data-page-thumbnail="${escapeAttr(pid)}" data-thumbnail-page="${escapeAttr(entry.sourcePdfPageNumber)}"${allowStale}></canvas><span class="page-thumb-placeholder ui-skeleton">読み込み中</span>${stale?'<span class="pdf-image-stale-band">原稿が更新されています（変換PDFが古い）</span>':''}${entry.unknown?'<span class="pdf-image-checking">頁数確認中</span>':''}${errorBadge}</div>`;
  }
  const label=`${caption}${stale?'、変換PDFが古い':''}${hasPdf?'':'、PDF未作成'}${entry.unknown&&hasPdf?'、頁数確認中':''}。クリックで選択、Enterでプレビュー`;
  return `<div role="option" tabindex="-1" aria-selected="${selected}" class="pdf-image-sheet ${stale?'pdf-image-stale':''} ${hasPdf?'':'pdf-image-unknown'} ${visible?'':'pdf-image-dimmed'} ${selected?'selected-row':''} ${highlighted?'new-page-row':''}" data-page-id="${escapeAttr(pid)}" data-pdf-image-position="${escapeAttr(position)}" data-source-page="${escapeAttr(hasPdf?entry.sourcePdfPageNumber:0)}" aria-label="${escapeAttr(label)}" title="${escapeAttr(`${displayTitle}${partText}\n${source}`)}">${paper}<div class="pdf-image-caption">${escapeHtml(caption)}</div>${clampedEnd?'<div class="pdf-image-range-note">使用ページ範囲の終わりが、変換PDFのページ数を超えています（存在するページまで表示）</div>':''}</div>`;
}
function pdfImageVolumeContentHtml(panel,pages,visibleIds){
  const volume=panel.volume,ready=volumeReadiness(volume),laneIds=pages.map(resolvedPageId);
  // 並びの読み取り（collectBoardVolumes）は、紙ではなくこの器から行う（見開きと同じ）。
  // 紙に出力先の属性を付けると、1シートが複数枚になって並びが重複する。
  const index=`<div class="spread-lane-index" data-volume="${escapeAttr(volume)}" hidden>${laneIds.map(id=>filteredOutPageHtml(id,false)).join('')}</div>`;
  const fileName=String(ready?.snapshot?.outputFileName||'');
  // 「全体」では出力先ごとに別ファイルとして区切る。
  const fileBreak=activePageVolume==='all'?`<div class="pdf-image-file-break" role="separator">ここから ${escapeHtml(fileName||`${panel.title}（提出用PDF）`)}</div>`:'';
  if(!pages.length){
    const target=activeTargetDefinitions().find(item=>targetVolume(item.targetId)===volume);
    const empty=target?.required===false?'<div class="pdf-image-empty">このPDFは0ページのため出力されません</div>':'<div class="empty-row page-empty-drop"><strong>ページはありません</strong><span>サムネイル表示か詳細表示で、ページをここへ移してください。</span></div>';
    return `<div class="pdf-image-wrap volume-content">${index}${fileBreak}${empty}</div>`;
  }
  const layout=buildPdfImageLayout(laneIds,pdfImagePageCounts,{pending:!!ready?.physicalPagesPending});
  const pageMap=new Map(pages.map(page=>[resolvedPageId(page),page]));
  const notes=[];
  const needsPdf=pages.filter(page=>!pagePreviewAvailable(page)).length;
  // 古い変換PDFで描くページ（変換PDFの無いページは「PDF未作成」として数える）。
  const staleCount=layout.stalePageIds.filter(id=>!!pageMap.get(id)?.contentPdf).length;
  if(layout.unknownPageIds.length)notes.push(`<div class="spread-note">頁数がわからないページが ${layout.unknownPageIds.length}件あります（PDF未作成・頁数確認中）。1枚分の場所で並べています。</div>`);
  if(staleCount)notes.push(`<div class="spread-note">原稿が更新されて変換PDFが古いページが ${staleCount}件あります。古い変換PDFで並べているため、頁数は変わる可能性があります。</div>`);
  if(layout.clampedPageIds.length)notes.push(`<div class="spread-note">使用ページ範囲が変換PDFのページ数を超えているページが ${layout.clampedPageIds.length}件あります。存在するページまで並べています。</div>`);
  if(needsPdf)notes.push(`<div class="spread-note pdf-image-blocked"><span>このままでは出力できません：変換PDFの作成が必要なページが ${needsPdf}件あります。</span><button class="btn secondary compact" type="button" data-page-go-source>1. 原稿をそろえる へ</button></div>`);
  const fresh=ready?.physicalPagesPending&&!layout.unknownPageIds.length&&!layout.stalePageIds.length?'<span class="spread-freshness pending">並びは反映済み・頁数を確認中</span>':'';
  const clampedEnds=new Set(layout.clampedPageIds);
  const sheets=layout.sheets.map((entry,i)=>pdfImageSheetHtml(entry,i+1,panel,pageMap.get(entry.pageId),visibleIds.has(entry.pageId),clampedEnds.has(entry.pageId)&&entry.partIndex===entry.partCount)).join('');
  const summary=`${panel.title}（提出用PDF）${layout.approximate?'約 ':''}${layout.pageCount} ページ`;
  return `<div class="pdf-image-wrap volume-content">${index}${fileBreak}<div class="spread-summary pdf-image-summary"><strong>${escapeHtml(summary)}</strong>${fileName?`<span class="pdf-image-file-name">${escapeHtml(fileName)}</span>`:''}${fresh}<button class="btn ghost compact" type="button" data-set-page-board-view="spread" title="頁・左右は見開きで確かめられます">見開きで見る</button></div>${notes.join('')}<div class="pdf-image-list" role="listbox" aria-label="${escapeAttr(`${panel.title}のPDFイメージ`)}" aria-multiselectable="true">${sheets}</div></div>`;
}
// ---- 横パネル「PDFイメージを横に表示」（操作しながら見る） ----
// サムネイル・詳細の盤面の右に、表示中の出力先の物理ページを小さく縦に並べる。並びは盤面のDOM
// （collectBoardVolumes）から読むので、ドラッグ・キー操作の直後、保存を待たずに組み直す。
// パネルは #page-board の外に置き、レーンの属性もカードのクラスも持たない（並びの読み取りに混ざらない）。
// renderPages のシグネチャとは切り離し、rAF で1回にまとめて軽く更新する。頁・左右は出さない。
function pdfImagePaneWideEnough(){return !window.matchMedia||window.matchMedia(`(min-width: ${PDF_IMAGE_PANE_MIN_WIDTH}px)`).matches;}
function pdfImagePaneVisible(){return pdfImagePaneEnabled&&!isReadOnlyBoardView()&&pdfImagePaneWideEnough();}
function syncPdfImagePaneControls(){
  const toggle=$('page-pdf-pane-toggle'),wide=pdfImagePaneWideEnough();
  if(toggle){
    // 見開き・PDFイメージは盤面そのものが物理ページの並びなので、トグルを出さない。
    toggle.classList.toggle('hidden',isReadOnlyBoardView());
    toggle.disabled=!wide;
    toggle.classList.toggle('active',pdfImagePaneEnabled&&wide);
    toggle.setAttribute('aria-pressed',String(pdfImagePaneEnabled&&wide));
    toggle.textContent=pdfImagePaneEnabled&&wide?'紙面プレビューを隠す':'右側に紙面プレビューを表示';
    toggle.title=wide?'表示中の出力先を、提出用PDFと同じ並びで右側に小さく並べます。並べ替えるとすぐ反映します':'画面が狭いため PDFイメージ表示に切り替えてください';
  }
  const visible=pdfImagePaneVisible(),pane=$('page-pdf-image-pane');
  if(pane)pane.hidden=!visible;
  $('page-board-layout')?.classList.toggle('with-pdf-pane',visible);
  if(visible)schedulePdfImagePaneRefresh();else releasePdfImagePane();
}
// 既定は表示する。利用者が閉じた（'0' を保存した）ときだけ、そのセッションでは閉じたままにする。
// 未設定・'1'・sessionStorage が読めないときは表示する（狭い画面で出さないのは pdfImagePaneWideEnough 側）。
function readPdfImagePaneEnabled(){try{return sessionStorage.getItem('ReportBinderPdfImagePane')!=='0';}catch{return true;}}
function setPdfImagePaneEnabled(enabled){
  pdfImagePaneEnabled=!!enabled;
  try{sessionStorage.setItem('ReportBinderPdfImagePane',pdfImagePaneEnabled?'1':'0');}catch{}
  syncPdfImagePaneControls();
}
// 閉じたパネルの canvas を手放す（描画待ちからも外す）。
function releasePdfImagePane(){
  if(pdfImagePaneFrame){cancelAnimationFrame(pdfImagePaneFrame);pdfImagePaneFrame=0;}
  if(pdfImagePaneObserver){pdfImagePaneObserver.disconnect();pdfImagePaneObserver=null;}
  const pane=$('page-pdf-image-pane');
  if(pane&&pane.childElementCount){pane.querySelectorAll('[data-page-thumbnail]').forEach(dequeuePageThumbnail);pane.innerHTML='';}
  pdfImagePaneSignature='';pdfImagePaneVolumes=null;
}
// volumes を渡せばその並びで、省略すれば描く直前の盤面のDOMで組む。同じフレーム内の呼び出しは1回にまとめる。
function schedulePdfImagePaneRefresh(volumes=null){
  pdfImagePaneVolumes=volumes?clonePageVolumes(volumes):null;
  if(pdfImagePaneFrame||!pdfImagePaneVisible())return;
  pdfImagePaneFrame=requestAnimationFrame(()=>{
    pdfImagePaneFrame=0;
    const pending=pdfImagePaneVolumes;pdfImagePaneVolumes=null;
    if(state&&pdfImagePaneVisible())renderPdfImagePane(pending||collectBoardVolumes());
  });
}
// 表示する出力先: タブで選んでいる出力先。「全体」（と未振り分け）では最後に選択したページの出力先、
// 無ければ前回出した出力先、それも無ければ最初の出力先。
function pdfImagePaneTargetVolume(volumes,targets=activeTargetVolumes(),active=activePageVolume,selected=selectedPages,remembered=pdfImagePaneLastVolume){
  const list=(Array.isArray(targets)?targets:[]).map(String);
  if(!list.length)return '';
  if(list.includes(String(active)))return String(active);
  for(const id of [...(selected||[])].map(String).reverse()){
    const volume=list.find(item=>asArray(volumes?.[item]).map(String).includes(id));
    if(volume)return volume;
  }
  return list.includes(String(remembered))?String(remembered):list[0];
}
function pdfImagePaneSheetHtml(entry,position,page){
  const pid=entry.pageId,displayTitle=page?.title||page?.sheetName||'ページ';
  const partText=entry.partCount>1?`（${entry.partIndex}/${entry.partCount}）`:'';
  const hasPdf=!!page?.contentPdf,stale=hasPdf&&!!entry.stale,error=page?.status==='render-error';
  let paper;
  if(!hasPdf){
    paper=`<span class="page-thumb-paper pdf-pane-paper pdf-pane-paper-missing" aria-hidden="true"><span>${error?'作成エラー':'PDF未作成'}</span></span>`;
  }else{
    const allowStale=!pagePreviewAvailable(page)?' data-thumbnail-allow-stale="1"':'';
    const ratio=pdfImagePaperRatios.get(pageThumbnailCacheKey(page,entry.sourcePdfPageNumber));
    const flag=stale?'<span class="pdf-pane-flag">変換PDFが古い</span>':entry.unknown?'<span class="pdf-pane-flag">頁数確認中</span>':'';
    paper=`<span class="page-thumb-paper pdf-image-paper pdf-pane-paper" aria-hidden="true"${ratio?` style="aspect-ratio:${escapeAttr(ratio)}"`:''}><canvas data-page-thumbnail="${escapeAttr(pid)}" data-thumbnail-page="${escapeAttr(entry.sourcePdfPageNumber)}"${allowStale}></canvas><span class="page-thumb-placeholder ui-skeleton">読み込み中</span>${flag}</span>`;
  }
  const label=`${entry.laneIndex+1}番目・${displayTitle}${partText}${stale?'、変換PDFが古い':''}${hasPdf?'':error?'、作成エラー':'、PDF未作成'}。クリックで盤面のカードを選択`;
  return `<button type="button" class="pdf-pane-sheet ${stale?'pdf-image-stale':''} ${hasPdf?'':'pdf-pane-missing'}" data-pane-page-id="${escapeAttr(pid)}" data-pane-position="${escapeAttr(position)}" data-source-page="${escapeAttr(hasPdf?entry.sourcePdfPageNumber:0)}" aria-pressed="false" aria-label="${escapeAttr(label)}" title="${escapeAttr(`${displayTitle}${partText}`)}">${paper}<span class="pdf-pane-caption"><b>${escapeHtml(entry.laneIndex+1)}</b>${escapeHtml(`${displayTitle}${partText}`)}</span></button>`;
}
function renderPdfImagePane(volumes){
  const pane=$('page-pdf-image-pane');if(!pane)return;
  const volume=pdfImagePaneTargetVolume(volumes);
  if(volume)pdfImagePaneLastVolume=volume;
  const target=activeTargetDefinitions().find(item=>targetVolume(item.targetId)===volume);
  const title=String(target?.displayName||target?.targetId||'');
  const pages=pagesForActivePreset(),pageMap=new Map(pages.map(page=>[resolvedPageId(page),page]));
  const laneIds=asArray(volumes?.[volume]).map(String).filter(id=>pageMap.has(id));
  const ready=volume?volumeReadiness(volume):null;
  // 頁数表は PDFイメージ表示と同じ作り方（readiness の physicalPages → 開いた変換PDFの頁数 → 不明）。
  const counts=collectPdfImagePageCounts(activeTargetVolumes().map(item=>volumeReadiness(item)),pdfImageObservedPageCounts,pages);
  const layout=buildPdfImageLayout(laneIds,counts,{pending:!!ready?.physicalPagesPending});
  const signature=JSON.stringify([volume,title,layout.approximate,layout.sheets.map(entry=>{const page=pageMap.get(entry.pageId);return [entry.pageId,entry.laneIndex,entry.partIndex,entry.partCount,entry.sourcePdfPageNumber,entry.unknown,entry.stale,page?.contentPdf?pageThumbnailCacheKey(page,entry.sourcePdfPageNumber):'',page?.status,page?.title||page?.sheetName||''];})]);
  if(signature!==pdfImagePaneSignature){
    pdfImagePaneSignature=signature;
    const scrollTop=pane.scrollTop;
    pane.querySelectorAll('[data-page-thumbnail]').forEach(dequeuePageThumbnail);
    let body;
    if(!volume)body='<p class="pdf-pane-empty">出力先がありません。</p>';
    else if(!layout.sheets.length)body='<p class="pdf-pane-empty">このPDFにはまだページがありません。</p>';
    else body=`<div class="pdf-pane-list" role="group" aria-label="${escapeAttr(`${title}のPDFイメージ`)}">${layout.sheets.map((entry,i)=>pdfImagePaneSheetHtml(entry,i+1,pageMap.get(entry.pageId))).join('')}</div>`;
    const count=volume?`${layout.approximate?'約 ':''}${layout.pageCount} ページ`:'';
    pane.innerHTML=`<div class="pdf-pane-head"><strong>${escapeHtml(title?`${title}（提出用PDF）`:'PDFイメージ')}</strong>${count?`<span>${escapeHtml(count)}</span>`:''}<small>並べ替えると保存前でもすぐ反映します。頁番号・余白は反映しません。</small></div>${body}`;
    pane.scrollTop=scrollTop;
    pdfImagePaneObserveDirty=true;
  }
  pane.querySelectorAll('[data-pane-page-id]').forEach(sheet=>{
    const on=selectedPages.has(String(sheet.dataset.panePageId||''));
    sheet.classList.toggle('selected',on);sheet.setAttribute('aria-pressed',String(on));
  });
  if(pdfImagePaneObserveDirty)observePdfImagePaneThumbnails(pane);
}
// パネルは自分の中でスクロールするので、root をパネルにした専用の Observer で見る。盤面の
// preparePageThumbnails は描画待ちを空にするので、そのあとにも観測し直す（observe 直後に交差を通知する）。
function observePdfImagePaneThumbnails(pane){
  pdfImagePaneObserveDirty=false;
  if(pdfImagePaneObserver){pdfImagePaneObserver.disconnect();pdfImagePaneObserver=null;}
  const canvases=[...pane.querySelectorAll('[data-page-thumbnail]')];
  if(!('IntersectionObserver'in window)){canvases.forEach(queuePageThumbnail);return;}
  pdfImagePaneObserver=new IntersectionObserver(entries=>{
    for(const entry of entries){
      if(entry.isIntersecting)queuePageThumbnail(entry.target);
      else releasePageThumbnailCanvas(entry.target);
    }
  },{root:pane,rootMargin:'240px 0px'});
  canvases.forEach(canvas=>pdfImagePaneObserver.observe(canvas));
}
// パネルの紙をクリックすると、盤面の対応カードへスクロールして選ぶ（Ctrl/Cmd・Shift も盤面と同じ）。
function attachPdfImagePaneEvents(){
  const pane=$('page-pdf-image-pane');if(!pane||pane.dataset.eventsBound)return;pane.dataset.eventsBound='1';
  const boardCardFor=id=>[...document.querySelectorAll('#page-board .page-row')].find(row=>String(row.dataset.pageId||'')===id&&!row.classList.contains('page-filter-hidden')&&row.offsetParent!==null)||null;
  pane.addEventListener('click',e=>{
    const sheet=e.target.closest('[data-pane-page-id]');if(!sheet)return;
    const card=boardCardFor(String(sheet.dataset.panePageId||''));
    if(!card){showMessage('warn','盤面にこのページが表示されていません','検索・「変更分のみ」の絞り込みか、出力先の折りたたみで隠れています。解除すると選べます。',null,[],6000);return;}
    handlePageCardSelection(card,e);
    syncPageRovingTabIndex(card);
    card.scrollIntoView({block:'center',inline:'nearest',behavior:window.matchMedia?.('(prefers-reduced-motion:reduce)').matches?'auto':'smooth'});
    try{card.focus({preventScroll:true});}catch{card.focus?.();}
  });
  pane.addEventListener('dblclick',e=>{
    const sheet=e.target.closest('[data-pane-page-id]');if(!sheet)return;
    const id=String(sheet.dataset.panePageId||''),page=getPage(id);
    if(pagePreviewAvailable(page)){e.preventDefault();previewPage(id,page,{sourcePage:Number(sheet.dataset.sourcePage)||0});}
  });
}
// 位置を指定した移動の before/after の差分。before/after は出力先ごとの buildSpreadLayout の
// 結果（{[volume]: layout}）。物理ページは pageId＋sourcePdfPageNumber で突き合わせる。
// 頁・左右が未確定のマス（PDF未作成のページより後ろ）は、出力先と前にあるページの組が
// 同じなら頁も変わらないので「変化なし」、そうでなければ「未確定」とし、数え直した頁で
// 左右の反転を言わない。movedIds は利用者が動かしたページ。
function classifySpreadDiff(before, after, movedIds){
  const moved=new Set((Array.isArray(movedIds)?movedIds:[]).map(String));
  const keyOf=cell=>`${cell.pageId}|${cell.unknown?'?':cell.sourcePdfPageNumber}`;
  const precedingOf=(cells,index)=>{const self=cells[index].pageId;return [...new Set(cells.slice(0,index).map(cell=>cell.pageId).filter(id=>id!==self))].sort().join('\n');};
  const beforeIndex=new Map();
  for(const [volume,layout] of Object.entries(before||{})){const cells=layout?.cells||[];cells.forEach((cell,index)=>beforeIndex.set(keyOf(cell),{volume,cell,cells,index}));}
  const flags=new Map(),entries=[],removed=[],volumes={};
  const counts={moved:0,side:0,shift:0,volume:0,uncertain:0,removed:0};
  const sideRanges={};let firstAffected=null;
  const lane=volume=>volumes[volume]||(volumes[volume]={beforeSpreads:new Set(),afterSpreads:new Set()});
  for(const [volume,layout] of Object.entries(after||{})){
    const cells=layout?.cells||[];lane(volume);
    cells.forEach((cell,index)=>{
      const key=keyOf(cell),prev=beforeIndex.get(key),from=prev?.cell||null;
      const volumeChanged=!prev||prev.volume!==volume;
      let uncertain=!!(cell.uncertain||from?.uncertain);
      if(uncertain&&prev&&!volumeChanged&&precedingOf(prev.cells,prev.index)===precedingOf(cells,index))uncertain=false;
      const certain=!!(from&&!cell.uncertain&&!from.uncertain);
      const sideFlipped=certain&&from.side!==cell.side;
      const shifted=certain&&!sideFlipped&&from.outputPageNumber!==cell.outputPageNumber;
      // 元の位置へ置き直しただけのページは「移動」にしない（並びが同じ案は差分なし）。
      const isMoved=moved.has(String(cell.pageId))&&(volumeChanged||from.position!==cell.position);
      const kind=isMoved?'moved':uncertain?'uncertain':sideFlipped?'side':shifted?'shift':volumeChanged?'volume':'same';
      const info={key,pageId:cell.pageId,kind,moved:isMoved,sideFlipped,shifted,volumeChanged,uncertain:uncertain&&kind!=='same',
        fromVolume:prev?prev.volume:'none',volume,
        before:from?{outputPageNumber:from.outputPageNumber,side:from.side,position:from.position,uncertain:!!from.uncertain}:null,
        after:{outputPageNumber:cell.outputPageNumber,side:cell.side,position:cell.position,uncertain:!!cell.uncertain}};
      flags.set(key,info);entries.push(info);
      if(kind==='same')return;
      lane(volume).afterSpreads.add(Math.floor(cell.position/2));
      if(isMoved)counts.moved++;
      if(sideFlipped){counts.side++;const n=cell.outputPageNumber,range=sideRanges[volume];sideRanges[volume]=range?[Math.min(range[0],n),Math.max(range[1],n)]:[n,n];}
      // 動かしたページ自身の頁のずれは「移動」で数える。反転は動かしたページも数える。
      if(kind==='shift')counts.shift++;
      if(volumeChanged)counts.volume++;
      if(kind==='uncertain')counts.uncertain++;
      if(!firstAffected)firstAffected={volume,position:cell.position,spreadIndex:Math.floor(cell.position/2),outputPageNumber:cell.uncertain?0:cell.outputPageNumber,uncertain:!!cell.uncertain};
    });
  }
  for(const [key,prev] of beforeIndex){
    const spread=Math.floor(prev.cell.position/2),info=flags.get(key);
    if(!info){const gone={key,pageId:prev.cell.pageId,kind:'removed',moved:moved.has(String(prev.cell.pageId)),sideFlipped:false,shifted:false,volumeChanged:true,uncertain:false,fromVolume:prev.volume,volume:'none',before:{outputPageNumber:prev.cell.outputPageNumber,side:prev.cell.side,position:prev.cell.position,uncertain:!!prev.cell.uncertain},after:null};flags.set(key,gone);removed.push(gone);counts.removed++;lane(prev.volume).beforeSpreads.add(spread);continue;}
    if(info.kind!=='same')lane(prev.volume).beforeSpreads.add(spread);
  }
  if(!firstAffected&&removed.length){const first=removed[0];firstAffected={volume:first.fromVolume,position:first.before.position,spreadIndex:Math.floor(first.before.position/2),outputPageNumber:first.before.uncertain?0:first.before.outputPageNumber,uncertain:first.before.uncertain,beforeOnly:true};}
  const changedVolumes=Object.keys(volumes).filter(volume=>volumes[volume].beforeSpreads.size||volumes[volume].afterSpreads.size);
  return {keyOf,flags,entries,removed,volumes,changedVolumes,counts,sideRanges,firstAffected,changed:changedVolumes.length>0};
}
// 差分の要約。左右の反転が1枚でもあれば alert を立て、画面で赤橙に強調する。
function spreadDiffSummary(diff, label=volume=>String(volume)){
  if(!diff?.changed)return {text:'並びは変わりません',alert:false};
  const c=diff.counts,parts=[];
  if(c.side){const ranges=Object.entries(diff.sideRanges).map(([volume,[a,b]])=>`${label(volume)}${a===b?a:`${a}〜${b}`}頁`);parts.push(`左右が反転 ${c.side}枚（${ranges.join('、')}）`);}
  if(c.shift)parts.push(`頁だけずれた ${c.shift}枚`);
  if(c.moved)parts.push(`移動 ${c.moved}枚`);
  if(c.uncertain)parts.push(`頁未確定 ${c.uncertain}枚`);
  if(c.removed)parts.push(`出力先から外れる ${c.removed}枚`);
  const first=diff.firstAffected;
  if(first)parts.push(first.uncertain?`最初に影響する頁: ${label(first.volume)}の${first.position}枚目（頁未確定）`:`最初に影響する頁: ${label(first.volume)}${first.outputPageNumber}頁`);
  return {text:parts.join('／'),alert:c.side>0};
}
// ---- 位置を指定した移動（見開きの before/after） ----
// 試算API（spread-preview）で before/after を作り、「この並びで確定」を押すまで何も保存しない。
// 確定は既存の reorder に試算の指紋を baseLayout として送り、Undo に積む。見開きの中では
// ドラッグしない。サムネイル表示・詳細表示のドラッグは今までどおりすぐ保存する。
let spreadMoveSession=null,spreadMoveReturnFocus=null;
function isSpreadMoveOpen(){return !!$('spread-move-modal')&&!$('spread-move-modal').classList.contains('hidden');}
// 確定と同じ並び（出力先ごと、未振り分けを含む）を状態から読む。見開きのマスからは読まない。
function pageLaneVolumesForMove(){
  const first=activeTargetVolumes()[0]||mainVolume(),volumes=Object.fromEntries([...activeTargetVolumes(),'none'].map(key=>[key,[]])),activePages=pagesForActivePreset();
  for(const p of [...activePages].sort(compositionPageComparator(activePages))){const id=resolvedPageId(p);if(!id)continue;const v=(p.enabled===false||String(p.volume||first)==='none')?'none':String(p.volume||first);if(!volumes[v])volumes[v]=[];volumes[v].push(id);}
  return volumes;
}
// 試算の応答（出力先ごと、キーは targetId）を、volume ごとの台紙にする。
function spreadLayoutsFromPreview(side,volumes){
  const layouts={};
  for(const entry of Object.values(side||{})){const volume=String(entry?.volume||'');if(!volume)continue;layouts[volume]=buildSpreadLayout(asArray(volumes?.[volume]),asArray(entry?.physicalPages));}
  return layouts;
}
async function openSpreadMoveDialog(pageIds,options={}){
  const ids=[...new Set(asArray(pageIds).map(String).filter(id=>!!getPage(id)))];
  if(!ids.length){showMessage('warn','ページを選択してください','移動するカードをクリックして選んでから「位置を指定して移動」を押してください。');return false;}
  const targets=activeTargetVolumes();
  if(!targets.length){showMessage('warn','出力先がありません','この一式には移動先になる出力先がありません。');return false;}
  if(!(await waitForQueuedPageLayoutMutation()))return false;
  const current=assignedPageVolume(getPage(ids[0])),wanted=String(options.target||'');
  const packId=String(activePackRecord()?.packId||activePackId||'');
  spreadMoveReturnFocus=options.returnFocus||document.activeElement;
  spreadMoveSession={pageIds:ids,target:targets.includes(wanted)?wanted:targets.includes(current)?current:targets[0],position:'end',packId,beforeVolumes:pageLaneVolumesForMove(),baseLayout:activeLayoutFingerprint(packId),plan:null,preview:null,diff:null,error:'',conflict:false,loading:false,saving:false,seq:0,scrolledSeq:0,changedOnly:true,pane:'after',onSaved:options.onSaved||null};
  $('spread-move-modal')?.classList.remove('hidden');
  renderSpreadMoveDialog();
  requestAnimationFrame(()=>$('spread-move-target')?.focus());
  return runSpreadMovePreview();
}
// 移動先・位置を変えるたびに試算し直す。古い試算の応答は捨てる。試算が終わるまでは確定できない。
async function runSpreadMovePreview(){
  const session=spreadMoveSession;if(!session)return false;
  const seq=++session.seq;
  session.preview=null;session.diff=null;session.error='';session.conflict=false;
  const plan=planPageMove(session.beforeVolumes,session.pageIds,session.target,session.position);
  session.plan=plan.ok?plan:null;
  if(!plan.ok){session.loading=false;session.error=plan.maxPosition?`${assignmentVolumeLabel(session.target)}の1〜${plan.maxPosition}番目を指定してください。`:'移動先がありません。';renderSpreadMoveDialog();return false;}
  session.loading=true;renderSpreadMoveDialog();
  const body={packId:session.packId,volumes:plan.volumes};if(session.baseLayout)body.baseLayout=session.baseLayout;
  try{
    const response=await api('/api/v2/outputs/spread-preview',{method:'POST',body});
    if(spreadMoveSession!==session||seq!==session.seq)return false;
    const preview=response?.preview||{};
    const before=spreadLayoutsFromPreview(preview.before,session.beforeVolumes),after=spreadLayoutsFromPreview(preview.after,plan.volumes);
    session.preview={layoutFingerprint:String(preview.layoutFingerprint||session.baseLayout||''),before,after};
    session.diff=classifySpreadDiff(before,after,plan.movedIds);
    session.loading=false;renderSpreadMoveDialog();return true;
  }catch(error){
    if(spreadMoveSession!==session||seq!==session.seq)return false;
    session.loading=false;
    if(error.code==='structure-conflict'){session.conflict=true;session.error='ほかの画面でページの並びが変わりました。最新の並びを読み込んで、試算し直してください。';}
    else session.error=userFriendlyError(error.message);
    renderSpreadMoveDialog();return false;
  }
}
// 楽観ロックで止まったとき。最新の構成を読み直し、同じページ・移動先・位置で試算し直す。
async function reloadSpreadMoveBase(){
  const session=spreadMoveSession;if(!session||session.saving)return false;
  session.loading=true;session.error='';session.preview=null;session.diff=null;renderSpreadMoveDialog();
  try{await refresh({authoritativeReadiness:true,render:false});}catch{}
  if(spreadMoveSession!==session)return false;
  lastPageBoardRenderSignature='';
  renderGlobalHeader();renderNavBadges();renderStepBar();renderDashboardOverview();renderFinalOverview();renderPages();renderPageOverview();renderVolumeLinks();updateBulkSelectionLabel();
  session.pageIds=session.pageIds.filter(id=>!!getPage(id));
  if(!session.pageIds.length){closeSpreadMoveDialog();showMessage('warn','移動するページがなくなりました','ほかの画面でページが外されました。ページを選び直してください。');return false;}
  session.beforeVolumes=pageLaneVolumesForMove();session.baseLayout=activeLayoutFingerprint(session.packId);
  return runSpreadMovePreview();
}
async function confirmSpreadMove(){
  const session=spreadMoveSession;
  if(!session||session.saving||session.loading||session.conflict||!session.preview||!session.plan||!session.diff?.changed)return false;
  // 試算の後で並びが変わっていたら、古い before/after のまま確定しない。
  if(!pageVolumeSnapshotsEqual(pageLaneVolumesForMove(),session.beforeVolumes)||(session.baseLayout&&activeLayoutFingerprint(session.packId)!==session.baseLayout)){
    session.preview=null;session.diff=null;session.conflict=true;session.error='試算の後でページの並びが変わりました。試算し直してから確定してください。';renderSpreadMoveDialog();return false;
  }
  if(!(await waitForQueuedPageLayoutMutation())||spreadMoveSession!==session||session.saving)return false;
  const plan=session.plan,ids=[...plan.movedIds],target=plan.target;
  const body={packId:session.packId,volumes:plan.volumes};const base=session.preview.layoutFingerprint||session.baseLayout;if(base)body.baseLayout=base;
  session.saving=true;session.error='';pageMutationBusy=true;updateBulkSelectionLabel();renderSpreadMoveDialog();
  setPageSaveStatus('saving','保存中');
  try{
    const response=await api('/api/v2/items/reorder',{method:'POST',body});
    applyPageMutationResult(response);setPageSaveStatus('saved','保存済み');
    rememberPageLayoutUndo(`${ids.length}ページの移動（位置を指定）`,session.beforeVolumes,plan.volumes);
    session.saving=false;closeSpreadMoveDialog(false);session.onSaved?.();
    if(activePageVolume!=='all'&&target!==activePageVolume){activePageVolume=target;pageVolumeAutoPicked=true;try{sessionStorage.setItem('ReportBinderActivePageVolume',activePageVolume);}catch{}}
    selectedPages=new Set(ids);lastPageRangeAnchor=ids[ids.length-1]||'';lastPageBoardRenderSignature='';renderPages();syncPageSelectionUi();
    showMessage('ok','ページの並びを保存しました',`${ids.length}ページを${assignmentVolumeLabel(target)}の${plan.index+1}番目へ移動しました。`,null,[{label:'元に戻す',handler:()=>undoLastPageLayout()},{label:'次へ：提出用PDFをつくる',view:'final'}],8000);
    return true;
  }catch(error){
    setPageSaveStatus('error','保存できません');
    if(error.code==='structure-conflict'){session.conflict=true;session.error='ほかの画面でページの並びが変わったため、保存していません。最新の並びを読み込んで、試算し直してください。';}
    else session.error=`保存できません: ${userFriendlyError(error.message)}`;
    return false;
  }finally{
    session.saving=false;pageMutationBusy=false;updateBulkSelectionLabel();renderPageOverview();
    if(spreadMoveSession===session)renderSpreadMoveDialog();
  }
}
// 取消・閉じるは何も保存しない（保存履歴も増えない）。保存中は閉じない。
function closeSpreadMoveDialog(returnFocus=true){
  if(spreadMoveSession?.saving)return false;
  spreadMoveSession=null;
  const modal=$('spread-move-modal');if(modal)modal.classList.add('hidden');
  const compare=$('spread-move-compare');if(compare)compare.innerHTML='';
  const focus=spreadMoveReturnFocus;spreadMoveReturnFocus=null;
  if(returnFocus&&focus?.isConnected&&typeof focus.focus==='function')focus.focus();
  return true;
}
function openSpreadMoveForCard(row){
  const id=String(row?.dataset?.pageId||'');if(!id)return;
  if(!selectedPages.has(id)){selectedPages.clear();selectedPages.add(id);lastPageRangeAnchor=id;syncPageSelectionUi();}
  void openSpreadMoveDialog([...selectedPages],{returnFocus:row});
}
function openSpreadMoveFromPreview(){
  const id=String(currentPreviewPageId||'');if(!id)return;
  // プレビューは開いたまま画面から退避する（style.css の :has()）。取消で元のページへ戻り、保存したら閉じる。
  void openSpreadMoveDialog([id],{returnFocus:$('preview-move-position'),onSaved:closePreview});
}
function spreadMoveBadgeText(info,label){
  if(!info||info.kind==='same')return '';
  const sideText=side=>side==='left'?'左':'右',b=info.before,a=info.after;
  const turn=b&&a?(info.sideFlipped?`${sideText(b.side)}から${sideText(a.side)}`:info.shifted?`${b.outputPageNumber}から${a.outputPageNumber}頁`:''):'';
  const move=`${label(info.fromVolume)}から${label(info.volume)}`;
  return info.kind==='moved'?['移動',info.volumeChanged?move:'',turn].filter(Boolean).join(' '):info.kind==='side'||info.kind==='shift'?turn:info.kind==='volume'||info.kind==='removed'?move:'頁未確定';
}
function spreadMoveCellHtml(cell,info,label){
  if(!cell)return '<div class="spread-slot-empty" aria-hidden="true"><span>（空き）</span></div>';
  const page=getPage(cell.pageId),title=page?.title||page?.sheetName||cell.title||'ページ',kind=info?.kind||'same';
  const pageText=cell.unknown?'頁数未確定':cell.uncertain?'頁未確定':`${cell.outputPageNumber} ${cell.side==='left'?'左':'右'}`;
  const partText=cell.partCount>1?`${cell.partIndex}/${cell.partCount}`:'',badge=spreadMoveBadgeText(info,label);
  const paper=cell.unknown||!pagePreviewAvailable(page)
    ?`<div class="page-thumb-paper spread-paper spread-paper-unknown" aria-hidden="true"><span class="page-thumb-placeholder ${pagePreviewAvailable(page)?'ui-skeleton':''}">${pagePreviewAvailable(page)?'頁数を確認中':'PDF未作成'}</span></div>`
    :`<div class="page-thumb-paper spread-paper" aria-hidden="true"><canvas data-page-thumbnail="${escapeAttr(cell.pageId)}" data-thumbnail-page="${escapeAttr(cell.sourcePdfPageNumber)}"></canvas><span class="page-thumb-placeholder ui-skeleton">読み込み中</span></div>`;
  return `<div class="spread-cell spread-diff-cell spread-diff-${escapeAttr(kind)} spread-${cell.position%2===1?'right':'left'}" data-page-id="${escapeAttr(cell.pageId)}" aria-label="${escapeAttr(`${pageText}、${title}${partText?` ${partText}`:''}${badge?`、${badge}`:''}`)}">${paper}<div class="spread-cell-head"><b>${escapeHtml(pageText)}</b></div><div class="spread-cell-name"><strong title="${escapeAttr(title)}">${escapeHtml(title)}</strong>${partText?`<span class="spread-part">${escapeHtml(partText)}</span>`:''}</div>${badge?`<div class="spread-diff-badge">${escapeHtml(badge)}</div>`:''}</div>`;
}
function spreadMoveSheetsHtml(layout,diff,volume,side,changedOnly,label){
  const lane=diff.volumes[volume],wanted=side==='before'?lane?.beforeSpreads:lane?.afterSpreads;
  const spreads=asArray(layout?.spreads).filter(spread=>!changedOnly||wanted?.has(spread.index));
  if(!layout||!asArray(layout.cells).length)return '<p class="spread-move-empty">ページはありません</p>';
  if(!spreads.length)return '<p class="spread-move-empty">変化のある見開きはありません</p>';
  const infoOf=cell=>cell?diff.flags.get(diff.keyOf(cell)):null;
  let previous=-1;
  return spreads.map(spread=>{
    const gap=changedOnly&&previous>=0&&spread.index>previous+1?'<div class="spread-move-gap">変化のない見開きを省略</div>':'';previous=spread.index;
    const range=[spread.left,spread.right].filter(Boolean).map(cell=>cell.uncertain?'?':String(cell.outputPageNumber));
    return `${gap}<div class="spread-sheet spread-move-sheet" role="group" aria-label="${escapeAttr(`${side==='before'?'移動前':'移動後'} 見開き ${spread.index+1}（${range.join('・')}頁）`)}" data-spread-move-sheet="${escapeAttr(`${side}:${volume}:${spread.index}`)}">${spreadMoveCellHtml(spread.left,infoOf(spread.left),label)}<span class="spread-gutter" aria-hidden="true"></span>${spreadMoveCellHtml(spread.right,infoOf(spread.right),label)}</div>`;
  }).join('');
}
function renderSpreadMoveDialog(){
  const session=spreadMoveSession,modal=$('spread-move-modal');if(!session||!modal)return;
  const label=volume=>assignmentVolumeLabel(volume);
  const names=session.pageIds.map(id=>{const page=getPage(id);return page?.title||page?.sheetName||'ページ';});
  const subtitle=$('spread-move-subtitle');if(subtitle)subtitle.textContent=`${names.length===1?names[0]:`${names[0]} ほか${names.length-1}ページ`}を動かした後の見開きを、確定する前に確かめます。確定するまで保存しません。`;
  const targetSelect=$('spread-move-target');
  if(targetSelect){targetSelect.innerHTML=activeTargetVolumes().map(volume=>`<option value="${escapeAttr(volume)}">${escapeHtml(label(volume))}</option>`).join('');targetSelect.value=session.target;targetSelect.disabled=session.saving;}
  const positionSelect=$('spread-move-position');
  if(positionSelect){
    const moving=new Set(session.pageIds),lane=asArray(session.beforeVolumes[session.target]).filter(id=>!moving.has(String(id)));
    const pageName=id=>{const page=getPage(id);return page?.title||page?.sheetName||'ページ';};
    positionSelect.innerHTML=lane.map((id,index)=>`<option value="${index+1}">${index+1}番目（${escapeHtml(pageName(id))}の前）</option>`).join('')+`<option value="end">末尾（${lane.length+1}番目）</option>`;
    positionSelect.value=String(session.position);positionSelect.disabled=session.saving;
  }
  const changedOnly=$('spread-move-changed-only');if(changedOnly){changedOnly.checked=session.changedOnly;}
  document.querySelectorAll('[data-spread-move-pane]').forEach(button=>{const on=button.dataset.spreadMovePane===session.pane;button.classList.toggle('active',on);button.setAttribute('aria-pressed',String(on));});
  const summary=$('spread-move-summary'),diff=session.diff;
  if(summary){
    const result=diff?spreadDiffSummary(diff,label):null;
    summary.className=`spread-move-summary${session.error?' error':result?.alert?' alert':''}`;
    summary.innerHTML=session.saving?'<strong>保存しています</strong>'
      :session.error?`<strong>${escapeHtml(session.error)}</strong>${session.conflict?'<button class="btn secondary compact" type="button" data-spread-move-reload>最新の並びで試算し直す</button>':''}`
      :session.loading||!result?'<strong>移動後の頁・左右を試算しています</strong><span>試算が終わるまで確定できません。</span>'
      :`<strong>${escapeHtml(result.text)}</strong>`;
  }
  const accept=$('spread-move-accept');if(accept)accept.disabled=session.saving||session.loading||session.conflict||!session.preview||!diff?.changed;
  const cancel=$('spread-move-cancel');if(cancel)cancel.disabled=session.saving;
  const compare=$('spread-move-compare');if(!compare)return;
  compare.className=`spread-move-compare show-${session.pane}`;
  if(!session.preview||!diff){compare.innerHTML='';return;}
  const order=[...activeTargetVolumes()],volumes=(session.changedOnly?diff.changedVolumes:order.filter(volume=>session.preview.before[volume]||session.preview.after[volume])).sort((a,b)=>order.indexOf(a)-order.indexOf(b));
  compare.innerHTML=volumes.length?volumes.map(volume=>{
    const before=session.preview.before[volume],after=session.preview.after[volume];
    const count=layout=>layout?`${layout.uncertainFrom?'約':''}${layout.pageCount}頁`:'0頁';
    return `<section class="spread-move-volume"><h3>${escapeHtml(label(volume))}</h3><div class="spread-move-columns"><div class="spread-move-column before"><h4>移動前（${escapeHtml(count(before))}）</h4><div class="spread-list">${spreadMoveSheetsHtml(before,diff,volume,'before',session.changedOnly,label)}</div></div><div class="spread-move-column after"><h4>移動後（${escapeHtml(count(after))}）</h4><div class="spread-list">${spreadMoveSheetsHtml(after,diff,volume,'after',session.changedOnly,label)}</div></div></div></section>`;
  }).join(''):'<p class="spread-move-empty">並びは変わりません。移動先か位置を変えてください。</p>';
  const canvases=[...compare.querySelectorAll('[data-page-thumbnail]')];
  if(pageThumbnailObserver)canvases.forEach(canvas=>pageThumbnailObserver.observe(canvas));else canvases.forEach(queuePageThumbnail);
  // 最初に影響する見開きまで送る（試算ごとに1回）。
  const first=diff.firstAffected;
  if(first&&session.scrolledSeq!==session.seq){
    session.scrolledSeq=session.seq;
    const side=first.beforeOnly?'before':'after';
    if(first.beforeOnly&&session.pane==='after'){session.pane='before';compare.className='spread-move-compare show-before';document.querySelectorAll('[data-spread-move-pane]').forEach(button=>{const on=button.dataset.spreadMovePane==='before';button.classList.toggle('active',on);button.setAttribute('aria-pressed',String(on));});}
    const sheet=[...compare.querySelectorAll('[data-spread-move-sheet]')].find(el=>el.dataset.spreadMoveSheet===`${side}:${first.volume}:${first.spreadIndex}`);
    if(sheet)requestAnimationFrame(()=>sheet.scrollIntoView({block:'nearest',inline:'nearest'}));
  }
}
// カードと一覧で見せる「原稿のどこか」。Excelは中身の見出しより、シート名で探すことが多い。
function pageUnitText(source,page){return sourceTypeValue(source)==='excel'?`シート「${String(page?.sheetName||'')}」`:sourceUnitReference(source,page?.sheetName);}
function pageRangeErrorHtml(message=''){return `<span class="page-range-error" data-page-range-error role="alert"${message?'':' hidden'}>${escapeHtml(message)}</span>`;}
function pageRowHtml(p, idx, filteredOut=false) {
  if(filteredOut)return filteredOutPageHtml(resolvedPageId(p),true);
  const wb=getWorkbook(p.workbookId),pid=resolvedPageId(p),hasPdf=pagePreviewAvailable(p);const warnings=asArray(p.warnings).filter(w=>!/縮尺例外|Zoom|倍率例外/.test(String(w))).map(userFriendlyError);const checked=selectedPages.has(pid),highlighted=highlightedPageIds.has(pid);
  // Table headers do not name form controls, so without these every row read
  // out as an unlabelled checkbox / textbox / combobox in a list of hundreds.
  const rowLabel=`${idx+1}ページ目 ${p.title||p.sheetName||'ページ'}`,rangeError=storedPageRangeError(p);
  return `<tr tabindex="0" aria-label="${escapeAttr(`${rowLabel}。クリックで選択、Ctrl/Cmdで追加・解除、Shiftで範囲選択。ダブルクリックまたはEnterでプレビュー`)}" class="page-row ${filteredOut?'page-filter-hidden':''} ${checked?'selected-row':''} ${highlighted?'new-page-row':''} ${p.status==='render-error'?'error-row':''}" data-page-id="${escapeAttr(pid)}" data-workbook-id="${escapeAttr(p.workbookId||'')}" data-sheet-name="${escapeAttr(p.sheetName||'')}" data-content-pdf="${escapeAttr(p.contentPdf||'')}"><td class="seq-col"><span class="seq-badge" data-seq-cell>${idx+1}</span><span class="page-number-badge" data-number-badge></span></td><td class="page-main-cell"><input class="title-input" data-page-title aria-label="${escapeAttr(`${rowLabel}のページ名`)}" value="${escapeAttr(p.title||'')}"><button class="file-link btn ghost" type="button" ${hasPdf?`data-preview-page="${escapeAttr(pid)}"`:''}>${escapeHtml(wb?.displayName||wb?.fileName||'')} / ${escapeHtml(pageUnitText(wb,p))}</button>${warnings.length?`<div class="page-warning">${warnings.map(escapeHtml).join('<br>')}</div>`:''}</td><td class="${hasPdf?'preview-trigger':''}" ${hasPdf?`data-preview-page="${escapeAttr(pid)}"`:''}>${pdfStatusForPage(p)} ${pageChangeBadge(p)}<div class="subtext">${escapeHtml(pagePdfSubtext(p))}</div></td><td><select data-page-numbering aria-label="${escapeAttr(`${rowLabel}のページ番号表示`)}"><option value="auto" ${numberingSelectValue(p)==='auto'?'selected':''}>自動</option><option value="none" ${numberingSelectValue(p)==='none'?'selected':''}>表示なし</option><option value="visible" ${numberingSelectValue(p)==='visible'?'selected':''}>表示</option></select><div class="subtext">${escapeHtml(numberingText(p,idx))}</div><label class="page-range-inline">使用ページ<input data-page-range aria-label="${escapeAttr(`${rowLabel}で使用するページ範囲`)}" value="${escapeAttr(pageRangeText(p))}" placeholder="すべて"${rangeError?' aria-invalid="true"':''}></label>${pageRangeErrorHtml(rangeError)}</td></tr>`;
}
// 変換PDFのうち、提出用PDFに使う最初のページ（使用ページ範囲の開始。範囲なしは1）。
// サムネイルはこのページを描く。範囲は {start,end}（サーバーで正規化済み）か「3-5」の文字列。
function pageFirstSourcePage(page){
  const range=page?.pageRange;
  const start=typeof range==='string'?Number((/^\s*(\d+)/.exec(range)||[])[1]):Number(range?.start);
  return Number.isFinite(start)&&start>=1?Math.floor(start):1;
}
// 複数ページの項目の枚数（pageId → 枚数。2枚以上だけ）を readiness の physicalPages から数える。
// 頁・左右は使わない。範囲の開始が今の設定と違う・範囲より多い（範囲を変えた直後で
// 読み直し前）ものと、出力先の間で食い違うもの（移した直後）は出さない。
function pagePartCountsFromPhysicalPages(pages,physicalPageLists){
  const found=new Map(),conflicts=new Set();
  for(const list of (Array.isArray(physicalPageLists)?physicalPageLists:[])){
    const groups=new Map();
    for(const entry of (Array.isArray(list)?list:[])){
      const id=String(entry?.pageId||'');if(!id)continue;
      const number=Number(entry?.sourcePdfPageNumber)||0,group=groups.get(id)||{start:0,count:0,entries:0};
      if(number>0&&(!group.start||number<group.start))group.start=number;
      group.count=Math.max(group.count,Number(entry?.pagePartCount)||0);group.entries++;
      groups.set(id,group);
    }
    for(const [id,group] of groups){
      const count=Math.max(group.count,group.entries),previous=found.get(id);
      if(previous&&(previous.start!==group.start||previous.count!==count))conflicts.add(id);
      found.set(id,{start:group.start,count});
    }
  }
  const counts=new Map();
  for(const page of (Array.isArray(pages)?pages:[])){
    const id=resolvedPageId(page),entry=found.get(id);
    if(!entry||conflicts.has(id)||entry.count<2||entry.start!==pageFirstSourcePage(page))continue;
    const range=page?.pageRange,end=typeof range==='string'?Number((/-\s*(\d+)\s*$/.exec(range)||/^\s*(\d+)\s*$/.exec(range)||[])[1]):Number(range?.end||range?.start);
    if(range&&Number.isFinite(end)&&end>=entry.start&&entry.count>end-entry.start+1)continue;
    counts.set(id,entry.count);
  }
  return counts;
}
function pageThumbnailHtml(p,idx,filteredOut=false){
  if(filteredOut)return filteredOutPageHtml(resolvedPageId(p),false);
  const wb=getWorkbook(p.workbookId),pid=resolvedPageId(p),hasPdf=pagePreviewAvailable(p),partCount=Number(pageThumbnailPartCounts.get(pid))||0;
  const warnings=asArray(p.warnings).filter(w=>!/縮尺例外|Zoom|倍率例外/.test(String(w))).map(userFriendlyError);
  const checked=selectedPages.has(pid),highlighted=highlightedPageIds.has(pid);
  const isExcel=sourceTypeValue(wb)==='excel',fileText=String(wb?.displayName||wb?.fileName||''),unitText=pageUnitText(wb,p),source=`${fileText} / ${unitText}`;
  const numbering=numberingSelectValue(p),range=pageRangeText(p),displayTitle=p.title||p.sheetName||'ページ',rangeError=storedPageRangeError(p);
  const editorId=`page-thumb-editor-${pid}`;
  return `<article role="option" aria-selected="${checked}" tabindex="-1" class="page-row page-thumb-card ${filteredOut?'page-filter-hidden':''} ${checked?'selected-row':''} ${highlighted?'new-page-row':''} ${p.status==='render-error'?'error-row':''}" data-page-id="${escapeAttr(pid)}" data-workbook-id="${escapeAttr(p.workbookId||'')}" data-sheet-name="${escapeAttr(p.sheetName||'')}" data-content-pdf="${escapeAttr(p.contentPdf||'')}" aria-label="${escapeAttr(`${idx+1}ページ目 ${displayTitle}${partCount>1?`（全${partCount}枚）`:''}。クリックで選択、Ctrl/Cmdで追加・解除、Shiftで範囲選択。ダブルクリックまたはEnterでプレビュー、F2で設定`)}" title="${escapeAttr(displayTitle)}"><div class="page-thumb-paper" data-page-surface aria-hidden="true"><canvas data-page-thumbnail="${escapeAttr(pid)}" data-thumbnail-page="${escapeAttr(pageFirstSourcePage(p))}"></canvas><span class="page-thumb-placeholder ${hasPdf?'ui-skeleton':''}">${hasPdf?'プレビューを読み込み中':'PDF未作成'}</span><span class="page-number-badge" data-number-badge></span></div><div class="page-thumb-copy"><div class="page-thumb-order"><span class="page-thumb-seq" data-seq-cell>${idx+1}</span>${partCount>1?`<span class="page-thumb-parts">全${partCount}枚</span>`:''}</div><strong title="${escapeAttr(displayTitle)}">${escapeHtml(displayTitle)}</strong>${isExcel?`<span class="page-thumb-sheet" title="${escapeAttr(unitText)}">${escapeHtml(unitText)}</span>`:''}<span title="${escapeAttr(source)}">${escapeHtml(isExcel?fileText:source)}</span>${rangeError?`<div class="page-warning page-range-warning">${badge('範囲エラー','danger')}<span>${escapeHtml(rangeError)}</span></div>`:''}${warnings.length?`<div class="page-warning">${warnings.map(escapeHtml).join('<br>')}</div>`:''}</div><div class="page-thumb-meta"><span>${!hasPdf?pdfStatusForPage(p):''}</span><span class="page-thumb-settings-summary">${hasPdf?`<button tabindex="-1" class="btn ghost compact page-thumb-preview" type="button" data-preview-page="${escapeAttr(pid)}">プレビュー</button>`:''}<button tabindex="-1" class="btn ghost compact page-thumb-edit" type="button" data-thumb-edit aria-label="${escapeAttr(`${displayTitle}の設定を編集`)}" aria-controls="${escapeAttr(editorId)}" aria-expanded="false">設定</button></span></div><div id="${escapeAttr(editorId)}" class="page-thumb-editor" data-thumb-editor hidden><label>ページ名<input data-thumb-page-title value="${escapeAttr(p.title||'')}" data-original-value="${escapeAttr(p.title||'')}"></label>${isExcel&&String(p.sheetName||'').trim()&&String(p.sheetName)!==String(p.title||'')?`<button class="btn ghost compact page-thumb-use-sheet" type="button" data-thumb-use-sheet="${escapeAttr(p.sheetName)}">シート名をページ名にする</button>`:''}<details class="page-thumb-range" ${range||partCount>1||rangeError?'open':''}><summary>複数ページの原稿から一部だけ使う場合</summary><label>使うページの範囲<input data-thumb-page-range value="${escapeAttr(range)}" data-original-value="${escapeAttr(range)}" placeholder="すべて（例: 2-5）"${rangeError?' aria-invalid="true"':''}></label>${pageRangeErrorHtml(rangeError)}</details><label>ページ番号<select data-thumb-page-numbering data-original-value="${escapeAttr(numbering)}"><option value="auto" ${numbering==='auto'?'selected':''}>自動</option><option value="none" ${numbering==='none'?'selected':''}>表示なし</option><option value="visible" ${numbering==='visible'?'selected':''}>表示</option></select></label><div class="page-thumb-editor-actions"><button class="btn ghost compact" type="button" data-thumb-cancel>取消</button><button class="btn secondary compact" type="button" data-thumb-save>保存</button></div></div></article>`;
}

// pageNumber は変換PDF内のページ番号（physicalPages の sourcePdfPageNumber）。見開きでは
// 複数ページのシートの2枚目以降も描く。サムネイル表示は使用ページ範囲の先頭（pageFirstSourcePage）。
function pageDocumentCacheKey(page){const workbook=getWorkbook(page?.workbookId);return `${resolvedPageId(page)}|${String(page?.contentPdf||'')}|${String(workbook?.lastRenderedSnapshotId||'')}|${String(workbook?.lastRenderedVersionId||workbook?.lastRenderedAt||'')}`;}
function pageThumbnailCacheKey(page,pageNumber=1){return `${pageDocumentCacheKey(page)}|p${Math.max(1,Math.floor(Number(pageNumber)||1))}`;}
// 変換PDFの文書を借りる。返す release() を必ず呼ぶ。使用中（refs>0）の文書は追い出さない。
// 取得に失敗した文書はキャッシュに残さず、次に借りるときに取り直す。
function acquirePageDocument(page){
  const key=pageDocumentCacheKey(page);
  let entry=pageDocumentCache.get(key);
  if(!entry){
    const created={promise:null,refs:0,lastUsed:0,detached:false};
    created.promise=(async()=>{const lib=await ensureDiffPdfJs();return await lib.getDocument({url:apiUrl('/api/file',{pageId:resolvedPageId(page),workbookId:page?.workbookId||'',sheetName:page?.sheetName||''}),httpHeaders:{'X-ReportBinder-Token':token,'Accept':'application/pdf'},disableRange:false,disableStream:false,...lib.fontOptions}).promise;})();
    created.promise.catch(()=>{created.detached=true;if(pageDocumentCache.get(key)===created)pageDocumentCache.delete(key);});
    pageDocumentCache.set(key,created);entry=created;
  }
  const held=entry;
  held.refs++;held.lastUsed=++pageDocumentCacheClock;
  let released=false;
  const release=()=>{
    if(released)return;released=true;
    held.refs=Math.max(0,held.refs-1);held.lastUsed=++pageDocumentCacheClock;
    // 使用中にキャッシュから外れた文書は、最後の利用者が返したときに破棄する。
    if(held.detached&&held.refs===0)Promise.resolve(held.promise).then(doc=>doc?.destroy?.()).catch(()=>{});
    evictPageDocuments();
  };
  evictPageDocuments();
  return held.promise.then(doc=>({doc,release}),error=>{release();throw error;});
}
// 上限を超えたら、使用中でない文書を古い順に破棄する。差分画面の fetchDiffPdfDocument と違い、
// 使用中の文書は追い出さない（全部使用中なら上限を一時的に超えてよい）。
function evictPageDocuments(){
  while(pageDocumentCache.size>PAGE_DOCUMENT_CACHE_LIMIT){
    let oldestKey=null,oldest=null;
    for(const [key,entry] of pageDocumentCache){if(entry.refs===0&&(!oldest||entry.lastUsed<oldest.lastUsed)){oldestKey=key;oldest=entry;}}
    if(!oldest)break;
    pageDocumentCache.delete(oldestKey);oldest.detached=true;
    Promise.resolve(oldest.promise).then(doc=>doc?.destroy?.()).catch(()=>{});
  }
}
// 一式の切替や画面を閉じるときに全文書を手放す。使用中のものは返却時に破棄する。
function clearPageDocumentCache(){
  for(const entry of pageDocumentCache.values()){
    entry.detached=true;
    if(entry.refs===0)Promise.resolve(entry.promise).then(doc=>doc?.destroy?.()).catch(()=>{});
  }
  pageDocumentCache.clear();
}
async function buildPageThumbnail(page,pageNumber=1){
  const sourcePage=Math.max(1,Math.floor(Number(pageNumber)||1));
  const key=pageThumbnailCacheKey(page,sourcePage);if(pageThumbnailCache.has(key)){const cached=pageThumbnailCache.get(key);pageThumbnailCache.delete(key);pageThumbnailCache.set(key,cached);return cached;}
  const promise=(async()=>{const {doc,release}=await acquirePageDocument(page);try{if(Number(doc.numPages)>0)pdfImageObservedPageCounts.set(resolvedPageId(page),Number(doc.numPages));const pdfPage=await doc.getPage(Math.min(sourcePage,Math.max(1,Number(doc.numPages)||1)));const base=pdfPage.getViewport({scale:1});const pixelRatio=Math.min(2,Math.max(1,window.devicePixelRatio||1));const targetWidth=220*pixelRatio;const viewport=pdfPage.getViewport({scale:targetWidth/Math.max(1,base.width)});const canvas=document.createElement('canvas');canvas.width=Math.max(1,Math.ceil(viewport.width));canvas.height=Math.max(1,Math.ceil(viewport.height));const context=canvas.getContext('2d',{alpha:false});context.fillStyle='#fff';context.fillRect(0,0,canvas.width,canvas.height);await pdfPage.render({canvasContext:context,viewport,background:'rgb(255,255,255)'}).promise;return canvas;}finally{release();}})();
  pageThumbnailCache.set(key,promise);while(pageThumbnailCache.size>PAGE_THUMBNAIL_CACHE_LIMIT)pageThumbnailCache.delete(pageThumbnailCache.keys().next().value);try{return await promise;}catch(error){pageThumbnailCache.delete(key);throw error;}
}
function pumpPageThumbnailQueue(){
  while(pageThumbnailRenderActive<PAGE_THUMBNAIL_RENDER_LIMIT&&pageThumbnailRenderQueue.length){const canvas=pageThumbnailRenderQueue.shift();if(!canvas?.isConnected||canvas.dataset.thumbnailState==='loading'||canvas.closest('.page-filter-hidden'))continue;const page=getPage(canvas.dataset.pageThumbnail);if(!page||!(pagePreviewAvailable(page)||(canvas.dataset.thumbnailAllowStale&&page.contentPdf)))continue;canvas.dataset.thumbnailState='loading';pageThumbnailRenderActive++;const pageNumber=Number(canvas.dataset.thumbnailPage)||1,countBefore=pdfImageObservedPageCounts.get(resolvedPageId(page));buildPageThumbnail(page,pageNumber).then(source=>{if(pdfImageObservedPageCounts.get(resolvedPageId(page))!==countBefore){schedulePdfImageCountRefresh();schedulePdfImagePaneRefresh();}if(!canvas.isConnected)return;canvas.width=source.width;canvas.height=source.height;canvas.getContext('2d',{alpha:false}).drawImage(source,0,0);canvas.dataset.thumbnailState='ready';const paper=canvas.closest('.pdf-image-paper');if(paper){const ratio=`${source.width} / ${source.height}`;paper.style.aspectRatio=ratio;rememberPdfImagePaperRatio(pageThumbnailCacheKey(page,pageNumber),ratio);}const placeholder=canvas.parentElement?.querySelector('.page-thumb-placeholder');if(placeholder)placeholder.classList.add('hidden');}).catch(()=>{if(!canvas.isConnected)return;canvas.dataset.thumbnailState='error';const placeholder=canvas.parentElement?.querySelector('.page-thumb-placeholder');if(placeholder){placeholder.classList.remove('ui-skeleton');placeholder.textContent='プレビューできません';}}).finally(()=>{pageThumbnailRenderActive--;pumpPageThumbnailQueue();});}
}
function queuePageThumbnail(canvas){if(!canvas||canvas.dataset.thumbnailState||pageThumbnailRenderQueue.includes(canvas))return;pageThumbnailRenderQueue.push(canvas);pumpPageThumbnailQueue();}
function dequeuePageThumbnail(canvas){const index=pageThumbnailRenderQueue.indexOf(canvas);if(index>=0)pageThumbnailRenderQueue.splice(index,1);}
// 画面外へ出たサムネイルの canvas を解放する。A4縦は 440x622x4B ≒ 1.09MB あり、
// 174ページを一度スクロールし切ると描画済みcanvasだけで100MBを超える。
// 解放しても data-page-id は DOM に残るので、並べ替えの絶対位置は変わらない。
function releasePageThumbnailCanvas(canvas){
  if(!canvas)return;
  // 未着手のまま画面外へ出たものはキューから外す。速くスクロールしたとき、通り過ぎたページまで描かない。
  if(!canvas.dataset.thumbnailState){dequeuePageThumbnail(canvas);return;}
  // 描画中(loading)を捨てると描き直しが二重に走る。完了済みだけ解放する。
  if(canvas.dataset.thumbnailState!=='ready')return;
  canvas.width=0;canvas.height=0;
  delete canvas.dataset.thumbnailState;
  const placeholder=canvas.parentElement?.querySelector('.page-thumb-placeholder');
  if(placeholder)placeholder.classList.remove('hidden');
}
function preparePageThumbnails(){
  // 横パネルの canvas はパネル専用の Observer（root=パネル）が見る。描画待ちを空にするので観測し直させる。
  if(pageThumbnailObserver){pageThumbnailObserver.disconnect();pageThumbnailObserver=null;}pageThumbnailRenderQueue.length=0;pdfImagePaneObserveDirty=true;if(pageBoardView==='detail')return;
  const canvases=[...document.querySelectorAll('[data-page-thumbnail]')].filter(canvas=>!canvas.closest('#page-pdf-image-pane'));
  if(!('IntersectionObserver'in window)){canvases.forEach(queuePageThumbnail);return;}
  pageThumbnailObserver=new IntersectionObserver(entries=>{
    for(const entry of entries){
      if(entry.isIntersecting)queuePageThumbnail(entry.target);
      else releasePageThumbnailCanvas(entry.target);
    }
  },{rootMargin:'240px 0px'});
  // unobserve せず観測を続ける。離脱時に解放し、再入場で描き直す。
  canvases.forEach(canvas=>{if(!canvas.closest('.page-filter-hidden'))pageThumbnailObserver.observe(canvas);});
}

function clearDropHighlights() {
  document.querySelectorAll('.drop-active').forEach(el => el.classList.remove('drop-active'));
  document.querySelectorAll('.drop-placeholder').forEach(el => el.remove());
  document.querySelectorAll('.drop-target-tab').forEach(el => el.classList.remove('drop-target-tab'));
}
// Only one volume panel is rendered at a time (.inactive-volume{display:none}),
// so there is no in-board drop target for the other volumes. The tabs stand in
// for them: drop a drag on a tab to send the pages to that volume.
function findVolumeTabAt(x, y) {
  for (const el of document.elementsFromPoint(x, y)) {
    const tab = el.closest?.('[data-page-volume-tab]');
    // "全体" changes only the view; it is not a real destination.
    if (tab && String(tab.dataset.pageVolumeTab||'')!=='all') return tab;
  }
  return null;
}
function volumeOfRow(row) {
  return String(row?.closest('[data-volume]')?.getAttribute('data-volume') || '');
}
function highlightVolumeTabTarget(tab) {
  document.querySelectorAll('.drop-target-tab').forEach(el => { if (el !== tab) el.classList.remove('drop-target-tab'); });
  tab?.classList.add('drop-target-tab');
}
function renumberBoardRows() {
  pageBoardLanes().forEach(tbody => {
    let n = 1;
    [...tbody.querySelectorAll('.page-row,.drop-placeholder')].forEach(row => {
      if (row.classList.contains('empty-row')) return;
      const seq = row.querySelector('[data-seq-cell], [data-placeholder-seq]');
      if (seq) seq.textContent = String(n);
      if(row.classList.contains('page-thumb-card')){const title=row.querySelector('.page-thumb-copy strong')?.textContent?.trim()||'ページ';row.setAttribute('aria-label',`${n}ページ目 ${title}。クリックで選択、Ctrl/Cmdで追加・解除、Shiftで範囲選択。ダブルクリックまたはEnterでプレビュー、F2で設定`);}
      n++;
    });
  });
}
function getRowsForDrag(sourceRow) {
  const sourceId = sourceRow?.getAttribute('data-page-id') || '';
  if (sourceId && selectedPages.has(sourceId) && selectedPages.size > 1) {
    // A command-bar move intentionally includes the clearly counted hidden
    // selection. A pointer drag is spatial, so it only moves selected cards
    // visible beside the card being dragged.
    const selectedRows = [...document.querySelectorAll('.page-row:not(.page-filter-hidden)')].filter(r => r.offsetParent!==null&&selectedPages.has(r.getAttribute('data-page-id')));
    if (selectedRows.some(r => r === sourceRow)) return selectedRows;
  }
  return sourceRow ? [sourceRow] : [];
}
function currentBoardSignature() { return JSON.stringify(collectBoardVolumes()); }
function dragRowIds(drag=draggingRow) {
  return asArray(drag?.rows).map(r => String(r.getAttribute('data-page-id') || '')).filter(Boolean);
}
function previewBoardVolumesForDrop(tbody, afterRow) {
  const drag = draggingRow;
  const movingIds = dragRowIds(drag);
  const moving = new Set(movingIds);
  const volumes = {};
  pageBoardLanes().forEach(tb => {
    volumes[tb.getAttribute('data-volume')] = [...tb.querySelectorAll('.page-row')]
      .map(row => String(row.getAttribute('data-page-id') || ''))
      .filter(id => id && !moving.has(id));
  });
  const volumeName = tbody?.getAttribute('data-volume') || '';
  if (!Object.prototype.hasOwnProperty.call(volumes, volumeName)) volumes[volumeName] = [];
  const afterId = afterRow ? String(afterRow.getAttribute('data-page-id') || '') : '';
  let insertAt = afterId ? volumes[volumeName].indexOf(afterId) : volumes[volumeName].length;
  if (insertAt < 0) insertAt = volumes[volumeName].length;
  volumes[volumeName].splice(insertAt, 0, ...movingIds);
  return volumes;
}
function createDropPlaceholder(sourceRows) {
  const rows = asArray(sourceRows);
  const title = rows.length > 1
    ? `${rows.length}ページをまとめて移動`
    : (rows[0]?.querySelector('.title-input')?.value || rows[0]?.querySelector('.page-thumb-copy strong')?.textContent || rows[0]?.querySelector('.page-main-cell .subtext')?.textContent || 'このページ');
  const thumbnail = rows[0]?.classList?.contains('page-thumb-card');
  const ph = document.createElement(thumbnail?'div':'tr');
  ph.className = `drop-placeholder ${thumbnail?'thumbnail-drop-placeholder':''}`;
  ph.innerHTML = thumbnail?`<div class="placeholder-card">ここへ移動<br><strong>${escapeHtml(title)}</strong></div>`:`<td colspan="4"><div class="placeholder-card">ここへ移動：${escapeHtml(title)}</div></td>`;
  return ph;
}
function createPageDragGhost(sourceRows) {
  const rows=asArray(sourceRows),first=rows[0];
  const title=first?.querySelector('.page-thumb-copy strong')?.textContent?.trim()||first?.querySelector('.title-input')?.value||'ページ';
  const ghost=document.createElement('div');ghost.className='page-drag-ghost';ghost.setAttribute('aria-hidden','true');
  ghost.innerHTML=rows.length>1?`<strong>${rows.length}ページ</strong><span>${escapeHtml(title)} ほか</span>`:`<strong>${escapeHtml(title)}</strong><span>移動先へドロップ</span>`;
  document.body.appendChild(ghost);return ghost;
}
function positionPageDragGhost(ghost,x,y){
  if(!ghost)return;const margin=12,width=ghost.offsetWidth||210,height=ghost.offsetHeight||58;const left=Math.max(margin,Math.min(window.innerWidth-width-margin,x+18));const top=Math.max(margin,Math.min(window.innerHeight-height-margin,y+18));ghost.style.transform=`translate3d(${left}px,${top}px,0)`;
}
function removeEmptyRow(tbody) {
  const empty = tbody?.querySelector?.('.empty-row');
  if (empty) empty.remove();
}
function findDropTbodyAt(x, y) {
  const elements = document.elementsFromPoint(x, y);
  for (const el of elements) {
    const tbody = el.closest?.('[data-volume]');
    if (tbody) return tbody;
    const panel = el.closest?.('.volume-panel');
    if (panel) {
      panel.classList.remove('collapsed');
      const toggle=panel.querySelector('[data-toggle-volume]');if(toggle)toggle.setAttribute('aria-expanded','true');
      const volume=panel.getAttribute('data-volume-panel')||'';if(volume)pageVolumeCollapseOverrides.set(volume,false);
      const candidate = panel.querySelector('[data-volume]');
      if (candidate) return candidate;
    }
  }
  // Fallback for cases where the pointer is over a sticky header or a scrollbar.
  let best = null;
  let bestDistance = Infinity;
  pageBoardLanes().forEach(tbody => {
    const panel = tbody.closest('.volume-panel');
    const rect = panel?.getBoundingClientRect?.();
    if (!rect) return;
    const inX = x >= rect.left && x <= rect.right;
    if (!inX) return;
    const dy = y < rect.top ? rect.top - y : (y > rect.bottom ? y - rect.bottom : 0);
    if (dy < bestDistance) { bestDistance = dy; best = tbody; }
  });
  return best;
}
function autoScrollDuringDragPointer(e, tbody) {
  const margin = 86;
  const speed = 22;
  if (e.clientY > window.innerHeight - margin) window.scrollBy(0, speed);
  else if (e.clientY < margin) window.scrollBy(0, -speed);
  const wrap = tbody?.closest?.('.table-wrap,.thumbnail-wrap');
  if (wrap) {
    const rect = wrap.getBoundingClientRect();
    if (e.clientY > rect.bottom - 64) wrap.scrollTop += 24;
    else if (e.clientY < rect.top + 64) wrap.scrollTop -= 24;
  }
}
function getDragAfterRow(tbody, x, y) {
  const rows = [...tbody.querySelectorAll('.page-row:not(.dragging):not(.page-filter-hidden)')];
  if(tbody.classList.contains('thumbnail-grid')){
    for(const child of rows){const box=child.getBoundingClientRect();const centerY=box.top+box.height/2;if(y<centerY){if(y<box.top-8||x<box.left+box.width/2)return child;}}
    return null;
  }
  return rows.reduce((closest, child) => {
    const box = child.getBoundingClientRect();
    const offset = y - box.top - box.height / 2;
    if (offset < 0 && offset > closest.offset) return {offset, element: child};
    return closest;
  }, {offset: Number.NEGATIVE_INFINITY, element: null}).element;
}
function moveDropPlaceholder(tbody, x, y) {
  if (!draggingRow || !draggingRow.placeholder || !tbody) return;
  const ph = draggingRow.placeholder;
  const after = getDragAfterRow(tbody, x, y);
  const previewVolumes = previewBoardVolumesForDrop(tbody, after);
  const previewSignature = JSON.stringify(previewVolumes);
  const samePlace = previewSignature === draggingRow.originalSignature;
  draggingRow.previewSignature = previewSignature;
  draggingRow.isNoop = samePlace;

  document.querySelectorAll('.volume-panel.drop-active').forEach(p => p.classList.remove('drop-active'));
  if (samePlace) {
    // Same-position hover is not a real move. Do not show "ここへ移動" there,
    // because it makes users think dropping will change the order.
    if (ph.parentElement) ph.remove();
    renumberBoardRows();
    return;
  }

  removeEmptyRow(tbody);
  tbody.closest('.volume-panel')?.classList.add('drop-active');
  if (after) tbody.insertBefore(ph, after);
  else tbody.appendChild(ph);
  renumberBoardRows();
}
function finishPointerDrag(commit) {
  const drag = draggingRow;
  if (!drag) return;
  const ph = drag.placeholder;
  const beforeSignature = drag.originalSignature || currentBoardSignature();
  let moved = false;
  if (commit && !drag.isNoop && ph && ph.parentElement) {
    for (const row of drag.rows) ph.parentElement.insertBefore(row, ph);
    moved = true;
  }
  for (const row of drag.rows) row.classList.remove('dragging');
  drag.ghost?.remove();
  draggingRow = null;
  document.body.classList.remove('is-dragging-page');
  clearDropHighlights();
  renumberBoardRows();
  const afterSignature = currentBoardSignature();
  let beforeVolumes=drag.originalVolumes,afterVolumes=null;try{beforeVolumes=JSON.parse(beforeSignature);}catch{}try{afterVolumes=JSON.parse(drag.previewSignature||afterSignature);}catch{}
  setTimeout(()=>{if(drag.sourceRow?.dataset)delete drag.sourceRow.dataset.suppressClick;},0);
  if (commit && moved && afterSignature !== beforeSignature) {
    // Match Explorer/Finder: after a move, keep only the cards that actually
    // moved selected.  A later drag on an unselected card replaces this set,
    // while a selected card can intentionally move the whole explicit group.
    selectedPages.clear();drag.rows.forEach(row=>{const id=String(row?.dataset?.pageId||'');if(id)selectedPages.add(id);});
    lastPageRangeAnchor=drag.rows.length?String(drag.rows[drag.rows.length-1]?.dataset?.pageId||''):'';
    syncPageSelectionUi();renderPageOverview({volumes:afterVolumes});
    const focusRow=drag.rows.find(row=>row.offsetParent!==null)||null;
    if(focusRow){syncPageRovingTabIndex(focusRow);try{focusRow.focus({preventScroll:true});}catch{focusRow.focus?.();}}
    scheduleBoardSave({label:`${drag.rows.length}ページの並べ替え`,volumes:beforeVolumes,afterVolumes});
  }
}
function beginPointerPageDrag(e, row) {
  if (pageMutationBusy || !row || e.button !== 0) return;
  // 見開き・PDFイメージではドラッグしない（見開きの未振り分けの格子も含む）。選択はクリックの委譲で行う。
  if (isReadOnlyBoardView()) return;
  const pointerType=String(e.pointerType||'mouse');
  const interactive=!!e.target.closest('button,input,select,textarea,a,label,[contenteditable="true"],.page-thumb-editor,[data-preview-page]');
  // Mouse/pen users can grab the card's non-editing body.  Touch deliberately
  // never starts a drag so a vertical page scroll cannot be hijacked; tapping
  // still selects through the delegated click handler below.
  if(interactive)return;
  if(pointerType==='touch')return;
  // A modifier click belongs to selection, not drag initiation.  This keeps
  // Ctrl/Cmd toggle and Shift range selection reliable even when the pointer
  // moves a few pixels before the browser emits click.
  if(e.ctrlKey||e.metaKey||e.shiftKey)return;
  const sourceId=String(row.dataset.pageId||'');
  if(sourceId&&!selectedPages.has(sourceId)){
    selectedPages.clear();selectedPages.add(sourceId);lastPageRangeAnchor=sourceId;syncPageSelectionUi();
  }
  e.preventDefault();
  const captureTarget = e.currentTarget || row;
  const startX = e.clientX;
  const startY = e.clientY;
  let started = false;
  const startDrag = (ev) => {
    if (started) return;
    started = true;
    ev.preventDefault();row.dataset.suppressClick='true';
    const rows = getRowsForDrag(row);
    const ghost=createPageDragGhost(rows);positionPageDragGhost(ghost,ev.clientX,ev.clientY);
    draggingRow = {sourceRow: row, rows, placeholder: createDropPlaceholder(rows), ghost, originalSignature: currentBoardSignature(), originalVolumes:collectBoardVolumes(), previewSignature: '', isNoop: true};
    for (const r of rows) r.classList.add('dragging');
    document.body.classList.add('is-dragging-page');
    const tbody = findDropTbodyAt(ev.clientX, ev.clientY) || row.closest('[data-volume]');
    if (tbody) moveDropPlaceholder(tbody, ev.clientX, ev.clientY);
  };
  try { captureTarget.setPointerCapture?.(e.pointerId); } catch {}
  let onLost=null,cleaned=false;
  const cleanup = (ev) => {
    if(cleaned)return;
    cleaned=true;
    try { captureTarget.releasePointerCapture?.(ev.pointerId); } catch {}
    // 保留中のフレームを残すと、ドロップ後の確定済みDOMをもう一度動かしてしまう。
    if (moveFrame) { cancelAnimationFrame(moveFrame); moveFrame = 0; }
    pendingMove = null;
    document.removeEventListener('pointermove', onMove, true);
    document.removeEventListener('pointerup', onUp, true);
    document.removeEventListener('pointercancel', onCancel, true);
    window.removeEventListener('blur',onBlur,true);
    if(onLost)captureTarget.removeEventListener('lostpointercapture',onLost);
  };
  // pointermove は毎秒60回来る。1回ごとに盤面を全走査して getBoundingClientRect と
  // DOM書き込みを交互に行うと、毎イベントで全文書レイアウトが強制され、155ページの
  // 詳細表示では16.7msのフレーム予算を確実に超える。rAFで1フレーム1回に束ねる。
  let pendingMove = null;
  let moveFrame = 0;
  const applyMove = () => {
    moveFrame = 0;
    const ev = pendingMove;
    pendingMove = null;
    if (!ev || !draggingRow) return;
    positionPageDragGhost(draggingRow.ghost, ev.clientX, ev.clientY);
    const tab = findVolumeTabAt(ev.clientX, ev.clientY);
    draggingRow.tabTarget = tab && volumeOfRow(draggingRow.sourceRow) !== String(tab.dataset.pageVolumeTab || '') ? tab : null;
    highlightVolumeTabTarget(draggingRow.tabTarget);
    if (draggingRow.tabTarget) return;
    const tbody = findDropTbodyAt(ev.clientX, ev.clientY);
    autoScrollDuringDragPointer(ev, tbody);
    if (tbody) moveDropPlaceholder(tbody, ev.clientX, ev.clientY);
  };
  const onMove = (ev) => {
    const moved = Math.abs(ev.clientX - startX) + Math.abs(ev.clientY - startY);
    if (!started && moved < 7) return;
    if (!started) startDrag(ev);
    if (!draggingRow) return;
    ev.preventDefault();
    pendingMove = {clientX: ev.clientX, clientY: ev.clientY, target: ev.target};
    if (!moveFrame) moveFrame = requestAnimationFrame(applyMove);
  };
  const onUp = (ev) => {
    cleanup(ev);
    if (!started) {
      // A selected multi-group that never crossed the drag threshold is still
      // a normal plain click: collapse it to the clicked card.  Modifier
      // clicks never enter this pointer lifecycle and are handled by click.
      if(!ev.ctrlKey&&!ev.metaKey&&!ev.shiftKey)handlePageCardSelection(row,ev);
      return;
    }
    const tab = draggingRow ? findVolumeTabAt(ev.clientX, ev.clientY) : null;
    if (tab) {
      const target = String(tab.dataset.pageVolumeTab || '');
      const ids = draggingRow.rows.map(r => r.getAttribute('data-page-id')).filter(Boolean);
      const sameVolume = volumeOfRow(draggingRow.sourceRow) === target;
      // Cancel first: that restores the board to its pre-drag DOM, which
      // movePageIdsToVolume reads as the undo baseline.
      finishPointerDrag(false);
      if (!sameVolume && ids.length) void movePageIdsToVolume(ids, target, null);
      return;
    }
    const targetTbody = findDropTbodyAt(ev.clientX, ev.clientY);
    const commit = !!(draggingRow && draggingRow.placeholder && targetTbody && draggingRow.placeholder.parentElement && !draggingRow.isNoop);
    finishPointerDrag(commit);
  };
  const onCancel = (ev) => {
    cleanup(ev);
    if (started) finishPointerDrag(false);
  };
  const onBlur = () => {
    cleanup({pointerId:e.pointerId});
    if(started)finishPointerDrag(false);
  };
  onLost = () => {
    cleanup({pointerId:e.pointerId});
    if(started)finishPointerDrag(false);
  };
  document.addEventListener('pointermove', onMove, true);
  document.addEventListener('pointerup', onUp, true);
  document.addEventListener('pointercancel', onCancel, true);
  window.addEventListener('blur',onBlur,true);
  captureTarget.addEventListener('lostpointercapture',onLost);
}

// 盤面は保存のたびに作り直す。打ちかけの値と開いている設定欄は、作り直した後の同じページへ戻す。
const PAGE_EDITOR_FIELDS='[data-page-title],[data-page-range],[data-page-numbering],[data-thumb-page-title],[data-thumb-page-range],[data-thumb-page-numbering]';
function pageEditorFieldName(field){return ['data-page-title','data-page-range','data-page-numbering','data-thumb-page-title','data-thumb-page-range','data-thumb-page-numbering'].find(name=>field.hasAttribute(name))||'';}
function pageEditorFieldDirty(field){return field.matches('select')?[...field.options].some(option=>option.selected!==option.defaultSelected):field.value!==field.defaultValue;}
function markPageEditorFieldClean(field){if(field.matches('select'))[...field.options].forEach(option=>{option.defaultSelected=option.selected;});else field.defaultValue=field.value;}
function capturePageEditorDrafts(box){
  const drafts=[];
  box.querySelectorAll('.page-row').forEach(row=>{
    const pageId=String(row.dataset.pageId||''),editing=row.classList.contains('editing');
    const fields=[...row.querySelectorAll(PAGE_EDITOR_FIELDS)].filter(field=>field===document.activeElement||pageEditorFieldDirty(field)).map(field=>({name:pageEditorFieldName(field),value:field.value,dirty:pageEditorFieldDirty(field),focused:field===document.activeElement,start:field.selectionStart??null,end:field.selectionEnd??null}));
    const rangeText=row.querySelector('[data-page-range-error]');
    if(pageId&&(editing||fields.length))drafts.push({pageId,editing,rangeError:rangeText&&!rangeText.hidden?rangeText.textContent:'',rangeOpen:!!row.querySelector('.page-thumb-range')?.open,fields});
  });
  return drafts;
}
// 入力欄へフォーカスを戻したら true（カードへのフォーカス復元で奪わないため）。
function restorePageEditorDrafts(box,drafts){
  let focused=null;
  for(const draft of asArray(drafts)){
    const row=pageRowById(draft.pageId,box);if(!row)continue;
    if(draft.editing){setPageThumbnailEditor(row,true,false,false);const range=row.querySelector('.page-thumb-range');if(range&&draft.rangeOpen)range.open=true;}
    for(const item of draft.fields){
      const field=row.querySelector(`[${item.name}]`);if(!field)continue;
      if(item.dirty){field.value=item.value;if(item.name.endsWith('page-range'))setPageRangeError(row,draft.rangeError||pageRangeProblem(item.value));}
      if(item.focused)focused={field,start:item.start,end:item.end};
    }
  }
  if(!focused)return false;
  focused.field.focus({preventScroll:true});
  if(focused.start!==null){try{focused.field.setSelectionRange(focused.start,focused.end);}catch{}}
  return true;
}
function pageRowById(pageId,box=$('page-board')){const id=String(pageId||'');return id&&box?[...box.querySelectorAll('.page-row')].find(row=>String(row.dataset.pageId||'')===id)||null:null;}
function setPageRangeError(row,message=''){
  if(!row)return;
  const field=row.querySelector('[data-page-range],[data-thumb-page-range]'),text=row.querySelector('[data-page-range-error]');
  if(field){if(message)field.setAttribute('aria-invalid','true');else field.removeAttribute('aria-invalid');}
  if(text){setTextIfChanged(text,message);text.hidden=!message;}
}
// 変換PDFの枚数。開けないときは 0（書き方だけを確かめ、枚数は保存後の確認に任せる）。
async function pageSourcePdfCount(page){
  if(!pagePreviewAvailable(page))return 0;
  let borrowed=null;
  try{borrowed=await acquirePageDocument(page);return Number(borrowed.doc?.numPages)||0;}catch{return 0;}finally{borrowed?.release();}
}
// 出力前チェックから、範囲を直すページの設定欄まで連れていく。
function openPageRangeSettings(pageId){
  setActiveView('pages');
  const page=getPage(pageId);if(!page)return;
  if(isReadOnlyBoardView()){pageBoardView='thumbnail';try{sessionStorage.setItem('ReportBinderPageBoardView',pageBoardView);}catch{}syncPageBoardViewControls();}
  const volume=assignedPageVolume(page);
  if(activePageVolume!=='all'&&activePageVolume!==volume)activePageVolume=volume;
  pageVolumeAutoPicked=true;pageVolumeCollapseOverrides.set(volume,false);
  pageFilterText='';showChangedOnly=false;const search=$('page-search-input'),changed=$('changed-only-toggle');if(search)search.value='';if(changed)changed.checked=false;$('page-search-clear')?.classList.add('hidden');
  lastPageBoardRenderSignature='';renderPages();
  // 画面の切り替えと盤面の位置合わせが済んでから、対象の欄を見せる。
  requestAnimationFrame(()=>requestAnimationFrame(()=>{
    const row=pageRowById(pageId);if(!row)return;
    if(row.classList.contains('page-thumb-card')){setPageThumbnailEditor(row,true);const range=row.querySelector('.page-thumb-range');if(range)range.open=true;}
    const field=row.querySelector('[data-page-range],[data-thumb-page-range]');
    row.scrollIntoView({block:'center'});field?.focus({preventScroll:true});field?.select?.();
  }));
}

function setPageThumbnailEditor(row,open,reset=false,focusTitle=true){
  if(!row)return;if(open)document.querySelectorAll('.page-thumb-card.editing').forEach(card=>{if(card!==row)setPageThumbnailEditor(card,false,true);});const editor=row.querySelector('[data-thumb-editor]'),toggle=row.querySelector('[data-thumb-edit]');if(!editor||!toggle)return;row.classList.toggle('editing',!!open);editor.hidden=!open;toggle.setAttribute('aria-expanded',String(!!open));
  if(!open&&reset){const title=editor.querySelector('[data-thumb-page-title]'),range=editor.querySelector('[data-thumb-page-range]'),numbering=editor.querySelector('[data-thumb-page-numbering]');if(title)title.value=String(title.dataset.originalValue||'');if(range)range.value=String(range.dataset.originalValue||'');if(numbering)numbering.value=String(numbering.dataset.originalValue||'auto');setPageRangeError(row,storedPageRangeError(getPage(row.dataset.pageId)));}
  if(open&&focusTitle){const title=editor.querySelector('[data-thumb-page-title]');title?.focus();title?.select();}
}

function visiblePageRowsForKeyboard(){return [...document.querySelectorAll('.page-row:not(.page-filter-hidden)')].filter(row=>row.offsetParent!==null);}
function pageRowKeyboardTarget(row,key){
  const rows=visiblePageRowsForKeyboard(),index=rows.indexOf(row);if(index<0||!rows.length)return null;if(key==='Home')return rows[0];if(key==='End')return rows[rows.length-1];
  if(pageBoardView!=='detail'&&(key==='ArrowUp'||key==='ArrowDown')){const current=row.getBoundingClientRect(),currentX=(current.left+current.right)/2,currentY=(current.top+current.bottom)/2,direction=key==='ArrowUp'?-1:1,sameVolume=rows.filter(candidate=>candidate.parentElement===row.parentElement&&candidate!==row),ranked=sameVolume.map(candidate=>{const rect=candidate.getBoundingClientRect(),x=(rect.left+rect.right)/2,y=(rect.top+rect.bottom)/2,dy=(y-currentY)*direction;return{candidate,dy,score:dy*10000+Math.abs(x-currentX)};}).filter(item=>item.dy>4).sort((a,b)=>a.score-b.score);if(ranked.length)return ranked[0].candidate;}
  const delta=(key==='ArrowLeft'||key==='ArrowUp')?-1:1,next=index+delta;return next>=0&&next<rows.length?rows[next]:null;
}
function handlePageRowNavigation(row,e){
  if(!['ArrowUp','ArrowDown','ArrowLeft','ArrowRight','Home','End'].includes(e.key))return false;const target=pageRowKeyboardTarget(row,e.key);if(!target)return false;e.preventDefault();syncPageRovingTabIndex(target);target.focus();target.scrollIntoView({block:'nearest',inline:'nearest'});return true;
}

function syncPageRovingTabIndex(preferred=null){
  if(pageBoardView==='detail')return;
  const rows=visiblePageRowsForKeyboard().filter(row=>row.classList.contains('page-thumb-card'));
  if(pageBoardView==='spread')rows.push(...[...document.querySelectorAll('#page-board .spread-cell:not(.spread-cell-dimmed)')].filter(cell=>cell.offsetParent!==null));
  if(pageBoardView==='pdf')rows.push(...[...document.querySelectorAll('#page-board .pdf-image-sheet:not(.pdf-image-dimmed)')].filter(cell=>cell.offsetParent!==null));
  if(!rows.length)return;
  const focused=document.activeElement?.closest?.('.page-thumb-card,.spread-cell,.pdf-image-sheet');
  const target=(preferred&&rows.includes(preferred)?preferred:null)||(focused&&rows.includes(focused)?focused:null)||rows.find(row=>selectedPages.has(String(row.dataset.pageId||'')))||rows[0];
  rows.forEach(row=>row.setAttribute('tabindex',row===target?'0':'-1'));
}

// 以前は再描画のたびに行ごと約8個のリスナーを張り直していた。174ページで1描画
// あたり約1,400個のクロージャを生成・破棄することになり、検索の1打鍵ごとに
// それが繰り返されていた。#page-board に1組だけ委譲リスナーを置く。
// 委譲なら、後から差し込まれたカード(遅延展開分)にもそのまま効く。
// 見開き・PDFイメージは見るだけ。並べ替えはサムネイル表示・詳細表示か「移動先」で行う。
function showSpreadReorderGuidance(view=pageBoardView){
  showMessage('warn',`${view==='pdf'?'PDFイメージ':'見開き'}では並べ替えできません`,'並べ替えはサムネイル表示か詳細表示で行ってください。ページを選んで「移動先」のボタンを押すと、出力先へ移せます。',null,[{label:'サムネイル表示へ',handler:()=>setPageBoardView('thumbnail')}],8000);
}
function spreadCellsInList(cell){
  const list=cell?.closest?.('.spread-list,.pdf-image-list');
  return list?[...list.querySelectorAll('.spread-cell:not(.spread-cell-dimmed),.pdf-image-sheet:not(.pdf-image-dimmed)')]:[];
}
// 見開きのマスと PDFイメージの紙は、選択・キー操作を共用する（どちらも pageId 単位で選ぶ）。
function handleSpreadCellSelection(cell,event={}){
  const id=String(cell?.dataset?.pageId||'');
  if(!id||cell.classList.contains('spread-cell-dimmed')||cell.classList.contains('pdf-image-dimmed'))return;
  const values=[...new Set(spreadCellsInList(cell).map(item=>String(item.dataset.pageId||'')).filter(Boolean))];
  if(event.shiftKey){
    event.preventDefault?.();
    try{window.getSelection?.()?.removeAllRanges();}catch{}
    const anchor=lastPageRangeAnchor||id,from=values.indexOf(anchor),to=values.indexOf(id);
    selectedPages.clear();
    if(from>=0&&to>=0){for(let i=Math.min(from,to);i<=Math.max(from,to);i++)selectedPages.add(values[i]);}
    else selectedPages.add(id);
  }else if(event.ctrlKey||event.metaKey){
    if(selectedPages.has(id))selectedPages.delete(id);else selectedPages.add(id);
  }else{
    // 同じシートのマスはまとめて選ばれる（選択は pageId 単位）。
    selectedPages.clear();selectedPages.add(id);
  }
  lastPageRangeAnchor=id;
  syncPageSelectionUi();syncPageRovingTabIndex(cell);
  try{cell.focus({preventScroll:true});}catch{cell.focus?.();}
}
function spreadCellKeyboardTarget(cell,key){
  const cells=spreadCellsInList(cell),index=cells.indexOf(cell);if(index<0)return null;
  if(key==='Home')return cells[0];if(key==='End')return cells[cells.length-1];
  // PDFイメージは1列に並ぶので、↑←で前の紙、↓→で次の紙。
  if(cell.classList.contains('pdf-image-sheet'))return cells[index+(key==='ArrowUp'||key==='ArrowLeft'?-1:1)]||null;
  if(key==='ArrowLeft')return cells[index-1]||null;if(key==='ArrowRight')return cells[index+1]||null;
  // ↑↓は台紙を移る。同じ側のマスが無ければ、その台紙の残りのマスへ。
  const position=Number(cell.dataset.spreadPosition)||0,spread=Math.floor(position/2),targetSpread=spread+(key==='ArrowUp'?-1:1),side=position%2;
  const inTarget=cells.filter(item=>Math.floor((Number(item.dataset.spreadPosition)||0)/2)===targetSpread);
  return inTarget.find(item=>(Number(item.dataset.spreadPosition)||0)%2===side)||inTarget[0]||null;
}
function handleSpreadCellKeydown(cell,e){
  if(e.target.matches('input,select,textarea,button,a,[contenteditable="true"]'))return;
  const arrows=['ArrowUp','ArrowDown','ArrowLeft','ArrowRight'];
  if(e.altKey&&arrows.includes(e.key)){e.preventDefault();showSpreadReorderGuidance();return;}
  if(e.key===' '||e.key==='Spacebar'){e.preventDefault();handleSpreadCellSelection(cell,e);return;}
  if((e.key==='m'||e.key==='M')&&!e.altKey&&!e.ctrlKey&&!e.metaKey){e.preventDefault();openSpreadMoveForCard(cell);return;}
  if(e.key==='Enter'){const page=getPage(cell.dataset.pageId);if(pagePreviewAvailable(page)){e.preventDefault();previewPage(cell.dataset.pageId,page,{sourcePage:Number(cell.dataset.sourcePage)||0});}return;}
  if(![...arrows,'Home','End'].includes(e.key))return;
  const target=spreadCellKeyboardTarget(cell,e.key);if(!target)return;
  e.preventDefault();syncPageRovingTabIndex(target);target.focus();target.scrollIntoView({block:'nearest',inline:'nearest'});
}
let boardEventsDelegated=false;
function handleBoardRowKeydown(row,e){
  if(e.target.matches('input,select,textarea,button,a,[contenteditable="true"]'))return;
  // Navigation/selection remain available while saving, but a second layout
  // mutation must not start from the keyboard with the same baseLayout.
  if(pageMutationBusy&&e.altKey){e.preventDefault();return;}
  if(isReadOnlyBoardView()&&e.altKey&&['ArrowUp','ArrowDown','ArrowLeft','ArrowRight'].includes(e.key)){e.preventDefault();showSpreadReorderGuidance();return;}
  if(!e.altKey){
    if(e.key==='F2'&&row.classList.contains('page-thumb-card')){e.preventDefault();setPageThumbnailEditor(row,true);return;}
    if((e.key==='m'||e.key==='M')&&!e.ctrlKey&&!e.metaKey){e.preventDefault();openSpreadMoveForCard(row);return;}
    if(e.key===' '||e.key==='Spacebar'){e.preventDefault();handlePageCardSelection(row,e);return;}
    if(e.key==='Enter'){
      const page=getPage(row.dataset.pageId)||pageFallbackFromRow(row);
      if(pagePreviewAvailable(page)){e.preventDefault();previewPage(row.dataset.pageId,page);}
      return;
    }
    handlePageRowNavigation(row,e);return;
  }
  if(!['ArrowUp','ArrowDown','ArrowLeft','ArrowRight'].includes(e.key))return;
  e.preventDefault();const tbody=row.parentElement;const rows=[...tbody.querySelectorAll('.page-row:not(.page-filter-hidden)')];const idx=rows.indexOf(row);if(idx<0)return;const beforeVolumes=collectBoardVolumes();let moved=false;
  if(e.key==='ArrowLeft'||e.key==='ArrowRight'){
    const volumeOrder=['none',...activeTargetVolumes()],current=String(tbody.dataset.volume||''),currentIndex=volumeOrder.indexOf(current);if(currentIndex<0)return;const targetIndex=e.shiftKey?(e.key==='ArrowLeft'?0:volumeOrder.length-1):currentIndex+(e.key==='ArrowLeft'?-1:1);if(targetIndex<0||targetIndex>=volumeOrder.length||targetIndex===currentIndex)return;const targetVolume=volumeOrder[targetIndex],target=[...pageBoardLanes()].find(container=>String(container.dataset.volume||'')===targetVolume);if(!target)return;const targetPanel=target.closest('.volume-panel');targetPanel?.classList.remove('collapsed');targetPanel?.querySelector('[data-toggle-volume]')?.setAttribute('aria-expanded','true');pageVolumeCollapseOverrides.set(targetVolume,false);for(const movingRow of getRowsForDrag(row)){target.appendChild(movingRow);moved=true;}
  }else if(e.shiftKey){if(e.key==='ArrowUp'&&idx>0){tbody.insertBefore(row,rows[0]);moved=true;}else if(e.key==='ArrowDown'&&idx<rows.length-1){tbody.appendChild(row);moved=true;}}
  else if(e.key==='ArrowUp'&&idx>0){tbody.insertBefore(row,rows[idx-1]);moved=true;}else if(e.key==='ArrowDown'&&idx<rows.length-1){tbody.insertBefore(rows[idx+1],row);moved=true;}
  if(!moved)return;renumberBoardRows();const afterVolumes=collectBoardVolumes();renderPageOverview({volumes:afterVolumes});scheduleBoardSave({label:e.key==='ArrowLeft'||e.key==='ArrowRight'?'キーボードでの出力先移動':'キーボードでの並べ替え',volumes:beforeVolumes,afterVolumes});const focusTarget=row.offsetParent!==null?row:visiblePageRowsForKeyboard().find(candidate=>candidate!==row);syncPageRovingTabIndex(focusTarget||null);if(focusTarget)focusTarget.focus();else $('page-volume-tabs')?.querySelector('.page-volume-tab.active')?.focus();
}
function volumeIdsForSelectAll(volume){
  const container=[...pageBoardLanes()].find(t=>String(t.dataset.volume||'')===String(volume||''));
  return container?[...container.querySelectorAll('.page-row:not(.page-filter-hidden)')].map(r=>r.dataset.pageId).filter(Boolean):[];
}
function delegateBoardEvents(box){
  if(boardEventsDelegated)return;
  boardEventsDelegated=true;
  box.addEventListener('pointerdown',e=>{const row=e.target.closest('.page-row');if(row)beginPointerPageDrag(e,row);});
  box.addEventListener('click',e=>{
    if(e.target.closest('[data-page-go-source]')){setActiveView('excel');return;}
    const viewSwitch=e.target.closest('[data-set-page-board-view]');
    if(viewSwitch){setPageBoardView(String(viewSwitch.dataset.setPageBoardView||'thumbnail'));return;}
    if(e.target.closest('[data-clear-page-filters]')){pageFilterText='';showChangedOnly=false;const input=$('page-search-input'),toggle=$('changed-only-toggle');if(input)input.value='';if(toggle)toggle.checked=false;$('page-search-clear')?.classList.add('hidden');lastPageBoardRenderSignature='';renderPages();return;}
    const check=e.target.closest('[data-page-check]');
    if(check){e.stopPropagation();handlePageCheckboxToggle(check,e.shiftKey);return;}
    const toggle=e.target.closest('[data-toggle-volume]');
    if(toggle){const panel=toggle.closest('.volume-panel'),volume=String(toggle.dataset.toggleVolume||'');const collapsed=!panel.classList.contains('collapsed');panel.classList.toggle('collapsed',collapsed);toggle.setAttribute('aria-expanded',String(!collapsed));pageVolumeCollapseOverrides.set(volume,collapsed);lastPageBoardRenderSignature='';if(!collapsed)preparePageThumbnails();return;}
    const edit=e.target.closest('[data-thumb-edit]');
    if(edit){e.stopPropagation();const row=edit.closest('.page-thumb-card');setPageThumbnailEditor(row,!row?.classList.contains('editing'));return;}
    const cancel=e.target.closest('[data-thumb-cancel]');
    if(cancel){e.stopPropagation();setPageThumbnailEditor(cancel.closest('.page-thumb-card'),false,true);return;}
    const useSheet=e.target.closest('[data-thumb-use-sheet]');
    if(useSheet){e.stopPropagation();const row=useSheet.closest('.page-thumb-card'),title=row?.querySelector('[data-thumb-page-title]');if(title){title.value=String(useSheet.dataset.thumbUseSheet||'');void savePageFromThumbnail(row,useSheet);}return;}
    const save=e.target.closest('[data-thumb-save]');
    if(save){e.stopPropagation();void savePageFromThumbnail(save.closest('.page-thumb-card'),save);return;}
    const preview=e.target.closest('[data-preview-page]');
    if(preview){if(draggingRow)return;if(e.target&&e.target.matches('input,select,option'))return;const row=preview.closest('.page-row');previewPage(preview.dataset.previewPage||row?.dataset.pageId,pageFallbackFromRow(row));return;}
    // .page-row, not .page-thumb-card: the detail view renders <tr class="page-row">
    // and used to ignore row clicks entirely, so the on-screen instruction
    // "ページをクリックして選ぶ" did nothing there and hitting the widest target
    // (the title input) silently started a rename instead.
    const spreadCell=e.target.closest('.spread-cell,.pdf-image-sheet');
    if(spreadCell){handleSpreadCellSelection(spreadCell,e);return;}
    const card=e.target.closest('.page-row');
    if(card){
      if(card.dataset.suppressClick==='true'){delete card.dataset.suppressClick;e.preventDefault();e.stopPropagation();return;}
      if(e.target.closest('input,button,a,select,.drag-handle,.badge,.page-thumb-editor,[data-preview-page]'))return;
      handlePageCardSelection(card,e);
    }
  });
  box.addEventListener('dblclick',e=>{
    const spreadCell=e.target.closest('.spread-cell,.pdf-image-sheet');
    if(spreadCell){const page=getPage(spreadCell.dataset.pageId);if(pagePreviewAvailable(page)){e.preventDefault();previewPage(spreadCell.dataset.pageId,page,{sourcePage:Number(spreadCell.dataset.sourcePage)||0});}return;}
    const row=e.target.closest('.page-row');
    if(!row||draggingRow||e.target.closest('input,select,button,a,[contenteditable="true"],.page-thumb-editor'))return;
    const page=getPage(row.dataset.pageId)||pageFallbackFromRow(row);
    if(!pagePreviewAvailable(page))return;
    e.preventDefault();previewPage(row.dataset.pageId,page);
  });
  box.addEventListener('keydown',e=>{
    const editor=e.target.closest('[data-thumb-editor]');
    if(editor){
      if(e.key==='Escape'){e.preventDefault();const card=editor.closest('.page-thumb-card');setPageThumbnailEditor(card,false,true);syncPageRovingTabIndex(card);card?.focus();return;}
      if(e.key==='Enter'&&e.target.matches('[data-thumb-page-title],[data-thumb-page-range]')){e.preventDefault();editor.querySelector('[data-thumb-save]')?.click();return;}
    }
    const spreadCell=e.target.closest('.spread-cell,.pdf-image-sheet');
    if(spreadCell){handleSpreadCellKeydown(spreadCell,e);return;}
    const row=e.target.closest('.page-row');
    if(row)handleBoardRowKeydown(row,e);
  });
  box.addEventListener('change',e=>{
    const selectAll=e.target.closest('[data-select-all-pages]');
    if(selectAll){const ids=volumeIdsForSelectAll(selectAll.dataset.selectAllPages);if(selectAll.checked)ids.forEach(id=>selectedPages.add(id));else ids.forEach(id=>selectedPages.delete(id));lastPageRangeAnchor='';syncPageSelectionUi();return;}
    if(e.target.closest('[data-page-range]')){savePageFromRow(e.target.closest('.page-row'),false);return;}
    if(e.target.closest('[data-page-numbering]')){savePageFromRow(e.target.closest('.page-row'),true);}
  });
  // 範囲の書き間違いは、保存を待たずに打っているその場で知らせる。
  box.addEventListener('input',e=>{const range=e.target.closest('[data-page-range],[data-thumb-page-range]');if(range)setPageRangeError(range.closest('.page-row'),/^\d+-$/.test(normalizePageRangeText(range.value))?'':pageRangeProblem(range.value));});
  // blur は伝播しないため focusout を使う。
  box.addEventListener('focusout',e=>{if(e.target.closest('[data-page-title]'))savePageFromRow(e.target.closest('.page-row'),false);});
}
function attachBoardEvents() {
  const box=$('page-board');
  if(!box)return;
  delegateBoardEvents(box);
  // 委譲できない「その時点の状態」だけを描画のたびに反映する。
  box.querySelectorAll('.page-row').forEach(row=>row.setAttribute('aria-keyshortcuts',`${row.classList.contains('page-thumb-card')?'F2 ':''}Space Enter ArrowUp ArrowDown ArrowLeft ArrowRight Home End Alt+ArrowUp Alt+ArrowDown Alt+ArrowLeft Alt+ArrowRight Control+A`));
  box.querySelectorAll('[data-select-all-pages]').forEach(ch=>{
    const ids=volumeIdsForSelectAll(ch.dataset.selectAllPages);
    const all=ids.length&&ids.every(id=>selectedPages.has(id)),some=ids.some(id=>selectedPages.has(id));
    ch.checked=!!all;ch.indeterminate=some&&!all;
  });
  syncPageRovingTabIndex();
}

// ページ構成のレーンは #page-board の中にだけある。文書全体から [data-volume] を探すと、
// 後ろにある提出用PDF画面などの要素まで拾い、同じ出力先の並びを空で上書きしてしまう。
// そうなると並べ替え前後の並びが同じに見えて保存されず、PDFは変更前の構成で作られていた。
function pageBoardLanes(){
  const board=$('page-board');
  return board?[...board.querySelectorAll('[data-volume]')]:[];
}
function collectBoardVolumes() {
  const volumes = {};
  pageBoardLanes().forEach(tbody => {
    volumes[tbody.getAttribute('data-volume')] = [...tbody.querySelectorAll('.page-row')].map(row => row.getAttribute('data-page-id'));
  });
  return volumes;
}
function applyPageMutationResult(payload){
  const result=payload?.result||payload||{};
  // Advance independently of the local structure guard.  A mutation response
  // can still invalidate a boot-time readiness request even when a partial
  // state (or a compatibility response without pages) is being applied.
  advanceFinalReadinessEpoch();
  const structure=state?.structure;
  if(!structure)return;
  // V2 page mutations return an atomic state snapshot alongside the mutation
  // result.  The old client kept only result.pages/volumes, leaving Home's
  // packProgress and the final screen's readiness from before the move.  That
  // produced the contradictory "ページ構成 0" / "未振り分け 1" view and let a
  // reordered lane continue to read "提出用PDFは最新です".
  const mutationState=payload?.state;
  const readinessKey=finalReadinessKey();
  // /api/v2/state はサーバーで確認に失敗した出力先を黙って落とす。欠けた entry を採ると、
  // その出力先が確認中（既定値）のまま取り直しも起きずに止まるので、採らずに読み直す。
  let incomingReadiness=mutationState?.finalReadiness&&typeof mutationState.finalReadiness==='object'?Object.assign({},mutationState.finalReadiness):null;
  if(incomingReadiness&&readinessKey&&Object.prototype.hasOwnProperty.call(incomingReadiness,readinessKey)){
    const incomingVolumes=incomingReadiness[readinessKey]?.volumes||{};
    if(activeTargetVolumes().some(volume=>!incomingVolumes[volume]))delete incomingReadiness[readinessKey];
  }
  if(mutationState&&typeof mutationState==='object'){
    if(mutationState.packProgress&&typeof mutationState.packProgress==='object')state.packProgress=mutationState.packProgress;
    if(incomingReadiness){
      state.finalReadiness=Object.assign({},state.finalReadiness||{},incomingReadiness);
    }
  }
  const serverIncludedReadiness=!!(incomingReadiness&&readinessKey&&Object.prototype.hasOwnProperty.call(incomingReadiness,readinessKey));
  if(serverIncludedReadiness)stampFinalReadinessReceived(readinessKey);
  else markFinalReadinessStaleForPageMutation(result.affectedVolumes);
  // 保存が通ったら、次の操作の基準を新しい指紋へ進める。ここを忘れると
  // 自分の直前の変更を「他のタブの変更」と誤認して2回目以降が必ず失敗する。
  if(result.layoutFingerprint)rememberLayoutFingerprint(activePackRecord()?.packId||activePackId,result.layoutFingerprint);
  if(Array.isArray(result.pages))structure.pages=result.pages;
  else if(result.page){
    const id=resolvedPageId(result.page);
    const index=asArray(structure.pages).findIndex(p=>resolvedPageId(p)===id);
    if(index>=0)structure.pages[index]=result.page;else structure.pages.push(result.page);
  }
  if(result.volumes)structure.volumes=result.volumes;
  // Restore responses carry the authoritative structure in state rather than
  // duplicating every page in result.  Adopt it when the result has no more
  // specific page/volume payload; this keeps custom restore atomic before the
  // follow-up refresh paints the rest of the dashboard.
  const mutationStructure=mutationState?.structure;
  if(mutationStructure&&typeof mutationStructure==='object'){
    if(!Array.isArray(result.pages)&&!result.page&&Array.isArray(mutationStructure.pages))structure.pages=mutationStructure.pages;
    if(!result.volumes&&mutationStructure.volumes&&typeof mutationStructure.volumes==='object')structure.volumes=mutationStructure.volumes;
  }
  const pages=asArray(structure.pages);
  state.summary=state.summary||{};
  state.summary.totalPages=pages.length;
  state.summary.confirmedPages=pages.filter(p=>String(p.status||'')==='confirmed').length;
  state.summary.uncheckedPages=pages.filter(p=>['rendered','stale','not-rendered'].includes(String(p.status||''))).length;
  state.summary.pdfReadyPages=pages.filter(p=>String(p.contentPdf||'').trim()).length;
  lastPageBoardRenderSignature='';
  // 左ナビのバッジだけを更新し、上のステップ表示を置き去りにしていた。全ページを
  // 出力先へ移しても「!」のまま、全ページを未振り分けへ戻しても「✓」のままになり、
  // 画面を読み込み直すまで直らない。判断の材料がそこにあるので、同時に更新する。
  renderGlobalHeader();renderNavBadges();renderStepBar();renderDashboardOverview();renderFinalOverview();renderPages();renderPageOverview();renderVolumeLinks();if(isModalOpen())syncPreviewOrganizerControls();
  if(!serverIncludedReadiness)void reloadFinalReadinessAfterPageMutation();
}

function rememberPageMutationFingerprint(payload,packId=null){
  const result=payload?.result||payload||{};
  if(result.layoutFingerprint)rememberLayoutFingerprint(String(packId||activePackRecord()?.packId||activePackId),result.layoutFingerprint);
}

function scheduleBoardSave(undo=null) {
  // 横パネルは盤面のDOMの並び（＝これから保存する並び）で、保存を待たずに組み直す。
  schedulePdfImagePaneRefresh(collectBoardVolumes());
  // A pointer/keyboard reorder is an optimistic mutation until its save (and
  // possible 409 refresh) finishes.  Disable every other layout mutation so a
  // bulk move, collect, or Undo cannot race with the same baseLayout token.
  boardSaveMutationBusy=true;pageMutationBusy=true;updateBulkSelectionLabel();
  setPageSaveStatus('saving','保存中');
  boardSaveRevision+=1;
  const afterVolumes=clonePageVolumes(undo?.afterVolumes||collectBoardVolumes());pendingBoardSaveVolumes=afterVolumes;
  renderPageOverview({volumes:afterVolumes});
  refreshPageNumberBadges();
  if(undo){
    rememberPageLayoutUndo(undo.label,undo.volumes,afterVolumes);
    if(!pendingPageLayoutUndo)pendingPageLayoutUndo=undo;
  }
  if(boardSaveTimer){clearTimeout(boardSaveTimer);boardSaveTimer=null;}
  void saveBoardOrder();
}
// 他のタブが先にページ構成を保存していた場合。こちらの並びで上書きすると相手の変更が
// 消えるので、画面を最新へ戻し、何が起きたかと次にどうするかを伝える。
async function handlePageLayoutConflict(rejectedVolumes,requestRevision){
  const failedUndo=pageLayoutUndoStack[pageLayoutUndoStack.length-1];
  if(failedUndo&&pageVolumeSnapshotsEqual(failedUndo.after,rejectedVolumes))pageLayoutUndoStack.pop();
  // A conflict means the server's layout/fingerprint is authoritative.  Drop
  // the active custom-pack readiness key and await its fresh GET before
  // repainting Home/final, otherwise the conflict screen can still say
  // "latest" for the previous layout.
  try{await refresh({authoritativeReadiness:true,render:false});}catch{}
  if(requestRevision!==boardSaveRevision)return;
  selectedPages.clear();lastPageRangeAnchor='';lastPageBoardRenderSignature='';
  renderGlobalHeader();renderNavBadges();renderStepBar();renderDashboardOverview();renderFinalOverview();renderPages();renderPageOverview();renderVolumeLinks();
  updateBulkSelectionLabel();
  setPageSaveStatus('error','別画面の変更を反映');
  showMessage('warn','ページの並びが別の画面で変更されました',
    'この画面の並びは保存していません。最新の状態を読み込み直したので、内容を確認してからもう一度操作してください。',
    null,[],0);
}
function saveBoardOrder() {
  if(boardSaveTimer){clearTimeout(boardSaveTimer);boardSaveTimer=null;}
  const undo=pendingPageLayoutUndo;pendingPageLayoutUndo=null;
  const volumes=clonePageVolumes(pendingBoardSaveVolumes||collectBoardVolumes()),requestRevision=boardSaveRevision;pendingBoardSaveVolumes=null;
  // Freeze the pack identity when queued, but read its fingerprint only when
  // this serialized request starts. That lets save B use save A's new token.
  const requestPackId=String(activePackRecord()?.packId||activePackId||'');
  const persist=async()=>{
    try{
      const requestBody={packId:requestPackId,volumes};const base=activeLayoutFingerprint(requestPackId);if(base)requestBody.baseLayout=base;
      const response=await api('/api/v2/items/reorder',{method:'POST',body:requestBody});
      const newerBoardExists=requestRevision!==boardSaveRevision;
      // Even when a newer local layout is waiting, its request must be based on
      // this successful save. Suppress only the older DOM payload, never the
      // server's new optimistic-lock fingerprint.
      rememberPageMutationFingerprint(response,requestPackId);
      if(!newerBoardExists){applyPageMutationResult(response);setPageSaveStatus('saved','保存済み');}
      if(!newerBoardExists)showMessage('ok','ページの並びを保存しました','新しい並びを保存しました。',null,[{label:'元に戻す',handler:()=>undoLastPageLayout()},{label:'次へ：提出用PDFをつくる',view:'final'}],8000);
      return true;
    }catch(e){
      if(e.code==='structure-conflict'){await handlePageLayoutConflict(volumes,requestRevision);return false;}
      setPageSaveStatus('error','保存できません');showMessage('danger','並び替えを保存できません',userFriendlyError(e.message),e.detail||e.stack||e.message);
      lastPageBoardRenderSignature='';
      // 保存できなかった並びを画面に残すと、collectBoardVolumes() が次の操作でそれを一緒に
      // 送ってしまい、拒否されたはずの移動が無言で確定する。サーバの状態へ戻す。
      const newerBoardExists=requestRevision!==boardSaveRevision;
      if(!newerBoardExists){
        const failedUndo=pageLayoutUndoStack[pageLayoutUndoStack.length-1];
        if(failedUndo&&pageVolumeSnapshotsEqual(failedUndo.after,volumes))pageLayoutUndoStack.pop();
        selectedPages.clear();lastPageRangeAnchor='';
        renderPages();
        updateBulkSelectionLabel();
      }
      return false;
    }finally{
      if(boardSaveMutationBusy&&requestRevision===boardSaveRevision){
        boardSaveMutationBusy=false;
        if(!pageLayoutHistoryBusy)pageMutationBusy=false;
        updateBulkSelectionLabel();
        renderPageOverview();
      }
    }
  };
  boardSavePromise=boardSavePromise.then(persist,persist);
  return boardSavePromise;
}
async function savePageFromRow(row, numberingChanged=false) {
  if(!row)return;
  // 値は呼ばれた時点で控える。ほかの保存を待つ間に行が作り直されても、入れた値を送る。
  const pageId=row.getAttribute('data-page-id'),page=getPage(pageId),titleInput=row.querySelector('[data-page-title]'),pageRangeInput=row.querySelector('[data-page-range]'),numberingInput=row.querySelector('[data-page-numbering]');
  const title=String(titleInput?.value||page?.title||''),range=normalizePageRangeText(pageRangeInput?.value),numbering=numberingInput?.value||'auto';
  const sent=[['data-page-title',titleInput?.value],['data-page-range',pageRangeInput?.value],...(numberingChanged?[['data-page-numbering',numberingInput?.value]]:[])];
  // 範囲が変わっていなければ、ページ名や番号だけの保存を範囲の間違いで止めない。
  // 保存待ちがあるうちは手元の状態が古いので、同じ値に見えても送る。
  const waiting=pageSettingsSavesPending>0,rangeChanged=!!pageRangeInput&&(waiting||range!==pageRangeText(page));
  const problem=rangeChanged?await checkedPageRangeProblem(range,page):'';
  if(rangeChanged)setPageRangeError(pageRowById(pageId),problem);
  const titleChanged=waiting||title!==String(page?.title||'');
  if(problem){setPageSaveStatus('error','ページの範囲が正しくありません');if(!titleChanged&&!numberingChanged)return;}
  if(!rangeChanged&&!titleChanged&&!numberingChanged)return;
  return enqueuePageSettingsSave(async()=>{
    const body=pageApiBody({pageId,title});
    if(rangeChanged&&!problem){if(range)body.pageRange=range;else body.clearPageRange=true;}
    if(numberingChanged){if(numbering==='auto')body.resetNumbering=true;else{body.numberingMode=numbering;body.numberingManual=true;}}
    try{
      const response=await api('/api/pages/update',{method:'POST',body});
      settleSavedPageEditor(pageId,problem?sent.filter(([name])=>name!=='data-page-range'):sent);
      applyPageMutationResult(response);
      setPageSaveStatus(problem?'error':'saved',problem?'ページの範囲が正しくありません':'保存済み');
    }catch(e){setPageSaveStatus('error','保存できません');if(e.code==='structure-conflict'){await handlePageSettingsConflict();return;}showMessage('danger','ページを保存できません',userFriendlyError(e.message),e.detail||e.stack||e.message);}
  });
}
// ページの設定（名前・範囲・番号）の保存は、ほかの保存が終わるのを待って1件ずつ送る。
// 以前は保存中に確定した値を、何も言わずに捨てていた。
let pageSettingsSaveChain=Promise.resolve(),pageSettingsSavesPending=0;
// 範囲を枚数まで確かめる。確かめている間も「保存待ち」に数え、出力が先に始まらないようにする。
async function checkedPageRangeProblem(range,page){
  const problem=pageRangeProblem(range);if(problem||!range)return problem;
  pageSettingsSavesPending+=1;
  try{return pageRangeProblem(range,await pageSourcePdfCount(page));}finally{pageSettingsSavesPending-=1;}
}
function enqueuePageSettingsSave(save){
  pageSettingsSavesPending+=1;setPageSaveStatus('saving','保存中');
  const run=async()=>{
    try{
      const deadline=Date.now()+120000;
      while(boardSaveMutationBusy||pendingBoardSaveVolumes||pageMutationBusy||pageLayoutHistoryBusy){
        if(Date.now()>deadline){setPageSaveStatus('error','保存できません');showMessage('warn','ページの設定を保存していません','ほかの保存が終わりませんでした。少し待ってから、もう一度入力してください。');return false;}
        await sleep(50);
      }
      pageMutationBusy=true;updateBulkSelectionLabel();setPageSaveStatus('saving','保存中');
      try{return await save();}
      finally{pageMutationBusy=false;updateBulkSelectionLabel();renderPageOverview();}
    }finally{pageSettingsSavesPending-=1;}
  };
  pageSettingsSaveChain=pageSettingsSaveChain.then(run,run);
  return pageSettingsSaveChain;
}
// 送った値のままの欄は「保存済み」にする。待つ間にさらに打ち替えた欄は、打ちかけのまま残す。
function settleSavedPageEditor(pageId,sent){
  const row=pageRowById(pageId);if(!row)return;
  for(const [name,value] of sent){const field=row.querySelector(`[${name}]`);if(field&&value!==undefined&&field.value===value)markPageEditorFieldClean(field);}
}

async function handlePageSettingsConflict(){
  // Settings conflicts also invalidate the final-input fingerprint (page
  // range/numbering can change the emitted PDF), including custom packs.
  try{await refresh({authoritativeReadiness:true,render:false});}catch{}
  // 保存しなかった値を盤面に残すと、読み直した最新の内容と見分けられない。
  document.querySelectorAll('#page-board .page-row').forEach(row=>{row.querySelectorAll(PAGE_EDITOR_FIELDS).forEach(markPageEditorFieldClean);if(row.classList.contains('editing'))setPageThumbnailEditor(row,false);});
  lastPageBoardRenderSignature='';
  renderGlobalHeader();renderNavBadges();renderStepBar();renderDashboardOverview();renderFinalOverview();renderPages();renderPageOverview();renderVolumeLinks();
  setPageSaveStatus('error','別画面の変更を反映');
  showMessage('warn','ページの並びが別の画面で変更されました',
    'この変更は保存していません。最新の状態を読み込み直したので、内容を確認してからもう一度操作してください。',
    null,[],0);
}
function pageSettingsBody(pageId,title,numbering,pageRange=''){
  const body=pageApiBody({pageId:String(pageId||''),title:String(title||'').trim()});const range=String(pageRange||'').trim();if(range)body.pageRange=range;else body.clearPageRange=true;if(numbering==='auto')body.resetNumbering=true;else{body.numberingMode=numbering==='none'?'none':'visible';body.numberingManual=true;}return body;
}
async function restorePageSettings(previous){
  return enqueuePageSettingsSave(async()=>{
  try{const body=pageSettingsBody(previous.pageId,previous.title,previous.numbering,previous.pageRange);const response=await api('/api/pages/update',{method:'POST',body});applyPageMutationResult(response);setPageSaveStatus('saved','保存済み');showMessage('ok','ページ設定を元に戻しました',previous.title);}
  catch(error){setPageSaveStatus('error','保存できません');if(error.code==='structure-conflict'){await handlePageSettingsConflict();return;}showMessage('danger','ページ設定を元に戻せません',userFriendlyError(error.message),error.detail||error.stack||error.message);}
  });
}
async function savePageFromThumbnail(row,btn){
  if(!row)return;const pageId=String(row.dataset.pageId||''),page=getPage(pageId),titleInput=row.querySelector('[data-thumb-page-title]'),rangeInput=row.querySelector('[data-thumb-page-range]'),numberingInput=row.querySelector('[data-thumb-page-numbering]'),title=String(titleInput?.value||'').trim(),pageRange=normalizePageRangeText(rangeInput?.value),numbering=String(numberingInput?.value||'auto');if(!title){showMessage('warn','ページ名を入力してください','ページ名は空にできません。');titleInput?.focus();return;}const sent=[['data-thumb-page-title',titleInput?.value],['data-thumb-page-range',rangeInput?.value],['data-thumb-page-numbering',numberingInput?.value]];const previous={pageId,title:String(page?.title||page?.sheetName||''),pageRange:pageRangeText(page),numbering:numberingSelectValue(page)};
  const problem=await checkedPageRangeProblem(pageRange,page);
  const current=pageRowById(pageId)||row;setPageRangeError(current,problem);
  if(problem){const details=current.querySelector('.page-thumb-range');if(details)details.open=true;setPageSaveStatus('error','ページの範囲が正しくありません');current.querySelector('[data-thumb-page-range]')?.focus();return;}
  await runBusy(btn,()=>enqueuePageSettingsSave(async()=>{try{const body=pageSettingsBody(pageId,title,numbering,pageRange);const response=await api('/api/pages/update',{method:'POST',body});settleSavedPageEditor(pageId,sent);const saved=pageRowById(pageId);if(saved&&![...saved.querySelectorAll(PAGE_EDITOR_FIELDS)].some(pageEditorFieldDirty))setPageThumbnailEditor(saved,false);applyPageMutationResult(response);setPageSaveStatus('saved','保存済み');showMessage('ok','ページ設定を保存しました',title,null,[{label:'元に戻す',handler:()=>restorePageSettings(previous)}],8000);}catch(error){setPageSaveStatus('error','保存できません');if(error.code==='structure-conflict'){await handlePageSettingsConflict();return;}showMessage('danger','ページ設定を保存できません',userFriendlyError(error.message),error.detail||error.stack||error.message);}}),false);
}

async function collectNumericSheets(btn=null){
  const targets=activeTargetVolumes(),target=String($('numeric-sheet-target')?.value||targets[0]||'');
  if(!target||!targets.includes(target)){showMessage('warn','まとめ先を選べません','先に出力先を1つ設定してください。');return;}
  if(!(await waitForQueuedPageLayoutMutation()))return;
  // The proposed layout and its optimistic-lock fingerprint must come from the
  // same state. A background refresh can finish while the confirmation dialog
  // is open, so never rebuild the request body from the newer global state.
  const requestPackId=String(activePackRecord()?.packId||activePackId||''),requestBaseLayout=activeLayoutFingerprint(requestPackId);
  const activePages=pagesForActivePreset(),pages=[...activePages].sort(compositionPageComparator(activePages)),volumeKeys=[...targets,'none'],byVolume=Object.fromEntries(volumeKeys.map(key=>[key,[]]));
  for(const page of pages){const volume=assignedPageVolume(page);if(!byVolume[volume])byVolume[volume]=[];byVolume[volume].push(page);}
  const numeric=[],excluded=[];
  for(const page of pages){const info=numericSheetPageInfo(page);if(!info.excel)continue;if(info.numeric)numeric.push(page);else excluded.push(page);}
  if(!numeric.length){showMessage('warn','半角数字シートがありません','表示中のExcelページに、シート名が半角数字だけ（例：1、2、10）のものがありません。必要なシートを表示し、シート名を変更してからもう一度実行してください。');return;}
  numeric.sort(compareNumericSheetPages);
  const nonExcelPages=page=>!numericSheetPageInfo(page).excel;
  const desired=Object.fromEntries(volumeKeys.map(key=>[key,[]]));
  desired[target]=fillExcelPageSlots(byVolume[target]||[],numeric);
  for(const key of volumeKeys){
    if(key===target)continue;
    desired[key]=(byVolume[key]||[]).filter(nonExcelPages);
  }
  // Every excluded Excel page, including an existing hidden-sheet record, is
  // deliberately made unassigned. Numeric candidates are already represented
  // once in the selected target, so they are not copied into none.
  desired.none=fillExcelPageSlots(byVolume.none||[],excluded);
  const before=collectBoardVolumes();
  const normalizedBefore=Object.fromEntries(volumeKeys.map(key=>[key,asArray(before[key])]));
  const normalizedAfter=Object.fromEntries(volumeKeys.map(key=>[key,asArray(desired[key]).map(resolvedPageId)]));
  if(pageVolumeSnapshotsEqual(normalizedBefore,normalizedAfter)){
    showMessage('ok','すでに半角数字シートの配置です','数字順の並びと、その他のページの配置に変更はありません。');
    return;
  }
  const targetLabel=assignmentVolumeLabel(target),excludedLabel=excluded.length?`半角数字以外または非表示のExcel ${excluded.length}ページは未振り分けへ戻します。`:'';
  const accepted=await confirmAction({
    title:'半角数字シートをまとめますか？',
    message:`表示中のExcelページ ${numeric.length}件を「${targetLabel}」へ数字順で配置します。`,
    detail:[excludedLabel,'Excel以外のページは現在の配置と順番を保持します。これは今回のページの並びに対する一度の操作です。再取込後は必要に応じてもう一度実行してください。','実行後は元に戻せます。'].filter(Boolean).join('\n'),
    confirmLabel:'まとめる'
  });
  if(!accepted)return;
  pageMutationBusy=true;updateBulkSelectionLabel();setPageSaveStatus('saving','保存中');
  await runBusy(btn||$('collect-numeric-sheets-btn'),async()=>{
    try{
      // Keep the proposal and its optimistic-lock token from the same state.
      // If an auto refresh or another tab changes the layout while the dialog
      // is open, the server must reject this old proposal instead of accepting
      // it with a newer fingerprint and overwriting that change.
      const body={packId:requestPackId,volumes:normalizedAfter};if(requestBaseLayout)body.baseLayout=requestBaseLayout;
      const response=await api('/api/v2/items/reorder',{method:'POST',body});
      applyPageMutationResult(response);rememberPageLayoutUndo('半角数字シートをまとめる',normalizedBefore,normalizedAfter);setPageSaveStatus('saved','保存済み');selectedPages.clear();lastPageRangeAnchor='';showMessage('ok','半角数字シートをまとめました',`${numeric.length}ページを${targetLabel}へ数字順で配置しました。${excluded.length?` ${excluded.length}ページは未振り分けです。`:''}`,null,[{label:'元に戻す',handler:()=>undoLastPageLayout()},{label:'次へ：提出用PDFをつくる',view:'final'}],8000);
    }catch(error){setPageSaveStatus('error','保存できません');if(error.code==='structure-conflict'){await handlePageLayoutConflict(normalizedAfter,boardSaveRevision);return;}showMessage('danger','半角数字シートをまとめられません',userFriendlyError(error.message),error.detail||error.stack||error.message);}
  });
  pageMutationBusy=false;updateBulkSelectionLabel();syncPageSelectionUi();renderPageOverview();
}



async function sortPagesByNumericSheet(btn=null) {
  if(pageMutationBusy||pageLayoutHistoryBusy)return;
  pageMutationBusy=true;updateBulkSelectionLabel();
  try{
    // A drag save may already be queued. Sort only after it advances the
    // optimistic-lock fingerprint, otherwise both requests share the same
    // baseLayout and one necessarily loses.
    const priorSaveSucceeded=await awaitBoardSave();
    if(!priorSaveSucceeded)return;
    const beforeVolumes=collectBoardVolumes(),requestRevision=boardSaveRevision;
    const numericBefore=numericSheetSequenceIsDefault();
    // The server treats a sequence-equal lane as a true no-op. Mirror that
    // contract here so stale orderManual metadata cannot create a request,
    // history entry, or misleading "sorted" notification without a visible
    // layout change.
    if(numericBefore){
      showMessage('ok','すでに半角数字順です','各レーンの半角数字シートは数字順に並んでいます。');
      return;
    }
    setPageSaveStatus('saving','保存中');
    await runBusy(btn||$('sort-by-sheet-btn'),async()=>{
      try{
        const response=await api('/api/pages/sort-by-numeric-sheet',{method:'POST',body:pageApiBody({volumes:[...activeTargetVolumes(),'none']})});
        applyPageMutationResult(response);setPageSaveStatus('saved','保存済み');
        const changed=!pageVolumeSnapshotsEqual(beforeVolumes,collectBoardVolumes());
        if(changed)rememberPageLayoutUndo('半角数字順への整列',beforeVolumes);
        showMessage('ok',changed?'半角数字順に並べ直しました':'すでに半角数字順です',changed?'未振り分け・本体・補足の各レーンを半角数字シート順に整列しました。':'ページの並びに変更はありませんでした。',null,changed?[{label:'元に戻す',handler:()=>undoLastPageLayout()},{label:'提出用PDFへ',view:'final'}]:[{label:'次へ：提出用PDFをつくる',view:'final'}],8000);
      }catch(error){
        setPageSaveStatus('error','保存できません');
        if(error.code==='structure-conflict'){await handlePageLayoutConflict(beforeVolumes,requestRevision);return;}
        throw error;
      }
    });
  }finally{pageMutationBusy=false;updateBulkSelectionLabel();syncPageSelectionUi();renderPageOverview();}
}
// Backward-compatible internal name for keyboard/extensions that used the
// former tab-order action. The action now means numeric-sheet ordering.
async function sortPagesBySheet(btn=null){return sortPagesByNumericSheet(btn);}
function pageFallbackFromRow(row) {
  return {
    pageId: row?.getAttribute('data-page-id') || '',
    workbookId: row?.getAttribute('data-workbook-id') || '',
    sheetName: row?.getAttribute('data-sheet-name') || '',
    contentPdf: row?.getAttribute('data-content-pdf') || ''
  };
}
function firstSelectedPage() {
  for (const id of selectedPages) {
    const page = getPage(id);
    if (page) return page;
  }
  return null;
}
async function previewSelectedPage(btn) {
  const page = firstSelectedPage();
  if (!page) { showMessage('warn', 'ページを選択してください', '確認したいページを1つ選んでください。行をダブルクリックしても開けます。'); return; }
  await previewPage(resolvedPageId(page), page);
}
function assignedPageVolume(page){return !page||page.enabled===false||String(page.volume)==='none'?'none':String(page.volume||(activeTargetVolumes()[0]||mainVolume()));}
function previewOrganizerPageIds(pageId){
  const current=getPage(pageId);if(!current)return[];const volume=assignedPageVolume(current),visible=visiblePageSelectionValues(),useVisible=visible.includes(String(pageId)),activePages=pagesForActivePreset(),ordered=useVisible?visible.map(getPage).filter(Boolean):[...activePages].sort(compositionPageComparator(activePages));return ordered.filter(page=>assignedPageVolume(page)===volume&&pagePreviewAvailable(page)).map(resolvedPageId);
}
function syncPreviewOrganizerControls(){
  const tools=$('preview-page-tools'),page=getPage(currentPreviewPageId);const active=!!(previewOrganizerMode&&page);if(tools)tools.classList.toggle('hidden',!active);if(!active){previewPageIds=[];return;}
  previewPageIds=previewOrganizerPageIds(currentPreviewPageId);if(!previewPageIds.includes(currentPreviewPageId))previewPageIds=[currentPreviewPageId];const index=Math.max(0,previewPageIds.indexOf(currentPreviewPageId)),volume=assignedPageVolume(page),position=$('preview-page-position'),previous=$('preview-prev-page'),next=$('preview-next-page');if(position)position.textContent=`${assignmentVolumeLabel(volume)} ${index+1} / ${previewPageIds.length}`;if(previous)previous.disabled=index<=0;if(next)next.disabled=index>=previewPageIds.length-1;
  document.querySelectorAll('[data-preview-target],#preview-move-none').forEach(button=>{const target=button.id==='preview-move-none'?'none':String(button.dataset.previewTarget||''),current=volume===target;button.disabled=current;button.classList.toggle('active',current);button.setAttribute('aria-pressed',String(current));});
}
async function navigatePreviewPage(delta){
  if(!previewOrganizerMode)return;syncPreviewOrganizerControls();const index=previewPageIds.indexOf(currentPreviewPageId),nextIndex=index+Number(delta||0);if(index<0||nextIndex<0||nextIndex>=previewPageIds.length)return;const page=getPage(previewPageIds[nextIndex]);if(page)await previewPage(resolvedPageId(page),page,{preserveFocus:true});
}
async function moveCurrentPreviewPageToVolume(volume,btn,position=null){
  const target=String(volume||'');
  if(!(await waitForQueuedPageLayoutMutation()))return;
  const page=getPage(currentPreviewPageId);
  if(!page||assignedPageVolume(page)===target)return;
  setPageSaveStatus('saving','保存中');
  await runBusy(btn,async()=>{
    if(!(await waitForQueuedPageLayoutMutation()))return;
    const current=getPage(currentPreviewPageId);if(!current||assignedPageVolume(current)===target)return;
    if(pageMutationBusy)return;
    pageMutationBusy=true;updateBulkSelectionLabel();
    const beforeVolumes=collectBoardVolumes(),laneVolumes=Object.fromEntries([...activeTargetVolumes(),'none'].map(key=>[key,[]])),pageId=resolvedPageId(current),activePages=pagesForActivePreset();
    for(const candidate of[...activePages].sort(compositionPageComparator(activePages))){const id=resolvedPageId(candidate);if(!id)continue;const assigned=assignedPageVolume(candidate);if(!laneVolumes[assigned])laneVolumes[assigned]=[];laneVolumes[assigned].push(id);}
    const plan=planPageMove(laneVolumes,[pageId],target,position);
    if(!plan.ok){pageMutationBusy=false;updateBulkSelectionLabel();setPageSaveStatus('saved','保存済み');showMessage('warn','移動先の位置を指定し直してください',plan.maxPosition?`${assignmentVolumeLabel(target)}の1〜${plan.maxPosition}番目を指定してください。`:'移動先がありません。');return;}
    const volumes=plan.volumes;
    try{const body=pageApiBody({volumes});const response=await api('/api/v2/items/reorder',{method:'POST',body});applyPageMutationResult(response);setPageSaveStatus('saved','保存済み');rememberPageLayoutUndo('プレビューからのページ移動',beforeVolumes);syncPreviewOrganizerControls();showMessage('ok','ページを移動しました',`${current.title||current.sheetName||'ページ'}を${assignmentVolumeLabel(target)}へ移動しました。`,null,[{label:'元に戻す',handler:()=>undoLastPageLayout()}],8000);}catch(error){setPageSaveStatus('error','保存できません');showMessage('danger','ページを移動できません',userFriendlyError(error.message),error.detail||error.stack||error.message);}finally{pageMutationBusy=false;updateBulkSelectionLabel();renderPageOverview();}
  });
}
async function previewPage(pageId, fallback={}, options={}) {
  const page=getPage(pageId)||getPageByWorkbookSheet(fallback.workbookId,fallback.sheetName);
  const pid=resolvedPageId(page)||String(pageId||'').trim();
  const contentPdf=String(page?.contentPdf||fallback.contentPdf||'').trim();
  if(!contentPdf){showMessage('warn','PDF未作成です','「1. 原稿をそろえる」で、この原稿をPDFにしてください。');return;}
  const wasOpen=isModalOpen();if(!wasOpen&&!options.preserveFocus)modalReturnFocus=document.activeElement;
  const wb=getWorkbook(page?.workbookId||fallback.workbookId);
  $('preview-title').textContent=page?.title||fallback.title||'PDF確認';
  $('preview-subtitle').textContent=`${wb?.displayName||wb?.fileName||''}${(page?.sheetName||fallback.sheetName)?` / ${sourceUnitReference(wb,page?.sheetName||fallback.sheetName)}`:''}`;
  clearPreviewObjectUrl();
  const previewUrl=apiUrl('/api/file',{
    pageId:pid,
    workbookId:page?.workbookId||fallback.workbookId||'',
    sheetName:page?.sheetName||fallback.sheetName||''
  });
  $('preview-open-new').href=previewUrl;
  // PDFイメージの紙からは、そのページを開く（内蔵ビューアが #page に対応していれば効く）。
  const sourcePage=Math.floor(Number(options.sourcePage)||0);
  $('pdf-frame').src=`${previewUrl}#${sourcePage>1?`page=${sourcePage}&`:''}toolbar=0&navpanes=0`;
  previewOrganizerMode=!!page&&activeView==='pages';currentPreviewPageId=previewOrganizerMode?pid:'';syncPreviewOrganizerControls();
  $('preview-modal').classList.remove('hidden');
  if(!wasOpen)$('preview-close').focus();
}




function closePreview() {
  const modal=$('preview-modal');if(!modal||modal.classList.contains('hidden'))return;const returnPageId=currentPreviewPageId,originalFocus=modalReturnFocus;modal.classList.add('hidden');$('pdf-frame').src='about:blank';clearPreviewObjectUrl();previewOrganizerMode=false;currentPreviewPageId='';previewPageIds=[];$('preview-page-tools')?.classList.add('hidden');const currentCard=returnPageId?[...document.querySelectorAll('[data-page-id]')].find(row=>String(row.dataset.pageId||'')===returnPageId):null,focusTarget=originalFocus?.isConnected?originalFocus:currentCard?.querySelector('[data-preview-page]');if(focusTarget&&typeof focusTarget.focus==='function')focusTarget.focus();modalReturnFocus=null;
}


// Used by the success toast when more than one PDF was produced: put the cards
// that carry the per-target "PDFを開く" buttons in front of the user.
function focusFinalOutputs(){
  const grid=$('final-target-grid');
  if(!grid)return;
  grid.scrollIntoView({block:'center',behavior:window.matchMedia?.('(prefers-reduced-motion:reduce)').matches?'auto':'smooth'});
  const first=grid.querySelector('[data-final-open]:not(.hidden)');
  if(first){first.setAttribute('tabindex','-1');first.focus({preventScroll:true});}
}
async function openFinalVolume(volume, category=activePreset) {
  // 名前付きターゲットにして同じタブを使い回す。'_blank' だと開くたびにタブが増え、
  // どれが今見ているPDFなのか分からなくなる。
  let blank=null;try{blank=window.open('about:blank','reportbinder-pdf');}catch{}if(blank){try{blank.opener=null;}catch{}}
  try{const custom=!activePackIsBuiltIn(),path=custom?'/api/v2/outputs/file':'/api/final/file',body=custom?{packId:activePackId,targetId:targetIdFromVolume(volume)}:{volume,category};const objectUrl=await fetchPdfObjectUrl(path,body);if(blank&&!blank.closed)blank.location.href=objectUrl;else window.open(objectUrl,'reportbinder-pdf');
    // PDFは別タブで開く。戻り方が分からず迷う人がいるため、こちら側に案内を残す。
    // 自動では消さない(利用者は別タブへ行っており、戻ってきたときに読めないと意味がない)。
    showMessage('ok','別のタブでPDFを開きました','確認が終わったら、ブラウザのタブを切り替えてこの画面（ReportBinder）に戻ってください。',null,[],0);}
  catch(e){if(blank){try{blank.close();}catch{}}showMessage('danger','PDFを開けません',userFriendlyError(e.message),e.detail||e.stack||e.message);}
}
// 別タブのPDFは見るだけで、掴んで持ち出せない。メールに添付する・共有フォルダーへ
// 置くには実体が要るので、保存先のフォルダーをエクスプローラーで開いて選択状態にする。
async function revealFinalVolume(volume, trigger=null) {
  await runBusy(trigger,async()=>{
    const custom=!activePackIsBuiltIn();
    await api('/api/v2/outputs/reveal',{method:'POST',body:custom?{packId:activePackId,targetId:targetIdFromVolume(volume)}:{volume,category:activePreset}});
    showMessage('ok','保存フォルダーを開きました','エクスプローラーでPDFが選択された状態になっています。そこからメールに添付したり、共有フォルダーへコピーしたりできます。');
  });
}


function pathElementValue(id) {
  const el=$(id);if(!el)return '';return String(('value' in el?el.value:el.textContent)||'').trim().replace(/^—$/,'');
}
function setPathElementValue(id,value) {
  const el=$(id);if(!el)return;if('value' in el)el.value=value||'';else el.textContent=value||'—';
}
async function applyDefaultChildPaths(force=false) {
  const sub = pathElementValue('submissionDir');
  if (!sub) return;
  try {
    const result=await api('/api/paths/defaults',{method:'POST',body:{submissionDir:sub}});
    const next=result?.paths||{};
    if(force||!pathElementValue('dataDir'))setPathElementValue('dataDir',next.dataDir||'');
    if(force||!pathElementValue('outputDir'))setPathElementValue('outputDir',next.outputDir||'');
    lastSubmissionDefaultBase=sub;
  } catch {}
}
// フォルダー名をそのまま一式の名前にする。名前を聞くために手を止めさせない（あとで変えられる）。
function packNameFromFolder(folder){
  const path=String(folder||'').replace(/[\\/]+$/,''),name=path.split(/[\\/]/).pop()||'';
  return (/^[A-Za-z]:$/.test(name)||!name?'提出資料':name).slice(0,120);
}
async function ensurePackForCurrentFolder(){
  if(activePackRecord())return activePackRecord();
  const usable=asArray(state?.packs).find(pack=>pack?.workflowAvailable&&!pack?.archived);
  if(usable){await applyPresetSelection(String(usable.packId));return activePackRecord();}
  const response=await api('/api/v2/packs',{method:'POST',body:{displayName:packNameFromFolder(state?.paths?.submissionDir),templateId:'builtin-generic-department-pack'}});
  await refreshPacksAfterMutation();
  if(response?.result?.packId)await applyPresetSelection(String(response.result.packId));
  return activePackRecord();
}
// フォルダーを選んだあとの続き。一式を用意して、そのままステップ1の原稿一覧を見せる。
async function continueFirstRunAfterFolderSelection(){
  await ensurePackForCurrentFolder();
  setActiveView('excel');
  if(!availableFiles.length)await loadFilesSilently();
  renderAll();
  const count=visibleUnregisteredFiles(availableFiles).length,pack=activePackRecord();
  showMessage(count?'ok':'warn',count?`資料が ${count}件見つかりました`:'取り込める資料が見つかりません',
    count?'取り込む資料を確かめて、「選んだ資料を取り込んでPDF化する」を押してください。':'フォルダーの直下にExcel・Word・PowerPoint・PDFを入れて「フォルダー内を再確認」を押すか、「フォルダーを変更」で選び直してください。',null,
    pack?[{label:`一式の名前「${String(pack.displayName||'')}」を変える`,handler:()=>openPackEditor('rename',String(pack.packId||''))}]:[],count?9000:0);
}
// 新しいサーバーは、フォルダー選択と一式の用意を1回で済ませる。無ければ従来のAPIで選び、
// 一式は continueFirstRunAfterFolderSelection() が用意する。
async function quickStartFolder(){
  const initialDir=state?.paths?.submissionDir||'';
  try{return await api('/api/v2/quick-start-folder',{method:'POST',body:{openDialog:true,autoCreatePack:true,initialDir}});}
  catch(error){if(!isUnknownApiRoute(error))throw error;}
  return await api('/api/submission/select-and-start',{method:'POST',body:{initialDir}});
}
async function chooseSubmissionFolder(btn) {
  if (folderPickerBusy) return;
  if(renderJobActive||activeFinalJobId){showMessage('warn','PDFを作成中はフォルダーを変えられません','作成が終わるか、「中止」を押してから変更してください。');return;}
  const replacingExistingFolder=configured()&&(!!activePackRecord()||asArray(state?.packs).length>0);
  const previousFolder=String(state?.paths?.submissionDir||'');
  // 原稿フォルダーを変えると、作業データ領域ごと別のワークスペースに切り替わる。
  // 登録済みの原稿も作った一式も画面から消えるため、押した瞬間に実行してはいけない。
  if (replacingExistingFolder) {
    const packCount=asArray(state?.packs).filter(pack=>!pack?.archived).length;
    const sourceCount=asArray(state?.structure?.workbooks).length;
    const accepted=await confirmAction({
      title:'資料フォルダーを変更しますか？',
      message:`いま表示している原稿 ${sourceCount}件と一式 ${packCount}件は、この画面から見えなくなります。`,
      detail:`現在のフォルダー：${previousFolder||'(未設定)'}\n\n作業内容が消えるわけではありません。元に戻すには、このフォルダーをもう一度選び直してください。`,
      confirmLabel:'変更する',
      danger:true
    });
    if(!accepted)return;
  }
  folderPickerBusy = true;
  const old = btn?.innerHTML;
  if (btn) { btn.disabled = true; btn.textContent = 'フォルダーを選ぶ画面を開いています'; }
  showMessage('', '資料フォルダーを選んでください', 'フォルダーを選ぶ画面が開きます。見えないときは、この画面のうしろを確かめてください。',null,[],0);
  try {
    await sleep(40); // Let the button/message repaint before the local server opens the native dialog.
    const data = await quickStartFolder();
    if (data.cancelled || data.result?.cancelled) {
      hideMessage();
      return;
    }
    // 応答の state が画面用の形（workbooks つき）でなければ、正規の状態を取り直す。
    const nextState = Array.isArray(data.state?.structure?.workbooks) ? data.state : (await api('/api/state'));
    await replaceStatePayload(nextState);
    availableFiles = asArray(data.files || []);
    availableFilesScannedAt = String(data.scannedAt || '');
    seenFileScope='';selectedFiles.clear();
    selectedWorkbooks.clear();
    selectedPages.clear();
    lastFileRangeAnchor = '';
    lastWorkbookRangeAnchor = '';
    lastPageRangeAnchor = '';
    packAdminPacks = [];
    renderAll();
    await loadFilesSilently();
    await continueFirstRunAfterFolderSelection();
    if (replacingExistingFolder) {
      // 旧パスを残さないと、戻りたくなったときに選び直す先が分からなくなる。
      // 画面のパス表示は既に新しい値へ上書きされている。
      showMessage('ok', '資料フォルダーを変更しました', `新しいフォルダーの資料 ${visibleUnregisteredFiles(availableFiles).length}件を確認しました。`,
        previousFolder?`前のフォルダー：${previousFolder}`:null,
        previousFolder?[{label:'前のフォルダーに戻す',handler:()=>restorePreviousSubmissionFolder(previousFolder)}]:[], 0);
    }
  } catch(e) {
    showMessage('danger', '資料フォルダーを選べませんでした', `${userFriendlyError(e.message)}`, e.detail || e.stack || e.message,
      [{label:'もう一度選ぶ',primary:true,handler:()=>chooseSubmissionFolder(btn)},{label:'場所を入力する',view:'excel',handler:()=>{document.querySelector('.source-folder-options')?.setAttribute('open','');$('submissionDir')?.focus();}}]);
  } finally {
    folderPickerBusy = false;
    if (btn) { btn.disabled = false; btn.innerHTML = old; }
  }
}

// Kept for compatibility with older local pages; the current UX uses chooseSubmissionFolder().
// 変更直後に「やっぱり戻したい」を1操作で満たす。ネイティブのフォルダー選択画面から
// 元のパスを探し直させると、パス表示が既に上書きされているため到達できない。
async function restorePreviousSubmissionFolder(previousFolder) {
  const target=String(previousFolder||'').trim();
  if(!target)return;
  try{
    await api('/api/paths', {method:'POST', body:{submissionDir:target, dataDir:'', outputDir:''}});
    await refresh();
    await loadFiles(null);
    seenFileScope='';selectedFiles.clear();selectedWorkbooks.clear();selectedPages.clear();
    lastFileRangeAnchor='';lastWorkbookRangeAnchor='';lastPageRangeAnchor='';
    renderAll();
    showMessage('ok','前の資料フォルダーに戻しました',target);
  }catch(e){
    showMessage('danger','前のフォルダーに戻せません',userFriendlyError(e.message),e.detail||e.stack||e.message);
  }
}
function setSubmissionPathError(text){
  const box=$('submissionDir-error'),input=$('submissionDir');if(!box||!input)return;
  box.textContent=text;box.hidden=!text;
  if(text){input.setAttribute('aria-invalid','true');input.closest('details')?.setAttribute('open','');input.focus();}else input.removeAttribute('aria-invalid');
}
async function savePaths(btn) {
  const submissionDir = pathElementValue('submissionDir').trim();
  if (!submissionDir) {
    setSubmissionPathError('資料フォルダーの場所を入力してください。');
    return;
  }
  const body = { submissionDir, dataDir: pathElementValue('dataDir'), outputDir: pathElementValue('outputDir') };
  await runBusy(btn, async () => {
    try{await api('/api/paths', {method:'POST', body});}
    catch(error){
      // 入力した場所の間違いは、入力欄の直下だけに出す。通信断は全体のエラーとして扱う。
      if(!Number(error?.status||0))throw error;
      hideMessage();
      setSubmissionPathError(splitTechnicalDetail(userFriendlyError(error.message)).main);return;
    }
    setSubmissionPathError('');
    seenFileScope='';selectedFiles.clear();selectedWorkbooks.clear();selectedPages.clear();packAdminPacks=[];
    await refresh();
    await loadFiles(null);
    await continueFirstRunAfterFolderSelection();
    document.querySelector('.source-folder-options')?.removeAttribute('open');
  });
}
// 控え(アーカイブ)の作成に失敗したことをサーバーは archiveError で返していたが、
// どこからも読まれておらず画面に一切出ていなかった。控えは、出力の元になった原稿の
// 版を後日の掃除から守る仕組みと同じ経路にあるため、黙って落とすと後から追えなくなる。
function showBuildArchiveWarning(job) {
  const failed=asArray(job?.built).filter(item=>String(item?.archiveError||'').trim());
  if(!failed.length)return;
  const detail=String(failed[0].archiveError||'');
  setTimeout(()=>showMessage('warn','提出用PDFは出力しましたが、控えを保存できませんでした',`${detail} 提出用PDF自体は保存されています。出力フォルダーの空き容量とアクセス権を確認してから、もう一度出力してください。`,failed,[],0),700);
}
// 作成中に原稿や入力が変わっても、出力は作成開始時点の内容で最後まで終わる。その出力先は
// サーバーが needs-rebuild と理由（changed-during-build）を残しているので、完了直後に知らせる。
function showChangedDuringBuildWarning(job) {
  const changed=asArray(job?.built).filter(item=>item&&item.inputChangedDuringBuild);
  if(!changed.length)return false;
  const names=changed.map(item=>outputFileName(item?.outputPdf)).filter(Boolean);
  setTimeout(()=>showMessage('warn','作成中に原稿が変わったので再出力が必要です',`${names.length?`${names.join('、')} は`:'出力したPDFは'}作成開始時点の内容で保存しました。最新の原稿で作り直すには、もう一度出力してください。`,changed,[{label:'提出用PDFを確認',handler:()=>{setActiveView('final');focusFinalOutputs();}}],0),900);
  return true;
}
function showPostBuildWarning(volume) {
  const after=volumeReadiness(volume),blockers=asArray(after.blockers);
  if(blockers.length){setTimeout(()=>showMessage('warn','提出用PDFは出力しましたが、追加対応が必要です',blockers[0]?.message||'変換PDFを作成し直してから、提出用PDFを再出力してください。',blockers,[{label:'原稿・変換PDFへ',view:'excel'}],0),900);}
  else if(String(after.displayState)==='needs-rebuild'){setTimeout(()=>showMessage('warn','提出用PDFの再出力が必要です','出力中に入力が変更されました。最新状態で再度出力してください。',after.staleReasons,[{label:'提出用PDFを確認',view:'final'}],0),900);}
}
async function buildVolume(volume, btn) {
  const ready=volumeReadiness(volume);if(asArray(ready.blockers).length){const guide=finalBlockerGuide(ready.blockers[0]);showMessage('warn',guide.cause,guide.fix);return;}
  const unassigned=unresolvedPageCount();
  if(unassigned){const accepted=await confirmAction({title:`出力先が決まっていない ${unassigned}ページを入れずに作りますか？`,message:'このまま作ると、提出用PDFに入りません。',detail:'入れるつもりのページがあれば「キャンセル」を押し、「2. 順番とページを整える」で出力先を決めてください。',confirmLabel:'入れずに作成する'});if(!accepted)return;}
  await runBusy(btn,async()=>{
    const job=await runFinalBuildJob([targetIdFromVolume(volume)]);
    if(!job)return;
    if(job.status==='cancelled'){showMessage('warn','提出用PDFの出力を中止しました',String(job.message||''),null,[],0);return;}
    if(job.status==='failed'||asArray(job.errors).length){
      showMessage('danger','提出用PDFを出力できませんでした',userFriendlyError(asArray(job.errors)[0]?.userError||asArray(job.errors)[0]?.error||job.message||''),job.errors,
        [{label:'動作環境を診断',primary:true,handler:()=>runSystemDiagnostics($('run-diagnostics-btn'))}]);
      return;
    }
    const built=asArray(job.built)[0];
    showMessage('ok',`${volumeLabel(volume)}の提出用PDFができました`,built?.outputPdf?`${String(built.outputPdf)} に保存しました。`:'出力フォルダーを確認してください。',built,[{label:'完成したPDFを開く',primary:true,handler:()=>openFinalVolume(volume,activePreset)},{label:'保存フォルダーを開く',handler:()=>revealFinalVolume(volume)}],0);
    // 控えの作成に失敗しても提出用PDF自体はできている。ただし黙って進むと、
    // 出力の元になった原稿の版がいつ消えたか誰にも分からなくなる。
    showBuildArchiveWarning(job);
    if(!showChangedDuringBuildWarning(job))showPostBuildWarning(volume);
  },false);
}

// 提出用PDFの出力はジョブとして走らせ、変換PDFと同じ進捗パネルで件数・段階・中止を出す。
// 単発awaitのままだと、数十秒のあいだ4秒で消えるトーストしか手掛かりがない。
async function runFinalBuildJob(targetIds){
  const ids=asArray(targetIds).map(id=>String(id||'')).filter(Boolean);
  if(!ids.length){showMessage('warn','出力先がありません','「2. 順番とページを整える」で、入れるページを選んでください。');return null;}
  // ページ構成の変更は非同期で送る。直後に出力を押すと、保存より先に出力が始まり
  // 変更前の構成でPDFができる。保存を待ち、保存できなかったら出力しない。
  if(!(await awaitPageMutationsIdle())){showMessage('warn','ページの並びを保存できなかったため出力していません','ページの並びを確認してから、もう一度出力してください。');return null;}
  const started=await api('/api/v2/outputs/build',{method:'POST',body:{packId:activePackId,targetIds:ids}});
  const jobId=String(started.job?.jobId||'');
  if(!jobId)throw new Error('提出用PDFの出力を開始できませんでした。もう一度作成ボタンを押してください。');
  activeFinalJobId=jobId;activeFinalCancelRequested=false;
  // 出力中は共有用フォルダーへのコピーを押せなくする（M-3）。置き換え途中のPDFや
  // 世代の違う本体と補足を発行しない。終わったら finally で戻す。
  renderVolumeLinks();
  updateFinalProgressPanel(started.job);
  try{
    let missingPolls=0;
    for(;;){
      await sleep(700);
      const polled=await api(`/api/v2/outputs/build/status?jobId=${encodeURIComponent(jobId)}`);
      const job=polled.job||{};
      // 状態ファイルの書き換えと読み取りが重なると、一時的に missing が返る。続いたときだけ打ち切る。
      if(String(job.status||'')==='missing'){
        if(++missingPolls<10)continue;
        throw new Error('提出用PDFの作成状況を確認できません。少し待ってから「最新状態を再確認」を押してください。');
      }
      missingPolls=0;
      updateFinalProgressPanel(job);
      if(['completed','completed-with-errors','failed','cancelled','missing'].includes(String(job.status||'')))
        {
          // Was: refresh() painted, then loadFinalReadiness() painted again a
          // network round trip later, with the progress panel still up and then
          // vanishing - three visual states in a row, seen as flicker.
          // 状態を取り直してから、force で出力前に始まった readiness 要求を捨てて最新を取る。
          await refresh({render:false});
          await loadFinalPanels({force:true, render:false});
          hideProgressPanel();
          renderAll();
          return job;
        }
    }
  } finally {
    activeFinalJobId='';activeFinalCancelRequested=false;
    hideProgressPanel();
    renderVolumeLinks();
  }
}
function updateFinalProgressPanel(job){
  if(!job)return;
  // 変換PDFの進捗パネルをそのまま使う。中止ボタンの宛先だけ出力ジョブへ切り替える。
  updateProgressPanel({
    status:String(job.status||'running'),
    percent:Number(job.percent||0),
    total:Number(job.total||0),
    completed:Number(job.completed||0),
    failed:Number(job.failed||0),
    message:String(job.message||''),
    currentWorkbookName:'',
    currentSheet:''
  });
  const title=$('progress-title');
  if(title)title.textContent=String(job.status||'')==='cancelled'?'提出用PDFの出力を中止しました'
    :String(job.status||'')==='completed'?'提出用PDFを出力しました'
    :(String(job.status||'')==='failed'||String(job.status||'')==='completed-with-errors')?'提出用PDFの出力を確認してください'
    :'提出用PDFを作成中';
  const cancel=$('progress-cancel');
  if(cancel){
    const terminal=['completed','completed-with-errors','failed','cancelled','missing'].includes(String(job.status||''));
    cancel.hidden=!activeFinalJobId||terminal;
    cancel.disabled=activeFinalCancelRequested;
    cancel.textContent=activeFinalCancelRequested?'中止を受け付けました':'出力を中止';
  }
}
async function cancelActiveFinalJob(){
  if(!activeFinalJobId||activeFinalCancelRequested)return;
  activeFinalCancelRequested=true;
  const cancel=$('progress-cancel');
  if(cancel){cancel.disabled=true;cancel.textContent='中止を受け付けました';}
  try{
    const response=await api('/api/v2/outputs/build/cancel',{method:'POST',body:{jobId:activeFinalJobId}});
    showMessage('warn','出力の中止を受け付けました',String(response.result?.message||'作成中の1冊は最後まで書き上げてから停止します。'),null,[],0);
  }catch(e){
    activeFinalCancelRequested=false;
    showMessage('danger','出力を中止できません',userFriendlyError(e.message),e.detail||e.stack||e.message);
  }
}

// ---- 共有用フォルダーへのコピーに変更点PDFを同梱する（includeChangeReports）----
// 付けられるのは「前回コピーした版 → 今の提出用PDF」の変更点PDFだけ（サーバーの report.attachable）。
// 既定では付けない（確認画面のチェックは最初は外してある）。チェックを付けたときだけ、
// まだ作っていなければ先に作ってからコピーする。コピーの処理の中では作らない（作成には時間が
// かかり、その間ずっと出力のロックを持つことになるため）。付けてよいかはコピーのときにサーバーが確かめ直す。
function publishChangeReportPlan(items){
  const ready=[],create=[];
  for(const item of asArray(items)){
    const changes=item?.changes;
    if(String(changes?.status||'')!=='ready'||!changes?.report?.attachable)continue;
    if(changes.report.publishable)ready.push(item);else create.push(item);
  }
  return {offer:ready.length+create.length>0,ready,create};
}
async function loadPublishChangeReportPlan(volumes){
  const packId=String(activePackId||''),items=[];
  for(const volume of asArray(volumes)){
    const targetId=targetIdFromVolume(volume);if(!targetId)continue;
    // 変更点を読めなくても、提出用PDFのコピーは今までどおりできる。
    try{items.push({volume,targetId,label:volumeLabel(volume),changes:(await api(packChangeRequestPath(packId,targetId)))?.changes||null});}catch{}
  }
  return publishChangeReportPlan(items);
}
// 確認画面。チェックは最初は外してあり、付けたときだけ変更点PDFを作る・同梱する。キャンセルなら null。付けられる変更点PDFが無ければ、今までどおり確認なしでコピーする。
async function confirmPublishChangeReports(plan,title){
  if(!plan?.offer)return {includeChangeReports:false};
  const names=[...plan.ready,...plan.create].map(item=>item.label).join('、');
  const createNames=plan.create.map(item=>item.label).join('、');
  const accepted=await confirmAction({
    title,
    message:'共有用フォルダーに発行フォルダーを作り、提出用PDFをコピーします。',
    detail:`変更点PDF（前回コピーしたときからの変更点をまとめた確認用のPDF。提出物ではありません）を、提出用PDFと同じ発行フォルダーに入れられます。対象：${names}`+(createNames?`\nチェックを付けると、まだ作っていない${createNames}の変更点PDFを先に作ってからコピーします。`:''),
    confirmLabel:'コピーする',
    check:{label:'変更点PDFもいっしょにコピーする',checked:false,confirmLabelChecked:createNames?'変更点PDFを作ってからコピーする':'コピーする'}
  });
  if(!accepted)return null;
  return {includeChangeReports:confirmCheckState()};
}
async function runPackChangeReportJob(body,onProgress=null){
  let job=(await api('/api/v2/outputs/changes/report',{method:'POST',body}))?.job||{};
  const jobId=String(job.jobId||'');
  while(jobId&&!PACK_CHANGE_REPORT_TERMINAL.includes(String(job.status||''))){
    if(onProgress)onProgress(job);
    await sleep(1000);
    job=(await api(`/api/v2/outputs/changes/report/status?jobId=${encodeURIComponent(jobId)}`))?.job||{};
  }
  return job;
}
// まだ作っていない変更点PDFを作る。作れなかった出力先を返す（1つでもあればコピーしない）。
async function createPublishChangeReports(plan){
  const failed=[];
  for(const item of asArray(plan?.create)){
    const body=packChangeReportBody(item.changes,activePackId,item.targetId);
    if(!body){failed.push({label:item.label,message:'比べる2つの版が分かりません。'});continue;}
    try{
      // 画面の「変更点をPDFにする」と同じく、先に「くわしく見る」の結果を集めて送る。
      let details=[];
      try{details=await collectPackChangeReportDetails(item.changes,({done,total})=>{if(total)showMessage('','変更点PDFを作っています',`${item.label}の変更点PDF：変わったページを比べています（${done} / ${total}ページ）`,null,[],0);})||[];}catch{details=[];}
      const job=await runPackChangeReportJob({...body,details},progress=>showMessage('','変更点PDFを作っています',`${item.label}の変更点PDF：${String(progress?.message||'')}（${Math.max(0,Math.min(100,Number(progress?.percent||0)))}%）`,null,[],0));
      if(String(job?.status||'')!=='completed')failed.push({label:item.label,message:String(job?.message||'変更点PDFを作れませんでした。')});
    }catch(e){failed.push({label:item.label,message:userFriendlyError(e.message)});}
  }
  return failed;
}
// コピーの通知に添える、変更点PDFの結果。はじめての出力先など、付けないのが当たり前のものは書かない。
function publishChangeReportNote(result,requested){
  if(!requested)return '';
  const quiet=['not-published','same-as-published','no-build'];
  const lines=[];
  const attached=asArray(result?.changeReports).map(r=>String(r?.fileName||'')).filter(Boolean);
  if(attached.length)lines.push(`変更点PDF（${attached.join('、')}）もいっしょにコピーしました。`);
  for(const skipped of asArray(result?.changeReportsSkipped)){
    if(quiet.includes(String(skipped?.reason||'')))continue;
    lines.push(`${String(skipped?.targetName||skipped?.targetId||'')}の変更点PDFは付けていません：${String(skipped?.message||'')}`);
  }
  return lines.length?`\n${lines.join('\n')}`:'';
}
// 確認と、必要なら変更点PDFの作成。コピーしないときは null。
async function preparePublishChangeReports(volumes,title){
  const plan=await loadPublishChangeReportPlan(volumes);
  const choice=await confirmPublishChangeReports(plan,title);
  if(!choice)return null;
  if(choice.includeChangeReports&&plan.create.length){
    const failed=await createPublishChangeReports(plan);
    if(failed.length){
      showMessage('warn','変更点PDFを作れなかったため、コピーしていません',`${failed.map(f=>`${f.label}：${f.message}`).join('\n')}\n変更点PDFを付けずにコピーするときは、「変更点PDFもいっしょにコピーする」のチェックを外してください。`,null,[],0);
      return null;
    }
  }
  return choice;
}

async function publishFinalVolume(volume,btn) {
  await runBusy(btn,async()=>{
    if(activeFinalJobId){showMessage('warn','提出用PDFを出力中です','出力が終わってから、もう一度共有用フォルダーにコピーしてください。');return;}
    if(!(await awaitPageMutationsIdle())){showMessage('warn','ページの並びを保存できなかったためコピーしていません','ページの並びを確認してから、もう一度コピーしてください。');return;}
    const custom=!activePackIsBuiltIn();
    let includeChangeReports=false;
    if(custom){
      const choice=await preparePublishChangeReports([volume],`${volumeLabel(volume)}PDFを共有用フォルダーにコピーしますか？`);
      if(!choice)return;
      includeChangeReports=!!choice.includeChangeReports;
    }
    const response=await api(custom?'/api/v2/outputs/publish':'/api/final/publish',{method:'POST',body:custom?{packId:activePackId,targetId:targetIdFromVolume(volume),includeChangeReports}:{volume,category:activePreset}});
    const result=response.result||{};
    // 発行フォルダー名だけでは、どのドライブのどこに出来たのか画面から辿れない。
    // 第4引数の detail は danger 以外では描かれないので、そこに載せても出ない。
    // sharedPath はサーバーが返しているので、ローカル出力の通知と同じ形に揃える。
    showMessage('ok',`${volumeLabel(volume)}PDFを共有用フォルダーにコピーしました`,
      (result.sharedPath
        ?`${String(result.sharedPath)} に保存しました。`
        :`${result.folderName||'発行フォルダー'} に ${result.fileName||'PDF'} を保存しました。`)+publishChangeReportNote(result,includeChangeReports),
      result,[],0);
  });
}

// 本体・補足を別々にコピーすると、共有側に発行フォルダーが2つできて受け取る側が
// 組み合わせを取り違える。ページの入っている出力先をすべて1つのフォルダーへ入れる。
async function publishAllFinalVolumes(btn) {
  await runBusy(btn,async()=>{
    if(activeFinalJobId){showMessage('warn','提出用PDFを出力中です','出力が終わってから、もう一度共有用フォルダーにコピーしてください。');return;}
    if(!(await awaitPageMutationsIdle())){showMessage('warn','ページの並びを保存できなかったためコピーしていません','ページの並びを確認してから、もう一度コピーしてください。');return;}
    // サーバーがまとめてコピーするのは、ページの入っている出力先だけ。
    const volumes=activePackIsBuiltIn()?[]:activeTargetDefinitions().map(target=>targetVolume(target.targetId)).filter(volume=>targetItemCount(volumeReadiness(volume))>0);
    const choice=await preparePublishChangeReports(volumes,'提出用PDFをまとめて共有用フォルダーにコピーしますか？');
    if(!choice)return;
    const includeChangeReports=!!choice.includeChangeReports;
    const response=await api('/api/v2/outputs/publish-all',{method:'POST',body:{packId:activePackId,includeChangeReports}});
    const result=response.result||{};
    const names=asArray(result.files).map(file=>String(file?.fileName||'')).filter(Boolean);
    showMessage('ok','提出用PDFをまとめて共有用フォルダーにコピーしました',
      (result.sharedFolder
        ?`${String(result.sharedFolder)} に ${names.join('、')||'PDF'} を保存しました。`
        :`${result.folderName||'発行フォルダー'} に ${names.join('、')||'PDF'} を保存しました。`)+publishChangeReportNote(result,includeChangeReports),
      result,[],0);
  });
}

async function buildAllVolumes(btn) {
  const unassigned=unresolvedPageCount();
  // Match buildVolume: the per-target button lets you confirm and go ahead, so
  // refusing outright here made two adjacent buttons disagree about the rule.
  if(unassigned){
    const accepted=await confirmAction({title:`出力先が決まっていない ${unassigned}ページを入れずに作りますか？`,message:'このまま作ると、提出用PDFに入りません。',detail:'「キャンセル」を押すと、出力先を決める画面へ戻ります。',confirmLabel:'入れずに作成する'});
    if(!accepted){setActiveView('pages');return;}
  }
  // V5: 本体だけ成功する状態を作らないよう、組み込みパックの一括出力はサーバー側の
  // 準トランザクションAPIを1回だけ呼ぶ。ジョブ化してもその分岐はサーバー側で維持している。
  await runBusy(btn, async () => {
    const job=await runFinalBuildJob(activeTargetDefinitions().map(target=>String(target.targetId)));
    if(!job)return;
    if(job.status==='cancelled'){showMessage('warn','提出用PDFの出力を中止しました',String(job.message||''),null,[],0);return;}
    const built=asArray(job.built),skipped=asArray(job.skipped),errors=asArray(job.errors);
    if(errors.length){
      showMessage('danger','提出用PDFを出力できませんでした',userFriendlyError(errors[0]?.userError||errors[0]?.error||job.message||''),errors,
        [{label:'動作環境を診断',primary:true,handler:()=>runSystemDiagnostics($('run-diagnostics-btn'))}]);
      return;
    }
    if (built.length) {
      // The old action was {view:'final'} with no handler. You are already on the
      // final screen when you press 出力, so it navigated to where you stood and
      // looked like a dead button. Open the PDF instead.
      const openable=built.filter(item=>item&&item.volume);
      const names=built.map(item=>outputFileName(item?.outputPdf)).filter(Boolean);
      const detailText=names.length?`${names.join('、')} を保存しました。`:`${built.length}件を出力しました。`;
      const actions=openable.length===1
        ? [{label:'完成したPDFを開く',primary:true,handler:()=>openFinalVolume(String(openable[0].volume))}]
        : [{label:'できたPDFを確かめる',primary:true,handler:()=>{setActiveView('final');focusFinalOutputs();}}];
      showMessage('ok','提出用PDFができました', detailText, {built, skipped}, actions, 0);
      showBuildArchiveWarning(job);
      showChangedDuringBuildWarning(job);
    } else {
      showMessage('warn','出力対象がありません','「2. 順番とページを整える」で、入れるページを選んでください。');
    }
  }, false);
}


async function runBusy(btn, fn, showProcessing=true) {
  // Disabling the focused button hands focus to <body>, and most of these
  // handlers re-render their own button, so remember the id and put focus back
  // rather than dumping keyboard users at the top of the page after every action.
  const btnId=btn?.id||'';
  const hadFocus=!!btn&&document.activeElement===btn;
  if(btn){btn.disabled=true;btn.classList.add('busy');btn.setAttribute('aria-busy','true');}
  if(showProcessing)showMessage('working','処理中です','完了すると画面が更新されます。',null,[],0);
  // ほぼ全ての操作の失敗がここに落ちる。以前はボタンが1つも無く、
  // 「押してはいけないものを押したのか」と考えて手が止まっていた。
  // 少なくとも「もう一度試す」と、原因を調べる入口は常に出す。
  try{await fn();}catch(e){
    hideProgressPanel();
    const actions=[{label:'もう一度試す',primary:true,handler:()=>runBusy((btnId&&$(btnId))||btn,fn,showProcessing)},
                   {label:'動作環境を診断',handler:()=>runSystemDiagnostics($('run-diagnostics-btn'))}];
    showMessage('danger','処理できませんでした',userFriendlyError(e.message),e.detail||e.stack||e.message,actions,0);
  }
  finally{
    if($('notice')?.classList.contains('working'))hideMessage();
    const back=(btnId&&$(btnId))||btn;
    if(back){back.disabled=false;back.classList.remove('busy');back.removeAttribute('aria-busy');}
    if(hadFocus&&back&&back.isConnected&&document.activeElement===document.body)back.focus({preventScroll:true});
  }
}


// ハートビートの失敗を黙って捨てると、画面は正常に見えたまま、次にボタンを押した
// 瞬間に初めて壊れたと分かる。続けて落ちたらサーバーは居ないと判断して知らせる。
// 1回だけの失敗では出さない（一時的な取りこぼしで驚かせないため）。
let heartbeatFailures = 0;
async function sendHeartbeat() {
  try {
    await api('/api/heartbeat', {method:'POST', body:{clientId}, keepalive:true});
    heartbeatFailures = 0;
  } catch {
    heartbeatFailures++;
    if (heartbeatFailures === 3) showServerGoneScreen();
  }
}
function showServerGoneScreen() {
  const screen=$('shutdown-screen');
  // 利用者が自分で終了した場合は既に出ている。その文言（作業内容は保存されています）を
  // 上書きしない。押した本人にとっては事故ではないため。
  if(!screen || !screen.classList.contains('hidden')) return;
  setTextIfChanged($('shutdown-title'), 'ReportBinderが終了しました');
  setTextIfChanged($('shutdown-detail'), SERVER_GONE_MESSAGE);
  screen.classList.remove('hidden');
  screen.focus();
}
function notifyClientClosing() {
  try {
    const payload = new Blob([JSON.stringify({clientId})], {type:'application/json'});
    navigator.sendBeacon(`/api/client/close?token=${encodeURIComponent(token)}`, payload);
  } catch { try { fetch(`/api/client/close?token=${encodeURIComponent(token)}`, {method:'POST', body:'{}', keepalive:true}); } catch {} }
}
function startLifecycle() {
  sendHeartbeat();
  setInterval(sendHeartbeat, 15000);
  // Do not stop the local server just because a browser tab is closed or refreshed.
  // Long PDF creation jobs should keep running; the server exits later after idle timeout.
}

function bind(id, event, handler) {
  const el = $(id);
  if (el) el.addEventListener(event, handler);
}

document.querySelectorAll('[data-view-nav]').forEach(btn=>btn.addEventListener('click',()=>{
  if(btn.classList.contains('nav-locked')){explainPackRequired();return;}
  setActiveView(btn.dataset.viewNav);
}));
bind('pages-next-final','click',()=>setActiveView('final'));
document.querySelectorAll('[data-view-shortcut]').forEach(btn=>btn.addEventListener('click',()=>setActiveView(btn.dataset.viewShortcut)));
setActiveView(activeView,{noScroll:true,instant:true});
$('relink-all-btn')?.addEventListener('click',event=>openRelinkBulkDialog(event.currentTarget));
$('relink-bulk-cancel')?.addEventListener('click',closeRelinkBulkDialog);
$('relink-bulk-accept')?.addEventListener('click',event=>submitRelinkBulk(event.currentTarget));
$('relink-bulk-modal')?.addEventListener('keydown',event=>{if(event.key==='Escape'){event.preventDefault();closeRelinkBulkDialog();}});
$('relink-cancel')?.addEventListener('click',closeRelinkDialog);
$('relink-accept')?.addEventListener('click',event=>submitRelink(event.currentTarget));
$('relink-modal')?.addEventListener('keydown',event=>{if(event.key==='Escape'){event.preventDefault();closeRelinkDialog();}});
$('pack-output-pattern')?.addEventListener('input',()=>markUnsavedField('pack-output-pattern'));
const fileFilterInput=$('file-filter');if(fileFilterInput)fileFilterInput.addEventListener('input',()=>{fileFilterText=fileFilterInput.value||'';renderFileList(availableFiles);});
bind('dashboard-action-btn','click',async()=>{const action=$('dashboard-action-btn')?.dataset.dashboardAction||'excel';if(action==='folder'){await chooseSubmissionFolder($('dashboard-action-btn'));}else if(action==='render'){setActiveView('excel');await renderUpdated($('render-selected-btn'));}else setActiveView(action==='pages'?'pages':action==='final'?'final':'excel');});
bind('notice-close','click',hideMessage);bind('error-close','click',()=>hideErrorPanel(true));bind('scan-btn','click',()=>scanAndRefresh($('scan-btn')));
bind('app-load-retry','click',()=>loadInitialAppState($('app-load-retry')));
bind('progress-cancel','click',()=>{if(activeFinalJobId)return void cancelActiveFinalJob();void cancelActiveRenderJob();});
bind('run-diagnostics-btn','click',()=>runSystemDiagnostics($('run-diagnostics-btn')));
bind('template-add-target','click',()=>{const requirements=collectTemplateRequirements(),destination=String($('template-new-destination')?.value||'unassigned');renderTemplateTargets([...collectTemplateTargets(),newTemplateTarget()],false);renderTemplateDestinationOptions(destination);renderTemplateRequirements(requirements,false);});
bind('pack-progress-attention-only','change',event=>{packProgressAttentionOnly=!!event.target.checked;renderPackProgressDashboard();});
bind('confirm-cancel','click',()=>closeConfirmModal(false));bind('confirm-accept','click',()=>closeConfirmModal(true));const confirmModal=$('confirm-modal');if(confirmModal)confirmModal.addEventListener('click',e=>{if(e.target===confirmModal)closeConfirmModal(false);});
bind('pack-menu-button','click',()=>togglePackMenu());bind('create-pack-btn','click',()=>openPackEditor('create'));bind('manage-pack-templates-btn','click',openTemplateManager);bind('toggle-archived-packs','click',()=>{archivedPacksExpanded=!archivedPacksExpanded;renderPackSwitcher();});
const packMenu=$('pack-menu');if(packMenu)packMenu.addEventListener('click',handlePackMenuAction);
bind('pack-editor-cancel','click',()=>closePackEditor());bind('pack-editor-template','change',updatePackTemplateDescription);const packEditorForm=$('pack-editor-form');if(packEditorForm)packEditorForm.addEventListener('submit',event=>{event.preventDefault();void submitPackEditor($('pack-editor-save'));});const packEditorModal=$('pack-editor-modal');if(packEditorModal)packEditorModal.addEventListener('click',event=>{if(event.target===packEditorModal)closePackEditor();});
bind('template-manager-cancel','click',()=>closeTemplateManager());bind('template-manager-select','change',populateTemplateManager);bind('template-add-requirement','click',()=>renderTemplateRequirements([...collectTemplateRequirements(),newTemplateRequirement()],false));bind('template-manager-delete','click',()=>deleteManagedTemplate($('template-manager-delete')));bind('template-manager-duplicate','click',()=>duplicateManagedTemplate($('template-manager-duplicate')));bind('template-manager-export','click',exportManagedTemplate);bind('template-manager-import','click',()=>$('template-manager-import-file')?.click());bind('template-manager-import-file','change',event=>importManagedTemplateFile(event.target.files?.[0],event.target));const templateManagerForm=$('template-manager-form');if(templateManagerForm)templateManagerForm.addEventListener('submit',event=>{event.preventDefault();void submitTemplateManager($('template-manager-save'));});const templateManagerModal=$('template-manager-modal');if(templateManagerModal)templateManagerModal.addEventListener('click',event=>{if(event.target===templateManagerModal)closeTemplateManager();});
document.addEventListener('click',event=>{if(!$('pack-menu')?.classList.contains('hidden')&&!event.target.closest('.pack-select-wrap'))closePackMenu();if(!$('app-menu-popover')?.classList.contains('hidden')&&!event.target.closest('.app-menu-wrap'))closeAppMenu();});
bind('use-submission-path-btn','click',()=>savePaths($('use-submission-path-btn')));bind('submissionDir','input',()=>setSubmissionPathError(''));bind('submissionDir','keydown',event=>{if(event.key==='Enter'){event.preventDefault();savePaths($('use-submission-path-btn'));}});
bind('clear-selected-files-btn','click',clearVisibleFilesSelection);bind('clear-selected-workbooks-btn','click',clearWorkbookSelection);bind('select-all-visible-pages-btn','click',selectAllActivePages);bind('clear-selected-pages-btn','click',clearActivePageSelection);
bind('page-view-thumbnail-btn','click',()=>setPageBoardView('thumbnail'));bind('page-view-detail-btn','click',()=>setPageBoardView('detail'));bind('page-view-spread-btn','click',()=>setPageBoardView('spread'));bind('page-view-pdf-btn','click',()=>setPageBoardView('pdf'));
// 横パネル: トグルは sessionStorage に保存する。狭い画面（1100px 未満）では出さず、広がれば戻す。
bind('page-pdf-pane-toggle','click',()=>setPdfImagePaneEnabled(!pdfImagePaneEnabled));attachPdfImagePaneEvents();window.matchMedia?.(`(min-width: ${PDF_IMAGE_PANE_MIN_WIDTH}px)`)?.addEventListener?.('change',()=>syncPdfImagePaneControls());syncPdfImagePaneControls();
bind('page-layout-undo-btn','click',()=>undoLastPageLayout($('page-layout-undo-btn')));bind('page-layout-redo-btn','click',()=>redoLastPageLayout($('page-layout-redo-btn')));bind('page-layout-revisions-btn','click',()=>openPageLayoutRevisions());
bind('page-layout-revisions-refresh','click',()=>loadLayoutSnapshots());bind('page-layout-revisions-close','click',()=>closePageLayoutRevisions());const pageLayoutRevisionsModal=$('page-layout-revisions-modal');if(pageLayoutRevisionsModal)pageLayoutRevisionsModal.addEventListener('click',event=>{if(event.target===pageLayoutRevisionsModal)closePageLayoutRevisions();});
const pageSearchInput=$('page-search-input'),pageSearchClear=$('page-search-clear');
// 1打鍵ごとに盤面を作り直すと、6文字入力で完全な破棄・再構築が6回走る。
// preparePageThumbnails がそのたびに描画キューを捨てるため、進行中のPDF描画も
// 打鍵のたびに破棄・再実行されていた。入力が落ち着いてから1回だけ描画する。
let pageSearchDebounceTimer=null;
if(pageSearchInput)pageSearchInput.addEventListener('input',()=>{
  pageFilterText=String(pageSearchInput.value||'');
  pageSearchClear?.classList.toggle('hidden',!pageFilterText);
  if(pageSearchDebounceTimer)clearTimeout(pageSearchDebounceTimer);
  pageSearchDebounceTimer=setTimeout(()=>{
    pageSearchDebounceTimer=null;
    // Keep the selection: renderPages() already drops ids that no longer exist,
    // and clearing here threw away work every time a filter character was typed.
    lastPageRangeAnchor='';lastPageBoardRenderSignature='';renderPages();
  },180);
});
if(pageSearchClear)pageSearchClear.addEventListener('click',()=>{pageFilterText='';if(pageSearchInput){pageSearchInput.value='';pageSearchInput.focus();}pageSearchClear.classList.add('hidden');lastPageRangeAnchor='';lastPageBoardRenderSignature='';renderPages();});
const pageThumbnailSizeInput=$('page-thumbnail-size');if(pageThumbnailSizeInput){pageThumbnailSizeInput.value=String(pageThumbnailSize);pageThumbnailSizeInput.addEventListener('input',()=>applyPageThumbnailSize(pageThumbnailSizeInput.value));pageThumbnailSizeInput.addEventListener('change',()=>{try{sessionStorage.setItem('ReportBinderPageThumbnailSize',String(pageThumbnailSize));}catch{}});}
bind('bulk-none-btn','click',()=>moveSelectedPagesToVolume('none',$('bulk-none-btn')));
bind('spread-move-btn','click',()=>openSpreadMoveDialog([...selectedPages],{returnFocus:$('spread-move-btn')}));
bind('preview-move-position','click',()=>openSpreadMoveFromPreview());
bind('spread-move-cancel','click',()=>closeSpreadMoveDialog());
bind('spread-move-accept','click',()=>confirmSpreadMove());
bind('spread-move-target','change',event=>{if(!spreadMoveSession)return;spreadMoveSession.target=String(event.target.value||'');spreadMoveSession.position='end';void runSpreadMovePreview();});
bind('spread-move-position','change',event=>{if(!spreadMoveSession)return;const value=String(event.target.value||'end');spreadMoveSession.position=value==='end'?'end':Number(value);void runSpreadMovePreview();});
bind('spread-move-changed-only','change',event=>{if(!spreadMoveSession)return;spreadMoveSession.changedOnly=!!event.target.checked;renderSpreadMoveDialog();});
const spreadMoveModal=$('spread-move-modal');if(spreadMoveModal)spreadMoveModal.addEventListener('click',event=>{if(event.target===spreadMoveModal){closeSpreadMoveDialog();return;}const pane=event.target.closest('[data-spread-move-pane]');if(pane&&spreadMoveSession){spreadMoveSession.pane=String(pane.dataset.spreadMovePane||'after');renderSpreadMoveDialog();return;}if(event.target.closest('[data-spread-move-reload]'))void reloadSpreadMoveBase();});
bind('register-selected-btn','click',()=>registerSelected($('register-selected-btn')));bind('unregister-selected-btn','click',()=>unregisterSelected($('unregister-selected-btn')));bind('render-selected-btn','click',()=>renderSelectedWorkbooks($('render-selected-btn')));bind('render-all-btn','click',()=>renderAllWorkbooks($('render-all-btn')));bind('sort-by-sheet-btn','click',()=>sortPagesByNumericSheet($('sort-by-sheet-btn')));bind('collect-numeric-sheets-btn','click',()=>collectNumericSheets($('collect-numeric-sheets-btn')));
bind('build-all-btn','click',()=>buildAllVolumes($('build-all-btn')));
bind('publish-all-btn','click',()=>publishAllFinalVolumes($('publish-all-btn')));
bind('source-next-pages','click',()=>setActiveView('pages'));
bind('welcome-start-btn','click',()=>chooseSubmissionFolder($('welcome-start-btn')));
bind('menu-diagnostics-btn','click',()=>{closeAppMenu();void runSystemDiagnostics($('run-diagnostics-btn'));});
document.querySelectorAll('input[name="register-sheet-mode"]').forEach(radio=>radio.addEventListener('change',()=>{if(radio.checked)registerSheetMode=radio.value==='all-visible'?'all-visible':'numeric-only';}));
bind('page-tools-toggle','click',()=>setPageToolsOpen($('page-tools-panel')?.hidden));
bind('bulk-numbering-btn','click',()=>toggleSelectedPagesNumbering($('bulk-numbering-btn')));
// 右上の「閉じる」は、その画面のキャンセルと同じ後始末を通す。
document.querySelectorAll('[data-modal-close]').forEach(button=>button.addEventListener('click',()=>$(button.dataset.modalClose)?.click()));
$('relink-modal')?.addEventListener('click',event=>{if(event.target===event.currentTarget)closeRelinkDialog();});
$('relink-bulk-modal')?.addEventListener('click',event=>{if(event.target===event.currentTarget)closeRelinkBulkDialog();});
bind('change-source-folder-btn','click',()=>chooseSubmissionFolder($('change-source-folder-btn')));
bind('save-pack-settings-btn','click',()=>savePackSettings($('save-pack-settings-btn')));
bind('final-preflight-refresh','click',()=>refreshFinalPreflight($('final-preflight-refresh')));
bind('pack-review-approve','click',()=>performPackReviewAction('approve',$('pack-review-approve')));
bind('pack-review-reopen','click',()=>performPackReviewAction('reopen',$('pack-review-reopen')));
const changedOnlyToggle=$('changed-only-toggle');
if(changedOnlyToggle)changedOnlyToggle.addEventListener('change',()=>{showChangedOnly=!!changedOnlyToggle.checked;lastPageRangeAnchor='';lastPageBoardRenderSignature='';renderPages();});
bind('history-refresh-btn','click',()=>loadHistoryPanels({force:true}));
// V5-P1(#12): 版履歴パネルの対象Excel切り替え。
bind('snapshot-history-workbook','change',e=>{snapshotHistoryState.workbookId=String(e.target.value||'');try{sessionStorage.setItem('ReportBinderSnapshotWorkbook',snapshotHistoryState.workbookId);}catch{}snapshotHistoryState.snapshots=[];snapshotHistoryState.fromId='';snapshotHistoryState.toId='';const db=$('snapshot-history-diff');if(db)db.innerHTML='';void loadSnapshotHistory();});
bind('app-menu-button','click',()=>{const pop=$('app-menu-popover'),btn=$('app-menu-button');const hidden=pop.classList.toggle('hidden');btn.setAttribute('aria-expanded',String(!hidden));if(!hidden){closePopoverOnFocusOut(pop,closeAppMenu);requestAnimationFrame(()=>focusFirstIn(pop));}});bind('app-exit-button','click',()=>requestAppShutdown($('app-exit-button')));
bind('preview-close','click',closePreview);const previewModal=$('preview-modal');if(previewModal)previewModal.addEventListener('click',e=>{if(e.target===previewModal)closePreview();});
bind('preview-prev-page','click',()=>navigatePreviewPage(-1));bind('preview-next-page','click',()=>navigatePreviewPage(1));bind('preview-move-none','click',()=>moveCurrentPreviewPageToVolume('none',$('preview-move-none')));
bind('diff-close','click',closeDiffDetail);
bind('diff-export-summary','click',exportDiffSummary);
const diffModal=$('diff-modal');if(diffModal)diffModal.addEventListener('click',e=>{if(e.target===diffModal)closeDiffDetail();});
// 提出用PDF一式の変更点。行・丸ボタンは描き直すたびに作り直すので、親で受ける。
bind('pack-change-close','click',closePackChanges);
const packChangeModal=$('pack-change-modal');if(packChangeModal)packChangeModal.addEventListener('click',e=>{if(e.target===packChangeModal)closePackChanges();});
bind('pack-change-summary','click',e=>{const btn=e.target.closest('[data-pack-change-filter]');if(!btn)return;packChangeState.filter=String(btn.dataset.packChangeFilter||'all');renderPackChangeSummary();renderPackChangeList();});
bind('pack-change-show-all','change',e=>{packChangeState.showAll=!!e.target.checked;renderPackChangeList();});
bind('pack-change-list','click',e=>{const btn=e.target.closest('[data-pack-change-detail]');if(!btn)return;void openPackChangeDetail(asArray(packChangeState.changes?.pages)[Number(btn.dataset.packChangeDetail)],btn);});
bind('pack-change-compare','click',()=>{void comparePackChangeVersions();});
bind('pack-change-default','click',()=>{void loadPackChanges({});});
bind('pack-change-report-create','click',()=>{void createPackChangeReport();});
bind('pack-change-report-open','click',()=>{void openPackChangeReport();});
bind('pack-change-report-reveal','click',e=>{void revealPackChangeReport(e.currentTarget);});
bind('final-archive-history','click',e=>{const btn=e.target.closest('[data-archive-compare]');if(!btn)return;void openPackChanges(String(btn.dataset.archiveVolume||''),btn,{fromBuildId:String(btn.dataset.archiveCompare||'')});});
bind('diff-mode-side','click',()=>{diffViewState.mode='side';applyDiffMode();});
bind('diff-mode-overlay','click',()=>{diffViewState.mode='overlay';applyDiffMode();});
bind('diff-highlight','change',applyDiffHighlightSettings);
bind('diff-unreviewed-only','change',event=>{
  diffViewState.unreviewedOnly=!!event.target.checked;
  if(diffViewState.unreviewedOnly&&diffViewState.filter==='confirmed')diffViewState.filter='all';
  const visible=diffFilteredSheets();
  if(!visible.some(sheet=>String(sheet.sheetKey||'')===diffViewState.selectedSheetKey)){
    diffViewState.selectedSheetKey=String(visible[0]?.sheetKey||'');diffViewState.pageIndex=preferredDiffPageIndex(visible[0]);diffViewState.regionIndex=-1;
  }
  renderDiffSummary();renderDiffSheetList();renderDiffPage();
});
bind('diff-density','change',applyDiffHighlightSettings);
bind('diff-zoom','change',updateDiffStageScale);
bind('diff-opacity','input',applyDiffMode);
bind('diff-prev-page','click',()=>setDiffPage(diffViewState.pageIndex-1));
bind('diff-next-page','click',()=>setDiffPage(diffViewState.pageIndex+1));
bind('diff-prev-region','click',()=>moveDiffRegion(-1));
bind('diff-next-region','click',()=>moveDiffRegion(1));
bind('diff-confirm-sheet','click',()=>toggleDiffSheetReviewed($('diff-confirm-sheet')));
document.querySelectorAll('[data-diff-tab]').forEach(btn=>btn.addEventListener('click',()=>{
  diffViewState.mobileTab=btn.dataset.diffTab||'before';
  document.querySelectorAll('[data-diff-tab]').forEach(x=>{x.classList.toggle('active',x===btn);x.setAttribute('aria-pressed',String(x===btn));});
  $('diff-viewers')?.classList.toggle('show-after',diffViewState.mobileTab==='after');
  requestAnimationFrame(updateDiffStageScale);
}));
const beforeDiffViewport=$('diff-before-viewport'),afterDiffViewport=$('diff-after-viewport');
beforeDiffViewport?.addEventListener('scroll',()=>syncDiffScroll(beforeDiffViewport,afterDiffViewport),{passive:true});
afterDiffViewport?.addEventListener('scroll',()=>syncDiffScroll(afterDiffViewport,beforeDiffViewport),{passive:true});
window.addEventListener('resize',()=>{if(isDiffModalOpen())updateDiffStageScale();});
// 行のどこを押しても、その行の主操作を1回だけ動かす。行内のボタンや入力はそれぞれの動作のままにする。
document.addEventListener('click',event=>{
  const row=event.target.closest?.('[data-row-click]');
  if(!row||event.target.closest('button,a,input,select,textarea,label,summary')||String(window.getSelection?.()||''))return;
  const action=row.querySelector(row.dataset.rowClick);if(action&&!action.disabled)action.click();
});
window.addEventListener('keydown',e=>{
  const shortcutKey=String(e.key||'').toLowerCase(),editableTarget=e.target.matches('input,select,textarea,[contenteditable="true"]');
  if(isDiffModalOpen()&&!isConfirmModalOpen()&&!editableTarget&&!e.ctrlKey&&!e.metaKey&&!e.altKey&&shortcutKey==='r'){e.preventDefault();void toggleDiffSheetReviewed();return;}
  if(activeView==='pages'&&!isAnyModalOpen()&&(e.ctrlKey||e.metaKey)&&!e.altKey&&!editableTarget&&shortcutKey==='a'){e.preventDefault();selectAllActivePages();return;}
  if(activeView==='pages'&&!isAnyModalOpen()&&(e.ctrlKey||e.metaKey)&&!e.altKey&&!editableTarget){const wantsUndo=shortcutKey==='z'&&!e.shiftKey,wantsRedo=(shortcutKey==='z'&&e.shiftKey)||(shortcutKey==='y'&&!e.shiftKey),available=wantsUndo?(pageLayoutUndoStack.length>0||!!pendingPageLayoutUndo):(wantsRedo&&pageLayoutRedoStack.length>0);if(available){e.preventDefault();void(wantsUndo?undoLastPageLayout():redoLastPageLayout());return;}}
  if(e.key==='Escape'){
    // Cancel an in-flight drag first. Previously Escape fell through to
    // clearActivePageSelection(), which unhighlighted the rows but left the
    // drag running, so the "cancelled" move still committed on drop.
    if(draggingRow){e.preventDefault();finishPointerDrag(false);return;}
    if(isConfirmModalOpen())closeConfirmModal(false);else if(isRelinkOpen()){closeRelinkDialog();closeRelinkBulkDialog();}else if(isSpreadMoveOpen())closeSpreadMoveDialog();else if(isPageLayoutRevisionsOpen())closePageLayoutRevisions();else if(isTemplateManagerOpen())closeTemplateManager();else if(isPackEditorOpen())closePackEditor();else if(isDiffModalOpen())closeDiffDetail();else if(isPackChangeOpen())closePackChanges();else if(isModalOpen())closePreview();else if(!$('app-menu-popover')?.classList.contains('hidden'))closeAppMenu(true);else if(!$('pack-menu')?.classList.contains('hidden'))closePackMenu(true);else if(activeView==='pages'&&selectedPages.size)clearActivePageSelection();
    return;
  }
  if(isModalOpen()&&!isDiffModalOpen()&&!isSpreadMoveOpen()&&!isConfirmModalOpen()&&previewOrganizerMode&&!e.altKey&&!e.ctrlKey&&!e.metaKey&&!e.target.matches('input,select,textarea')&&['ArrowLeft','ArrowRight'].includes(e.key)){e.preventDefault();void navigatePreviewPage(e.key==='ArrowLeft'?-1:1);return;}
  if(e.key!=='Tab')return;
  const modal=isConfirmModalOpen()?$('confirm-modal'):isRelinkOpen()?($('relink-modal')?.classList.contains('hidden')?$('relink-bulk-modal'):$('relink-modal')):isSpreadMoveOpen()?$('spread-move-modal'):(isPageLayoutRevisionsOpen()?$('page-layout-revisions-modal'):(isTemplateManagerOpen()?$('template-manager-modal'):(isPackEditorOpen()?$('pack-editor-modal'):(isDiffModalOpen()?$('diff-modal'):(isPackChangeOpen()?$('pack-change-modal'):(isModalOpen()?$('preview-modal'):null))))));
  // The pack switcher and the app menu are NOT trapped: they have no scrim and a
  // click anywhere outside dismisses them, so they are non-modal popovers. They
  // get focus-in, Escape and focus-return instead; tabbing past closes them.
  if(!modal)return;
  const focusable=[...modal.querySelectorAll('a[href],button:not([disabled]),input:not([disabled]),select:not([disabled]),[tabindex]:not([tabindex="-1"]),iframe')].filter(el=>el.offsetParent!==null);
  if(!focusable.length)return;
  const first=focusable[0],last=focusable[focusable.length-1];
  if(e.shiftKey&&document.activeElement===first){e.preventDefault();last.focus();}
  else if(!e.shiftKey&&document.activeElement===last){e.preventDefault();first.focus();}
});

let initialUpdateScanScheduled=false;
async function loadInitialAppState(button=null) {
  const screen=$('app-loading-screen'),title=$('app-loading-title'),message=$('app-loading-message'),layout=document.querySelector('.app-layout');
  document.body.classList.add('app-initializing');
  document.body.classList.remove('app-load-failed');
  if(screen)screen.setAttribute('aria-live','polite');
  if(title)title.textContent='ReportBinderを準備しています';
  if(message)message.textContent='原稿やページの状態を読み込んでいます。';
  if(button){button.classList.add('hidden');button.disabled=true;}
  if(layout){layout.setAttribute('aria-hidden','true');layout.setAttribute('inert','');}
  try {
    state=normalizeStatePayload(await api('/api/state'));
    if(configured()){
      try{await loadFilesSilently();}
      catch(e){log('原稿一覧の初期読み込みでエラー',e.detail||e.stack||e.message);}
    }
    // Paint once to reconcile the active pack (renderAll does that), then fetch
    // readiness, then paint again. Both happen while .app-layout is still
    // visibility:hidden, so the user only ever sees the settled result. Fetching
    // before the first renderAll does not work: activePackId is not resolved yet
    // and loadFinalReadiness() bails out, which left the header and the output
    // cards showing 未出力 / 0ページ until something else repainted them.
    // フォルダーを選ぶ前は、最初にすることが1つだけ書かれた画面から始める。
    if(!configured())activeView='excel';
    renderAll();
    try{
      if(activeView==='final')await loadFinalPanels({render:false});
      else await loadFinalReadiness({render:false});
    }catch(e){log('提出用PDF状態の初期読み込みでエラー',e.detail||e.message);}
    renderAll();
    if(layout){layout.removeAttribute('aria-hidden');layout.removeAttribute('inert');}
    document.body.classList.remove('app-initializing','app-load-failed');
    if(configured()&&!initialUpdateScanScheduled){
      initialUpdateScanScheduled=true;
      // Heavy update checks can make the first folder/dialog action feel unresponsive on a single local server thread.
      // Run the first scan after the user has had time to interact; normal monitoring continues afterwards.
      setTimeout(() => scanUpdatesSilently({withFiles:true}), 30000);
    }
  } catch(e) {
    log('初期データを読み込めません',e.detail||e.stack||e.message);
    document.body.classList.add('app-load-failed');
    if(screen)screen.setAttribute('aria-live','assertive');
    if(title)title.textContent='資料を読み込めませんでした';
    if(message)message.textContent='「もう一度読み込む」を押してください。変わらないときは、'+SERVER_GONE_MESSAGE;
    if(button){button.classList.remove('hidden');button.disabled=false;}
  }
}
// ---- 共有フォルダーの新版案内(控えめな通知) ----
async function pollVersionNotice(){
  let info=null;
  try{info=await api('/api/version-check');}catch(error){return;}
  renderUpdateNotice(!!(info&&info.updateAvailable)&&!sessionStorage.getItem('rb-update-dismissed'));
}
function renderUpdateNotice(show){
  const popover=$('app-menu-popover'),button=$('app-menu-button');
  if(!popover||!button)return;
  let line=document.getElementById('update-notice-line');
  if(!line){
    line=document.createElement('div');
    line.id='update-notice-line';
    line.className='update-notice-line hidden';
    line.innerHTML='<span>共有フォルダーに新しい版があります。次回の起動で更新されます。</span><button class="btn ghost compact" type="button">閉じる</button>';
    line.querySelector('button').addEventListener('click',()=>{sessionStorage.setItem('rb-update-dismissed','1');renderUpdateNotice(false);});
    const actions=popover.querySelector('.popover-actions');
    if(actions)actions.insertAdjacentElement('beforebegin',line);else popover.appendChild(line);
  }
  line.classList.toggle('hidden',!show);
  button.querySelector(':scope > .menu-dot')?.remove();
  if(show){
    const dot=document.createElement('span');
    dot.className='menu-dot';
    dot.setAttribute('aria-hidden','true');
    button.appendChild(dot);
  }
}
setTimeout(pollVersionNotice,15000);
setInterval(pollVersionNotice,1800000);

(async function init() {
  startLifecycle();
  startUpdateMonitor();
  await loadInitialAppState($('app-load-retry'));
})();

window.addEventListener('pagehide', () => { clearDiffBrowserResources(true); clearPageDocumentCache(); for (const u of [...pdfObjectUrls]) revokePdfObjectUrl(u); });


// ---- V5: 自動処理の状態表示と履歴タイムライン ----
async function loadAutoStateDetail(){
  if(autoStateInFlight)return autoStateInFlight;autoStateInFlight=api('/api/auto/state').then(response=>{state.auto=response.auto||state.auto;renderAutoStatus();showAutoNotifications(state.auto);}).catch(error=>log('自動PDF作成の状態を取得できません',error.detail||error.message)).finally(()=>{autoStateInFlight=null;});return autoStateInFlight;
}
function showAutoNotifications(auto){
  const enabledResults=new Set([...(auto?.notifyOnCompletion?['completed']:[]),...(auto?.notifyOnFailure?['failed']:[])]);const item=asArray(auto?.items).filter(entry=>entry.notificationId&&enabledResults.has(String(entry.lastResult||''))&&!seenAutoNotificationIds.has(String(entry.notificationId))).sort((a,b)=>String(b.lastResultAt||'').localeCompare(String(a.lastResultAt||'')))[0];if(!item)return;seenAutoNotificationIds.add(String(item.notificationId));const wb=getWorkbook(item.workbookId),name=wb?workbookDisplayName(wb):String(item.workbookId||'原稿');if(String(item.lastResult)==='completed')showMessage('ok','自動PDF作成が完了しました',name);else showMessage('danger','自動PDF作成に失敗しました',`${name}：${item.lastError||'原稿を確認して再実行してください。'}`,null,[{label:'原稿を確認',view:'excel'}],0);
}
async function saveAutoSettings(btn){
  const body={enabled:!!$('auto-enabled')?.checked,quietPeriodSeconds:Number($('auto-quiet-seconds')?.value||180),maxRetryCount:Number($('auto-max-retries')?.value||3),minFreeMegabytes:Number($('auto-min-free')?.value||1024),notifyOnCompletion:!!$('auto-notify-success')?.checked,notifyOnFailure:!!$('auto-notify-failure')?.checked};await runBusy(btn,async()=>{const response=await api('/api/auto/settings',{method:'PATCH',body});state.auto=response.auto||body;renderAutoStatus();showMessage('ok','自動PDF作成の設定を保存しました',body.enabled?'原稿更新後、静止を確認して自動変換します。':'自動PDF作成を停止しました。');},false);
}
function renderAutoStatus(){
  const box=$('auto-status');
  if(!box)return;
  const auto=state?.auto;
  if(!auto||!auto.inputHistoryApproved){box.classList.add('hidden');box.innerHTML='';return;}
  box.classList.remove('hidden');
  const items=asArray(auto.items);
  const cap=Number(auto.softCapMegabytes||0),size=Number(auto.historySizeMb||0);
  const overCap=cap>0&&size>=cap*0.8;
  const lines=items.slice(0,8).map(it=>{
    const wb=getWorkbook(it.workbookId);
    const name=wb?workbookDisplayName(wb):String(it.workbookId||'');
    const reason={'excel-in-use':'Excelが使用されています','job-busy':'他のPDF作成が実行中です','start-failed':'開始できませんでした','file-missing':'ファイルが見つかりません','retry-backoff':`${Number(it.retryCount||0)}回目の再試行待ち（${formatDateTime(it.nextRetryAt)}）`,'retry-exhausted':it.lastError||'再試行回数の上限に達しました','disk-low':'空き容量が不足しています','job-status-missing':'実行状態を再確認しています'}[String(it.deferReason||'')]||'';
    const label={idle:it.lastResult==='completed'?'完了':'待機中',waiting:'変更を検知（保存が落ち着くまで待つ時間）',deferred:'保留中',rendering:'PDF作成中',ready:'実行待ち','retry-wait':'再試行待ち',failed:'自動処理失敗'}[String(it.state||'')]||String(it.state||'');
    const retryable=['deferred','retry-wait','failed'].includes(String(it.state||''));return `<div class="auto-row"><span>${escapeHtml(name)}</span><span>${escapeHtml(label)}</span><span class="subtext">${escapeHtml(reason||it.lastResultAt?`${reason}${reason?'・':''}${formatDateTime(it.lastResultAt)}`:'')}</span>${retryable?`<button class="btn ghost compact" type="button" data-auto-run="${escapeAttr(it.workbookId)}">今すぐ実行</button>`:''}</div>`;
  }).join('');
  const attentionCount=items.filter(item=>!['idle',''].includes(String(item.state||''))).length;
  const statusText=attentionCount?`${attentionCount}件に対応が必要`:auto.enabled?`有効・変更後 ${Math.round(Number(auto.quietPeriodSeconds||180)/60)}分待機`:'無効';
  box.innerHTML=`<details class="secondary-disclosure auto-disclosure"><summary><span>自動PDF作成</span><small>${escapeHtml(statusText)}</small></summary><div class="secondary-disclosure-body"><div class="disclosure-actions"><p>${attentionCount?'保留中または再試行待ちの原稿があります。':'原稿更新後のPDF作成を自動化できます。'}</p><button class="btn ghost compact" type="button" data-auto-settings-toggle>設定を変更</button></div><div class="auto-settings" data-auto-settings hidden><label><input id="auto-enabled" type="checkbox" ${auto.enabled?'checked':''}> 自動PDF作成を有効にする</label><label>保存が落ち着くまで待つ時間<select id="auto-quiet-seconds">${[[60,'1分'],[180,'3分'],[300,'5分'],[600,'10分']].map(([value,label])=>`<option value="${value}" ${Number(auto.quietPeriodSeconds||180)===value?'selected':''}>${label}</option>`).join('')}</select></label><label>失敗時の再試行<select id="auto-max-retries">${[0,1,3,5].map(value=>`<option value="${value}" ${Number(auto.maxRetryCount||3)===value?'selected':''}>${value}回</option>`).join('')}</select></label><label>必要な空き容量<select id="auto-min-free">${[[512,'0.5 GB'],[1024,'1 GB'],[2048,'2 GB'],[5120,'5 GB']].map(([value,label])=>`<option value="${value}" ${Number(auto.minFreeMegabytes||1024)===value?'selected':''}>${label}</option>`).join('')}</select></label><label><input id="auto-notify-success" type="checkbox" ${auto.notifyOnCompletion!==false?'checked':''}> 完了を通知</label><label><input id="auto-notify-failure" type="checkbox" ${auto.notifyOnFailure!==false?'checked':''}> 失敗を通知</label><button class="btn primary compact" type="button" data-auto-settings-save>保存</button></div>`
    +(items.length?`<div class="auto-list">${lines}</div>`:'<div class="caption">自動処理の待ち行列は空です。原稿を更新すると、ここに検知した変更が並びます。</div>')
    +(overCap?`<p class="warn-strip">変更履歴の使用量が ${size}MB です（上限の目安 ${cap}MB）。</p>`:'')
    +'</div></details>';
  box.querySelectorAll('[data-auto-run]').forEach(b=>b.addEventListener('click',()=>runBusy(b,async()=>{
    await api('/api/auto/run-now',{method:'POST',body:{workbookId:b.getAttribute('data-auto-run')}});
    await refresh();
    showMessage('ok','実行を要求しました','変換の開始を待っています。');
  },false)));
  box.querySelector('[data-auto-settings-toggle]')?.addEventListener('click',()=>{const settings=box.querySelector('[data-auto-settings]');if(settings)settings.hidden=!settings.hidden;});box.querySelector('[data-auto-settings-save]')?.addEventListener('click',event=>saveAutoSettings(event.currentTarget));
}

async function loadHistoryTimeline(){
  const box=$('history-timeline');
  if(!box)return;
  if(!state?.inputHistoryEnabled){box.innerHTML='<div class="caption">変更履歴の記録がオフになっているため、更新前後の比較は利用できません。比較を使うには、情報システム担当者に変更履歴の有効化を依頼してください。</div>';return;}
  try{
    const r=await api('/api/history/timeline?limit=50');
    const events=asArray(r.events).filter(e=>e&&e.eventType);
    if(!events.length){box.innerHTML='<div class="caption">履歴はまだありません。</div>';return;}
    const label={'input.snapshot.created':'提出Excelの変更を検知','input.snapshot.deduplicated':'同じ内容を再検知','input.source.removed':'保存期限により現物を削除','render.started':'PDF作成を開始','render.completed':'PDF作成が完了','render.failed':'PDF作成に失敗','compare.completed':'変更を判定','layout.changed':'ページの並びを変更','layout.restored':'ページの並びを復元','final.built':'提出用PDFを出力','final.build.failed':'提出用PDFの出力に失敗','final.archive.created':'提出用PDFを保存','final.published':'提出用PDFを共有発行','auto.detected':'自動処理が変更を検知','auto.deferred':'自動処理を保留','history.cleanup':'履歴を整理'};
    box.innerHTML=events.map(e=>{
      const t=String(e.eventType||'');
      return `<div class="history-row"><span class="date-col">${escapeHtml(formatDateTime(e.at))}</span><span>${escapeHtml(label[t]||t)}</span><span class="subtext">${escapeHtml(String(e.data?.workbookId||e.data?.category||''))}</span></div>`;
    }).join('');
  }catch(e){box.innerHTML=`<div class="caption">履歴を読み込めません：${escapeHtml(userFriendlyError(e.message))}</div>`;}
}


// ---- ページ構成の永続履歴・限定復元 ----
let pageLayoutRevisionsReturnFocus=null;
function openPageLayoutRevisions(returnFocus=null){
  const modal=$('page-layout-revisions-modal');if(!modal)return;
  pageLayoutRevisionsReturnFocus=returnFocus||document.activeElement;modal.classList.remove('hidden');
  requestAnimationFrame(()=>$('page-layout-revisions-close')?.focus());
  void loadLayoutSnapshots();
}
function closePageLayoutRevisions(returnFocus=true){
  const modal=$('page-layout-revisions-modal');if(!modal||modal.classList.contains('hidden'))return;
  modal.classList.add('hidden');const focus=pageLayoutRevisionsReturnFocus;pageLayoutRevisionsReturnFocus=null;
  if(returnFocus&&focus?.isConnected&&typeof focus.focus==='function')focus.focus();
}
async function loadLayoutSnapshots(){
  const box=$('page-layout-revisions-list');
  if(!box)return;
  if(!state?.inputHistoryEnabled){box.innerHTML='<div class="caption">変更履歴の記録がオフになっているため、更新前後の比較は利用できません。比較を使うには、情報システム担当者に変更履歴の有効化を依頼してください。</div>';return;}
  box.innerHTML=skeletonHtml('保存履歴を読み込んでいます。');
  try{
    const custom=!activePackIsBuiltIn();
    const r=await api(custom?`/api/v2/layout/snapshots?packId=${encodeURIComponent(activePackId)}`:`/api/layout/snapshots?category=${encodeURIComponent(activePreset)}`);
    const list=asArray(r.snapshots).filter(x=>x&&x.snapshotId);
    if(!list.length){box.innerHTML='<div class="empty-state">保存履歴はまだありません。ページを移動・並べ替え・設定変更すると、その直前の構成を自動保存します。</div>';return;}
    const reasonLabel={reorder:'ページの移動・並べ替え','sort-by-sheet':'半角数字順に並べ直す','sort-by-numeric-sheet':'半角数字順に並べ直す','page-update':'ページ設定の変更','volume-change':'出力先の変更',numbering:'ページ番号の変更',enabled:'出力対象の変更',restore:'復元',
      'pre-restore':'復元の直前','sheet-selection-cleanup':'除外シートの整理','source-relinked':'元ファイルの再指定','source-sheets-changed':'シート構成の更新',
      'pre-unregister':'登録解除の直前','sheet-selection':'取り込むシートの変更','assign-unassigned':'未振り分けページの割り当て'};
    // 辞書に無い内部コードは、そのまま見せない。
    const reasonText=value=>{const reason=String(value||'');return reasonLabel[reason]||(!reason?'ページの並びの変更':/^[a-z0-9_-]+$/i.test(reason)?'自動保存':reason);};
    box.innerHTML=list.map(x=>`<div class="page-layout-revision" data-row-click="[data-restore-layout]"><div><strong>${escapeHtml(reasonText(x.reason))}</strong><span>${escapeHtml(formatDateTime(x.createdAt))}・${Number(x.pageCount||0)}ページ</span></div><button class="btn secondary compact" type="button" data-restore-layout="${escapeAttr(x.snapshotId)}">この構成に戻す</button></div>`).join('');
    box.querySelectorAll('[data-restore-layout]').forEach(b=>b.addEventListener('click',()=>previewLayoutRestore(b.getAttribute('data-restore-layout'),b)));
  }catch(e){box.innerHTML=`<div class="empty-state">履歴を読み込めません：${escapeHtml(userFriendlyError(e.message))}</div>`;}
}

async function previewLayoutRestore(snapshotId, btn){
  // Both the preview fetch and the restore itself can take seconds; with no
  // busy state people pressed again and the second press replaced the confirm
  // dialog that the first press was still opening.
  if(btn){if(btn.disabled)return;btn.disabled=true;btn.classList.add('busy');}
  let restoreStarted=false;
  try{
    const custom=!activePackIsBuiltIn(),body=custom?{packId:activePackId,snapshotId}:{category:activePreset,snapshotId};
    const r=await api(custom?'/api/v2/layout/restore/preview':'/api/layout/restore/preview',{method:'POST',body});
    const p=r.preview||{};
    const volumeLines=asArray(p.volumeChanges).slice(0,10).map(v=>`・${v.title||v.pageId}：${volumeLabel(v.from)}から${volumeLabel(v.to)}`).join('\n');
      const detail=[`適用されるページ：${Number(p.appliedPageCount||0)}`,
      `過去にだけ存在するページ：${asArray(p.pastOnlyPageIds).length}（適用しません）`,
      `現在にだけ存在するページ：${asArray(p.currentOnlyPageIds).length}（そのまま残ります）`,
      volumeLines?`\n出力先の変更：\n${volumeLines}`:'',
      '','復元後、提出用PDFの再出力が必要になります。'].filter(Boolean).join('\n');
    const accepted=await confirmAction({title:'このページの並びに戻しますか？',message:`${formatDateTime(p.createdAt)} の構成を適用します。`,detail,confirmLabel:'この構成に戻す'});
    if(!accepted){if(btn){btn.disabled=false;btn.focus();}return;}
    closePageLayoutRevisions(false);
    restoreStarted=true;setPageSaveStatus('saving','保存中');
    const res=await api(custom?'/api/v2/layout/restore':'/api/layout/restore',{method:'POST',body});
    clearPageLayoutHistory();
    // V2 restore returns an atomic state snapshot.  Apply it before the
    // authoritative refresh so the response cannot be discarded (especially
    // custom-pack readiness/packProgress), while the refresh obtains the
    // legacy restore route's structure and a fresh final readiness key too.
    applyPageMutationResult(res);
    await refresh({authoritativeReadiness:true});
    setPageSaveStatus('saved','保存済み');
    $('page-layout-revisions-btn')?.focus();
    showMessage('ok','ページの並びを復元しました',`${Number(res.result?.appliedPageCount||0)}ページに適用しました。取り消す場合は保存履歴の「復元の直前」から戻せます。`,null,
                [{label:'提出用PDFを確認',view:'final'}],0);
  }catch(e){if(restoreStarted)setPageSaveStatus('error','保存できません');closePageLayoutRevisions(false);showMessage('danger','復元できません',userFriendlyError(e.message));}
  finally{if(btn&&btn.isConnected){btn.disabled=false;btn.classList.remove('busy');}}
}

function volumeLabel(v){
  const volume=String(v||'');if(volume==='none')return '出力しない';const targetId=targetIdFromVolume(volume);if(targetId){const target=activeTargetDefinitions().find(item=>String(item?.targetId||'')===targetId);if(target?.displayName)return String(target.displayName);}return {'ja-main':'本体','ja-appendix':'補足','en-main':'Main','en-appendix':'Appendix'}[volume]||volume;
}

async function loadFinalArchives(){
  const box=$('final-archive-history');
  if(!box)return;
  if(!activePackRecord()?.packId){finalArchivesState={packId:'',loaded:false,list:[]};box.innerHTML='<div class="caption">一式を作成すると出力履歴が表示されます。</div>';return;}
  const builtIn=activePackIsBuiltIn(),packId=String(activePackId||'');
  try{
    const r=await api(builtIn?`/api/final/archives?category=${encodeURIComponent(activePreset)}`:`/api/v2/outputs/archives?packId=${encodeURIComponent(packId)}`);
    // 読み込み中に一式を切り替えたら、前の一式の一覧で上書きしない。
    if(!builtIn&&String(activePackId||'')!==packId)return;
    const list=asArray(r.archives).filter(a=>a&&(a.buildId||a.builtAt||a.outputFileName));
    finalArchivesState=builtIn?{packId:'',loaded:false,list:[]}:{packId,loaded:true,list};
    if(!list.length){setHtmlIfChanged(box,'<div class="caption">保存された出力はまだありません。提出用PDFを出力すると、その時点のPDFを自動で保存します。</div>');return;}
    setHtmlIfChanged(box,list.slice(0,20).map(a=>{
      const marks=builtIn?'':[a.isCurrent?badge('今の提出用PDF','neutral'):'',a.publishedAt?badge(a.isLastPublished?'前回コピーした版':'共有にコピー済み','neutral'):''].join(' ');
      const toBuildId=builtIn?'':packChangeDefaultToBuildId(list,a.volume);
      const compare=toBuildId&&String(a.buildId||'')&&String(a.buildId)!==toBuildId?`<button class="btn ghost compact" type="button" data-archive-compare="${escapeAttr(String(a.buildId))}" data-archive-volume="${escapeAttr(String(a.volume||''))}">今の版と比べる</button>`:'';
      return `<div class="history-row"${compare?' data-row-click="[data-archive-compare]"':''}><span class="date-col">${escapeHtml(formatDateTime(a.builtAt))}</span><span>${escapeHtml(volumeLabel(a.volume))}</span><span class="subtext">${escapeHtml(String(a.outputFileName||''))}（${Number(a.pageCount||0)}ページ）</span><span>${marks}</span><span>${compare}</span></div>`;
    }).join(''));
  }catch(e){finalArchivesState={packId:'',loaded:false,list:[]};box.innerHTML=`<div class="caption">読み込めません：${escapeHtml(userFriendlyError(e.message))}</div>`;}
}

// ---- 提出用PDF一式の変更点（出力先ごと。GET /api/v2/outputs/changes）----
// 頁番号・左右はアーカイブに記録されたサーバーの値をそのまま出し、画面では数え直さない・推定しない。
function isPackChangeOpen(){const modal=$('pack-change-modal');return !!modal&&!modal.classList.contains('hidden');}
// 「今の版」= 出力先の isCurrent の版。無ければ最後に出力した版（一覧は新しい順）。サーバーの既定と同じ。
function packChangeDefaultToBuildId(list,volume){
  const rows=asArray(list).filter(a=>String(a?.volume||'')===String(volume||''));
  return String((rows.find(a=>a?.isCurrent)||rows[0])?.buildId||'');
}
// 出力先カードの入口。組み込み一式は版を保存しないので出さない。保存済み出力が1つだけなら理由だけを出す。
function packChangeEntryState(volume,readiness,builtIn,archivesState,packId){
  const hidden={show:false,note:false,label:'前回コピーしたときからの変更点を見る'};
  if(builtIn)return hidden;
  if(!archivesState?.loaded||String(archivesState.packId||'')!==String(packId||''))return hidden;
  const built=!!(readiness?.outputPdf||readiness?.lastBuiltAt);
  const rows=asArray(archivesState.list).filter(a=>String(a?.volume||'')===String(volume||''));
  if(!built||!rows.length)return hidden;
  if(rows.length<2)return {...hidden,note:true};
  const published=rows.some(a=>a?.isLastPublished);
  return {show:true,note:false,label:published?'前回コピーしたときからの変更点を見る':'前回の出力からの変更点を見る'};
}
function packChangeRequestPath(packId,targetId,fromBuildId='',toBuildId=''){
  const params=new URLSearchParams({packId:String(packId||''),targetId:String(targetId||'')});
  if(fromBuildId)params.set('fromBuildId',String(fromBuildId));
  if(toBuildId)params.set('toBuildId',String(toBuildId));
  return `/api/v2/outputs/changes?${params.toString()}`;
}
function packChangeSideLabel(side){return {right:'右',left:'左'}[String(side||'')]||'';}
// 記録された左右が無い（古い形式の版）ときは頁番号だけを出す。
function packChangePageLabel(page,side){
  const number=Number(page||0);if(!number)return 'なし';
  const sideLabel=packChangeSideLabel(side);
  return `p.${number}${sideLabel?`（${sideLabel}）`:''}`;
}
const PACK_CHANGE_KIND_LABELS={content:'内容が変わった','same-look':'原稿は更新されたが、見た目は同じ','maybe-content':'内容が変わった可能性あり（くわしく見てください）',unavailable:'比べられません（前の版の記録が残っていません）',added:'増えたページ',removed:'なくなったページ',moved:'場所が変わった',side:'左右が入れ替わった',renamed:'名前が変わった',unchanged:'変わっていない'};
function packChangeKindLabels(row){
  return asArray(row?.kinds).map(kind=>{
    if(kind==='moved'&&row?.shiftOnly)return '前のページが増減したためずれた';
    if(kind==='renamed'&&row?.fromTitle)return `名前が変わった（「${String(row.fromTitle)}」から「${String(row.title||'')}」）`;
    return PACK_CHANGE_KIND_LABELS[kind]||String(kind||'');
  }).filter(Boolean);
}
// 前のページの増減でずれただけのページ（左右は変わっていない）。一覧では最初は折りたたむ。
function packChangeIsShiftOnly(row){
  const kinds=asArray(row?.kinds);
  return !!row?.shiftOnly&&kinds.includes('moved')&&kinds.every(kind=>['moved','unchanged','same-look'].includes(kind));
}
function packChangeIsQuiet(row){
  const kinds=asArray(row?.kinds);
  return !kinds.length||kinds.every(kind=>['unchanged','same-look'].includes(kind));
}
function packChangeVisibleRows(pages,filter='all',showAll=false){
  const rows=asArray(pages);
  if(filter&&filter!=='all')return rows.filter(row=>asArray(row?.kinds).includes(filter));
  if(showAll)return rows;
  return rows.filter(row=>!packChangeIsQuiet(row)&&!packChangeIsShiftOnly(row));
}
function packChangeSummaryDefinitions(changes){
  const counts=changes?.counts||{};
  const definitions=[
    ['all','変わったページ',Number(counts.changed||0),true],
    ['content','内容が変わった',Number(counts.content||0),true],
    ['maybe-content','変わった可能性あり',Number(counts.maybeContent||0),Number(counts.maybeContent||0)>0],
    ['added','増えた',Number(counts.added||0),true],
    ['removed','なくなった',Number(counts.removed||0),true],
    ['moved','場所が変わった',Number(counts.moved||0),true],
    // 左右は両方の版に記録があるときだけ比べている。記録が無いのに 0 と出すと「入れ替わりなし」と読まれる。
    ['side','左右が入れ替わった',Number(counts.side||0),!!changes?.hasSides],
    ['renamed','名前が変わった',Number(counts.renamed||0),Number(counts.renamed||0)>0],
    ['unavailable','比べられません',Number(counts.unavailable||0),Number(counts.unavailable||0)>0]
  ];
  return definitions.filter(item=>item[3]).map(([key,label,count])=>({key,label,count}));
}
function packChangeVersionHtml(heading,version,kind,changes){
  if(!version)return `<div class="pack-change-version"><span class="pack-change-label">${escapeHtml(heading)}</span><strong>なし</strong></div>`;
  const pages=`${Number(version.pageCount||0)}ページ`;
  let line=`${formatDateTime(version.builtAt)} に出力した版（${pages}）`;
  if(kind==='from'&&changes?.fromReason==='published'&&version.publishedAt)line=`${formatDateTime(version.publishedAt)} にコピーした版（${pages}）`;
  const extra=[];
  if(kind==='from'&&changes?.fromReason==='previous')extra.push('1つ前に出力した版');
  if(kind==='from'&&version.publishedAt&&changes?.fromReason!=='published')extra.push('共有にコピー済み');
  if(kind==='from'&&version.folderName)extra.push(`発行フォルダー ${version.folderName}`);
  if(kind==='to'&&version.isCurrent)extra.push(version.isLatest?'今の提出用PDF':'最後に出力した版');
  if(kind==='to'&&version.outputFileName)extra.push(String(version.outputFileName));
  return `<div class="pack-change-version"><span class="pack-change-label">${escapeHtml(heading)}</span><strong>${escapeHtml(line)}</strong>${extra.length?`<small>${escapeHtml(extra.join('・'))}</small>`:''}</div>`;
}
function packChangeRowHtml(row,index){
  const name=[String(row?.sourceName||''),String(row?.sheetName||row?.title||'')].filter(Boolean).join(' / ')||String(row?.title||'');
  const kinds=packChangeKindLabels(row);
  const detail=row?.detailAvailable&&row?.sourceId?`<button class="btn ghost compact" type="button" data-pack-change-detail="${index}">くわしく見る</button>`:'';
  return `<div class="pack-change-row"${detail?' data-row-click="[data-pack-change-detail]"':''}><span class="pack-change-pages"><strong>今回 ${escapeHtml(packChangePageLabel(row?.toPage,row?.toSide))}</strong><small>前回 ${escapeHtml(packChangePageLabel(row?.fromPage,row?.fromSide))}</small></span><span class="pack-change-name">${escapeHtml(name)}</span><span class="pack-change-kinds">${kinds.map(label=>`<span class="badge neutral">${escapeHtml(label)}</span>`).join(' ')}${row?.message?`<small>${escapeHtml(String(row.message))}</small>`:''}</span><span>${detail}</span></div>`;
}
function packChangeArchiveOptionLabel(a){
  const parts=[`${formatDateTime(a?.builtAt)} 出力（${Number(a?.pageCount||0)}ページ）`];
  if(a?.isCurrent)parts.push('今の提出用PDF');
  if(a?.publishedAt)parts.push(a?.isLastPublished?'前回コピーした版':'共有にコピー済み');
  return parts.join('・');
}
function renderPackChangeOtherVersions(changes){
  const from=$('pack-change-from'),to=$('pack-change-to');if(!from||!to)return;
  const rows=asArray(packChangeState.archives).filter(a=>String(a?.volume||'')===packChangeState.volume&&String(a?.buildId||''));
  const options=selected=>rows.map(a=>`<option value="${escapeAttr(String(a.buildId))}"${String(a.buildId)===selected?' selected':''}>${escapeHtml(packChangeArchiveOptionLabel(a))}</option>`).join('');
  from.innerHTML=options(String(changes?.from?.buildId||''));
  to.innerHTML=options(String(changes?.to?.buildId||''));
  const compare=$('pack-change-compare');if(compare)compare.disabled=rows.length<2;
  $('pack-change-default')?.classList.toggle('hidden',changes?.defaultPair!==false);
  const hint=$('pack-change-other-hint');if(hint)hint.textContent=rows.length<2?'比べられる保存済み出力が2つ以上ありません。':'古い版を「比べる元」、新しい版を「比べる先」にします。逆に選んだときは入れ替えて比べます。';
}
function renderPackChangeList(){
  const list=$('pack-change-list');if(!list)return;
  const changes=packChangeState.changes;
  const pages=asArray(changes?.pages);
  const visible=packChangeVisibleRows(pages,packChangeState.filter,packChangeState.showAll);
  const folded=packChangeState.filter==='all'&&!packChangeState.showAll?pages.filter(packChangeIsShiftOnly).length:0;
  const foldedNote=folded?`<p class="caption">前のページが増減したためにずれただけのページ ${folded}件は折りたたんでいます（「変わっていないページ・ずれただけのページも表示」で出ます）。</p>`:'';
  list.innerHTML=(visible.length?visible.map(row=>packChangeRowHtml(row,pages.indexOf(row))).join(''):'<div class="empty-state">この条件に当てはまるページはありません。</div>')+foldedNote;
}
function renderPackChangeSummary(){
  const box=$('pack-change-summary');if(!box)return;
  box.innerHTML=packChangeSummaryDefinitions(packChangeState.changes).map(({key,label,count})=>`<button class="${escapeAttr(key)} ${packChangeState.filter===key?'active':''}" type="button" data-pack-change-filter="${escapeAttr(key)}" aria-pressed="${packChangeState.filter===key}">${escapeHtml(label)} ${count}</button>`).join('');
}
function renderPackChanges(changes,archives){
  packChangeState.changes=changes||null;packChangeState.archives=asArray(archives);
  const status=String(changes?.status||'');
  const ready=status==='ready';
  const fromHeading=changes?.fromReason==='selected'?'比べる元':'前回',toHeading=changes?.defaultPair===false?'比べる先':'今回';
  const versions=$('pack-change-versions');
  if(versions)versions.innerHTML=ready||changes?.to?`${packChangeVersionHtml(fromHeading,changes?.from,'from',changes)}${packChangeVersionHtml(toHeading,changes?.to,'to',changes)}`:'';
  const notes=asArray(changes?.notes).map(note=>String(note?.message||'')).filter(Boolean);
  if(!ready&&changes?.message&&!notes.includes(String(changes.message)))notes.unshift(String(changes.message));
  const notesBox=$('pack-change-notes');if(notesBox)notesBox.innerHTML=notes.map(text=>`<p class="caption">${escapeHtml(text)}</p>`).join('');
  $('pack-change-summary')?.classList.toggle('hidden',!ready);
  $('pack-change-show-all-wrap')?.classList.toggle('hidden',!ready);
  $('pack-change-list')?.classList.toggle('hidden',!ready);
  if($('pack-change-subtitle'))$('pack-change-subtitle').textContent=ready?`変わったページ ${Number(changes?.counts?.changed||0)}／全 ${Number(changes?.counts?.total||0)}ページ`:'';
  if(ready){renderPackChangeSummary();renderPackChangeList();}
  renderPackChangeOtherVersions(changes);
  renderPackChangeReport();
}
function renderPackChangeError(message){
  packChangeState.changes=null;
  if($('pack-change-versions'))$('pack-change-versions').innerHTML='';
  if($('pack-change-notes'))$('pack-change-notes').innerHTML=`<p class="caption">変更点を読み込めません：${escapeHtml(message)}</p>`;
  ['pack-change-summary','pack-change-show-all-wrap','pack-change-list','pack-change-report'].forEach(id=>$(id)?.classList.add('hidden'));
  if($('pack-change-subtitle'))$('pack-change-subtitle').textContent='';
}
async function loadPackChangeArchives(packId){
  if(finalArchivesState.loaded&&String(finalArchivesState.packId||'')===String(packId||''))return asArray(finalArchivesState.list);
  try{return asArray((await api(`/api/v2/outputs/archives?packId=${encodeURIComponent(packId)}`)).archives);}catch{return [];}
}
// 比べる組み合わせを切り替えたとき、前の組み合わせの応答（成功・失敗とも）で画面を上書きしない。
// openDiffDetail と同じ通し番号と要求パスの照合。
async function loadPackChanges(range={}){
  const serial=++packChangeOpenSerial;
  const packId=String(activePackId||''),fromBuildId=String(range?.fromBuildId||''),toBuildId=String(range?.toBuildId||'');
  const requestPath=packChangeRequestPath(packId,packChangeState.targetId,fromBuildId,toBuildId);
  packChangeState.fromBuildId=fromBuildId;packChangeState.toBuildId=toBuildId;packChangeState.requestPath=requestPath;
  packChangeState.filter='all';packChangeReportJob=null;
  if($('pack-change-notes'))$('pack-change-notes').innerHTML=`<div class="ui-skeleton" role="status"><span class="sr-only">変更点を読み込んでいます。</span><i></i><i></i><i></i></div>`;
  const stale=()=>serial!==packChangeOpenSerial||!isPackChangeOpen()||packChangeState.requestPath!==requestPath;
  try{
    const [response,archives]=await Promise.all([api(requestPath),loadPackChangeArchives(packId)]);
    if(stale())return;
    renderPackChanges(response?.changes||null,archives);
  }catch(error){if(stale())return;renderPackChangeError(userFriendlyError(error.message));}
}
function openPackChanges(volume,opener,range={}){
  const targetId=targetIdFromVolume(volume);if(!targetId||activePackIsBuiltIn())return;
  const modal=$('pack-change-modal');if(!modal)return;
  packChangeReturnFocus=opener||document.activeElement;
  packChangeState={volume:String(volume||''),targetId,fromBuildId:'',toBuildId:'',requestPath:'',changes:null,archives:[],filter:'all',showAll:false};
  if($('pack-change-show-all'))$('pack-change-show-all').checked=false;
  if($('pack-change-other'))$('pack-change-other').open=false;
  if($('pack-change-title'))$('pack-change-title').textContent=`${volumeLabel(volume)}の変更点`;
  if($('pack-change-subtitle'))$('pack-change-subtitle').textContent='';
  if($('pack-change-versions'))$('pack-change-versions').innerHTML='';
  ['pack-change-summary','pack-change-show-all-wrap','pack-change-list','pack-change-report'].forEach(id=>$(id)?.classList.add('hidden'));
  hideMessage();
  modal.classList.remove('hidden');
  requestAnimationFrame(()=>$('pack-change-close')?.focus());
  return loadPackChanges(range);
}
function closePackChanges(){
  const modal=$('pack-change-modal');if(!modal||modal.classList.contains('hidden'))return;
  packChangeOpenSerial++;modal.classList.add('hidden');
  const focus=packChangeReturnFocus;packChangeReturnFocus=null;
  if(focus?.isConnected&&typeof focus.focus==='function')focus.focus();
}
// 「くわしく見る」: 原稿単位の比較画面を、その原稿の前回の版→今回の版で開く。版は提出用PDFに
// 実際に入った版（アーカイブの記録）で固定する。同じ snapshot を後で描き直した新しい版には代えない。
function packChangeDetailRange(row){
  return {fromSnapshotId:String(row?.fromSnapshotId||''),toSnapshotId:String(row?.toSnapshotId||''),fromVersionId:String(row?.fromVersionId||''),toVersionId:String(row?.toVersionId||'')};
}
function openPackChangeDetail(row,opener){
  if(!row?.detailAvailable||!row?.sourceId)return;
  return openDiffDetail(String(row.sourceId),opener,packChangeDetailRange(row));
}
function comparePackChangeVersions(){
  const from=String($('pack-change-from')?.value||''),to=String($('pack-change-to')?.value||'');
  const hint=$('pack-change-other-hint');
  if(!from||!to)return;
  if(from===to){if(hint)hint.textContent='同じ版が選ばれています。異なる2つの版を選んでください。';return;}
  return loadPackChanges({fromBuildId:from,toBuildId:to});
}

// ---- 変更点PDF（確認用。POST /api/v2/outputs/changes/report）----
// 作るのは画面に出ている2つの版（changes.from → changes.to）。既定の組み合わせでも buildId を
// 両方送り、表示と作成のあいだに出力・コピーがあっても別の組み合わせのPDFにならないようにする。
const PACK_CHANGE_REPORT_TERMINAL=['completed','completed-with-errors','failed','cancelled','missing'];
function packChangeReportBody(changes,packId,targetId){
  const fromBuildId=String(changes?.from?.buildId||''),toBuildId=String(changes?.to?.buildId||'');
  if(String(changes?.status||'')!=='ready'||!fromBuildId||!toBuildId||!packId||!targetId)return null;
  return {packId:String(packId),targetId:String(targetId),fromBuildId,toBuildId};
}

// ---- 変更点PDF用に「くわしく見る」の結果を集める ----
// 内容が変わった（かもしれない）行だけ、差分画面と同じ計算（computeDiffPageResult）を回し、枠と変更前後の
// 文字を集める。版は行の記録（提出用PDFに入った版）で固定する。上限は PACK_CHANGE_DETAIL_LIMIT 件。
function packChangeDetailTargets(changes,limit=PACK_CHANGE_DETAIL_LIMIT){
  return asArray(changes?.pages).filter(row=>{
    const kinds=asArray(row?.kinds);
    return (kinds.includes('content')||kinds.includes('maybe-content'))&&!!row?.detailAvailable&&!!row?.sourceId&&!!row?.rowKey&&
      !!row?.fromVersionId&&!!row?.toVersionId&&Number(row?.toSourcePageNumber||0)>0;
  }).slice(0,Math.max(0,Number(limit)||0));
}
function packChangeDetailGroupKey(row){
  return [row?.sourceId,row?.fromSnapshotId,row?.fromVersionId,row?.toSnapshotId,row?.toVersionId].map(value=>String(value||'')).join('|');
}
// 原稿単位の比較（diff-detail）が、行の版どうしのものか。別の版の比較なら使わない。
function packChangeDetailMatchesRow(detail,row){
  const cmp=detail?.comparison||{};
  return String(detail?.status||'')==='ready'&&
    String(cmp.baselineSnapshotId||'')===String(row?.fromSnapshotId||'')&&String(cmp.baselineVersionId||'')===String(row?.fromVersionId||'')&&
    String(cmp.currentSnapshotId||'')===String(row?.toSnapshotId||'')&&String(cmp.currentVersionId||'')===String(row?.toVersionId||'');
}
// 行 → 原稿単位の比較のシートとページ。シートは今回の名前（無ければ前回の名前）で、ページは
// 原稿の変換PDFの中のページ番号（行の toSourcePageNumber ＝ pages[].afterPageNumber）で引く。
// 提出用PDFの出力ページ番号では引かない。
function packChangeDetailPage(detail,row){
  const sheetName=String(row?.sheetName||''),sourcePage=Number(row?.toSourcePageNumber||0);
  if(!sheetName||sourcePage<=0)return null;
  const sheets=asArray(detail?.sheets);
  const sheet=sheets.find(s=>String(s?.afterSheetName||s?.sheetName||'')===sheetName)||sheets.find(s=>String(s?.beforeSheetName||'')===sheetName);
  if(!sheet)return null;
  const pages=asArray(sheet.pages);
  if(pages.length){
    const pageIndex=pages.findIndex(page=>Number(page?.afterPageNumber||0)===sourcePage);
    return pageIndex>=0?{sheet,pageIndex}:null;
  }
  return sourcePage<=diffSheetPageCount(sheet)?{sheet,pageIndex:sourcePage-1}:null;
}
// 計算に渡すシート。行の組（前回 fromSheetName の fromSourcePageNumber ↔ 今回の toSourcePageNumber）どうしを
// 内容の変更として比べる。原稿単位の対応表（シートの kind・pages・unchangedPageNumbers）は使わない:
// 対応を確定できない（unknown）・増えた／なくなったシートだと計算せずにページ全体の枠だけになり、
// 前後のページ番号が違う行は前回の別のページと比べてしまう（サーバーは前回のページ番号の違う結果を捨てる）。
// 詳細ページの画像（Get-PackChangeReportImageSides）も行の組で作るので、枠はその2枚の違いと一致する。
function packChangeDetailRowSheet(sheet,row,pageIndex){
  const fromPage=Number(row?.fromSourcePageNumber||0),toPage=Number(row?.toSourcePageNumber||0);
  if(fromPage<=0||toPage<=0)return sheet;
  const mappedBefore=String(sheet?.beforeSheetName||sheet?.sheetName||''),fromSheetName=String(row?.fromSheetName||'')||mappedBefore;
  const sameBefore=fromSheetName===mappedBefore;
  const pages=Array.from({length:pageIndex+1},(_,index)=>index===pageIndex?{beforePageNumber:fromPage,afterPageNumber:toPage,comparisonKind:'modified'}:null);
  return {...sheet,kind:'modified',beforeSheetName:fromSheetName,afterSheetName:String(row?.sheetName||'')||String(sheet?.afterSheetName||sheet?.sheetName||''),
    // 前回のシートを差し替えたときは、PDFのキャッシュが対応表の前回のシートと混ざらないよう別の鍵にする。
    sheetKey:sameBefore?String(sheet?.sheetKey||''):`${String(sheet?.sheetKey||'')}|${fromSheetName}`,
    beforePages:Math.max(sameBefore?Number(sheet?.beforePages||0):0,fromPage),afterPages:Math.max(Number(sheet?.afterPages||0),toPage),
    unchangedPageNumbers:[],pages};
}
// 送る形。座標は 0〜1（左上を合わせた、前後のうち大きい方の寸法に対する割合）。
function packChangeDetailEntry(row,sheet,page){
  const round=value=>Math.round(Math.max(0,Math.min(1,Number(value)||0))*100000)/100000;
  const box=geometry=>({x:round(geometry?.x),y:round(geometry?.y),width:round(geometry?.width),height:round(geometry?.height)});
  const kinds=['modified','added','removed','unknown'];
  return {
    rowKey:String(row.rowKey),fromVersionId:String(row.fromVersionId||''),toVersionId:String(row.toVersionId||''),
    sheetName:String(sheet?.afterSheetName||sheet?.sheetName||row.sheetName||''),
    beforePageNumber:Number(page.beforePageNumber||0),afterPageNumber:Number(page.afterPageNumber||0),
    width:Number(page.width||0),height:Number(page.height||0),status:String(page.status||''),changedRatio:Number(page.changedRatio||0),
    // 枠は最初の PACK_CHANGE_DETAIL_REGION_LIMIT 件まで。regionCount は切る前の数。
    regionCount:asArray(page.regions).length,
    regions:asArray(page.regions).slice(0,PACK_CHANGE_DETAIL_REGION_LIMIT).map(region=>({
      kind:kinds.includes(String(region?.kind||''))?String(region.kind):'unknown',
      before:box(region?.before||region),after:box(region?.after||region),
      beforeText:String(region?.beforeText||''),afterText:String(region?.afterText||'')
    }))
  };
}
// 送る大きさを上限までに収める（前から順に入れ、入りきらない行は外す）。
function packChangeDetailsWithinBudget(details,maxBytes=PACK_CHANGE_DETAIL_BYTES_LIMIT){
  const encoder=new TextEncoder(),kept=[];let used=2;
  for(const entry of asArray(details)){
    const size=encoder.encode(JSON.stringify(entry)).length+1;
    if(used+size>maxBytes)continue;
    used+=size;kept.push(entry);
  }
  return kept;
}
// 集めた結果の配列を返す。isStale() が true になったら（比べる組み合わせを切り替えた・閉じた）null を返し、何も送らない。
// 比較情報を取れない・計算に失敗した行は入れない（その行はサーバーが予備の方法で埋める）。
async function collectPackChangeReportDetails(changes,onProgress=null,{isStale=()=>false,fetchDetail=null,compute=computeDiffPageResult,createSource=null}={}){
  const targets=packChangeDetailTargets(changes);
  const groups=new Map();
  for(const row of targets){
    const key=packChangeDetailGroupKey(row);
    if(!groups.has(key))groups.set(key,[]);
    groups.get(key).push(row);
  }
  const session=createSource?null:createDiffAnalysisSession();
  const loadDetail=fetchDetail||(async row=>(await fetchDiffDetailResponse(diffDetailPath(row.sourceId,packChangeDetailRange(row)),String(row.sourceId)))?.detail||null);
  const details=[];let done=0;
  const report=()=>{if(onProgress&&!isStale())onProgress({done,total:targets.length});};
  report();
  try{
    for(const rows of groups.values()){
      if(isStale())return null;
      let detail=null;
      try{detail=await loadDetail(rows[0]);}catch{detail=null;}
      if(isStale())return null;
      const usable=packChangeDetailMatchesRow(detail,rows[0]);
      const source=!usable?null:(createSource?createSource(String(rows[0].sourceId),detail.comparison):newDiffComputeSource({workbookId:String(rows[0].sourceId),comparison:detail.comparison,analyze:session.analyze}));
      try{
        for(const row of rows){
          const found=usable?packChangeDetailPage(detail,row):null;
          if(found){
            try{
              const result=await compute(packChangeDetailRowSheet(found.sheet,row,found.pageIndex),found.pageIndex,{isStale,source});
              if(isStale())return null;
              if(result?.page&&!result.page.analysisFailed)details.push(packChangeDetailEntry(row,found.sheet,result.page));
            }catch{}
          }
          done++;report();
        }
      }finally{
        // 原稿ごとに開いたPDFを閉じる（差分画面のキャッシュとは別なので、表示中の比較には触らない）。
        if(source?.documentCache)for(const promise of source.documentCache.values())Promise.resolve(promise).then(doc=>doc?.destroy?.()).catch(()=>{});
      }
    }
  }finally{session?.close();}
  return isStale()?null:packChangeDetailsWithinBudget(details);
}
// 作った変更点PDFを共有用フォルダーへ同梱できるか（サーバーの report.attachable・publishable）。
// 同梱できるのは「前回コピーした版 → 今の提出用PDF」の組み合わせで作ったものだけ。
function packChangeReportCopyNote(report){
  if(report?.publishable)return '共有用フォルダーにコピーするときに、提出用PDFといっしょにコピーできます。';
  if(report?.attachable)return '変更点PDFは、今の提出用PDFに合わせて作り直すとコピーできます。';
  return 'この組み合わせの変更点PDFは、共有用フォルダーにはコピーしません（コピーできるのは、前回コピーした版と今の提出用PDFの組み合わせだけです）。';
}
// 変更点PDFの詳細ページの枠の出どころ（サーバーの meta.json の detailSource）。アプリと同じ計算で作れなかった
// ページがあれば、そのページの枠は画像の違いから自動で検出した範囲だと伝える（もう一度作るときは画面で計算し直す）。
function packChangeReportDetailNote(report){
  const source=String(report?.detailSource||'');
  if(source==='server')return 'ページごとの詳細の枠は、画像の違いから自動で検出した範囲です。';
  if(source==='mixed')return '一部のページの詳細の枠は、画像の違いから自動で検出した範囲です。';
  return '';
}
// 変更点PDFの欄の見え方。job は作成中・作成後のジョブ（無ければ null）。
function packChangeReportView(changes,job){
  const hidden={show:false,busy:false,canCreate:false,canOpen:false,createLabel:'変更点をPDFにする',status:'',percent:0};
  if(String(changes?.status||'')!=='ready'||!changes?.from?.buildId||!changes?.to?.buildId)return hidden;
  const report=changes?.report||{};
  const status=String(job?.status||'');
  if(job&&!PACK_CHANGE_REPORT_TERMINAL.includes(status)){
    const percent=Math.max(0,Math.min(100,Number(job.percent||0)));
    return {...hidden,show:true,busy:true,createLabel:'変更点PDFを作っています',status:`${String(job.message||'変更点PDFを作っています。')}（${percent}%）`,percent};
  }
  if(job&&status==='completed')return {...hidden,show:true,canOpen:true,status:`変更点PDFを作りました。「開く」で確かめられます。${packChangeReportDetailNote(job.report||report)}${packChangeReportCopyNote(report)}`};
  if(job&&status)return {...hidden,show:true,canCreate:true,createLabel:'もう一度PDFにする',status:String(job.message||'変更点PDFを作れませんでした。')};
  if(report.exists)return {...hidden,show:true,canOpen:true,status:`変更点PDFは作成済みです${report.createdAt?`（${formatDateTime(report.createdAt)}）`:''}。${packChangeReportDetailNote(report)}${packChangeReportCopyNote(report)}`};
  if(report.reason==='outdated')return {...hidden,show:true,canCreate:true,createLabel:'変更点PDFを作り直す',status:'前に作った変更点PDFは、今の比べた結果と合いません。作り直してください。'};
  return {...hidden,show:true,canCreate:true,status:'この変更点を、紙やメールで渡せる確認用のPDFにします（提出物ではありません）。'};
}
function renderPackChangeReport(){
  const box=$('pack-change-report');if(!box)return;
  const view=packChangeReportView(packChangeState.changes,packChangeReportJob);
  box.classList.toggle('hidden',!view.show);
  const create=$('pack-change-report-create');
  if(create){create.textContent=view.createLabel;create.disabled=view.busy;create.classList.toggle('hidden',!view.canCreate&&!view.busy);}
  $('pack-change-report-open')?.classList.toggle('hidden',!view.canOpen);
  $('pack-change-report-reveal')?.classList.toggle('hidden',!view.canOpen);
  const progress=$('pack-change-report-progress');
  if(progress){progress.classList.toggle('hidden',!view.busy);progress.value=view.percent;}
  const status=$('pack-change-report-status');if(status)status.textContent=view.status;
}
// 作成中に組み合わせを切り替えた・閉じたら、その後のジョブの状態では画面を書き換えない
// （ジョブはサーバーで最後まで進む。同じ組み合わせでもう一度押すと、そのジョブに合流する）。
async function createPackChangeReport(){
  const body=packChangeReportBody(packChangeState.changes,activePackId,packChangeState.targetId);
  if(!body)return;
  if(packChangeReportJob&&!PACK_CHANGE_REPORT_TERMINAL.includes(String(packChangeReportJob.status||'')))return;
  const serial=packChangeOpenSerial,requestPath=packChangeState.requestPath;
  const stale=()=>serial!==packChangeOpenSerial||!isPackChangeOpen()||packChangeState.requestPath!==requestPath;
  packChangeReportJob={status:'queued',percent:0,message:'変更点PDFを準備しています。'};
  renderPackChangeReport();
  try{
    // 先に、内容が変わったページの「くわしく見る」の結果を集める（進み具合は変更点PDFの欄に出す）。
    // 集められなくても作成は止めない（その行はサーバーが埋める）。組み合わせを切り替えたら何も送らない。
    let details=[];
    try{
      details=await collectPackChangeReportDetails(packChangeState.changes,({done,total})=>{
        if(!total)return;
        packChangeReportJob={status:'collecting',percent:Math.round(done*100/total),message:`変わったページを比べています（${done} / ${total}ページ）`};
        renderPackChangeReport();
      },{isStale:stale});
    }catch{details=[];}
    if(stale()||!details)return;
    const started=await api('/api/v2/outputs/changes/report',{method:'POST',body:{...body,details}});
    if(stale())return;
    let job=started?.job||{};
    const jobId=String(job.jobId||'');
    while(jobId&&!PACK_CHANGE_REPORT_TERMINAL.includes(String(job.status||''))){
      packChangeReportJob=job;renderPackChangeReport();
      await sleep(1000);
      if(stale())return;
      job=(await api(`/api/v2/outputs/changes/report/status?jobId=${encodeURIComponent(jobId)}`))?.job||{};
      if(stale())return;
    }
    if(String(job.status||'')==='completed'&&packChangeState.changes){
      // ジョブの report は作成済みかどうかだけ。同梱できる組み合わせか（attachable）は開いたときの応答のまま。
      // 同梱できる組み合わせで作り終えたものは、コピーのときにサーバーが同じ条件で確かめ直す。
      const attachable=!!packChangeState.changes.report?.attachable;
      packChangeState.changes={...packChangeState.changes,report:{...(job.report||{...(packChangeState.changes.report||{}),exists:true}),attachable,publishable:attachable}};
    }else if(!String(job.status||'')){
      job={status:'failed',message:'変更点PDFの作成を始められませんでした。もう一度押してください。'};
    }
    packChangeReportJob=job;
    renderPackChangeReport();
  }catch(error){
    if(stale())return;
    packChangeReportJob={status:'failed',message:userFriendlyError(error.message)};
    renderPackChangeReport();
  }
}
async function openPackChangeReport(){
  const body=packChangeReportBody(packChangeState.changes,activePackId,packChangeState.targetId);if(!body)return;
  // 提出用PDF（reportbinder-pdf）のタブとは分ける。並べて見比べられるように。
  let blank=null;try{blank=window.open('about:blank','reportbinder-change-report');}catch{}if(blank){try{blank.opener=null;}catch{}}
  try{
    const objectUrl=await fetchPdfObjectUrl('/api/v2/outputs/changes/report/file',{...body,action:'open'});
    if(blank&&!blank.closed)blank.location.href=objectUrl;else window.open(objectUrl,'reportbinder-change-report');
  }catch(e){if(blank){try{blank.close();}catch{}}showMessage('danger','変更点PDFを開けません',userFriendlyError(e.message),e.detail||e.stack||e.message);}
}
async function revealPackChangeReport(trigger=null){
  const body=packChangeReportBody(packChangeState.changes,activePackId,packChangeState.targetId);if(!body)return;
  await runBusy(trigger,async()=>{
    await api('/api/v2/outputs/changes/report/file',{method:'POST',body:{...body,action:'reveal'}});
    showMessage('ok','変更点PDFの保存先を開きました','エクスプローラーで変更点PDFが選択された状態になっています。提出用PDFの出力フォルダーとは別の場所です。');
  });
}

// ---- V5-P1(#12): 版の履歴・差分・保護（手動pin / 2版差分 / 過去content-pdf表示）----
let lastSnapshotHistoryWorkbook = '';
try { lastSnapshotHistoryWorkbook = sessionStorage.getItem('ReportBinderSnapshotWorkbook') || ''; } catch {}
let snapshotHistoryState = { workbookId:lastSnapshotHistoryWorkbook, snapshots:[], fromId:'', toId:'' };

const SINGLE_SNAPSHOT_HINT='この原稿の版はまだ1つだけです。比較には2つの版が必要です。原稿を更新して変換PDFを作り直すと、更新前と更新後をここで見比べられます。';
function renderSnapshotHistorySelectionHint(){
  const box=$('snapshot-history-diff');if(!box)return;
  const from=snapshotHistoryState.snapshots.find(s=>String(s.snapshotId)===String(snapshotHistoryState.fromId));
  const to=snapshotHistoryState.snapshots.find(s=>String(s.snapshotId)===String(snapshotHistoryState.toId));
  // 版が1つしかないときも「比較元と比較先を選んでください」とだけ出ていた。選べる
  // ものが1つしか無いので、はじめて使う人はここで手が止まる。理由と次の一手を言う。
  if(snapshotHistoryState.snapshots.length===1){box.innerHTML=`<div class="caption">${SINGLE_SNAPSHOT_HINT}</div>`;return;}
  if(!from||!to){box.innerHTML='<div class="caption">比較可能な版から比較元と比較先を選んでください。</div>';return;}
  const same=String(from.snapshotId)===String(to.snapshotId);
  const unavailable=!from.visualCompareReady||!to.visualCompareReady;
  const reason=unavailable?String((!from.visualCompareReady?from:to).unavailableReason||'比較用PDFがありません。'):'';
  box.innerHTML=`<div class="snapshot-comparison-hint"><strong>比較元</strong><span>${escapeHtml(formatDateTime(from.detectedAt))}</span><strong>比較先</strong><span>${escapeHtml(formatDateTime(to.detectedAt))}</span></div>`
    +`<div class="caption">${escapeHtml(same?'同じ版が選ばれています。異なる2版を選んでください。':unavailable?reason:'古い版を比較元、新しい版を比較先にすると、更新の流れを追いやすくなります。')}</div>`;
  const button=$('snap-diff-btn');if(button)button.disabled=same||unavailable;
}

function populateSnapshotHistoryWorkbooks(){
  const sel=$('snapshot-history-workbook');
  if(!sel)return;
  const list=workbooksForActivePreset();
  const prev=snapshotHistoryState.workbookId || sel.value || '';
  const signature=JSON.stringify(list.map(w=>[String(w.workbookId||''),workbookDisplayName(w)]));
  if(signature!==snapshotHistoryWorkbookOptionsSignature){
    sel.innerHTML='<option value="">選択してください</option>'+list.map(w=>`<option value="${escapeAttr(w.workbookId)}">${escapeHtml(workbookDisplayName(w))}</option>`).join('');
    snapshotHistoryWorkbookOptionsSignature=signature;
  }
  if(prev && list.some(w=>String(w.workbookId)===String(prev))){ sel.value=prev; snapshotHistoryState.workbookId=String(prev); }
  else {
    snapshotHistoryState.workbookId='';
    snapshotHistoryState.snapshots=[];
    snapshotHistoryState.fromId='';
    snapshotHistoryState.toId='';
    sel.value='';
  }
}

function snapshotHistoryCachedRecord(workbookId){
  const record=snapshotHistoryResponseCache.get(String(workbookId||''));
  if(!record||Date.now()-Number(record.savedAt||0)>SNAPSHOT_HISTORY_CACHE_MS)return null;
  return record;
}

async function fetchSnapshotHistoryList(workbookId,force=false){
  const id=String(workbookId||'');
  const cached=!force?snapshotHistoryCachedRecord(id):null;
  if(cached)return cached.snapshots;
  let promise=snapshotHistoryRequestCache.get(id);
  // A forced refresh bypasses the completed cache, but still joins an identical
  // request already in flight so the single-threaded local server is not queued twice.
  if(!promise){
    promise=api(`/api/history/snapshots?workbookId=${encodeURIComponent(id)}`);
    snapshotHistoryRequestCache.set(id,promise);
  }
  try{
    const response=await promise;
    const list=asArray(response.snapshots).filter(s=>s&&s.snapshotId);
    snapshotHistoryResponseCache.set(id,{savedAt:Date.now(),snapshots:list});
    return list;
  }finally{
    if(snapshotHistoryRequestCache.get(id)===promise)snapshotHistoryRequestCache.delete(id);
  }
}

function syncSnapshotHistorySelectionInputs(){
  document.querySelectorAll('[data-snapshot-from]').forEach(el=>{const selected=String(el.dataset.snapshotFrom)===String(snapshotHistoryState.fromId);el.classList.toggle('active',selected);el.setAttribute('aria-pressed',String(selected));});
  document.querySelectorAll('[data-snapshot-to]').forEach(el=>{const selected=String(el.dataset.snapshotTo)===String(snapshotHistoryState.toId);el.classList.toggle('active',selected);el.setAttribute('aria-pressed',String(selected));});
  document.querySelectorAll('.snapshot-timeline-item').forEach(el=>{const id=String(el.dataset.snapshotId||'');el.classList.toggle('selected-from',id===String(snapshotHistoryState.fromId));el.classList.toggle('selected-to',id===String(snapshotHistoryState.toId));});
  renderSnapshotHistorySelectionHint();
}

async function loadSnapshotHistory(options={}){
  historyPanelsInitialized=true;
  const force=!!options.force;
  const requestSerial=++snapshotHistoryLoadSerial;
  const box=$('snapshot-history'), diffBox=$('snapshot-history-diff');
  if(!box)return;
  if(!state?.inputHistoryEnabled){snapshotHistoryState.snapshots=[];box.innerHTML='<div class="caption">変更履歴の記録がオフになっているため、更新前後の比較は利用できません。比較を使うには、情報システム担当者に変更履歴の有効化を依頼してください。</div>';if(diffBox)diffBox.innerHTML='';return;}
  populateSnapshotHistoryWorkbooks();
  const wbId=String(snapshotHistoryState.workbookId||'');
  if(!wbId){snapshotHistoryState.snapshots=[];box.innerHTML=workbooksForActivePreset().length?'<div class="caption">対象原稿を選ぶと、版の一覧・差分・保護を表示します。</div>':'<div class="caption">まだ原稿が登録されていません。「1. 原稿をそろえる」で取り込むと、ここで版を比べられます。</div>';if(diffBox)diffBox.innerHTML='';return;}
  const cached=!force?snapshotHistoryCachedRecord(wbId):null;
  if(!cached)box.innerHTML=skeletonHtml('版の一覧を読み込んでいます。');
  try{
    const list=await fetchSnapshotHistoryList(wbId,force);
    if(requestSerial!==snapshotHistoryLoadSerial||String(snapshotHistoryState.workbookId||'')!==wbId)return;
    snapshotHistoryState.snapshots=list;
    if(!list.length){box.innerHTML='<div class="caption">この原稿の保存された版はまだありません。</div>';if(diffBox)diffBox.innerHTML='';return;}
    const ready=list.filter(s=>!!s.visualCompareReady);
    if(!snapshotHistoryState.toId||!ready.some(s=>String(s.snapshotId)===String(snapshotHistoryState.toId)))snapshotHistoryState.toId=String(ready[0]?.snapshotId||'');
    if(!snapshotHistoryState.fromId||!ready.some(s=>String(s.snapshotId)===String(snapshotHistoryState.fromId)))snapshotHistoryState.fromId=String(ready[1]?.snapshotId||'');
    box.innerHTML=`<ol class="snapshot-timeline" aria-label="保存された版">${list.map((s,index)=>{
      const id=String(s.snapshotId||'');const pinned=asArray(s.pins).map(String).includes('manual');
      const retained=s.sourceRetained?'あり':'期限切れ';const hash=String(s.sourceHash||'').slice(0,10);
      const ready=!!s.visualCompareReady;const reason=String(s.unavailableReason||'比較用PDFがありません。');
      const disabled=ready?'':`disabled title="${escapeAttr(reason)}"`;
      const selectedFrom=String(snapshotHistoryState.fromId)===id,selectedTo=String(snapshotHistoryState.toId)===id;
      return `<li class="snapshot-timeline-item ${selectedFrom?'selected-from ':''}${selectedTo?'selected-to':''}" data-snapshot-id="${escapeAttr(id)}"><span class="snapshot-timeline-marker" aria-hidden="true"></span><div class="snapshot-card"><div class="snapshot-card-main"><div class="snapshot-title"><time>${escapeHtml(formatDateTime(s.detectedAt))}</time>${index===0?badge('最新版','neutral'):''}${pinned?badge('保護中','neutral'):''}</div>${ready?'':`<p>${escapeHtml(reason)}</p>`}<details><summary>版の詳細</summary><span>現物: ${escapeHtml(retained)} ／ 識別: ${escapeHtml(hash)}</span></details></div><div class="snapshot-card-actions"><div class="snapshot-role-buttons" aria-label="比較での役割"><button class="btn ghost compact ${selectedFrom?'active':''}" type="button" data-snapshot-from="${escapeAttr(id)}" aria-pressed="${selectedFrom}" ${disabled}>比較元にする</button><button class="btn ghost compact ${selectedTo?'active':''}" type="button" data-snapshot-to="${escapeAttr(id)}" aria-pressed="${selectedTo}" ${disabled}>比較先にする</button></div><button class="btn ghost compact" type="button" data-snap-pin="${escapeAttr(id)}" data-pinned="${pinned?'1':'0'}">${pinned?'保護を解除':'この版を保護'}</button></div></div></li>`;
    }).join('')}</ol><div class="snapshot-footer-actions"><button class="btn ghost compact" id="snap-swap-btn" type="button" ${ready.length<2?'disabled':''}>比較元・比較先を入れ替え</button><button class="btn primary compact" id="snap-diff-btn" type="button" ${ready.length<2?'disabled':''}>選んだ2版を比較</button></div>`;
    box.querySelectorAll('[data-snap-pin]').forEach(b=>b.addEventListener('click',()=>toggleSnapshotPin(wbId,b.getAttribute('data-snap-pin'),b.getAttribute('data-pinned')==='1',b)));
    box.querySelectorAll('[data-snapshot-from]').forEach(el=>el.addEventListener('click',()=>{snapshotHistoryState.fromId=el.dataset.snapshotFrom;syncSnapshotHistorySelectionInputs();}));
    box.querySelectorAll('[data-snapshot-to]').forEach(el=>el.addEventListener('click',()=>{snapshotHistoryState.toId=el.dataset.snapshotTo;syncSnapshotHistorySelectionInputs();}));
    // 行を押すと、いまの比較先より古い版は比較元、新しい版は比較先になる。
    const order=list.map(s=>String(s.snapshotId||''));
    box.querySelectorAll('.snapshot-timeline-item').forEach(row=>row.addEventListener('click',event=>{
      if(event.target.closest('button,a,summary,details'))return;
      const id=String(row.dataset.snapshotId||'');if(!list.find(s=>String(s.snapshotId)===id)?.visualCompareReady||id===String(snapshotHistoryState.toId))return;
      if(order.indexOf(id)>order.indexOf(String(snapshotHistoryState.toId)))snapshotHistoryState.fromId=id;else snapshotHistoryState.toId=id;
      syncSnapshotHistorySelectionInputs();
    }));
    const swap=$('snap-swap-btn');if(swap)swap.addEventListener('click',()=>{const previousFrom=snapshotHistoryState.fromId;snapshotHistoryState.fromId=snapshotHistoryState.toId;snapshotHistoryState.toId=previousFrom;syncSnapshotHistorySelectionInputs();});
    const db=$('snap-diff-btn');if(db)db.addEventListener('click',()=>loadSnapshotDiff(wbId));
    renderSnapshotHistorySelectionHint();
  }catch(e){
    if(requestSerial!==snapshotHistoryLoadSerial||String(snapshotHistoryState.workbookId||'')!==wbId)return;
    box.innerHTML=`<div class="caption">版の履歴を読み込めません：${escapeHtml(userFriendlyError(e.message))}</div>`;
  }
}

async function toggleSnapshotPin(workbookId, snapshotId, pinned, btn){
  // Without a busy state the button looked inert during the round trip, and a
  // double press sent pin and unpin back to back.
  if(btn){if(btn.disabled)return;btn.disabled=true;btn.classList.add('busy');}
  try{
    await api(pinned?'/api/history/unpin':'/api/history/pin',{method:'POST',body:{workbookId,snapshotId}});
    showMessage('ok',pinned?'保護を解除しました':'この版を保護しました',pinned?'':'保存期限による自動削除から守ります。');
    snapshotHistoryResponseCache.delete(String(workbookId||''));
    await loadSnapshotHistory({force:true});
  }catch(e){showMessage('danger','操作できません',userFriendlyError(e.message));}
  finally{if(btn){btn.disabled=false;btn.classList.remove('busy');}}
}

async function loadSnapshotDiff(workbookId){
  const diffBox=$('snapshot-history-diff');if(!diffBox)return;
  const from=String(snapshotHistoryState.fromId||''), to=String(snapshotHistoryState.toId||'');
  const fromItem=snapshotHistoryState.snapshots.find(s=>String(s.snapshotId)===from);
  const toItem=snapshotHistoryState.snapshots.find(s=>String(s.snapshotId)===to);
  if(snapshotHistoryState.snapshots.length===1){diffBox.innerHTML=`<div class="caption">${SINGLE_SNAPSHOT_HINT}</div>`;return;}
  if(!from||!to){diffBox.innerHTML='<div class="caption">比較可能な版から比較元と比較先を選んでください。</div>';return;}
  if(from===to){diffBox.innerHTML='<div class="caption">異なる2版を選んでください。</div>';return;}
  if(!fromItem?.visualCompareReady||!toItem?.visualCompareReady){diffBox.innerHTML='<div class="caption">この2つの版は比較できません。どちらかの版が古く、比較に使うPDFが残っていないためです。新しい2つの版を選び直してください。</div>';return;}
  diffBox.innerHTML='<div class="caption" data-diff-preparing>選択した履歴版の差分を準備します。自動比較の基準は変更されません。</div>';
  await openDiffDetail(workbookId,$('snap-diff-btn'),{fromSnapshotId:from,toSnapshotId:to});
}

async function viewHistoryContentPdf(workbookId, snapshotId, versionId, sheetName){
  if(!versionId){showMessage('warn','この版のPDFは保存されていません','この版ではページPDFが作成されていないため表示できません。');return;}
  modalReturnFocus=document.activeElement;
  previewOrganizerMode=false;currentPreviewPageId='';previewPageIds=[];$('preview-page-tools')?.classList.add('hidden');
  const wb=getWorkbook(workbookId);
  $('preview-title').textContent='過去の版のPDF';
  $('preview-subtitle').textContent=`${wb?.displayName||wb?.fileName||''} / ${sourceUnitReference(wb,sheetName)}`;
  clearPreviewObjectUrl();
  const previewUrl=apiUrl('/api/history/content-pdf',{workbookId,versionId,sheetName,snapshotId});
  $('preview-open-new').href=previewUrl;
  $('pdf-frame').src=`${previewUrl}#toolbar=0&navpanes=0`;
  $('preview-modal').classList.remove('hidden');
  $('preview-close').focus();
}



function loadHistoryPanels(options={}){
  historyPanelsInitialized=true;
  return loadSnapshotHistory(options);
}
