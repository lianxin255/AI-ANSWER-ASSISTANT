// DOM Elements
const statusBadge = document.getElementById("statusBadge");
const statusDot = document.getElementById("statusDot");
const statusText = document.getElementById("statusText");
const questionCount = document.getElementById("questionCount");
const answeredCount = document.getElementById("answeredCount");

const scanBtn = document.getElementById("scanBtn");
const startBtn = document.getElementById("startBtn");
const startBtnText = document.getElementById("startBtnText");
const answerOneBtn = document.getElementById("answerOneBtn");

// Settings Modal Elements
const settingsModal = document.getElementById("settingsModal");
const openSettingsBtn = document.getElementById("openSettingsBtn");
const closeSettingsBtn = document.getElementById("closeSettingsBtn");
const closeSettingsBackdrop = document.getElementById("closeSettingsBackdrop");
const modelList = document.getElementById("modelList");
const addModelBtn = document.getElementById("addModelBtn");
const exportModelBtn = document.getElementById("exportModelBtn");
const importModelBtn = document.getElementById("importModelBtn");
const importModelFile = document.getElementById("importModelFile");

// Edit Model Modal Elements
const editModelModal = document.getElementById("editModelModal");
const closeEditBtn = document.getElementById("closeEditBtn");
const closeEditBackdrop = document.getElementById("closeEditBackdrop");
const editModalTitle = document.getElementById("editModalTitle");
const editNameInput = document.getElementById("editName");
const editBaseUrlInput = document.getElementById("editBaseUrl");
const editApiKeyInput = document.getElementById("editApiKey");
const editModelInput = document.getElementById("editModel");
const editStatus = document.getElementById("editStatus");
const saveModelBtn = document.getElementById("saveModelBtn");
const toggleEditApiKeyBtn = document.getElementById("toggleEditApiKey");

let editingModelId = null;

const logContent = document.getElementById("logContent");
const clearLogBtn = document.getElementById("clearLog");

// State
let isRunning = false;
let hasScanned = false;
// 内容脚本正在扫描（从它推来的 stateChange 里知道）：扫描期间三个动作按钮都置灰
let isScanning = false;

// 这个面板当前对应的标签页：跟着浏览器的活动标签页走（chrome.tabs.onActivated）。
// 内容脚本推来的消息带着它所在的标签页；不是这个标签页的（比如别的标签页在后台用快捷键答题）和这个面板无关
let panelTabId = null;
// 绑定标签页最后一次知道的网址：扫描时判断是不是系统页面、查站点题库绑定都要用
let panelTabUrl = "";
// 面板自己所在的标签页 id（真侧栏不是标签页，这里是 null）。自己变成活动标签页时不跟着换绑
let selfTabId = null;

// 当前活动的标签页（没有就返回 null），顺便记住它
async function queryActiveTab() {
  const tabs = await chrome.tabs.query({ active: true, currentWindow: true });
  if (tabs[0]) {
    panelTabId = tabs[0].id;
    panelTabUrl = tabs[0].url || "";
  }
  return tabs[0] || null;
}

// 面板当前绑定的标签页。绑定过就只按 id 取最新信息，不再问「现在活动的是谁」：
// 发消息那一刻用户可能已经切走了，按活动标签页发会把动作落到别的页面上
async function getBoundTab() {
  if (panelTabId === null) return queryActiveTab();
  const tabId = panelTabId;
  let url = panelTabUrl;
  try {
    const tab = await chrome.tabs.get(tabId);
    if (tab && tab.url) {
      url = tab.url;
      // 按 id 取到的是最新网址：顺手更新绑定缓存（期间可能已经切走，只更新还绑着的那个）
      if (tabId === panelTabId) panelTabUrl = url;
    }
  } catch (_error) {
    // 标签页已经关了：保留最后一次知道的网址，让扫描的失败分支照实说明
  }
  return { id: tabId, url };
}

// 没有内容脚本、也不该往上注入的页面
function isRestrictedUrl(url) {
  return (
    !url ||
    url.startsWith("chrome://") ||
    url.startsWith("chrome-extension://") ||
    url.startsWith("edge://") ||
    url.startsWith("about:")
  );
}

// ---- 面板跟随活动标签页 ----
// 真侧栏是常驻的，切换标签页不会重新打开面板。不跟的话面板会一直挂着旧标签页的状态：
// 点「暂停」时 stop 发到新标签页，原来那一轮没停，它的状态推送又被消息过滤丢掉，面板写「已暂停」是假的

function getTabInfo(tabId) {
  return new Promise((resolve) => {
    try {
      chrome.tabs.get(tabId, (tab) => {
        void chrome.runtime.lastError;
        resolve(tab || null);
      });
    } catch (_error) {
      resolve(null);
    }
  });
}

// 问一个标签页的内容脚本现在的状态；连不上（没有内容脚本、标签页已经关了）回 null
function requestTabStatus(tabId) {
  return new Promise((resolve) => {
    chrome.tabs.sendMessage(tabId, { action: "getStatus" }, (response) => {
      if (chrome.runtime.lastError) {
        resolve(null);
        return;
      }
      resolve(response || null);
    });
  });
}

// 切换标签页的瞬间：先清掉旧标签页的数字和按钮，等新标签页回话再填。
// 不能把旧标签页的「答题中」挂在新标签页上
function showConnectingState() {
  questionCount.textContent = "0";
  answeredCount.textContent = "0";
  hasScanned = false;
  isRunning = false;
  isScanning = false;
  startBtn.disabled = true;
  scanBtn.disabled = true;
  startBtnText.textContent = "开始自动答题";
  startBtn.classList.remove("btn-warning");
  startBtn.classList.add("btn-dark");
  updateStatus("running", "连接中...");
  syncAnswerOneButton();
}

// 这个标签页没法接上（系统页面、已经关掉、没有内容脚本）：数字归 0，开始 / 答一题置灰，
// 「扫描」恢复可点：用户再点一次会得到准确的失败说明
function showDisconnectedState(statusText) {
  questionCount.textContent = "0";
  answeredCount.textContent = "0";
  hasScanned = false;
  isRunning = false;
  isScanning = false;
  startBtn.disabled = true;
  scanBtn.disabled = false;
  startBtnText.textContent = "开始自动答题";
  startBtn.classList.remove("btn-warning");
  startBtn.classList.add("btn-dark");
  updateStatus("error", statusText);
  syncAnswerOneButton();
}

// 把 getStatus 的回话画到面板上：题数、已答数、运行态、扫描态和按钮亮灰一起换
function applyStatusResponse(response, { initial = false } = {}) {
  if (!response) {
    showDisconnectedState("连接失败");
    return;
  }

  const count = Number(response.questionCount) || 0;
  questionCount.textContent = count;
  answeredCount.textContent = Number(response.answeredCount) || 0;
  hasScanned = count > 0;

  if (response.isScanning) {
    setScanningState(true);
    return;
  }

  setRunningState(Boolean(response.isRunning));
  if (!response.isRunning) {
    // 重开面板时保持原来的「等待开始」，不要凭空冒出「就绪」
    updateStatus("ready", hasScanned ? "就绪" : "等待开始");
  }

  if (initial) {
    if (response.isRunning) {
      addLog("info", "检测到正在运行的任务");
    } else if (hasScanned) {
      addLog("info", "检测到已扫描题目，可以开始");
    }
  }
}

// 换到 tabId：同步换绑（旧标签页的消息从这一刻起都丢掉），再异步问新标签页的状态
async function followTab(tabId) {
  if (tabId === selfTabId) return;
  panelTabId = tabId;
  panelTabUrl = "";
  showConnectingState();

  const tab = await getTabInfo(tabId);
  if (tabId !== panelTabId) return; // 等的时候又切走了
  if (!tab) {
    showDisconnectedState("连接失败");
    return;
  }

  panelTabUrl = tab.url || "";
  checkSiteBinding(panelTabUrl);

  if (isRestrictedUrl(tab.url)) {
    showDisconnectedState("系统页面");
    return;
  }

  const response = await requestTabStatus(tabId);
  if (tabId !== panelTabId) return; // 回话回来之前又切走了，这次的结果作废
  applyStatusResponse(response);
}

// 同一个标签页整页跳转（或者换了网址）：重新问一次状态，接上续答会话，别停在旧的「答题中」
async function refreshTabStatus(tabId) {
  const tab = await getTabInfo(tabId);
  if (tabId !== panelTabId) return;
  if (!tab) {
    showDisconnectedState("连接失败");
    return;
  }

  panelTabUrl = tab.url || panelTabUrl;
  if (isRestrictedUrl(tab.url)) {
    showDisconnectedState("系统页面");
    return;
  }

  const response = await requestTabStatus(tabId);
  if (tabId !== panelTabId) return;
  applyStatusResponse(response);
}

function setupTabTracking() {
  chrome.tabs.onActivated.addListener(({ tabId }) => {
    if (tabId === selfTabId) return;
    followTab(tabId).catch((error) => {
      console.warn("[popup] 跟随标签页失败:", error);
      if (tabId === panelTabId) showDisconnectedState("连接失败");
    });
  });

  chrome.tabs.onUpdated.addListener((tabId, changeInfo) => {
    if (tabId !== panelTabId) return;
    // 只有整页跳转才重新问：标题变化、favicon 变化不用管
    const navigated = changeInfo.status === "complete" || typeof changeInfo.url === "string";
    if (!navigated) return;
    if (typeof changeInfo.url === "string") {
      panelTabUrl = changeInfo.url;
      checkSiteBinding(changeInfo.url);
    }
    refreshTabStatus(tabId).catch((error) => {
      console.warn("[popup] 刷新标签页状态失败:", error);
      if (tabId === panelTabId) showDisconnectedState("连接失败");
    });
  });

  if (chrome.windows && chrome.windows.onFocusChanged) {
    chrome.windows.onFocusChanged.addListener((windowId) => {
      if (windowId === chrome.windows.WINDOW_ID_NONE) return;
      chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
        void chrome.runtime.lastError;
        const tab = tabs && tabs[0];
        if (tab && tab.id !== panelTabId) {
          followTab(tab.id).catch(() => {});
        }
      });
    });
  }
}

// 先确认面板自己是不是一个标签页：真侧栏不是标签页（getCurrent 回 undefined），
// 把 popup.html 当普通标签页打开时（调试 / 测试）它是。
// 只有真侧栏才跟随活动标签页：普通标签页形态下面板自己就是活动标签页，跟在后面的标签页会来回切；
// 普通标签页形态仍是「打开时绑定哪个标签页就只认它」，内容脚本消息过滤保持原样
try {
  chrome.tabs.getCurrent((tab) => {
    void chrome.runtime.lastError;
    selfTabId = tab ? tab.id : null;
    if (selfTabId === null) setupTabTracking();
  });
} catch (_error) {
  // 拿不到自己是不是标签页：按真侧栏处理（跟随）
  selfTabId = null;
  setupTabTracking();
}

// Initialize
document.addEventListener("DOMContentLoaded", async () => {
  await initModels();

  // Check active session
  const tab = await queryActiveTab();
  if (!tab) return;

  const response = await requestTabStatus(tab.id);
  // 刚打开、内容脚本还没就位时保持默认的「等待开始」，不要先报错
  if (response) applyStatusResponse(response, { initial: true });
});

// --- Modal Logic ---
function openModal() {
  settingsModal.classList.add("open");
  renderModelList();
  // 每次打开都从头开始：不留上次的行内提示
  clearHotkeyHints();
  renderHotkeys();
}

function closeModal() {
  settingsModal.classList.remove("open");
  stopHotkeyRecording();
}

function openEditModal(modelId = null) {
  stopHotkeyRecording();
  editingModelId = modelId;
  editModelModal.classList.add("open");

  if (modelId) {
    editModalTitle.textContent = "编辑模型";
    loadModelForEdit(modelId);
  } else {
    editModalTitle.textContent = "添加模型";
    editNameInput.value = "";
    editBaseUrlInput.value = "https://api.openai.com/v1";
    editApiKeyInput.value = "";
    editModelInput.value = "";
  }
}

function closeEditModal() {
  editModelModal.classList.remove("open");
  editingModelId = null;
}

openSettingsBtn.addEventListener("click", openModal);
closeSettingsBtn.addEventListener("click", closeModal);
closeSettingsBackdrop.addEventListener("click", closeModal);
addModelBtn.addEventListener("click", () => openEditModal());
closeEditBtn.addEventListener("click", closeEditModal);
closeEditBackdrop.addEventListener("click", closeEditModal);

exportModelBtn.addEventListener("click", async () => {
  const data = await chrome.storage.sync.get([
    "aiModels",
    "activeModelId",
    "answerStrategy",
  ]);
  const payload = {
    version: 1,
    exportedAt: new Date().toISOString(),
    aiModels: data.aiModels || [],
    activeModelId: data.activeModelId || AppSettings.BUILTIN_MODEL.id,
    answerStrategy: data.answerStrategy || "local_first",
  };

  const blob = new Blob([JSON.stringify(payload, null, 2)], {
    type: "application/json",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "ai-answer-bot-config.json";
  a.click();
  URL.revokeObjectURL(url);
  addLog("success", "配置已导出");
});

importModelBtn.addEventListener("click", () => {
  importModelFile.value = "";
  importModelFile.click();
});

importModelFile.addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;

  try {
    const text = await file.text();
    const json = JSON.parse(text);
    const models = Array.isArray(json.aiModels) ? json.aiModels : [];
    let activeModelId = json.activeModelId || AppSettings.BUILTIN_MODEL.id;
    if (!models.find((m) => m.id === activeModelId)) {
      activeModelId = models[0]?.id || AppSettings.BUILTIN_MODEL.id;
    }

    const updates = { aiModels: models, activeModelId };
    if (json.answerStrategy) {
      updates.answerStrategy = json.answerStrategy;
    }

    await chrome.storage.sync.set(updates);
    renderModelList();
    addLog("success", "配置已导入");
  } catch (err) {
    addLog("error", "导入失败：文件格式不正确");
  }
});

// --- Template Management ---
const openTemplatesBtn = document.getElementById("openTemplatesBtn");
openTemplatesBtn.addEventListener("click", () => {
  window.location.href = "template-manager.html";
});

// --- Question Bank Management ---
const openBankBtn = document.getElementById("openBankBtn");
openBankBtn.addEventListener("click", () => {
  window.location.href = "question-bank.html";
});

// 检查当前站点是否有关联题库。切换标签页、整页跳转以后都要按新网址重新查一次
async function checkSiteBinding(url) {
  let siteUrl = url;
  if (!siteUrl) {
    const tab = await getBoundTab();
    if (!tab || !tab.url) return;
    siteUrl = tab.url;
  }

  try {
    const response = await chrome.runtime.sendMessage({
      action: 'getBindingForUrl',
      url: siteUrl
    });

    // 查的时候面板又切走了：这次结果属于旧站点，不要画到新站点上（新站点会再查一次）
    if (siteUrl !== panelTabUrl) return;

    if (response && response.success && response.binding) {
      renderBankSelector(response.binding);
    } else {
      // 新站点没有绑定：把上一个站点的题库列表收起来
      hideBankSelector();
    }
  } catch (e) {
    console.log('[popup] 题库关联检查失败:', e);
    hideBankSelector();
  }
}

function hideBankSelector() {
  const selector = document.getElementById("bankSelector");
  const list = document.getElementById("bankCheckboxList");
  if (selector) selector.style.display = "none";
  if (list) list.innerHTML = "";
}

function renderBankSelector(binding) {
  const selector = document.getElementById("bankSelector");
  const list = document.getElementById("bankCheckboxList");
  const status = document.getElementById("bankStatus");

  if (!binding || !binding.banks || binding.banks.length === 0) {
    selector.style.display = "none";
    return;
  }

  selector.style.display = "";
  const activeIds = binding.activeBankIds || [];
  status.textContent = `${activeIds.length}/${binding.banks.length} 激活`;

  list.innerHTML = binding.banks.map(bank => `
    <label class="bank-check-item">
      <input type="checkbox" value="${bank.id}" ${activeIds.includes(bank.id) ? 'checked' : ''} data-pattern="${binding.pattern}">
      <span>${bank.name} (${bank.questionCount}题)</span>
    </label>
  `).join('');

  // 绑定 checkbox 事件
  list.querySelectorAll('input[type="checkbox"]').forEach(cb => {
    cb.addEventListener('change', async () => {
      const pattern = cb.dataset.pattern;
      const checkedIds = Array.from(list.querySelectorAll('input:checked')).map(c => c.value);
      status.textContent = `${checkedIds.length}/${binding.banks.length} 激活`;

      await chrome.runtime.sendMessage({
        action: 'setActiveBanks',
        sitePattern: pattern,
        activeBankIds: checkedIds
      });
    });
  });
}

// 初始化时检查题库
checkSiteBinding();

// --- Answer Strategy ---
const answerStrategySelect = document.getElementById("answerStrategy");

async function initAnswerStrategy() {
  try {
    const result = await chrome.storage.sync.get(["answerStrategy"]);
    answerStrategySelect.value = result.answerStrategy || "local_first";
  } catch (_e) {
    answerStrategySelect.value = "local_first";
  }
}

answerStrategySelect.addEventListener("change", async () => {
  await chrome.storage.sync.set({ answerStrategy: answerStrategySelect.value });
});

initAnswerStrategy();

// --- Page Marks ---
const pageMarksToggle = document.getElementById("pageMarksToggle");

// 勾选框永远跟着存储走：自己写完、写失败退回、别的面板实例改了，都以存储里的为准
async function refreshPageMarksToggle() {
  pageMarksToggle.checked = await AppSettings.getPageMarksEnabled();
}

async function initPageMarks() {
  try {
    await refreshPageMarksToggle();
  } catch (_e) {
    pageMarksToggle.checked = true;
  }
}

pageMarksToggle.addEventListener("change", async () => {
  const next = pageMarksToggle.checked;
  try {
    await chrome.storage.sync.set({ pageMarks: next });
  } catch (error) {
    // 没写进去：勾选框退回存储里的值，别让界面和实际用的对不上
    addLog("error", `页面标记没有保存成功：${(error && error.message) || error}`);
    pageMarksToggle.checked = !next;
    refreshPageMarksToggle().catch(() => {});
  }
});

// 存储在别处被改了（另一个面板实例、同步过来的）：勾选框立刻跟着变。没存过按开处理，和 getPageMarksEnabled 一致
AppSettings.onChange((changes) => {
  if (changes.pageMarks) {
    pageMarksToggle.checked = changes.pageMarks.newValue !== false;
  }
});

initPageMarks();

// --- Hotkeys ---
// 三个快捷键存在 chrome.storage.sync 的 hotkeys 里（{ scan, toggle, single }，空串 = 关闭）。
// 存储串怎么拼、怎么显示在 AppSettings 里；这里只管设置弹窗里的三行录制，和面板上操作按钮下面那一行小字。
const hotkeyList = document.getElementById("hotkeyList");
const hotkeyText = document.getElementById("hotkeyText");

// action 是存储里的键名，name 是设置里的叫法，short 是面板上那一行里的叫法。
// 增减一个快捷键只要在这里加一项：设置的行、小字、查重都跟着它走
const HOTKEY_ACTIONS = [
  { action: "scan", name: "扫描题目", short: "扫描" },
  { action: "toggle", name: "开始 / 暂停", short: "开始 / 暂停" },
  { action: "single", name: "答一题", short: "答一题" },
];

// 每一行只建一次，之后只改文字：录制时按钮不会因为重建而丢焦点，
// 焦点在按钮上按空格 / 回车才仍然是普通点击
const hotkeyRows = {};
for (const { action, name } of HOTKEY_ACTIONS) {
  hotkeyList.insertAdjacentHTML(
    "beforeend",
    `<div class="hotkey-item" data-hotkey="${action}">
      <div class="hotkey-row">
        <span class="hotkey-name">${name}</span>
        <button type="button" class="btn btn-outline hotkey-record"></button>
        <button type="button" class="btn-text hotkey-clear">清除</button>
      </div>
      <div class="hotkey-hint"></div>
    </div>`,
  );
  hotkeyRows[action] = {
    recordBtn: hotkeyList.querySelector(`[data-hotkey="${action}"] .hotkey-record`),
    hint: hotkeyList.querySelector(`[data-hotkey="${action}"] .hotkey-hint`),
  };
}

let hotkeys = null; // AppSettings.getHotkeys() 的结果；读回来之前不动界面
let recordingAction = null; // 正在录哪一行；null = 没在录
const hotkeyHints = {}; // 拒绝某次按键时写在那一行里的提示，键和 HOTKEY_ACTIONS 一致
for (const { action } of HOTKEY_ACTIONS) hotkeyHints[action] = "";

function clearHotkeyHints() {
  for (const { action } of HOTKEY_ACTIONS) hotkeyHints[action] = "";
}

function hotkeyLabel(combo) {
  return combo ? AppSettings.comboToDisplay(combo) : "未设置";
}

// 三行里和别的行用了同一个键：在行内说清楚按下去先执行哪个（扫描 > 开始 / 暂停 > 答一题）。
// 每次画界面时现算，不进 hotkeyHints：录制被拒的提示优先，clearHotkeyHints 也不会把它清掉
function duplicateHotkeyHint(action) {
  const combo = hotkeys[action];
  if (!combo) return "";
  const winner = HOTKEY_ACTIONS.find((item) => hotkeys[item.action] === combo);
  if (!winner) return "";
  const other =
    winner.action === action
      ? HOTKEY_ACTIONS.find((item) => item.action !== action && hotkeys[item.action] === combo)
      : winner;
  if (!other) return "";
  return `和「${other.name}」是同一个键，按了先${winner.short}`;
}

function renderHotkeys() {
  if (!hotkeys) return;
  for (const { action } of HOTKEY_ACTIONS) {
    const { recordBtn, hint } = hotkeyRows[action];
    const recording = recordingAction === action;
    recordBtn.textContent = recording ? "请按下组合键…" : hotkeyLabel(hotkeys[action]);
    recordBtn.classList.toggle("recording", recording);
    hint.textContent = hotkeyHints[action] || duplicateHotkeyHint(action);
  }
  const summary = HOTKEY_ACTIONS.map(({ action, short }) => `${hotkeyLabel(hotkeys[action])} ${short}`);
  hotkeyText.textContent = `快捷键：${summary.join(" · ")}`;
}

// 界面永远从存储读回来再画：自己写完、或者别的面板实例改了，都走这里
async function refreshHotkeys() {
  hotkeys = await AppSettings.getHotkeys();
  renderHotkeys();
}

AppSettings.onChange((changes) => {
  if (changes.hotkeys) refreshHotkeys();
});
refreshHotkeys();

const hasHotkeyHint = () => HOTKEY_ACTIONS.some(({ action }) => hotkeyHints[action] !== "");

function stopHotkeyRecording() {
  if (recordingAction === null && !hasHotkeyHint()) return;
  recordingAction = null;
  clearHotkeyHints();
  renderHotkeys();
}

// 把某一行的快捷键写成 combo（空串 = 关闭）。按钮上的字等存储写完、读回来才换
async function writeHotkey(action, combo) {
  recordingAction = null;
  clearHotkeyHints();
  try {
    await chrome.storage.sync.set({ hotkeys: { ...hotkeys, [action]: combo } });
  } catch (error) {
    // 没写进去：记一笔。按钮上的字照旧等从存储读回来再画，和实际生效的保持一致
    addLog("error", `快捷键没有保存成功：${(error && error.message) || error}`);
  }
  await refreshHotkeys();
}

hotkeyList.addEventListener("click", (event) => {
  if (!hotkeys) return; // 还没从存储读回来
  const button = event.target.closest("button");
  if (!button) return;
  const action = button.closest("[data-hotkey]").dataset.hotkey;

  if (button.classList.contains("hotkey-record")) {
    // 再点一次正在录的那一行 = 取消；点另一行 = 换成录它。同一时间只有一行在录
    recordingAction = recordingAction === action ? null : action;
    clearHotkeyHints();
    renderHotkeys();
  } else {
    writeHotkey(action, "");
  }
});

// 焦点在按钮上时按空格 / 回车 = 点它一下，不是录制输入
function isButtonActivation(event) {
  const unmodified = !event.ctrlKey && !event.altKey && !event.shiftKey && !event.metaKey;
  return unmodified && ["Space", "Enter", "NumpadEnter"].includes(event.code) && Boolean(event.target?.closest?.("button"));
}

// 录制中：等用户按下一个组合键。挂在捕获阶段，比面板里别的按键处理先拿到
document.addEventListener(
  "keydown",
  async (event) => {
    const action = recordingAction;
    if (action === null) return;

    if (event.code === "Escape") {
      event.preventDefault();
      stopHotkeyRecording();
      return;
    }
    if (isButtonActivation(event)) return;
    if (AppSettings.isIgnoredTarget(event.target)) {
      // 跑到输入框里打字去了：这次录制不要了，也别把打字的内容（比如 ⌘V 粘贴）录进去
      stopHotkeyRecording();
      return;
    }
    if (AppSettings.isIgnoredEvent(event)) return;
    // 按住 Ctrl 等修饰键时先到的是修饰键自己的 keydown，等主键
    if (AppSettings.isModifierCode(event.code)) return;

    const reject = (message) => {
      hotkeyHints[action] = message;
      renderHotkeys();
    };
    const combo = AppSettings.eventToCombo(event);
    if (!combo) {
      // 空串只有两种情况：主键不成立（修饰键自己、Unidentified、code 为空），
      // 或者单独按了 Enter / Tab / 空格 / 方向键这类导航键——后者要配上修饰键才能录
      reject("这个键不能单独录：请换字母、数字、F1–F12，或加上 Ctrl / Alt / Shift / ⌘ 一起按");
      return;
    }
    // 录下来的键不让它再去做浏览器自己的事（比如 Alt+← 后退）
    event.preventDefault();
    // 和别的任何一行重复都不收：三行里只要有一行已经是这个组合就拦下
    const other = HOTKEY_ACTIONS.find((item) => item.action !== action && combo === hotkeys[item.action]);
    if (other) {
      reject(`和「${other.name}」重复了，请换一个组合键`);
      return;
    }
    // 录完这个键就不归快捷键监听管了：writeHotkey 会同步结束录制，同一次按键不能顺势触发扫描 / 答题
    event.stopImmediatePropagation();
    await writeHotkey(action, combo);
  },
  true,
);

// 面板页里的快捷键：和在网页里按是同一个意思（扫描键 = 点「扫描」，开始 / 暂停键 = 点那个按钮）。
// 挂在录制监听后面：录制中的按键归录制，不触发
function onPanelHotkey(event) {
  if (recordingAction !== null) return;
  if (editModelModal.classList.contains("open")) return;
  if (!hotkeys) return;
  if (AppSettings.isIgnoredEvent(event) || AppSettings.isIgnoredTarget(event.target)) return;

  // 几个键设成一样时：扫描优先，其次是开始 / 暂停，最后是答一题。
  // 答题中扫描按钮是灰的：同一个键还绑了开始 / 暂停时，这一下就是暂停（别再空按一下什么都不做）
  if (AppSettings.matchesHotkey(event, hotkeys.scan)) {
    event.preventDefault();
    event.stopPropagation();
    if (!scanBtn.disabled) {
      scanBtn.click();
      return;
    }
    if (!isRunning) return; // 扫描中（或按钮灰着但没在答题）：不往下走
  }
  const toggleMatch = AppSettings.matchesHotkey(event, hotkeys.toggle);
  if (!toggleMatch && !AppSettings.matchesHotkey(event, hotkeys.single)) return;

  event.preventDefault();
  event.stopPropagation();
  // 开始 / 暂停键 = 点那个按钮（运行中就是暂停）
  if (toggleMatch && isRunning) {
    startBtn.click();
    return;
  }
  const button = toggleMatch ? startBtn : answerOneBtn;
  if (!button.disabled) {
    button.click();
    return;
  }
  // 还没扫到题：这个按钮点不了。扫描现在只识别不答题，扫到了要替用户把按钮也按下去，
  // 一键全自动的用法才和以前一样
  if (scanBtn.disabled) return;
  scanActiveTab()
    .then((count) => {
      if (count > 0) button.click();
    })
    .catch((error) => {
      addLog("error", `扫描失败：${(error && error.message) || error}`);
    });
}
document.addEventListener("keydown", onPanelHotkey, true);

// --- Model Management Logic ---
toggleEditApiKeyBtn.addEventListener("click", () => {
  const type = editApiKeyInput.type === "password" ? "text" : "password";
  editApiKeyInput.type = type;
  toggleEditApiKeyBtn.style.opacity = type === "text" ? "1" : "0.6";
});

async function initModels() {
  const data = await chrome.storage.sync.get([
    "aiModels",
    "activeModelId",
    "baseUrl",
    "apiKey",
    "model",
  ]);

  // Migrate old config to new structure
  if (!data.aiModels && data.apiKey) {
    // 旧字段怎么拼成模型，和内容脚本在面板没开时的回落是同一个函数
    const customModel = AppSettings.modelFromLegacy(data);
    await chrome.storage.sync.set({
      aiModels: [customModel],
      activeModelId: customModel.id,
    });
  } else if (!data.aiModels) {
    // First time, set builtin as active
    await chrome.storage.sync.set({
      aiModels: [],
      activeModelId: AppSettings.BUILTIN_MODEL.id,
    });
  }
}

async function renderModelList() {
  const models = await AppSettings.getAllModels();
  const data = await chrome.storage.sync.get(["activeModelId"]);
  const activeId = data.activeModelId || AppSettings.BUILTIN_MODEL.id;

  modelList.innerHTML = models
    .map(
      (model) => `
    <div class="model-item ${
      model.id === activeId ? "active" : ""
    }" data-model-id="${model.id}">
      <input type="radio" name="activeModel" class="model-radio" value="${
        model.id
      }" ${model.id === activeId ? "checked" : ""}>
      <div class="model-info">
        <div class="model-name">
          ${model.name}
          ${model.builtin ? '<span class="model-badge">内置</span>' : ""}
        </div>
        <div class="model-meta">${model.model}</div>
      </div>
      <div class="model-actions">
        ${
          !model.builtin
            ? `
          <button class="icon-btn edit-model-btn" data-model-id="${model.id}">
            <svg width="16" height="16" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M11 5H6a2 2 0 00-2 2v11a2 2 0 002 2h11a2 2 0 002-2v-5m-1.414-9.414a2 2 0 112.828 2.828L11.828 15H9v-2.828l8.586-8.586z" /></svg>
          </button>
          <button class="icon-btn delete-model-btn" data-model-id="${model.id}">
            <svg width="16" height="16" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16" /></svg>
          </button>
        `
            : ""
        }
      </div>
    </div>
  `
    )
    .join("");

  // Add click event to entire model card
  document.querySelectorAll(".model-item").forEach((item) => {
    item.addEventListener("click", async (e) => {
      // Don't trigger if clicking on action buttons
      if (
        e.target.closest(".edit-model-btn") ||
        e.target.closest(".delete-model-btn")
      ) {
        return;
      }

      const modelId = item.dataset.modelId;
      const model = models.find((m) => m.id === modelId);

      await chrome.storage.sync.set({ activeModelId: modelId });
      addLog("success", `已使用${model.name}模型`);
      closeModal();
    });
  });

  // Add event listeners for radio buttons
  document.querySelectorAll(".model-radio").forEach((radio) => {
    radio.addEventListener("change", async (e) => {
      e.stopPropagation();
      await chrome.storage.sync.set({ activeModelId: e.target.value });
      renderModelList();
    });
  });

  // Add event listeners for edit buttons
  document.querySelectorAll(".edit-model-btn").forEach((btn) => {
    btn.addEventListener("click", (e) => {
      e.stopPropagation();
      const modelId = e.currentTarget.dataset.modelId;
      openEditModal(modelId);
    });
  });

  // Add event listeners for delete buttons
  document.querySelectorAll(".delete-model-btn").forEach((btn) => {
    btn.addEventListener("click", async (e) => {
      e.stopPropagation();
      const modelId = e.currentTarget.dataset.modelId;
      if (!confirm("确定要删除这个模型吗？")) return;

      const data = await chrome.storage.sync.get(["aiModels", "activeModelId"]);
      const models = (data.aiModels || []).filter((m) => m.id !== modelId);

      const updates = { aiModels: models };
      if (data.activeModelId === modelId) {
        updates.activeModelId = AppSettings.BUILTIN_MODEL.id;
      }

      await chrome.storage.sync.set(updates);
      renderModelList();
    });
  });
}

async function loadModelForEdit(modelId) {
  const models = await AppSettings.getAllModels();
  const model = models.find((m) => m.id === modelId);
  if (model) {
    editNameInput.value = model.name;
    editBaseUrlInput.value = model.baseUrl;
    editApiKeyInput.value = model.apiKey;
    editModelInput.value = model.model;
  }
}

saveModelBtn.addEventListener("click", async () => {
  const name = editNameInput.value.trim();
  const baseUrl = editBaseUrlInput.value.trim();
  const apiKey = editApiKeyInput.value.trim();
  const model = editModelInput.value.trim();

  if (!name || !baseUrl || !apiKey || !model) {
    showEditStatus("error", "请填写所有配置项");
    return;
  }

  saveModelBtn.disabled = true;
  saveModelBtn.textContent = "保存中...";

  const data = await chrome.storage.sync.get(["aiModels"]);
  const models = data.aiModels || [];

  let savedModelId = null;

  if (editingModelId) {
    // Edit existing
    const index = models.findIndex((m) => m.id === editingModelId);
    if (index !== -1) {
      models[index] = { ...models[index], name, baseUrl, apiKey, model };
      savedModelId = editingModelId;
    }
  } else {
    // Add new
    savedModelId = "custom-" + Date.now();
    models.push({
      id: savedModelId,
      name,
      baseUrl,
      apiKey,
      model,
      builtin: false,
    });
  }

  const updates = { aiModels: models };
  if (!editingModelId && savedModelId) {
    updates.activeModelId = savedModelId;
  }
  await chrome.storage.sync.set(updates);

  setTimeout(() => {
    saveModelBtn.disabled = false;
    saveModelBtn.textContent = "保存";
    showEditStatus("success", !editingModelId ? "保存成功，已设为当前模型" : "保存成功");
    setTimeout(() => {
      closeEditModal();
      renderModelList();
    }, 500);
  }, 300);
});

function showEditStatus(type, message) {
  editStatus.textContent = message;
  editStatus.className = `config-status ${type}`;
  setTimeout(() => {
    editStatus.textContent = "";
    editStatus.className = "config-status";
  }, 3000);
}

// --- Action Logic ---

// 确保 content script 已注入到目标页面
async function ensureContentScriptInjected(tabId) {
  try {
    // 先尝试发送一个测试消息
    return new Promise((resolve) => {
      chrome.tabs.sendMessage(tabId, { action: "getStatus" }, (response) => {
        if (chrome.runtime.lastError) {
          // Content script 未加载，尝试注入
          console.log("[popup] Content script 未加载，尝试注入...");
          injectContentScript(tabId)
            .then(resolve)
            .catch(() => resolve(false));
        } else {
          // 已加载
          resolve(true);
        }
      });
    });
  } catch (e) {
    console.error("[popup] 检查 content script 失败:", e);
    return false;
  }
}

// 程序化注入 content script
async function injectContentScript(tabId) {
  try {
    // 检查是否是可以注入的页面
    const tab = await chrome.tabs.get(tabId);
    if (
      !tab.url ||
      tab.url.startsWith("chrome://") ||
      tab.url.startsWith("chrome-extension://") ||
      tab.url.startsWith("edge://") ||
      tab.url.startsWith("about:")
    ) {
      console.log("[popup] 无法在系统页面注入脚本");
      return false;
    }

    // 注入 CSS
    await chrome.scripting.insertCSS({
      target: { tabId },
      files: ["content.css"],
    });

    // 按顺序注入 JS 模块
    await chrome.scripting.executeScript({
      target: { tabId },
      files: [
        "lib/xlsx.mini.js",
        "modules/site-matcher.js",
        "modules/template-manager.js",
        "modules/scanner-enhanced.js",
        "modules/xlsx-parser.js",
        "modules/question-bank-manager.js",
        "modules/question-bank-matcher.js",
        "modules/app-settings.js",
        "content.js",
      ],
    });

    console.log("[popup] Content script 注入成功");
    // 等待脚本初始化
    await new Promise((resolve) => setTimeout(resolve, 200));
    return true;
  } catch (e) {
    console.error("[popup] 注入 content script 失败:", e);
    return false;
  }
}

// 扫描失败：这个页面的旧结果不再算数，开始 / 答一题置灰，日志照实写
function failScan(level, message, statusText) {
  hasScanned = false;
  questionCount.textContent = "0";
  startBtn.disabled = true;
  addLog(level, message);
  updateStatus(level === "warning" ? "ready" : "error", statusText);
  syncAnswerOneButton();
}

// 1. Scan：只识别，不答题。扫到几题就更新面板，「开始自动答题」跟着可点。
// 返回扫到的题数（没扫到、出错都是 0），面板上的快捷键要接着开始答题时用得上。
// 整段包在 try/finally 里：任何一步抛错（读配置、取标签页）都要让按钮复位，不能永久卡灰
async function scanActiveTab() {
  scanBtn.disabled = true;
  startBtn.disabled = true;
  syncAnswerOneButton();
  try {
    const activeModel = await AppSettings.getActiveModel();
    const config = {
      baseUrl: activeModel.baseUrl,
      apiKey: activeModel.apiKey,
      model: activeModel.model,
    };

    addLog("info", "正在扫描题目...");
    updateStatus("running", "扫描中...");

    // 用面板当前绑定的标签页：切换标签页以后扫描的也是屏幕上那一个
    const tab = await getBoundTab();
    if (!tab) {
      failScan("error", "无法获取当前标签页", "连接失败");
      return 0;
    }

    if (isRestrictedUrl(tab.url)) {
      failScan("error", "请切换到有题目的网页再扫描", "系统页面");
      return 0;
    }

    // 确保 content script 已注入
    const injected = await ensureContentScriptInjected(tab.id);
    if (!injected) {
      failScan("error", "无法连接到页面，请刷新页面后重试", "连接失败");
      return 0;
    }

    return await new Promise((resolve) => {
      chrome.tabs.sendMessage(tab.id, { action: "scan", config }, (response) => {
        if (chrome.runtime.lastError) {
          failScan("error", "连接失败，请刷新页面后重试", "连接失败");
          resolve(0);
          return;
        }

        if (response && response.success) {
          questionCount.textContent = response.count;
          hasScanned = response.count > 0;
          startBtn.disabled = !hasScanned;
          addLog("success", `扫描完成: ${response.count} 题`);
          updateStatus("ready", hasScanned ? "扫描完成" : "未发现题目");
          if (hasScanned) addLog("info", "扫描完成，点「开始自动答题」开始答题");
          resolve(response.count);
        } else {
          failScan("warning", response?.message || "未发现题目", "未发现题目");
          resolve(0);
        }
      });
    });
  } catch (error) {
    failScan("error", `扫描失败：${(error && error.message) || error}`, "扫描失败");
    return 0;
  } finally {
    // 扫描途中「扫描」「答一题」跟着置灰；扫完、出错、没扫到都恢复成可点，
    // 具体的亮灰（扫到没扫到）由上面的结果分支决定
    scanBtn.disabled = false;
    syncAnswerOneButton();
  }
}

scanBtn.addEventListener("click", () => {
  scanActiveTab().catch((error) => {
    addLog("error", `扫描失败：${(error && error.message) || error}`);
  });
});

// 这个标签页能不能答题：系统页面上没有内容脚本；普通页面连不上内容脚本时先试着补注入。
// 两种都不行就在面板上说明原因，返回 false
async function ensureAnswerableTab(tab) {
  // 检查是否是系统页面
  if (isRestrictedUrl(tab.url)) {
    addLog("error", "请切换到有题目的网页");
    return false;
  }

  // 确保 content script 已注入
  const injected = await ensureContentScriptInjected(tab.id);
  if (!injected) {
    addLog("error", "无法连接到页面，请刷新页面后重试");
    return false;
  }
  return true;
}

async function startAnsweringForTab(tab) {
  if (!(await ensureAnswerableTab(tab))) return;

  // Start
  const activeModel = await AppSettings.getActiveModel();
  const config = {
    baseUrl: activeModel.baseUrl,
    apiKey: activeModel.apiKey,
    model: activeModel.model,
  };

  setRunningState(true);
  addLog("info", "🚀 开始自动答题");
  chrome.tabs.sendMessage(
    tab.id,
    {
      action: "start",
      config: config,
    },
    () => {
      if (chrome.runtime.lastError) {
        setRunningState(false);
        addLog("error", "连接中断，请刷新页面后重试");
      }
    }
  );
}

// 「答一题」：只答本页第一道没答的题。消息不带配置，内容脚本用的是现在的模型；
// 进行中和结果靠内容脚本推来的状态、日志显示，这里不用等它
async function answerOneForTab(tab) {
  if (!(await ensureAnswerableTab(tab))) return;
  chrome.tabs.sendMessage(tab.id, { action: "answerOne" }, () => {
    if (chrome.runtime.lastError) addLog("error", "连接中断，请刷新页面后重试");
  });
}

answerOneBtn.addEventListener("click", async () => {
  if (answerOneBtn.disabled) return;

  // 一直用面板当前绑定的标签页：发送这一刻用户切走了也不会答到别的页面上
  const tab = await getBoundTab();
  if (!tab) {
    addLog("error", "无法获取当前标签页");
    return;
  }
  await answerOneForTab(tab);
});

// 2. Start/Pause Toggle
startBtn.addEventListener("click", async () => {
  if (!hasScanned && !isRunning) return;

  const tab = await getBoundTab();
  if (!tab) {
    addLog("error", "无法获取当前标签页");
    return;
  }

  if (isRunning) {
    // Pause/Stop
    setRunningState(false);
    addLog("warning", "已暂停答题");
    chrome.tabs.sendMessage(tab.id, { action: "stop" }, () => {
      // 标签页里可能没有内容脚本（比如打不开的页面）：读一下 lastError，不留没检查的错误
      void chrome.runtime.lastError;
    });
    // 整页跳转的瞬间页面上的脚本可能已经卸载，「暂停」到不了它那里：让 background 把续答记录也清掉
    chrome.runtime.sendMessage({ action: "clearAutoNextSession", tabId: tab.id }, () => {
      // 这条消息是发给 background 的，一定到得了；读一下 lastError，不留没检查的错误
      void chrome.runtime.lastError;
    });
  } else {
    await startAnsweringForTab(tab);
  }
});

// 扫描中：三个动作按钮都置灰，状态写「扫描中...」。扫描结束由调用方按实际状态恢复
function setScanningState(active) {
  isScanning = active;
  if (active) {
    isRunning = false;
    startBtn.disabled = true;
    scanBtn.disabled = true;
    startBtnText.textContent = "开始自动答题";
    startBtn.classList.remove("btn-warning");
    startBtn.classList.add("btn-dark");
    updateStatus("running", "扫描中...");
  }
  syncAnswerOneButton();
}

function setRunningState(active) {
  isRunning = active;
  if (active) {
    startBtn.disabled = false;
    startBtnText.textContent = "暂停答题";
    startBtn.classList.remove("btn-dark");
    startBtn.classList.add("btn-warning");
    scanBtn.disabled = true;
    updateStatus("running", "答题中...");
  } else {
    startBtn.disabled = !hasScanned; // Keep enabled if we have scanned
    startBtnText.textContent = "开始自动答题";
    startBtn.classList.remove("btn-warning");
    startBtn.classList.add("btn-dark");
    scanBtn.disabled = false;
    updateStatus("ready", "就绪");
  }
  syncAnswerOneButton();
}

// 「答一题」能不能点：扫到过题，并且现在没有在跑的东西（扫描中、答题中时扫描按钮是灰的，跟着它）。
// 按钮亮灰的地方都走这里：运行状态变化、面板重开、扫描收尾
function syncAnswerOneButton() {
  answerOneBtn.disabled = !hasScanned || scanBtn.disabled || isScanning;
}

// --- Helpers ---

function updateStatus(type, text) {
  statusDot.className = `status-dot ${type}`;
  statusText.textContent = text;
}

function addLog(type, message) {
  const time = new Date().toLocaleTimeString("zh-CN", {
    hour12: false,
    hour: "2-digit",
    minute: "2-digit",
  });
  const logItem = document.createElement("div");
  logItem.className = `log-item log-${type}`;
  logItem.innerHTML = `
    <span class="log-time">${time}</span>
    <span class="log-msg">${message}</span>
  `;
  logContent.appendChild(logItem);
  logContent.scrollTop = logContent.scrollHeight;
}

clearLogBtn.addEventListener("click", () => {
  logContent.innerHTML = "";
  addLog("info", "日志已清空");
});

// Message Listener
chrome.runtime.onMessage.addListener((message, sender) => {
  // 别的标签页里的内容脚本推来的状态（比如后台标签页在用快捷键答题）和这个面板无关，不理；
  // 没有 sender.tab 的（扩展自己的页面发来的）照旧处理
  if (sender && sender.tab && panelTabId !== null && sender.tab.id !== panelTabId) return;

  switch (message.type) {
    case "log":
      addLog(message.level, message.text);
      break;
    case "updateStats":
      questionCount.textContent = message.questionCount;
      answeredCount.textContent = message.answeredCount;
      break;
    case "stateChange":
      // 状态是内容脚本推过来的（在网页里按快捷键扫描、开始、暂停、答完）：数字和按钮跟着变
      questionCount.textContent = message.questionCount;
      answeredCount.textContent = message.answeredCount;
      hasScanned = message.questionCount > 0;
      if (message.isScanning) {
        // 扫描进行中：「扫描」「开始」「答一题」都置灰
        setScanningState(true);
      } else {
        // 扫描结束（或者普通状态变化）：按实际的运行态恢复
        setScanningState(false);
        setRunningState(Boolean(message.isRunning));
      }
      break;
    case "complete":
      setRunningState(false);
      updateStatus("ready", "完成");
      addLog("success", `🎉 全部完成 (共${message.answeredCount}题)`);
      break;
    case "error":
      setRunningState(false);
      updateStatus("error", "错误");
      addLog("error", message.text);
      break;
  }
});
