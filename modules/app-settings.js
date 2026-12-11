// App Settings Module - 面板页和内容脚本共用的设置读取
// 存储都在 chrome.storage.sync；这里只读，写入由面板负责。

(function () {
  "use strict";

  // 内置的默认模型
  const BUILTIN_MODEL = {
    id: "builtin-default",
    name: "默认",
    baseUrl: "https://d.yikfun.de5.net/",
    apiKey: "default",
    model: "Doubao-1.5-pro",
    builtin: true,
  };

  // 全部模型：内置的在前，后面是用户添加的
  async function getAllModels() {
    const data = await chrome.storage.sync.get(["aiModels"]);
    return [BUILTIN_MODEL, ...(data.aiModels || [])];
  }

  // 旧格式配置（顶层的 apiKey / baseUrl / model）拼成一个自定义模型。
  // 面板打开时的迁移、面板没开时内容脚本的回落，用的都是它，两边的口径不会分叉
  function modelFromLegacy(data) {
    return {
      id: "custom-" + Date.now(),
      name: "自定义模型",
      baseUrl: data.baseUrl || "https://api.openai.com/v1",
      apiKey: data.apiKey,
      model: data.model || "gpt-4o-mini",
      builtin: false,
    };
  }

  // 当前模型。
  // 存储里只有旧格式配置时（面板还没打开过、没来得及迁移），按面板迁移的口径把旧字段当成当前模型；这里只读不写。
  // 其余情况按 activeModelId 找；找不到对应模型时回落到内置的
  async function getActiveModel() {
    const data = await chrome.storage.sync.get(["activeModelId", "aiModels", "baseUrl", "apiKey", "model"]);
    if (!data.aiModels && data.apiKey) return modelFromLegacy(data);
    const activeId = data.activeModelId || BUILTIN_MODEL.id;
    const models = [BUILTIN_MODEL, ...(data.aiModels || [])];
    return models.find((m) => m.id === activeId) || BUILTIN_MODEL;
  }

  // 页面标记（答题时高亮当前题、答完后打绿框）开不开；没存过按开处理
  async function getPageMarksEnabled() {
    const data = await chrome.storage.sync.get(["pageMarks"]);
    return data.pageMarks !== false;
  }

  // 快捷键的默认值。存储里的 hotkeys 是 { scan, toggle, single }，空串 = 关闭
  //   scan = 扫描题目（只识别），toggle = 开始 / 暂停自动答题，single = 答一题（只处理一道）
  const DEFAULT_HOTKEYS = Object.freeze({ scan: "Alt+KeyS", toggle: "Alt+KeyA", single: "Alt+KeyQ" });

  // 修饰键自己的 event.code
  const MODIFIER_CODES = new Set([
    "ControlLeft",
    "ControlRight",
    "AltLeft",
    "AltRight",
    "ShiftLeft",
    "ShiftRight",
    "MetaLeft",
    "MetaRight",
  ]);

  function isModifierCode(code) {
    return MODIFIER_CODES.has(code);
  }

  // 存储里的快捷键；缺哪项、或哪项的值不合法，哪项就用默认值。空串（关闭）原样返回
  async function getHotkeys() {
    const data = await chrome.storage.sync.get(["hotkeys"]);
    const stored = data.hotkeys && typeof data.hotkeys === "object" ? data.hotkeys : {};
    return {
      scan: isCombo(stored.scan) ? stored.scan : DEFAULT_HOTKEYS.scan,
      toggle: isCombo(stored.toggle) ? stored.toggle : DEFAULT_HOTKEYS.toggle,
      single: isCombo(stored.single) ? stored.single : DEFAULT_HOTKEYS.single,
    };
  }

  // 页面内触发扫描时用的连接配置：和面板点「扫描」时发给页面的那三个字段一样
  async function getActiveConfig() {
    const model = await getActiveModel();
    return { baseUrl: model.baseUrl, apiKey: model.apiKey, model: model.model };
  }

  // 不带任何修饰键时，主键只收这些：字母、主键盘数字、F1–F12。
  // Enter、Tab、空格、方向键这些单独按是页面导航 / 表单操作，Escape 还要用来取消录制，都不收；
  // 按了任一修饰键（只按 Shift 也算）就不设限
  const BARE_MAIN_CODE = /^(?:Key[A-Za-z]|Digit[0-9]|F(?:[1-9]|1[0-2]))$/;

  // 键盘事件 → "Alt+KeyS" 或 "KeyJ"。只看 event.code：Mac 上按住 ⌥ 时 event.key 会变成特殊字符。
  // 主键是修饰键自己、code 为空 / Unidentified / 不是字母数字、或者上面那条裸键规则挡下 → ""
  function eventToCombo(event) {
    if (
      !event ||
      typeof event.code !== "string" ||
      !/^[A-Za-z0-9]+$/.test(event.code) ||
      event.code === "Unidentified" ||
      isModifierCode(event.code)
    ) {
      return "";
    }
    const hasModifier = event.ctrlKey || event.altKey || event.shiftKey || event.metaKey;
    if (!hasModifier && !BARE_MAIN_CODE.test(event.code)) return "";
    const parts = [];
    if (event.ctrlKey) parts.push("Ctrl");
    if (event.altKey) parts.push("Alt");
    if (event.shiftKey) parts.push("Shift");
    if (event.metaKey) parts.push("Meta");
    parts.push(event.code);
    return parts.join("+");
  }

  // combo 非空，且这次按键拼出来的正好是它
  function matchesHotkey(event, combo) {
    return Boolean(combo) && eventToCombo(event) === combo;
  }

  // 长按重复、输入法组字中：不当快捷键
  function isIgnoredEvent(event) {
    return Boolean(event && (event.repeat || event.isComposing));
  }

  // 不算「在打字」的 input 类型
  const NON_TEXT_INPUTS = new Set(["checkbox", "radio", "button", "submit", "reset", "range", "color", "file", "hidden", "image"]);

  // 焦点在可编辑区（输入框、textarea、contenteditable、select）时，按键是用户在打字，不当快捷键
  function isIgnoredTarget(target) {
    if (!target) return false;
    if (target.isContentEditable) return true;
    const tag = target.tagName;
    if (tag === "TEXTAREA" || tag === "SELECT") return true;
    return tag === "INPUT" && !NON_TEXT_INPUTS.has((target.type || "").toLowerCase());
  }

  // 存储里的值合不合法：空串（关闭），或者正好是 eventToCombo 能拼出来的样子。
  // 把它拆回「修饰键 + 主键」再拼一遍，拼不出一模一样的就不算——
  // 「固定顺序」「主键不是修饰键」「裸键只收字母 / 数字 / F1–F12」只在 eventToCombo 里定义一次
  function isCombo(value) {
    if (value === "") return true;
    if (typeof value !== "string") return false;
    const parts = value.split("+");
    const code = parts.pop();
    return (
      eventToCombo({
        code,
        ctrlKey: parts.includes("Ctrl"),
        altKey: parts.includes("Alt"),
        shiftKey: parts.includes("Shift"),
        metaKey: parts.includes("Meta"),
      }) === value
    );
  }

  const MAC_SYMBOLS = { Ctrl: "⌃", Alt: "⌥", Shift: "⇧", Meta: "⌘" };
  // navigator.userAgentData 只在安全上下文里有（普通 http 页面的内容脚本里没有），
  // navigator.platform 处处都有但已废弃：两个都看
  const IS_MAC = navigator.userAgentData?.platform === "macOS" || /Mac/.test(navigator.platform);

  // "Alt+KeyS" → Mac 上 "⌥S"，其它平台 "Alt+S"；空串返回空串
  function comboToDisplay(combo) {
    if (!combo) return "";
    const parts = combo.split("+");
    // KeyS → S，Digit1 → 1；别的（F5、Space、ArrowLeft…）原样
    const main = parts.pop().replace(/^(Key|Digit)/, "");
    if (!IS_MAC) return [...parts, main].join("+");
    return parts.map((name) => MAC_SYMBOLS[name] || name).join("") + main;
  }

  // 设置有变化时调 callback(changes)；只转发 sync 区的，changes 里只有变了的键
  function onChange(callback) {
    chrome.storage.onChanged.addListener((changes, areaName) => {
      if (areaName === "sync") {
        callback(changes);
      }
    });
  }

  // 导出到全局
  window.AppSettings = Object.freeze({
    BUILTIN_MODEL,
    DEFAULT_HOTKEYS,
    getAllModels,
    modelFromLegacy,
    getActiveModel,
    getActiveConfig,
    getPageMarksEnabled,
    getHotkeys,
    eventToCombo,
    matchesHotkey,
    isModifierCode,
    isIgnoredEvent,
    isIgnoredTarget,
    comboToDisplay,
    onChange,
  });
})();
