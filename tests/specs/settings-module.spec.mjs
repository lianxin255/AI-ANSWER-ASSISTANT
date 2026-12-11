// S1 共享设置模块：内容脚本所在的隔离环境里，AppSettings 读到的当前模型和面板里配置的一致。
// 会让它失败的生产代码改动：
//   - manifest.json 的 content_scripts.js 里去掉 modules/app-settings.js（页面里就没有 window.AppSettings）；
//   - popup.html 里不加载 modules/app-settings.js（面板保存模型时就用不了 AppSettings）；
//   - modules/app-settings.js 里 getActiveModel / getAllModels 的读取逻辑和面板不一致。
import { equal, ok } from "../lib/assert.mjs";
import { test } from "../lib/harness.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { startStaticServer } from "../lib/static-server.mjs";

// 内置的默认模型（手工抄下来的期望）
const BUILTIN_MODEL = {
  id: "builtin-default",
  name: "默认",
  baseUrl: "https://d.yikfun.de5.net/",
  apiKey: "default",
  model: "Doubao-1.5-pro",
  builtin: true,
};

const CUSTOM = {
  name: "模块测试模型",
  baseUrl: "http://127.0.0.1:1/v1",
  apiKey: "test-bmk-wqzs",
  model: "module-model-3",
};

// 面板「API 设置」里的模型列表（名称和「内置」徽章之间有空白，读的时候折叠成一个空格）
const PANEL_MODEL_LIST = [
  { name: "默认 内置", meta: "Doubao-1.5-pro", active: false },
  { name: "模块测试模型", meta: "module-model-3", active: true },
];

/** 读内容脚本所在环境里的 AppSettings。模块没加载时返回 { present: false }。 */
async function readSettingsInContentScript(panel) {
  return panel.evaluate(async () => {
    const tab = (await chrome.tabs.query({})).find((item) => item.url.includes("/multi.html"));
    if (!tab) throw new Error("面板里没找到测试页标签");
    const [{ result }] = await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      world: "ISOLATED",
      func: async () => {
        if (!window.AppSettings) return { present: false };
        const [active, all] = await Promise.all([AppSettings.getActiveModel(), AppSettings.getAllModels()]);
        return { present: true, active, all };
      },
    });
    return result;
  });
}

/** 读面板页里的 AppSettings。模块没加载时返回 { present: false }。 */
async function readSettingsInPanel(panel) {
  return panel.evaluate(async () => {
    if (!window.AppSettings) return { present: false };
    const [active, all] = await Promise.all([AppSettings.getActiveModel(), AppSettings.getAllModels()]);
    return { present: true, active, all };
  });
}

async function readModelList(panel) {
  return panel.evaluate(() =>
    Array.from(document.querySelectorAll("#modelList .model-item")).map((item) => ({
      name: item.querySelector(".model-name").textContent.replace(/\s+/g, " ").trim(),
      meta: item.querySelector(".model-meta").textContent.trim(),
      active: item.classList.contains("active"),
    })),
  );
}

test("S1 共享设置模块：内容脚本里读到的当前模型和面板里配置的一致", async () => {
  const server = await startStaticServer();
  const ext = await launchExtension();
  try {
    await openFixturePage(ext.context, `${server.url}/multi.html`);
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, CUSTOM);

    // 等测试页的内容脚本能应答消息（说明它已就位），再一次性读值：
    // 读值本身不轮询，模块缺失时报告的才是「没有 window.AppSettings」，而不是「等了多久」
    await panel.waitForFunction(
      async () => {
        const tab = (await chrome.tabs.query({})).find((item) => item.url.includes("/multi.html"));
        if (!tab) return false;
        try {
          await chrome.tabs.sendMessage(tab.id, { action: "getStatus" });
          return true;
        } catch {
          return false;
        }
      },
      null,
      { timeout: 45000 },
    );

    const stored = await panel.evaluate(() => chrome.storage.sync.get(["activeModelId"]));
    ok(
      typeof stored.activeModelId === "string" && stored.activeModelId.startsWith("custom-"),
      `当前模型 id 应该是面板保存时生成的 custom- 开头的 id（实际：${JSON.stringify(stored.activeModelId)}）`,
    );
    const custom = { id: stored.activeModelId, ...CUSTOM, builtin: false };

    const fromContent = await readSettingsInContentScript(panel);
    equal(
      fromContent.present,
      true,
      "测试页里有 window.AppSettings（false = modules/app-settings.js 没进 manifest.json 的内容脚本清单）",
    );
    equal(fromContent.active, custom, "内容脚本里 AppSettings.getActiveModel() 读到的当前模型");
    equal(fromContent.all, [BUILTIN_MODEL, custom], "内容脚本里 AppSettings.getAllModels() 读到的全部模型");

    const fromPanel = await readSettingsInPanel(panel);
    equal(fromPanel.present, true, "面板页里有 window.AppSettings（false = popup.html 没加载 modules/app-settings.js）");
    equal(fromPanel, fromContent, "面板页和内容脚本各自读到的，应该完全一样");

    await panel.click("#openSettingsBtn");
    equal(await readModelList(panel), PANEL_MODEL_LIST, "面板设置界面里的模型列表和当前模型");
  } finally {
    await ext.close();
    await server.close();
  }
});

// ---------- S2：共享设置模块的快捷键函数 ----------
// 会让它失败的生产代码改动：
//   - modules/app-settings.js 里 eventToCombo 的裸键规则不对（单个字母 / 数字 / F1–F12 要收，
//     Enter / 空格 / 方向键这些不收）、修饰键的顺序不固定、主键是修饰键或 code 为空时不返回空串；
//   - matchesHotkey 在 combo 是空串时还返回真；isIgnoredEvent 不看 repeat / isComposing；
//   - isIgnoredTarget 认不出输入框 / textarea / contenteditable / select，或者把 checkbox 也当成输入框；
//   - getHotkeys 在存储缺项或值不合法时不回默认值，或者把空串（关闭）也换成默认值；
//     返回值里少了 single（答一题）这一项，或者旧存储里没有它时不补默认值；
//   - getActiveConfig 返回的不是当前模型的三个字段。

/** 等测试页的内容脚本能应答消息（说明它已就位），再一次性读值 */
async function waitContentScriptReady(panel) {
  await panel.waitForFunction(
    async () => {
      const tab = (await chrome.tabs.query({})).find((item) => item.url.includes("/multi.html"));
      if (!tab) return false;
      try {
        await chrome.tabs.sendMessage(tab.id, { action: "getStatus" });
        return true;
      } catch {
        return false;
      }
    },
    null,
    { timeout: 45000 },
  );
}

/**
 * 在测试页的内容脚本隔离环境里读快捷键相关的值：
 * what 是 "helpers"（纯函数的返回值）、"hotkeys"（AppSettings.getHotkeys()）、"activeConfig"（AppSettings.getActiveConfig()）。
 * 模块没加载时返回 { present: false }。
 */
async function readHotkeyModule(panel, what) {
  return panel.evaluate(async (what) => {
    const tab = (await chrome.tabs.query({})).find((item) => item.url.includes("/multi.html"));
    if (!tab) throw new Error("面板里没找到测试页标签");
    const [{ result }] = await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      world: "ISOLATED",
      func: async (what) => {
        if (!window.AppSettings) return { present: false };
        if (what === "hotkeys") return AppSettings.getHotkeys();
        if (what === "activeConfig") return AppSettings.getActiveConfig();

        const A = AppSettings;
        const api = {
          eventToCombo: typeof A.eventToCombo,
          matchesHotkey: typeof A.matchesHotkey,
          isIgnoredEvent: typeof A.isIgnoredEvent,
          isIgnoredTarget: typeof A.isIgnoredTarget,
          isModifierCode: typeof A.isModifierCode,
          getHotkeys: typeof A.getHotkeys,
          getActiveConfig: typeof A.getActiveConfig,
        };
        if (Object.values(api).some((type) => type !== "function")) return { present: true, api };

        // 这几个函数只读 code 和修饰键标志，用普通对象当键盘事件就够了；真实按键拼出来的结果在 K6 里验
        const ev = (code, mods = {}) => ({ code, ctrlKey: false, altKey: false, shiftKey: false, metaKey: false, ...mods });
        // isIgnoredTarget 要真的元素：临时挂在测试页上，读完就删。
        // contenteditable 的元素没挂进文档时 isContentEditable 是 false，所以必须先挂上。
        const made = [];
        const make = (tag, props) => {
          const element = document.createElement(tag);
          Object.assign(element, props);
          document.body.appendChild(element);
          made.push(element);
          return element;
        };
        try {
          const textInput = make("input", { type: "text" });
          const passwordInput = make("input", { type: "password" });
          const checkbox = make("input", { type: "checkbox" });
          const radioButton = make("input", { type: "radio" });
          const textarea = make("textarea");
          const editable = make("div", { contentEditable: "true" });
          const select = make("select");
          const plain = make("div");
          return {
            present: true,
            api,
            eventToCombo: {
              noModifiers: A.eventToCombo(ev("KeyS")),
              shiftOnly: A.eventToCombo(ev("KeyS", { shiftKey: true })),
              bareSpace: A.eventToCombo(ev("Space")),
              bareEnter: A.eventToCombo(ev("Enter")),
              bareF5: A.eventToCombo(ev("F5")),
              modifierKey: A.eventToCombo(ev("ShiftLeft", { shiftKey: true })),
              modifierKeyWithCtrl: A.eventToCombo(ev("ControlRight", { ctrlKey: true })),
              emptyCode: A.eventToCombo(ev("", { altKey: true })),
              altS: A.eventToCombo(ev("KeyS", { altKey: true })),
              ctrlShiftK: A.eventToCombo(ev("KeyK", { shiftKey: true, ctrlKey: true })),
              allFour: A.eventToCombo(ev("Digit1", { metaKey: true, shiftKey: true, altKey: true, ctrlKey: true })),
            },
            matchesHotkey: {
              same: A.matchesHotkey(ev("KeyS", { altKey: true }), "Alt+KeyS"),
              otherKey: A.matchesHotkey(ev("KeyA", { altKey: true }), "Alt+KeyS"),
              extraShift: A.matchesHotkey(ev("KeyS", { altKey: true, shiftKey: true }), "Alt+KeyS"),
              noModifiers: A.matchesHotkey(ev("KeyS"), "KeyS"),
              emptyCombo: A.matchesHotkey(ev("KeyS", { altKey: true }), ""),
            },
            isIgnoredEvent: {
              repeat: A.isIgnoredEvent({ repeat: true }),
              composing: A.isIgnoredEvent({ isComposing: true }),
              plain: A.isIgnoredEvent({}),
            },
            isIgnoredTarget: {
              textInput: A.isIgnoredTarget(textInput),
              passwordInput: A.isIgnoredTarget(passwordInput),
              checkbox: A.isIgnoredTarget(checkbox),
              radioButton: A.isIgnoredTarget(radioButton),
              textarea: A.isIgnoredTarget(textarea),
              contentEditable: A.isIgnoredTarget(editable),
              select: A.isIgnoredTarget(select),
              plainDiv: A.isIgnoredTarget(plain),
              body: A.isIgnoredTarget(document.body),
              nothing: A.isIgnoredTarget(null),
            },
            isModifierCode: {
              left: A.isModifierCode("AltLeft"),
              right: A.isModifierCode("ShiftRight"),
              letter: A.isModifierCode("KeyS"),
              space: A.isModifierCode("Space"),
            },
          };
        } finally {
          for (const element of made) element.remove();
        }
      },
      args: [what],
    });
    return result;
  }, what);
}

/** 面板往存储里写 hotkeys，再从测试页的内容脚本隔离环境里读回来 */
async function roundTripHotkeys(panel, value) {
  await panel.evaluate((hotkeys) => chrome.storage.sync.set({ hotkeys }), value);
  return readHotkeyModule(panel, "hotkeys");
}

// 存了也白存的值：都要回默认值（手工核对的期望见用例里的字面量）。三个键各轮着写一种不合法的写法
const INVALID_STORED_HOTKEYS = [
  ["不是对象", "Alt+KeyS"],
  ["裸的导航键", { scan: "Space", toggle: "Enter", single: "ArrowLeft" }],
  ["不是字符串", { scan: 123, toggle: null, single: true }],
  ["修饰键顺序不对", { scan: "Shift+Alt+KeyS", toggle: "Meta+Alt+KeyJ", single: "Shift+Alt+KeyQ" }],
  ["主键是空的或就是修饰键", { scan: "Alt+", toggle: "Ctrl+ShiftLeft", single: "AltRight" }],
  ["拼不出来的写法", { scan: "Control+KeyS", toggle: "alt+KeyJ", single: "alt+KeyQ" }],
];

test("S2 共享设置模块的快捷键函数：组合键的拼法、忽略规则、存储的读法（内容脚本隔离环境）", async () => {
  const server = await startStaticServer();
  const ext = await launchExtension();
  try {
    await openFixturePage(ext.context, `${server.url}/multi.html`);
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, CUSTOM);
    await waitContentScriptReady(panel);

    const helpers = await readHotkeyModule(panel, "helpers");
    equal(helpers.present, true, "测试页里有 window.AppSettings（false = modules/app-settings.js 没进内容脚本清单）");
    equal(
      helpers.api,
      {
        eventToCombo: "function",
        matchesHotkey: "function",
        isIgnoredEvent: "function",
        isIgnoredTarget: "function",
        isModifierCode: "function",
        getHotkeys: "function",
        getActiveConfig: "function",
      },
      "AppSettings 导出的快捷键函数",
    );
    equal(
      helpers.eventToCombo,
      {
        noModifiers: "KeyS",
        shiftOnly: "Shift+KeyS",
        bareSpace: "",
        bareEnter: "",
        bareF5: "F5",
        modifierKey: "",
        modifierKeyWithCtrl: "",
        emptyCode: "",
        altS: "Alt+KeyS",
        ctrlShiftK: "Ctrl+Shift+KeyK",
        allFour: "Ctrl+Alt+Shift+Meta+Digit1",
      },
      "eventToCombo：单个字母 / 数字 / F1–F12 能单独录，裸的 Enter / 空格 / 方向键不收；主键是修饰键、code 为空返回空串；有修饰键时按 Ctrl、Alt、Shift、Meta 的固定顺序拼",
    );
    equal(
      helpers.matchesHotkey,
      { same: true, otherKey: false, extraShift: false, noModifiers: true, emptyCombo: false },
      "matchesHotkey：拼出来的组合完全一样才是真（裸字母也是）；空串永远是假",
    );
    equal(
      helpers.isIgnoredEvent,
      { repeat: true, composing: true, plain: false },
      "isIgnoredEvent：长按重复和输入法组字中要忽略",
    );
    equal(
      helpers.isIgnoredTarget,
      {
        textInput: true,
        passwordInput: true,
        checkbox: false,
        radioButton: false,
        textarea: true,
        contentEditable: true,
        select: true,
        plainDiv: false,
        body: false,
        nothing: false,
      },
      "isIgnoredTarget：输入框、textarea、contenteditable、select 是可编辑区；勾选框、普通元素、body 不是",
    );
    equal(
      helpers.isModifierCode,
      { left: true, right: true, letter: false, space: false },
      "isModifierCode：左右修饰键是真，字母和空格不是",
    );

    equal(
      await readHotkeyModule(panel, "hotkeys"),
      { scan: "Alt+KeyS", toggle: "Alt+KeyA", single: "Alt+KeyQ" },
      "没存过 hotkeys：读到三个默认值（答一题默认 ⌥Q）",
    );
    equal(
      await roundTripHotkeys(panel, { scan: "", toggle: "Ctrl+KeyJ", single: "" }),
      { scan: "", toggle: "Ctrl+KeyJ", single: "" },
      "存了什么读到什么（空串 = 关闭，不换成默认值）",
    );
    equal(
      await roundTripHotkeys(panel, { scan: "Ctrl+KeyJ" }),
      { scan: "Ctrl+KeyJ", toggle: "Alt+KeyA", single: "Alt+KeyQ" },
      "缺哪项哪项用默认值",
    );
    // 旧版本存下来的 hotkeys 里没有 single 这一项：读的时候补默认值，别的项原样
    equal(
      await roundTripHotkeys(panel, { scan: "Ctrl+KeyJ", toggle: "Alt+Shift+KeyJ" }),
      { scan: "Ctrl+KeyJ", toggle: "Alt+Shift+KeyJ", single: "Alt+KeyQ" },
      "旧存储缺 single：只把这一项补成默认值",
    );
    equal(
      await roundTripHotkeys(panel, { scan: "Ctrl+KeyJ", toggle: 123, single: "Alt+KeyQ" }),
      { scan: "Ctrl+KeyJ", toggle: "Alt+KeyA", single: "Alt+KeyQ" },
      "只有一项不合法：只把那一项换成默认值",
    );
    // 放开限制以后：裸字母、只带 Shift、裸功能键都是合法值，原样读回来
    equal(
      await roundTripHotkeys(panel, { scan: "KeyJ", toggle: "Shift+KeyA", single: "F5" }),
      { scan: "KeyJ", toggle: "Shift+KeyA", single: "F5" },
      "裸字母、只带 Shift、裸功能键都是合法值",
    );
    for (const [label, value] of INVALID_STORED_HOTKEYS) {
      equal(
        await roundTripHotkeys(panel, value),
        { scan: "Alt+KeyS", toggle: "Alt+KeyA", single: "Alt+KeyQ" },
        `存了不合法的值回默认值：${label}`,
      );
    }

    equal(
      await readHotkeyModule(panel, "activeConfig"),
      { baseUrl: CUSTOM.baseUrl, apiKey: CUSTOM.apiKey, model: CUSTOM.model },
      "getActiveConfig()：当前模型的三个字段，没有多余的键",
    );
  } finally {
    await ext.close();
    await server.close();
  }
});
