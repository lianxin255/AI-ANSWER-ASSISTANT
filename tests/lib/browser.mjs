// 真浏览器加载未打包的扩展，以及面板页的辅助操作。
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { getPlaywrightVersion, loadPlaywright } from "./playwright.mjs";
import { envInfo, note, panelLog, registerNet, setEnvInfo } from "./harness.mjs";

export const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "..");

const LOCAL_HOSTS = new Set(["127.0.0.1", "localhost", "[::1]"]);

// 网络隔离：
//   1. --no-proxy-server：不用系统代理。实测本机系统代理是 127.0.0.1:7890，走代理时域名由代理解析，
//      下面的解析规则形同虚设，统计上报会经代理发出去。
//   2. --host-resolver-rules：统计域名指到本机死端口；其余域名一律解析失败。
//      两条 EXCLUDE 保证本机地址（127.0.0.1 / localhost）照常直连，模拟 AI 和测试页才访问得到。
const HOST_RESOLVER_RULES =
  "MAP d.yikfun.de5.net 127.0.0.1:9, MAP * ~NOTFOUND, EXCLUDE 127.0.0.1, EXCLUDE localhost";
const BROWSER_ARGS = [
  "--no-proxy-server",
  `--host-resolver-rules=${HOST_RESOLVER_RULES}`,
];

// 面板当标签页打开时，活动标签页是它自己。把 chrome.tabs.query 换成只返回 http(s) 标签页的版本，
// 面板才能找到测试页。
// 顺带记下面板有没有走「给页面补注入内容脚本」那条路：它按文件注入，正常情况下不该被触发。
function installWatchers() {
  const retryUntil = (tryInstall) => {
    const timer = setInterval(() => {
      if (tryInstall()) clearInterval(timer);
    }, 0);
  };
  retryUntil(() => {
    if (typeof chrome === "undefined" || !chrome.tabs || typeof chrome.tabs.query !== "function") return false;
    const original = chrome.tabs.query.bind(chrome.tabs);
    chrome.tabs.query = function (queryInfo, callback) {
      const promise = original({}).then((tabs) => tabs.filter((tab) => /^https?:\/\//.test(tab.url || "")));
      if (typeof callback === "function") {
        promise.then(callback);
        return undefined;
      }
      return promise;
    };
    return true;
  });
  retryUntil(() => {
    if (typeof chrome === "undefined" || !chrome.scripting || typeof chrome.scripting.executeScript !== "function") {
      return false;
    }
    const original = chrome.scripting.executeScript.bind(chrome.scripting);
    chrome.scripting.executeScript = (injection, callback) => {
      if (injection && injection.files) window.__aaaInjectionAttempted(injection.files);
      return original(injection, callback);
    };
    return true;
  });
}

// 面板日志是写进 DOM 的：把新增的日志行推给 Node 侧，用例失败时一并打印。
function watchPanelLog() {
  const start = () => {
    const root = document.getElementById("logContent");
    if (!root) return false;
    let seen = 0;
    const flush = () => {
      const items = root.querySelectorAll(".log-item");
      if (items.length > seen) {
        const fresh = Array.from(items)
          .slice(seen)
          .map((item) => item.innerText.replace(/\s+/g, " ").trim());
        seen = items.length;
        window.__aaaPanelLog(fresh);
      }
    };
    new MutationObserver(flush).observe(root, { childList: true });
    flush();
    return true;
  };
  const tick = () => {
    if (!start()) requestAnimationFrame(tick);
  };
  tick();
}

function isLocal(url) {
  try {
    const { protocol, hostname, host } = new URL(url);
    if (protocol !== "http:" && protocol !== "https:") return true; // chrome-extension:// 等不走网络
    return LOCAL_HOSTS.has(hostname) || LOCAL_HOSTS.has(host);
  } catch {
    return true;
  }
}

// 记录这个浏览器上下文里所有发往本机以外的请求。
// 拿不到服务器地址的「成功响应」不是从网络来的（测试自己用 route 递的页面），单独归类。
function watchNetwork(context) {
  const net = { attempted: [], blocked: [], responded: [], served: [] };
  const external = (request) => (isLocal(request.url()) ? null : request.url());
  context.on("request", (request) => {
    const url = external(request);
    if (url) net.attempted.push(`${request.method()} ${url}`);
  });
  context.on("requestfailed", (request) => {
    const url = external(request);
    if (url) net.blocked.push(`${request.method()} ${url}（${request.failure()?.errorText || "失败"}）`);
  });
  context.on("requestfinished", async (request) => {
    const url = external(request);
    if (!url) return;
    let address = null;
    try {
      address = await (await request.response()).serverAddr();
    } catch {
      // 拿不到地址就按「不是从网络来的」处理
    }
    if (address) net.responded.push(`${request.method()} ${url} → ${JSON.stringify(address)}`);
    else net.served.push(`${request.method()} ${url}`);
  });
  return net;
}

async function removeDir(dir) {
  // Chromium 退出后还会短暂占着用户目录，所以重试几次
  for (let attempt = 0; attempt < 10; attempt++) {
    try {
      await fs.rm(dir, { recursive: true, force: true });
      return;
    } catch {
      await new Promise((resolve) => setTimeout(resolve, 200));
    }
  }
  note(`临时用户目录没删掉：${dir}`);
}

/**
 * 启动浏览器并加载未打包的扩展。每个用例用一个新的临时用户目录。
 * 返回 { context, extensionId, net, close }。
 */
export async function launchExtension() {
  const { chromium } = loadPlaywright();
  const userDataDir = await fs.mkdtemp(path.join(os.tmpdir(), "aaa-tests-profile-"));
  let context;
  try {
    context = await chromium.launchPersistentContext(userDataDir, {
      headless: true,
      channel: "chromium",
      args: [
        `--disable-extensions-except=${REPO_ROOT}`,
        `--load-extension=${REPO_ROOT}`,
        ...BROWSER_ARGS,
      ],
    });
  } catch (error) {
    await removeDir(userDataDir);
    throw error;
  }

  let worker = context.serviceWorkers()[0];
  if (!worker) worker = await context.waitForEvent("serviceworker", { timeout: 15000 });
  const extensionId = new URL(worker.url()).host;

  const net = watchNetwork(context);
  registerNet(net);
  if (!envInfo) {
    setEnvInfo(`playwright ${getPlaywrightVersion()} / Chromium ${context.browser()?.version() || "版本未知"}`);
  }

  return {
    context,
    extensionId,
    net,
    async close() {
      // 让还在途的网络事件落定，再关浏览器
      await new Promise((resolve) => setTimeout(resolve, 300));
      await context.close().catch(() => {});
      await removeDir(userDataDir);
    },
  };
}

/**
 * 把面板页（chrome-extension://<id>/popup.html）当标签页打开。
 * asSidePanel：模拟真侧栏——侧栏不是标签页，chrome.tabs.getCurrent 回 undefined。
 * 只有用到「面板跟随活动标签页」的用例才需要它；默认不改变标签页开头的行为。
 */
export async function openPanel(context, extensionId, { asSidePanel = false } = {}) {
  const panel = await context.newPage();
  panel.on("pageerror", (error) => note(`面板页报错 | ${error.message}`));
  await panel.exposeFunction("__aaaPanelLog", (lines) => lines.forEach(panelLog));
  await panel.exposeFunction("__aaaInjectionAttempted", (files) => note(`面板尝试按文件补注入内容脚本：${files.join(", ")}`));
  await panel.addInitScript(installWatchers);
  await panel.addInitScript(watchPanelLog);
  if (asSidePanel) {
    // 真侧栏不在标签页里：让面板页以为自己的 chrome.tabs.getCurrent 是空的
    await panel.addInitScript(() => {
      chrome.tabs.getCurrent = (callback) => {
        if (typeof callback === "function") callback(undefined);
      };
    });
  }
  await panel.goto(`chrome-extension://${extensionId}/popup.html`);
  return panel;
}

/** 打开本地测试页 */
export async function openFixturePage(context, url) {
  const page = await context.newPage();
  page.on("pageerror", (error) => note(`测试页报错 | ${error.message}`));
  await page.goto(url);
  return page;
}

/** 走面板的设置界面添加一个自定义模型并保存（保存后会自动成为当前模型） */
export async function addCustomModel(panel, { name, baseUrl, apiKey, model }) {
  await panel.click("#openSettingsBtn");
  await panel.click("#addModelBtn");
  await panel.fill("#editName", name);
  await panel.fill("#editBaseUrl", baseUrl);
  await panel.fill("#editApiKey", apiKey);
  await panel.fill("#editModel", model);
  await panel.click("#saveModelBtn");
  await panel.waitForFunction(
    () => !document.getElementById("editModelModal").classList.contains("open"),
    null,
    { timeout: 10000 },
  );
  // 设置浮层开着会挡住扫描按钮
  await panel.click("#closeSettingsBtn");
  await panel.waitForFunction(
    () => !document.getElementById("settingsModal").classList.contains("open"),
    null,
    { timeout: 5000 },
  );
}
