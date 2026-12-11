// 用例登记与「当前用例的观察记录」。
// run.mjs 串行执行用例：每个用例开始时换一个新的记录槽，
// 失败时把槽里的东西（面板日志、模拟 AI 请求摘要、页面报错）打印出来。

const tests = [];

export function test(name, fn) {
  tests.push({ name, fn });
}

export function registeredTests() {
  return tests;
}

// 当前用例的观察槽：{ notes, panelLog, nets } 或 null
let activeSink = null;

// 跑过浏览器后记下的环境信息（playwright / Chromium 版本）
export let envInfo = "";

export function setEnvInfo(text) {
  envInfo = text;
}

export function setSink(sink) {
  activeSink = sink;
}

// 给失败报告追加一行观察记录
export function note(text) {
  if (activeSink) activeSink.notes.push(text);
}

// 面板日志行（顺带记进观察槽）
export function panelLog(line) {
  if (activeSink) {
    activeSink.notes.push(`面板日志 | ${line}`);
    activeSink.panelLog.push(line);
  }
}

/** 用例用到的浏览器网络记录，用例结束后由 run.mjs 核对 */
export function registerNet(net) {
  if (activeSink) activeSink.nets.push(net);
}

/** 轮询等到条件成立（等 Node 侧的状态，比如模拟 AI 收到了第几个请求） */
export async function waitFor(predicate, { timeout = 10000, interval = 50, label = "条件" } = {}) {
  const deadline = Date.now() + timeout;
  for (;;) {
    const value = await predicate();
    if (value) return value;
    if (Date.now() > deadline) throw new Error(`等了 ${timeout} 毫秒，「${label}」还没有满足`);
    await new Promise((resolve) => setTimeout(resolve, interval));
  }
}
