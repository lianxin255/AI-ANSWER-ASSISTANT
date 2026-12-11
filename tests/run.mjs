// 回归验证入口：node tests/run.mjs [名称过滤词]
// 零依赖的迷你测试框架：串行执行、每个用例新的浏览器用户目录、失败时打印断言信息和该用例期间的面板日志。
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { registeredTests, setSink, envInfo } from "./lib/harness.mjs";

const TESTS_DIR = path.dirname(fileURLToPath(import.meta.url));
const FILTER = process.argv[2] || "";
const PER_TEST_TIMEOUT_MS = 90000;

const specDir = path.join(TESTS_DIR, "specs");
for (const file of fs.readdirSync(specDir).filter((name) => name.endsWith(".spec.mjs")).sort()) {
  await import(pathToFileURL(path.join(specDir, file)).href);
}

// 按名字排序，输出顺序稳定（A1 → A7）
const tests = registeredTests()
  .filter((t) => t.name.includes(FILTER))
  .sort((a, b) => a.name.localeCompare(b.name, "en"));
if (tests.length === 0) {
  console.log(`没有名字含「${FILTER}」的用例`);
  process.exit(1);
}

function withTimeout(promise, ms, label) {
  let timer;
  const timeout = new Promise((_, reject) => {
    timer = setTimeout(() => reject(new Error(`${label}：超过 ${ms / 1000} 秒没跑完`)), ms);
  });
  return Promise.race([promise, timeout]).finally(() => clearTimeout(timer));
}

/** 用例跑完后核对网络：发往外部的请求一条都不许成功 */
function networkProblems(sink) {
  const problems = [];
  for (const net of sink.nets) {
    for (const line of net.responded) {
      problems.push(`有请求真的发到了本机以外：${line}`);
    }
  }
  return problems;
}

const results = [];
const networkTotal = { attempted: 0, blocked: 0, responded: 0, served: 0, seen: new Set() };

for (const [index, testCase] of tests.entries()) {
  const sink = { notes: [], panelLog: [], nets: [] };
  setSink(sink);
  const startedAt = Date.now();
  let failure = null;
  try {
    await withTimeout(Promise.resolve().then(() => testCase.fn()), PER_TEST_TIMEOUT_MS, testCase.name);
    const problems = networkProblems(sink);
    if (problems.length) throw new Error(problems.join("\n"));
  } catch (error) {
    failure = error;
  }
  setSink(null);

  const seconds = ((Date.now() - startedAt) / 1000).toFixed(1);
  for (const net of sink.nets) {
    networkTotal.attempted += net.attempted.length;
    networkTotal.blocked += net.blocked.length;
    networkTotal.responded += net.responded.length;
    networkTotal.served += net.served.length;
    for (const line of [...net.blocked, ...net.responded]) networkTotal.seen.add(line);
  }

  const printNotes = () => {
    if (sink.notes.length) {
      console.log("  观察记录：");
      for (const line of sink.notes) console.log(`    | ${line}`);
    }
    if (sink.panelLog.length) {
      console.log("  面板日志：");
      for (const line of sink.panelLog) console.log(`    | ${line}`);
    }
  };

  if (failure) {
    console.log(`\n✗ ${testCase.name} 失败（${seconds}s）`);
    console.log(String(failure.message || failure).trim());
    // 用例自己失败时上面的网络核对不会执行，这里补上，别让「有请求真的发出去」埋在明细里
    for (const problem of networkProblems(sink)) console.log(`另外：${problem}`);
    printNotes();
    for (const [index, net] of sink.nets.entries()) {
      console.log(`  第 ${index + 1} 个浏览器的网络明细：`);
      for (const line of net.attempted) console.log(`    | 尝试 ${line}`);
      for (const line of net.blocked) console.log(`    | 被拦下 ${line}`);
      for (const line of net.responded) console.log(`    | 成功 ${line}`);
      for (const line of net.served) console.log(`    | 测试自己递的响应 ${line}`);
    }
  } else {
    console.log(`✓ ${testCase.name}（${seconds}s）`);
    if (process.env.AAA_VERBOSE) printNotes();
  }
  results.push({ name: testCase.name, failure });
}

const passed = results.filter((r) => !r.failure).length;
const failed = results.length - passed;
console.log("");
console.log(`环境：${envInfo || "（没有用例启动过浏览器）"}`);
console.log(
  `网络：发往本机以外的请求尝试 ${networkTotal.attempted} 条，其中 ${networkTotal.blocked} 条被拦下、${networkTotal.responded} 条成功、${networkTotal.served} 条由测试自己递的页面顶替`,
);
for (const line of networkTotal.seen) console.log(`  ${line}`);
console.log(`${passed} passed, ${failed} failed`);
process.exit(failed ? 1 : 0);
