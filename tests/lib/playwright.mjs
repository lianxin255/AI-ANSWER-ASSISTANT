// 找本机的 playwright：环境变量 PLAYWRIGHT_MODULE → 全局安装（npm root -g）/playwright → 普通 require。
// 仓库零依赖，所以不写 package.json，用 createRequire 去外部找。
import { createRequire } from "node:module";
import { execFileSync } from "node:child_process";
import path from "node:path";

const require = createRequire(import.meta.url);

function candidates() {
  const list = [];
  if (process.env.PLAYWRIGHT_MODULE) list.push(process.env.PLAYWRIGHT_MODULE);
  try {
    const globalRoot = execFileSync("npm", ["root", "-g"], {
      encoding: "utf8",
      stdio: ["ignore", "pipe", "ignore"],
    }).trim();
    if (globalRoot) list.push(path.join(globalRoot, "playwright"));
  } catch {
    // 没装 npm 也无所谓，后面还会试普通 require
  }
  list.push("playwright");
  return list;
}

function isNotFound(error) {
  return error && error.code === "MODULE_NOT_FOUND";
}

let version = "";

/** 已加载的 playwright 版本（没加载过时为空串） */
export function getPlaywrightVersion() {
  return version;
}

export function loadPlaywright() {
  for (const candidate of candidates()) {
    try {
      const playwright = require(candidate);
      try {
        const packageRoot = path.dirname(require.resolve(candidate));
        version = createRequire(path.join(packageRoot, "entry.js"))("./package.json").version;
      } catch {
        version = "版本未知";
      }
      return playwright;
    } catch (error) {
      if (!isNotFound(error)) throw error;
    }
  }

  console.error(
    [
      "没找到 playwright，无法启动浏览器。",
      "装法（任选其一）：",
      "  npm install -g playwright && npx playwright install chromium",
      "或者用环境变量指定已安装的模块目录：",
      "  PLAYWRIGHT_MODULE=/path/to/node_modules/playwright node tests/run.mjs",
    ].join("\n"),
  );
  process.exit(1);
}
