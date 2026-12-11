// 断言辅助：失败信息直接写明「哪一项、差在哪、期望什么、实际什么」。
import { strict as assert } from "node:assert";

const MAX_CHARS = 600;
const MAX_ITEMS = 40;

function compact(value) {
  try {
    return JSON.stringify(value) ?? String(value);
  } catch {
    return String(value);
  }
}

function short(value) {
  const text = compact(value);
  return text.length > 200 ? `${text.slice(0, 200)}…` : text;
}

/** 数组每项一行，其它压成一行；太长就截断并说明原长度 */
function show(value) {
  let text;
  if (Array.isArray(value)) {
    const lines = value.slice(0, MAX_ITEMS).map((item) => `  ${compact(item)}`);
    if (value.length > MAX_ITEMS) lines.push(`  …（共 ${value.length} 项）`);
    text = `[\n${lines.join("\n")}\n]`;
  } else {
    text = compact(value);
  }
  return text.length > MAX_CHARS ? `${text.slice(0, MAX_CHARS)}…（共 ${text.length} 字）` : text;
}

/** 找出第一处不一样的地方，写成「位置：期望 x，实际 y」 */
function firstDifference(actual, expected, path = "") {
  if (Object.is(actual, expected)) return null;
  if (Array.isArray(actual) && Array.isArray(expected)) {
    if (actual.length !== expected.length) return `${path || "整体"}：期望 ${expected.length} 项，实际 ${actual.length} 项`;
    for (let index = 0; index < actual.length; index += 1) {
      const difference = firstDifference(actual[index], expected[index], `${path}[${index}]`);
      if (difference) return difference;
    }
    return null;
  }
  if (actual && expected && typeof actual === "object" && typeof expected === "object") {
    const keys = [...new Set([...Object.keys(expected), ...Object.keys(actual)])];
    for (const key of keys) {
      const difference = firstDifference(actual[key], expected[key], path ? `${path}.${key}` : key);
      if (difference) return difference;
    }
    return null;
  }
  return `${path || "整体"}：期望 ${short(expected)}，实际 ${short(actual)}`;
}

/** 深比较（结构相等），带中文标签 */
export function equal(actual, expected, label) {
  try {
    assert.deepStrictEqual(actual, expected);
  } catch {
    const difference = firstDifference(actual, expected);
    throw new Error(
      `${label}\n差在哪：${difference || "内容一样，但类型或原型不一样"}\n期望：${show(expected)}\n实际：${show(actual)}`,
    );
  }
}

/** 条件必须为真 */
export function ok(value, label) {
  if (!value) {
    throw new Error(`${label}（实际值：${short(value)}）`);
  }
}
