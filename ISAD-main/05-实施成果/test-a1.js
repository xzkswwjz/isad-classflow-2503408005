/* A1/A4 逻辑自测（不依赖浏览器、不发网络请求）
   跑法：node test-a1.js
   作用：把「重复学号 / 非法学号 / 专业为空 / 空行」四类判定的结果打印出来，
        同时可作为 06-测试报告 的自动化证据（加分项「自动化测试脚本」）。 */
const fs = require("fs");
const vm = require("vm");
const path = require("path");

const src = fs.readFileSync(path.join(__dirname, "classflow.js"), "utf8");

function stubEl(){
  return {
    style: {}, innerHTML: "", textContent: "", hidden: true, value: "",
    classList: { add(){}, remove(){}, toggle(){} },
    setAttribute(){}, getAttribute(){ return null; },
    appendChild(){}, addEventListener(){}, removeEventListener(){},
    querySelector(){ return null; }, querySelectorAll(){ return []; },
    remove(){}, click(){}, focus(){}, matches(){ return false; }
  };
}

const sandbox = {
  console,
  setTimeout, clearTimeout, setInterval, clearInterval,
  Promise,
  URL: { createObjectURL(){ return "blob:x"; }, revokeObjectURL(){} },
  Blob: function(){},
  TextEncoder: global.TextEncoder,
  btoa: (s) => Buffer.from(s, "binary").toString("base64"),
  fetch: () => Promise.reject(new Error("测试环境不发起网络请求")),
  localStorage: (function(){
    var m = {};
    return {
      getItem(k){ return Object.prototype.hasOwnProperty.call(m, k) ? m[k] : null; },
      setItem(k, v){ m[k] = String(v); },
      removeItem(k){ delete m[k]; }
    };
  })(),
  sessionStorage: { getItem(){ return null; }, setItem(){}, removeItem(){} },
  document: {
    addEventListener(){},
    getElementById(){ return null; },
    createElement(){ return stubEl(); },
    querySelector(){ return null; },
    head: { appendChild(){} },
    body: { appendChild(){}, classList: { add(){}, remove(){} } }
  },
  location: { pathname: "/html教材/index.html" }
};
sandbox.window = sandbox;
vm.createContext(sandbox);
vm.runInContext(src, sandbox, { filename: "classflow.js" });

const CF = sandbox.window.ClassFlow;
let pass = 0, fail = 0;
function check(name, cond, detail){
  if(cond){ pass++; console.log("  PASS  " + name); }
  else { fail++; console.log("  FAIL  " + name + (detail ? "  -> " + detail : "")); }
}

console.log("== T1 学号格式判定 ==");
[["2503408001", true], ["25034080", true], ["250340800123", true],
 ["2503408", false], ["2503408001234", false], ["250340800a", false], ["", false]]
.forEach(([v, want]) => check(`isSidValid("${v}") === ${want}`, CF.isSidValid(v) === want));

console.log("\n== T2 混合脏数据 7 行 ==");
const text = [
  "序号,学号,姓名,专业",
  "1,2503408001,张三,信息资源管理",
  "2,2503408001,张三丰,图书馆学",
  "3,2503408,李四,档案学",
  "4,2503408002,王五,",
  "5,abc123,赵六,信息资源管理",
  "6,,周七,图书情报",
  "7,,,"
].join("\n");
const parsed = CF.parseText(text);
const mapping = { 序号: 0, 学号: 1, 姓名: 2, 专业: 3 };
const res = CF.analyzeRows(parsed, mapping, []);

check("识别 7 条数据行", res.total === 7, "实际 " + res.total);
check("可导入 1 行", res.counts.ok === 1, "实际 " + res.counts.ok);
check("自动修正 1 行（专业为空）", res.counts.warn === 1, "实际 " + res.counts.warn);
check("跳过 5 行", res.counts.bad === 5, "实际 " + res.counts.bad);

const byLine = {};
res.rows.forEach(r => { byLine[r.line] = r; });

/* 行号按原始输入计：第 1 行是表头，数据从第 2 行起 */
check("第 2 行（首条数据）可导入", byLine[2].level === "ok", JSON.stringify(byLine[2].codes));
check("第 3 行判为重复学号", byLine[3].codes.includes("dup"), JSON.stringify(byLine[3].codes));
check("第 4 行判为学号格式非法（7 位）", byLine[4].codes.includes("sid-format"), JSON.stringify(byLine[4].codes));
check("第 5 行专业被填为「未填写」", byLine[5].major === "未填写", "实际 " + byLine[5].major);
check("第 5 行仍可导入（warn）", byLine[5].level === "warn", "实际 " + byLine[5].level);
check("第 6 行判为学号格式非法（含字母）", byLine[6].codes.includes("sid-format"), JSON.stringify(byLine[6].codes));
check("第 7 行判为缺少学号", byLine[7].codes.includes("no-sid"), JSON.stringify(byLine[7].codes));
check("第 8 行判为整行为空", byLine[8].codes.includes("empty"), JSON.stringify(byLine[8].codes));
check("行号锚定原始输入（首条数据=2）", byLine[2].line === 2, "实际 " + byLine[2].line);

console.log("\n== T3 追加模式下与现有名单查重 ==");
const existing = [{ 学号: "2503408009", 姓名: "老生", 专业: "档案学", 状态: "正常" }];
const text2 = ["学号,姓名,专业", "2503408009,新生,档案学", "2503408010,新生2,档案学"].join("\n");
const res2 = CF.analyzeRows(CF.parseText(text2), { 学号: 0, 姓名: 1, 专业: 2 }, existing);
check("与现有名单重复也判 dup", res2.rows[0].codes.includes("dup"), JSON.stringify(res2.rows[0].codes));
check("新增行不受影响", res2.rows[1].level === "ok", JSON.stringify(res2.rows[1].codes));

console.log("\n== T4 正确答案字段兼容 ==");
check("answer_index 数字", CF.correctIndexOf({ answer_index: 2 }) === 2);
check("answer_index 字符串数字", CF.correctIndexOf({ answer_index: "1" }) === 1);
check("answer 字母 B", CF.correctIndexOf({ answer: "B" }) === 1);
check("正确字段缺失返回 -1", CF.correctIndexOf({}) === -1);
check("题目为空返回 -1", CF.correctIndexOf(null) === -1);

console.log("\n== T5 可复现随机点名 ==");
const ord1 = CF.seededOrder("ISAD|2026-12-18", 5);
const ord2 = CF.seededOrder("ISAD|2026-12-18", 5);
const ord3 = CF.seededOrder("ISAD|2026-12-19", 5);
check("同种子两次结果一致", JSON.stringify(ord1) === JSON.stringify(ord2), JSON.stringify(ord1));
check("结果是 0..n-1 的排列", JSON.stringify(ord1.slice().sort((a, b) => a - b)) === JSON.stringify([0, 1, 2, 3, 4]), JSON.stringify(ord1));
check("换日期结果会变", JSON.stringify(ord1) !== JSON.stringify(ord3), JSON.stringify(ord1) + " vs " + JSON.stringify(ord3));
check("n=1 时返回 [0]", JSON.stringify(CF.seededOrder("x", 1)) === "[0]");

console.log("\n== T6 学情提示 ==");
check("正确率<50 提示重讲", CF.buildInsight([1, 4, 0, 0], 5, 0, 0).join("|").includes("建议重讲"));
check("正确率>=80 提示可进入下一题", CF.buildInsight([9, 0, 1, 0], 10, 0, 0).join("|").includes("可进入下一题"));
check("最多人错选被识别为 B", CF.buildInsight([1, 4, 0, 0], 5, 0, 0).join("|").includes("最多人错选 B"));
check("无有效作答时给提示", CF.buildInsight([0, 0, 0, 0], 0, 0, 0).join("|").includes("暂无可统计"));
check("未设答案时只报分布", CF.buildInsight([1, 2, 0, 0], 3, -1, 0).join("|").includes("未设置正确答案"));

console.log("\n== T7 防重复作答 ==");
CF.markAnswered(17, 1);
check("标记后可查到已答", CF.isAnswered(17) === true);
check("未答的题返回 false", CF.isAnswered(18) === false);
check("已答题写入本地记录", String(sandbox.localStorage.getItem("isad_classflow_answered_v1")).includes('"17":1'), sandbox.localStorage.getItem("isad_classflow_answered_v1"));

console.log("\n== T8 数据入仓脱敏 ==");
const h1 = CF.hashSid("2503408001");
const h2 = CF.hashSid("2503408001");
const h3 = CF.hashSid("2503408002");
check("同一学号哈希一致", h1 === h2, h1);
check("不同学号哈希不同", h1 !== h3, h1 + " vs " + h3);
check("哈希为 8 位十六进制", /^[0-9a-f]{8}$/.test(h1), h1);
check("哈希中不含原学号", !String(h1).includes("2503408001"), h1);

console.log(`\n结果：${pass} 通过 / ${fail} 失败`);
process.exit(fail ? 1 : 0);
