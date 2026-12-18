/* ===========================================================
   ClassFlow · 《信息系统分析与设计》课堂悬浮条
   功能：名单导入 / 考勤状态标记 / 选课名单.json 生成 · 弹幕 · 练习入口
   依赖：无（原生 JS）；样式见 style.css 末尾 ClassFlow 段
   -----------------------------------------------------------
   本次优化（期末上机 阶段五）：
     A1 名单导入健壮性
        · 重复学号检测并高亮（批内 + 与现有名单）
        · 学号格式校验（8–12 位数字），非法行给出行号提示并跳过
        · 专业为空自动填「未填写」并在预览中标注
        · 导入汇总「成功 N 行 / 跳过 M 行」+ 跳过明细
     A4 答题统计增强
        · 各选项人数与占比（条形图）
        · 正确率（读取题目 answer_index）
        · 导出 CSV（UTF-8 BOM，Excel 可直接打开）
        · 无作答时显示空状态，不再报错
     A5 公平考核增强（加分项）
        · 可复现随机点名：seed = 课堂号|日期，按种子洗牌，轮内不重复
        · 防重复作答：同一题提交后锁定并提示（本地记录）
        · 学情提示：按正确率与错选分布自动给出讲评建议
   =========================================================== */
(function(){
  "use strict";

  var STORE_KEY  = "isad_classflow_roster_v1";
  var SESSION_KEY = "isad_classflow_prompted_v1";
  var ROSTER_URL = "../%E9%80%89%E8%AF%BE%E5%90%8D%E5%8D%95.json";
  var REPO_FILE = "选课名单.json";
  var XLSX_LIB = "../vendor/xlsx.full.min.js";
  var DB_NAME = "isad-classflow";
  var GH_API = "https://api.github.com/repos/DSDH-Python/ISAD";
  var GH_BRANCH = "main";
  var GH_TOKEN_KEY = "isad_classflow_github_token_v1";
  var STATUS = ["正常", "请假", "缺勤", "迟到", "早退", "其他"];
  var STATUS_CODE = {"正常":"normal", "请假":"leave", "缺勤":"absent", "迟到":"late", "早退":"early", "其他":"other"};
  var SEEDS = [
    "欢迎来到《信息系统分析与设计》课堂",
    "ClassFlow 弹幕已开启，请文明发言",
    "有疑问可以课后在课程仓库提 Issue",
    "第 1—9 章实验共用同一项目主线",
    "记得保存学习进度与练习证据"
  ];
  var ANSWERED_KEY = "isad_classflow_answered_v1";

  /* ---- A1：导入校验常量 ---- */
  var SID_RE = /^\d{8,12}$/;          /* 学号：8–12 位纯数字 */
  var EMPTY_MAJOR = "未填写";          /* 专业缺省值 */
  var CODE_TEXT = {
    "empty": "整行为空",
    "no-sid": "缺少学号",
    "sid-format": "学号格式非法（应为 8–12 位数字）",
    "dup": "学号重复",
    "major-empty": "专业为空，已填「" + EMPTY_MAJOR + "」",
    "no-name": "姓名为空，已填「（未填）」"
  };

  var state = {
    roster: {课程:"信息系统分析与设计", 更新时间:"", 学生:[]},
    modal: null,
    lastFocus: null,
    toastTimer: null,
    danmakuOn: false,
    danmakuTimer: null,
    rosterView: {filter:"全部", keyword:""},
    xlsxPromise: null,
    githubToken: "",
    preview: null,
    previewResult: null,
    lastStats: null,
    pickRound: 0,
    answered: null,
    live: {dmStop:null, qStop:null, lastDm:0, lastQ:0, currentQ:0, dmList:[]}
  };

  function cloud(){ return window.ClassFlowCloud || null; }

  /* ---------------- 通用工具 ---------------- */
  function esc(v){
    return String(v == null ? "" : v)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
  }
  function trim(v){ return String(v == null ? "" : v).trim(); }
  function byId(id){ return document.getElementById(id); }
  function baseHref(){
    try { return decodeURIComponent(location.pathname).indexOf("html教材") > -1 ? "" : "../html教材/"; }
    catch(e){ return ""; }
  }
  function isHomepage(){
    return /index\.html$/.test(location.pathname) && decodeURIComponentSafe(location.pathname).indexOf("html教材") > -1;
  }
  function decodeURIComponentSafe(s){
    try { return decodeURIComponent(s); } catch(e){ return s; }
  }
  function toast(msg, type){
    var t = byId("cfToast");
    if(!t){
      t = document.createElement("div");
      t.id = "cfToast";
      t.className = "cf-toast";
      t.setAttribute("role", "status");
      t.setAttribute("aria-live", "polite");
      document.body.appendChild(t);
    }
    t.textContent = msg;
    t.className = "cf-toast show" + (type ? " " + type : "");
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(function(){ t.className = "cf-toast"; }, 3200);
  }
  /* 通用文本下载（JSON / CSV 共用） */
  function downloadText(text, filename, mime){
    try {
      var blob = new Blob([text], {type: mime || "text/plain;charset=utf-8"});
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(function(){ URL.revokeObjectURL(url); }, 1500);
      return true;
    } catch(e){
      toast("导出失败：" + ((e && e.message) || e), "warn");
      return false;
    }
  }
  function csvCell(v){
    var s = String(v == null ? "" : v);
    return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }

  /* ---------------- 名单解析 ---------------- */
  function detectDelimiter(line){
    var s = String(line || "");
    var tabs = (s.match(/\t/g) || []).length;
    var commas = (s.match(/,/g) || []).length;
    var cn = (s.match(/，/g) || []).length;
    var semi = (s.match(/;/g) || []).length;
    var best = null, max = 0;
    if(tabs > max){ best = "\t"; max = tabs; }
    if(commas > max){ best = ","; max = commas; }
    if(cn > max){ best = "，"; max = cn; }
    if(semi > max){ best = ";"; max = semi; }
    return best;
  }
  function parseCsvLine(line){
    var out = [], cur = "", quoted = false;
    for(var i = 0; i < line.length; i++){
      var c = line.charAt(i);
      if(c === '"'){
        if(quoted && line.charAt(i + 1) === '"'){ cur += '"'; i++; }
        else quoted = !quoted;
      }else if(c === "," && !quoted){
        out.push(cur.trim()); cur = "";
      }else cur += c;
    }
    out.push(cur.trim());
    return out;
  }
  function splitLine(line, delim){
    if(delim === null) return line.trim().split(/\s{2,}/).map(trim);
    if(delim === ",") return parseCsvLine(line);
    return line.split(delim).map(trim);
  }
  function pick(o, keys){
    for(var i = 0; i < keys.length; i++){
      var v = o[keys[i]];
      if(v !== undefined && v !== null && v !== "") return v;
    }
    return "";
  }
  function normalizeData(data){
    var arr = Array.isArray(data) ? data : ((data && (data.学生 || data.students || data.data)) || []);
    if(!Array.isArray(arr)) return [];
    return arr.map(function(o){
      return {
        序号: pick(o, ["序号", "no", "NO", "index", "order"]),
        学号: pick(o, ["学号", "studentId", "student_id", "sid", "id", "ID"]),
        姓名: pick(o, ["姓名", "name", "Name"]),
        专业: pick(o, ["专业", "major", "Major", "院系"]),
        状态: pick(o, ["状态", "status", "statusText"]),
        备注: pick(o, ["备注", "note", "remark"])
      };
    });
  }
  function parseRosterText(text){
    var t = String(text || "").trim();
    if(!t) return {header:[], rows:[], hasHeader:false};
    if(t.charAt(0) === "[" || t.charAt(0) === "{"){
      var data;
      try { data = JSON.parse(t); }
      catch(e){ throw new Error("JSON 解析失败：" + e.message); }
      var arr = normalizeData(data);
      if(!arr.length) throw new Error("JSON 中没有读到学生记录");
      var keys = ["序号", "学号", "姓名", "专业", "状态", "备注"];
      return {
        header: keys,
        rows: arr.map(function(s){ return keys.map(function(k){ return s[k] || ""; }); }),
        hasHeader: true,
        json: true
      };
    }
    var lines = t.split(/\r?\n/).filter(function(l){ return l.trim(); });
    var delim = detectDelimiter(lines[0]);
    var matrix = lines.map(function(l){ return splitLine(l, delim); });
    var width = 0;
    matrix.forEach(function(r){ if(r.length > width) width = r.length; });
    if(width > 12) width = 12;
    matrix.forEach(function(r){ while(r.length < width) r.push(""); });
    var hasHeader = matrix[0].some(function(c){
      return /学号|姓名|专业|序号|student|name|major|^id$|^no\.?$/i.test(trim(c));
    });
    var header = hasHeader ? matrix[0].slice(0, width) : [];
    if(!hasHeader){ for(var i = 0; i < width; i++) header.push("第" + (i + 1) + "列"); }
    var rows = hasHeader ? matrix.slice(1) : matrix;
    return {header:header, rows:rows, hasHeader:hasHeader, delimiter:delim};
  }
  function guessMapping(parsed){
    var g = {};
    var patterns = {
      学号: /学号|student\s*id|^id$|^sno$|^no\./i,
      姓名: /姓名|名字|^name$/i,
      专业: /专业|major|院系/i,
      状态: /状态|考勤|status/i,
      备注: /备注|说明|note|remark/i,
      序号: /序号|^no\.?$|编号|index|序/i
    };
    ["学号", "姓名", "专业", "状态", "备注", "序号"].forEach(function(k){
      for(var i = 0; i < parsed.header.length; i++){
        if(g[k] === undefined && patterns[k].test(trim(parsed.header[i]))) g[k] = i;
      }
    });
    if(!parsed.hasHeader){
      if(parsed.header.length >= 4){ g.序号 = 0; g.学号 = 1; g.姓名 = 2; g.专业 = 3; }
      else if(parsed.header.length === 3){ g.学号 = 0; g.姓名 = 1; g.专业 = 2; }
      else if(parsed.header.length === 2){ g.学号 = 0; g.姓名 = 1; }
    }
    return g;
  }

  /* ===========================================================
     A1：导入校验
     设计要点：先把「哪一行有问题、什么问题、原始第几行」算清楚，
     再决定写不写库。脏数据在入口被拦住，后续入仓的文本才可信。
     =========================================================== */
  function isSidValid(sid){ return SID_RE.test(trim(sid)); }

  /* 原始行号：有表头时数据第一行是第 2 行 */
  function lineNoOf(parsed, index){
    return index + (parsed.hasHeader ? 2 : 1);
  }

  function readMapping(){
    var mapping = {};
    var box = byId("cfPreview");
    if(!box) return mapping;
    Array.prototype.forEach.call(box.querySelectorAll("select[data-col]"), function(s){
      if(s.value) mapping[s.value] = parseInt(s.getAttribute("data-col"), 10);
    });
    return mapping;
  }

  /**
   * 逐行校验
   * @param {Object} parsed   parseRosterText 的结果
   * @param {Object} mapping  {学号: 列索引, ...}
   * @param {Array}  existing 追加模式下已有名单
   * @return {{rows:Array, counts:Object, total:Number}}
   *   每个 row: {index, line, sid, name, major, status, remark, no, level, codes[], fix{}}
   *   level: ok | warn（已自动修正，仍导入） | bad（跳过）
   */
  function analyzeRows(parsed, mapping, existing){
    var mapping2 = mapping || {};
    var used = {};
    (existing || []).forEach(function(s){ if(s && s.学号) used[String(s.学号)] = true; });
    var seen = {};
    var out = [];
    var counts = {ok:0, warn:0, bad:0};

    parsed.rows.forEach(function(row, i){
      var cell = function(key){
        var idx = mapping2[key];
        return (idx === undefined || idx === null) ? "" : trim(row[idx]);
      };
      var it = {
        index: i,
        line: lineNoOf(parsed, i),
        sid: cell("学号"),
        name: cell("姓名"),
        major: cell("专业"),
        status: cell("状态"),
        remark: cell("备注"),
        no: cell("序号"),
        level: "ok",
        codes: [],
        fix: {}
      };

      /* —— 致命问题：不写入名单 —— */
      if(!it.sid && !it.name){
        it.level = "bad"; it.codes.push("empty");
      }else if(!it.sid){
        it.level = "bad"; it.codes.push("no-sid");
      }else if(!isSidValid(it.sid)){
        it.level = "bad"; it.codes.push("sid-format");
      }else if(seen[it.sid] || used[it.sid]){
        it.level = "bad"; it.codes.push("dup");
      }

      /* —— 可修正问题：修正后仍导入 —— */
      if(it.level !== "bad"){
        seen[it.sid] = true;
        if(!it.major){ it.major = EMPTY_MAJOR; it.fix.major = true; it.codes.push("major-empty"); it.level = "warn"; }
        if(!it.name){ it.name = "（未填）"; it.fix.name = true; it.codes.push("no-name"); it.level = "warn"; }
      }

      counts[it.level]++;
      out.push(it);
    });

    return {rows: out, counts: counts, total: out.length};
  }

  function codeList(it){
    return it.codes.map(function(c){ return CODE_TEXT[c] || c; }).join("；");
  }

  /* 预览区样式：随脚本注入，避免依赖 style.css 的改动 */
  function ensurePreviewStyles(){
    if(byId("cfPreviewStyles")) return;
    var st = document.createElement("style");
    st.id = "cfPreviewStyles";
    st.textContent = [
      ".cf-preview-summary{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:8px 0}",
      ".cf-badge{display:inline-block;padding:1px 9px;border-radius:999px;font-size:12px;line-height:1.8}",
      ".cf-badge.ok{background:#e6f7ee;color:#0f7b46}",
      ".cf-badge.warn{background:#fff4e0;color:#a35a00}",
      ".cf-badge.bad{background:#fdeaea;color:#b3261e}",
      ".cf-summary-note{font-size:12px;color:#6b7280}",
      ".cf-preview-table tr.cf-row-bad>td{background:#fdeaea}",
      ".cf-preview-table tr.cf-row-warn>td{background:#fff8ec}",
      ".cf-preview-table td.cf-cell-dup{font-weight:700;box-shadow:inset 0 0 0 2px #e05252}",
      ".cf-col-no{width:44px;text-align:center;color:#6b7280}",
      ".cf-col-check{min-width:132px}",
      ".cf-tag{display:inline-block;padding:0 6px;border-radius:4px;font-size:11px;line-height:18px}",
      ".cf-tag.ok{background:#e6f7ee;color:#0f7b46}",
      ".cf-tag.warn{background:#fff4e0;color:#a35a00}",
      ".cf-tag.bad{background:#fdeaea;color:#b3261e}",
      ".cf-tag-msg{font-size:11px;color:#6b7280;margin-top:2px;line-height:1.5}",
      ".cf-issue-title{font-weight:600;margin:10px 0 4px;font-size:13px;color:#374151}",
      ".cf-issue-list{margin:0 0 8px 18px;padding:0;font-size:12px;color:#4b5563;line-height:1.7}",
      ".cf-map-row select{max-width:132px}",
      ".cf-stats-head{font-size:14px;margin:2px 0 6px;line-height:1.6}",
      ".cf-stats-empty{padding:18px 12px;text-align:center;border:1px dashed #d7dbe0;border-radius:8px;color:#6b7280;background:#fafbfc;margin:10px 0}",
      ".cf-stat-row{display:flex;align-items:center;gap:8px;margin:6px 0;font-size:13px}",
      ".cf-stat-key{width:18px;font-weight:700;color:#374151}",
      ".cf-stat-bar{flex:1;height:10px;background:#eef1f4;border-radius:999px;overflow:hidden}",
      ".cf-stat-bar i{display:block;height:100%;background:#4a90d9;border-radius:999px}",
      ".cf-stat-correct .cf-stat-bar i{background:#2fa36b}",
      ".cf-stat-num{width:118px;text-align:right;color:#4b5563;font-variant-numeric:tabular-nums}",
      ".cf-ansline{margin:8px 0 2px;font-size:13px;color:#374151}",
      /* A5：学情提示、点名结果、禁用态 */
      ".cf-insight{margin:10px 0;padding:8px 10px;border-left:3px solid #4a90d9;background:#f3f8fd;border-radius:6px;font-size:13px}",
      ".cf-insight ul{margin:4px 0 0 18px;padding:0}",
      ".cf-insight li{margin:2px 0;line-height:1.6}",
      ".cf-pick-name{font-size:28px;font-weight:700;text-align:center;margin:14px 0 4px}",
      ".cf-q-opt[disabled]{opacity:.55;cursor:not-allowed}",
      ".cf-answered-tip{color:#a35a00}",
      /* 无障碍：键盘焦点可见、移动端触控目标 ≥ 40px */
      ".cf-dock button:focus-visible,.cf-modal button:focus-visible,.cf-modal input:focus-visible,.cf-modal select:focus-visible,.cf-modal textarea:focus-visible{outline:2px solid #1a73e8;outline-offset:2px}",
      "@media (max-width:480px){.cf-tool,.cf-toggle{min-width:40px;min-height:40px}.cf-btn{min-height:40px}.cf-modal-card{max-width:100%}}"
    ].join("\n");
    document.head.appendChild(st);
  }

  /* ---------------- 存取与 JSON ---------------- */
  function loadLocal(){
    try {
      var raw = localStorage.getItem(STORE_KEY);
      var data = raw ? JSON.parse(raw) : null;
      return data && Array.isArray(data.学生) ? data : null;
    } catch(e){ return null; }
  }
  function saveLocal(){
    try {
      localStorage.setItem(STORE_KEY, JSON.stringify(state.roster));
      return true;
    } catch(e){
      toast("本机存储不可用，状态可能无法保留", "warn");
      return false;
    }
  }
  function hasRoster(){ return state.roster.学生.length > 0; }
  function rosterJson(){
    return JSON.stringify({
      课程: state.roster.课程 || "信息系统分析与设计",
      更新时间: state.roster.更新时间 || "",
      学生: state.roster.学生.map(function(s){
        return {
          序号: Number(s.序号) || 0,
          学号: String(s.学号 || ""),
          姓名: String(s.姓名 || ""),
          专业: String(s.专业 || ""),
          状态: STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常",
          备注: String(s.备注 || "")
        };
      })
    }, null, 2);
  }
  function downloadJson(text){
    return downloadText(text, REPO_FILE, "application/json;charset=utf-8");
  }
  /* ---- 导出到仓库：绑定目录后可一键写入 ---- */
  function openDb(){
    return new Promise(function(resolve, reject){
      if(!window.indexedDB){ reject(new Error("浏览器不支持目录记忆")); return; }
      var req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = function(){ req.result.createObjectStore("settings"); };
      req.onsuccess = function(){ resolve(req.result); };
      req.onerror = function(){ reject(req.error || new Error("数据库打开失败")); };
    });
  }
  function getRepoHandle(){
    return openDb().then(function(db){
      return new Promise(function(resolve, reject){
        var req = db.transaction("settings", "readonly").objectStore("settings").get("repoDir");
        req.onsuccess = function(){ resolve(req.result || null); };
        req.onerror = function(){ reject(req.error); };
      });
    }).catch(function(){ return null; });
  }
  function setRepoHandle(handle){
    return openDb().then(function(db){
      return new Promise(function(resolve, reject){
        var tx = db.transaction("settings", "readwrite");
        tx.objectStore("settings").put(handle, "repoDir");
        tx.oncomplete = function(){ resolve(true); };
        tx.onerror = function(){ reject(tx.error); };
      });
    }).catch(function(){ return false; });
  }
  function canWrite(handle){
    if(!handle || !handle.queryPermission) return Promise.resolve(false);
    return handle.queryPermission({mode:"readwrite"}).then(function(p){ return p === "granted"; }).catch(function(){ return false; });
  }
  function askWrite(handle){
    if(!handle || !handle.requestPermission) return Promise.resolve(false);
    return handle.requestPermission({mode:"readwrite"}).then(function(p){ return p === "granted"; }).catch(function(){ return false; });
  }
  function writeToDir(handle, text){
    return handle.getFileHandle(REPO_FILE, {create:true})
      .then(function(fh){ return fh.createWritable(); })
      .then(function(w){ return w.write(text).then(function(){ return w.close(); }); });
  }
  function updateRepoState(){
    var el = byId("cfRepoState");
    if(!el) return;
    if(!window.showDirectoryPicker){ el.textContent = "本地目录：当前浏览器不支持直接写入，可使用下载方式。"; return; }
    getRepoHandle().then(function(h){
      if(!h){ el.textContent = "本地目录：尚未绑定，点「写入本地目录」时选择 ISAD 仓库根目录。"; return; }
      canWrite(h).then(function(ok){
        el.textContent = ok ? "本地目录：已绑定，可一键写入 " + REPO_FILE + "。" : "本地目录：已绑定，写入时会请求重新授权。";
      });
    });
  }
  function saveToRepo(forcePick){
    var text = rosterJson();
    if(!hasRoster()){ openImport(); return; }
    if(!window.showDirectoryPicker){
      downloadJson(text);
      toast("当前浏览器不支持直接写入目录，已下载 " + REPO_FILE);
      return;
    }
    getRepoHandle().then(function(handle){
      if(forcePick || !handle) return null;
      return canWrite(handle).then(function(ok){
        if(ok) return handle;
        return askWrite(handle).then(function(ok2){ return ok2 ? handle : null; });
      });
    }).then(function(handle){
      if(handle) return handle;
      return window.showDirectoryPicker({id:"isad-repo", mode:"readwrite"}).then(function(picked){
        return setRepoHandle(picked).then(function(){ return picked; });
      });
    }).then(function(handle){
      if(!handle) return;
      return writeToDir(handle, text).then(function(){
        toast("已写入仓库目录：" + REPO_FILE);
        updateRepoState();
      });
    }).catch(function(e){
      if(e && e.name === "AbortError"){ toast("已取消导出", "warn"); return; }
      downloadJson(text);
      toast("直接写入失败，已改为下载 JSON", "warn");
    });
  }
  function loadXlsxLib(){
    if(window.XLSX) return Promise.resolve(window.XLSX);
    if(state.xlsxPromise) return state.xlsxPromise;
    state.xlsxPromise = new Promise(function(resolve, reject){
      var s = document.createElement("script");
      s.src = XLSX_LIB;
      s.onload = function(){ window.XLSX ? resolve(window.XLSX) : reject(new Error("解析库未就绪")); };
      s.onerror = function(){ state.xlsxPromise = null; reject(new Error("解析库加载失败")); };
      document.head.appendChild(s);
    });
    return state.xlsxPromise;
  }
  function loadFromRepo(silent){
    return fetch(ROSTER_URL + "?t=" + Date.now(), {cache:"no-store"})
      .then(function(r){ if(!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(data){
        var arr = normalizeData(data);
        if(!arr.length) throw new Error("仓库名单为空");
        state.roster.学生 = arr.map(function(s, i){
          return {
            序号: s.序号 || (i + 1),
            学号: trim(s.学号),
            姓名: trim(s.姓名),
            专业: trim(s.专业),
            状态: STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常",
            备注: trim(s.备注)
          };
        });
        state.roster.更新时间 = (data && data.更新时间) || new Date().toLocaleString("zh-CN");
        saveLocal();
        refreshRosterRows();
        if(!silent) toast("已从仓库载入 " + arr.length + " 人");
        return arr.length;
      })
      .catch(function(e){
        if(!silent) toast("读取仓库名单失败：" + e.message, "warn");
        throw e;
      });
  }

  /* ---------------- 上传到线上仓库（GitHub Contents API） ---------------- */
  function toBase64(str){
    if(window.TextEncoder){
      var bytes = new TextEncoder().encode(str), bin = "";
      for(var i = 0; i < bytes.length; i += 0x8000){
        bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
      }
      return btoa(bin);
    }
    return btoa(unescape(encodeURIComponent(str)));
  }
  function ghHeaders(token){
    return {
      "Authorization": "Bearer " + token,
      "Accept": "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28",
      "Content-Type": "application/json"
    };
  }
  function ghPath(){ return encodeURIComponent(REPO_FILE); }
  function getOnlineSha(token){
    return fetch(GH_API + "/contents/" + ghPath() + "?ref=" + GH_BRANCH, {headers:ghHeaders(token)})
      .then(function(r){
        if(r.status === 200) return r.json().then(function(j){ return j.sha || null; });
        if(r.status === 404) return null;
        if(r.status === 401) throw new Error("令牌无效或已过期");
        if(r.status === 403) throw new Error("没有访问权限或请求过于频繁");
        throw new Error("HTTP " + r.status);
      });
  }
  function putOnline(token, text, sha){
    var payload = {message:"ClassFlow: 更新选课名单", content:toBase64(text), branch:GH_BRANCH};
    if(sha) payload.sha = sha;
    return fetch(GH_API + "/contents/" + ghPath(), {
      method:"PUT", headers:ghHeaders(token), body:JSON.stringify(payload)
    }).then(function(r){
      return r.json().then(function(j){
        var failed = (typeof r.status === "number") ? (r.status >= 400) : !r.ok;
        if(failed) throw new Error(j.message || ("HTTP " + (r.status || "")));
        return j;
      });
    });
  }
  function getToken(){
    if(state.githubToken) return state.githubToken;
    try { return sessionStorage.getItem(GH_TOKEN_KEY) || ""; } catch(e){ return ""; }
  }
  function openUploadModal(){
    var token = getToken();
    var body =
      '<p class="cf-sub">将当前名单直接提交到线上仓库 <code>DSDH-Python/ISAD</code> → <code>' + REPO_FILE + '</code>（<code>' + GH_BRANCH + '</code> 分支）。</p>' +
      '<label class="cf-field"><span>GitHub Personal Access Token</span>' +
        '<input type="password" id="cfToken" autocomplete="off" spellcheck="false" placeholder="ghp_… 或 github_pat_…" value="' + esc(token) + '">' +
      '</label>' +
      '<label class="cf-check"><input type="checkbox" id="cfRememberToken"' + (token ? " checked" : "") + '> 本次会话记住令牌（只存于浏览器会话，不写入本地文件）</label>' +
      '<p class="cf-sub">令牌需对该仓库有 Contents 写权限：经典 token 勾选 <code>repo</code>；fine-grained token 授予该仓库 <code>Contents: write</code>。' +
        '<a href="https://github.com/settings/tokens/new?scopes=repo&description=ISAD%20ClassFlow" target="_blank" rel="noopener noreferrer">创建令牌 →</a></p>' +
      '<p class="cf-sub" id="cfUploadStatus">令牌只用于调用 GitHub API，不会随名单内容上传。</p>';
    var foot =
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">取消</button>' +
      '<button type="button" class="cf-btn" data-cf-modal="doUpload">上传并提交</button>';
    openModal("上传到线上仓库", body, foot);
  }
  function performUpload(){
    var input = byId("cfToken");
    var token = input ? input.value.trim() : "";
    if(!token){ toast("请输入 GitHub 令牌", "warn"); return; }
    state.githubToken = token;
    try {
      if(byId("cfRememberToken").checked) sessionStorage.setItem(GH_TOKEN_KEY, token);
      else sessionStorage.removeItem(GH_TOKEN_KEY);
    } catch(e){}
    var status = byId("cfUploadStatus");
    status.textContent = "正在检查线上文件…";
    var text = rosterJson();
    getOnlineSha(token).then(function(sha){
      status.textContent = "正在提交到 GitHub…";
      return putOnline(token, text, sha);
    }).then(function(res){
      var url = res.html_url || ("https://github.com/DSDH-Python/ISAD/blob/" + GH_BRANCH + "/" + ghPath());
      status.innerHTML = '✓ 已上传并提交 · <a href="' + esc(url) + '" target="_blank" rel="noopener noreferrer">查看线上文件 →</a>';
      status.className = "cf-sub cf-ok-inline";
      toast("已上传到线上仓库");
    }).catch(function(e){
      var msg = (e && e.message) || "未知错误";
      if(msg.indexOf("fetch") > -1 || msg.indexOf("Failed") > -1) msg = "网络请求失败，请检查网络后重试";
      status.textContent = "上传失败：" + msg;
      status.className = "cf-sub";
      toast("上传失败：" + msg, "warn");
    });
  }

  /* ---------------- 悬浮条 ---------------- */
  function initDock(){
    if(byId("cfDock")) return;
    var dock = document.createElement("aside");
    dock.id = "cfDock";
    dock.className = "cf-dock";
    dock.setAttribute("aria-label", "ClassFlow 课堂工具");
    dock.innerHTML =
      '<div class="cf-tools" id="cfTools" hidden>' +
        '<button type="button" class="cf-tool" data-cf="roster"><span class="cf-ico">名</span><span>名单</span></button>' +
        '<button type="button" class="cf-tool" data-cf="live"><span class="cf-ico">互</span><span>互动</span></button>' +
        '<button type="button" class="cf-tool" data-cf="danmaku" aria-pressed="false"><span class="cf-ico">弹</span><span>弹幕</span></button>' +
        '<button type="button" class="cf-tool" data-cf="practice"><span class="cf-ico">练</span><span>练习</span></button>' +
        '<button type="button" class="cf-tool" data-cf="export" title="上传到线上仓库（GitHub）"><span class="cf-ico">云</span><span>上传</span></button>' +
      '</div>' +
      '<button type="button" class="cf-toggle" id="cfToggle" aria-expanded="false" aria-controls="cfTools" aria-label="展开 ClassFlow 课堂工具">' +
        '<span class="cf-mark">CF</span><span class="cf-name">ClassFlow</span><span class="cf-arrow" aria-hidden="true">›</span>' +
      '</button>';
    document.body.appendChild(dock);

    byId("cfToggle").addEventListener("click", function(){
      var tools = byId("cfTools");
      var open = tools.hidden;
      tools.hidden = !open;
      dock.classList.toggle("open", open);
      this.setAttribute("aria-expanded", String(open));
      this.setAttribute("aria-label", (open ? "收起" : "展开") + " ClassFlow 课堂工具");
      if(open && !hasRoster() && isHomepage()){
        var prompted = false;
        try { prompted = sessionStorage.getItem(SESSION_KEY) === "1"; } catch(e){}
        if(!prompted){
          try { sessionStorage.setItem(SESSION_KEY, "1"); } catch(e){}
          openImport();
        }
      }
    });

    dock.addEventListener("click", function(e){
      var btn = e.target.closest ? e.target.closest(".cf-tool") : null;
      if(!btn) return;
      var action = btn.getAttribute("data-cf");
      if(action === "roster"){ hasRoster() ? openRoster() : openImport(); }
      else if(action === "live") openLiveEntry();
      else if(action === "danmaku") toggleDanmaku(btn);
      else if(action === "practice") openPractice();
      else if(action === "export") openUploadModal();
    });
  }

  /* ---------------- 弹窗 ---------------- */
  function ensureModal(){
    if(state.modal) return state.modal;
    var m = document.createElement("div");
    m.className = "cf-modal";
    m.id = "cfModal";
    m.hidden = true;
    m.setAttribute("role", "dialog");
    m.setAttribute("aria-modal", "true");
    m.setAttribute("aria-labelledby", "cfModalTitle");
    m.innerHTML =
      '<div class="cf-modal-card">' +
        '<header class="cf-modal-head"><h3 class="cf-modal-title" id="cfModalTitle"></h3>' +
        '<button type="button" class="cf-modal-close" data-cf-modal="close" aria-label="关闭弹窗">×</button></header>' +
        '<div class="cf-modal-body"></div><footer class="cf-modal-foot"></footer>' +
      '</div>';
    document.body.appendChild(m);
    state.modal = m;
    m.addEventListener("click", function(e){
      if(e.target === m) closeModal();
    });
    m.querySelector(".cf-modal-close").addEventListener("click", closeModal);
    document.addEventListener("keydown", function(e){
      if(!state.modal || state.modal.hidden) return;
      if(e.key === "Escape"){ closeModal(); return; }
      if(e.key !== "Tab") return;
      var f = state.modal.querySelectorAll('button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), a[href]');
      if(!f.length) return;
      var first = f[0], last = f[f.length - 1];
      if(e.shiftKey && document.activeElement === first){ e.preventDefault(); last.focus(); }
      else if(!e.shiftKey && document.activeElement === last){ e.preventDefault(); first.focus(); }
    });
    return m;
  }
  function wireFoot(){
    var foot = state.modal.querySelector(".cf-modal-foot");
    function handle(e){
      var b = e.target.closest ? e.target.closest("[data-cf-modal]") : null;
      if(!b) return;
      var a = b.getAttribute("data-cf-modal");
      if(a === "close") closeModal();
      else if(a === "liveEnter") enterLive();
      else if(a === "liveSwitch"){ cloud().clearIdentity(); stopLiveSync(); closeModal(); openLiveEntry(); }
      else if(a === "livePublish"){
        var stem = byId("cfQStem"), opts = byId("cfQOpts"), ans = byId("cfQAnswer");
        if(!stem || !stem.value.trim()){ toast("请输入题干", "warn"); return; }
        var list = opts.value.split(/\r?\n/).map(function(x){ return x.trim(); }).filter(Boolean);
        if(list.length < 2){ toast("至少填写两个选项", "warn"); return; }
        cloud().publishQuestion({stem:stem.value, options:list, answer_index:ans.value}).then(function(){
          toast("题目已发布给学生端"); stem.value = ""; opts.value = ""; refreshTeacherList();
        }).catch(function(err){ toast(err.message, "warn"); });
      }
      else if(a === "liveSend") sendLive();
      else if(a === "liveBack") openTeacherPanel(liveIdentity());
      else if(a === "save") openUploadModal();
      else if(a === "doUpload") performUpload();
      else if(a === "localSave") saveToRepo();
      else if(a === "download"){ downloadJson(rosterJson()); toast("已下载 " + REPO_FILE); }
      else if(a === "roster") openRoster();
      else if(a === "import") openImport();
      else if(a === "reload") loadFromRepo(false).catch(function(){});
      else if(a === "rebind") saveToRepo(true);  /* 本地目录备用路径 */
      else if(a === "exportCsv") exportStatsCsv();  /* A4：答题统计导出 */
      else if(a === "pick") randomPick();             /* A5：可复现随机点名 */
      else if(a === "exportPack") exportClassroomPack(); /* A6：课堂数据包导出 */
      else if(a === "send"){
        var input = byId("cfDanmakuText");
        if(input && input.value.trim()){ shoot(input.value.trim()); input.value = ""; input.focus(); }
        else toast("请输入弹幕内容", "warn");
      }
      else if(a === "stop"){
        var dockBtn = document.querySelector('#cfDock [data-cf="danmaku"]');
        closeModal();
        toggleDanmaku(dockBtn);
      }
      else if(a === "clear"){
        if(confirm("确定清空本机名单吗？仓库中的 JSON 文件不会被删除。")){
          state.roster.学生 = [];
          state.roster.更新时间 = "";
          saveLocal();
          closeModal();
          toast("名单已清空");
        }
      }
    }
    foot.onclick = handle;
    var mb = state.modal.querySelector(".cf-modal-body");
    if(mb) mb.addEventListener("click", handle);
  }
  function openModal(title, bodyHtml, footHtml){
    var m = ensureModal();
    state.lastFocus = document.activeElement;
    m.querySelector(".cf-modal-title").textContent = title;
    var oldBody = m.querySelector(".cf-modal-body");
    var freshBody = oldBody.cloneNode(false);
    oldBody.parentNode.replaceChild(freshBody, oldBody);
    freshBody.innerHTML = bodyHtml;
    m.querySelector(".cf-modal-foot").innerHTML = footHtml || "";
    m.hidden = false;
    document.body.classList.add("cf-lock");
    wireFoot();
    var f = m.querySelector(".cf-modal-body button, .cf-modal-body input, .cf-modal-body textarea, .cf-modal-body select");
    if(f) f.focus();
    return m;
  }
  function closeModal(){
    if(!state.modal || state.modal.hidden) return;
    state.modal.hidden = true;
    document.body.classList.remove("cf-lock");
    if(state.lastFocus && typeof state.lastFocus.focus === "function") state.lastFocus.focus();
    state.lastFocus = null;
  }

  /* ---------------- 导入名单 ---------------- */
  function openImport(){
    var body =
      '<p class="cf-sub">支持 Excel 复制粘贴（制表符分隔）、<b>.xls / .xlsx</b> 工作簿、CSV / TSV / TXT / JSON 文件；首行可以是表头。导入后生成 <code>' + REPO_FILE + '</code>。</p>' +
      '<label class="cf-field"><span>粘贴名单</span><textarea id="cfInput" rows="8" spellcheck="false" placeholder="序号,学号,姓名,专业&#10;1,2503408001,张三,信息资源管理&#10;2,2503408002,李四,图书馆学"></textarea></label>' +
      '<label class="cf-field"><span>或选择文件（.xls / .xlsx / .csv / .tsv / .txt / .json）</span><input type="file" id="cfFile" accept=".xls,.xlsx,.csv,.tsv,.txt,.json,text/csv,application/json,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"></label>' +
      '<p class="cf-sub" id="cfRepoState"></p>' +
      '<div id="cfPreview" class="cf-preview" hidden></div>';
    var foot =
      '<label class="cf-check"><input type="radio" name="cfMode" value="replace" checked> 替换现有名单</label>' +
      '<label class="cf-check"><input type="radio" name="cfMode" value="append"' + (hasRoster() ? "" : " disabled") + '> 追加到现有名单</label>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">取消</button>' +
      '<button type="button" class="cf-btn" id="cfParse">解析并预览</button>';
    var m = openModal("导入选课名单", body, foot);
    updateRepoState();

    byId("cfFile").addEventListener("change", function(e){
      var file = e.target.files && e.target.files[0];
      if(!file) return;
      var name = file.name.toLowerCase();
      var reader = new FileReader();
      if(/\.(xls|xlsx)$/.test(name)){
        reader.onload = function(){
          loadXlsxLib().then(function(XLSX){
            var wb = XLSX.read(new Uint8Array(reader.result), {type:"array"});
            var sheet = wb.SheetNames[0];
            if(!sheet) throw new Error("工作簿中没有工作表");
            var csv = XLSX.utils.sheet_to_csv(wb.Sheets[sheet], {blankrows:false});
            byId("cfInput").value = csv;
            toast("已读取工作表“" + sheet + "”，请点击“解析并预览”");
          }).catch(function(err){
            toast("Excel 读取失败：" + err.message + "；可另存为 CSV 后导入", "warn");
          });
        };
        reader.onerror = function(){ toast("文件读取失败", "warn"); };
        reader.readAsArrayBuffer(file);
        return;
      }
      reader.onload = function(){ byId("cfInput").value = String(reader.result || ""); toast("文件已读入，请点击“解析并预览”"); };
      reader.onerror = function(){ toast("文件读取失败", "warn"); };
      reader.readAsText(file, "UTF-8");
    });
    byId("cfParse").addEventListener("click", function(){
      var text = byId("cfInput").value;
      if(!text.trim()){ toast("请先粘贴名单或选择文件", "warn"); return; }
      var parsed;
      try { parsed = parseRosterText(text); }
      catch(err){ toast(err.message, "warn"); return; }
      if(!parsed.rows.length){ toast("没有读到数据行", "warn"); return; }
      renderPreview(parsed);
    });
  }

  /* ---- A1：解析预览。首行下拉确认列映射，逐行校验并高亮 ---- */
  function renderPreview(parsed){
    var box = byId("cfPreview");
    if(!box) return;
    ensurePreviewStyles();
    state.preview = parsed;

    var guess = guessMapping(parsed);
    var keys = ["序号", "学号", "姓名", "专业", "状态", "备注"];
    var selectCells = parsed.header.map(function(h, i){
      return '<td><select class="cf-map" data-col="' + i + '" aria-label="第' + (i + 1) + '列映射">' +
        '<option value="">不使用</option>' +
        keys.map(function(k){ return '<option value="' + k + '"' + (guess[k] === i ? " selected" : "") + '>' + k + "</option>"; }).join("") +
        "</select></td>";
    }).join("");
    var head =
      '<tr class="cf-map-row"><th class="cf-col-no"></th>' + selectCells + '<th class="cf-col-check"></th></tr>' +
      '<tr class="cf-head-row"><th class="cf-col-no">#</th>' +
        parsed.header.map(function(h){ return "<th>" + esc(h) + "</th>"; }).join("") +
        '<th class="cf-col-check">校验</th></tr>';

    box.innerHTML =
      '<div class="cf-preview-head">识别到 ' + parsed.rows.length + ' 行 · 请在第一行下拉框确认列对应关系</div>' +
      '<div id="cfPreviewSummary" class="cf-preview-summary"></div>' +
      '<div class="cf-table-scroll"><table class="cf-table cf-preview-table"><thead>' + head + '</thead><tbody id="cfPreviewBody"></tbody></table></div>' +
      '<div id="cfPreviewIssues" class="cf-preview-issues"></div>' +
      '<button type="button" class="cf-btn" id="cfConfirm">确认导入</button>';
    box.hidden = false;

    paintPreview(parsed);

    /* 改列映射 → 立刻重新校验（只绑一次） */
    if(!box.__cfWired){
      box.__cfWired = true;
      box.addEventListener("change", function(e){
        if(e.target && e.target.matches && e.target.matches("select[data-col]") && state.preview){
          state.preview = {header:state.preview.header, rows:state.preview.rows, hasHeader:state.preview.hasHeader, json:state.preview.json, delimiter:state.preview.delimiter};
          paintPreview(state.preview);
        }
      });
    }
    byId("cfConfirm").addEventListener("click", function(){ confirmImport(parsed); });
    box.scrollIntoView({behavior:"smooth", block:"nearest"});
  }

  function paintPreview(parsed){
    var tbody = byId("cfPreviewBody");
    if(!tbody) return;
    var mapping = readMapping();
    var mode = "replace";
    var checked = document.querySelector('input[name="cfMode"]:checked');
    if(checked) mode = checked.value;
    var existing = (mode === "append" && hasRoster()) ? state.roster.学生 : [];
    var res = analyzeRows(parsed, mapping, existing);
    state.previewResult = res;

    var LIMIT = 12;
    tbody.innerHTML = res.rows.slice(0, LIMIT).map(function(it){
      var cls = it.level === "bad" ? "cf-row-bad" : (it.level === "warn" ? "cf-row-warn" : "");
      var tag = it.level === "bad" ? '<span class="cf-tag bad">跳过</span>'
              : it.level === "warn" ? '<span class="cf-tag warn">已修正</span>'
              : '<span class="cf-tag ok">可导入</span>';
      var msg = codeList(it);
      var dupCol = (it.codes.indexOf("dup") > -1) ? mapping["学号"] : -1;
      return '<tr class="' + cls + '">' +
        '<td class="cf-col-no">' + it.line + '</td>' +
        parsed.rows[it.index].map(function(c, ci){
          return '<td class="' + (ci === dupCol ? "cf-cell-dup" : "") + '">' + esc(c) + "</td>";
        }).join("") +
        '<td class="cf-col-check">' + tag + (msg ? '<div class="cf-tag-msg">' + esc(msg) + '</div>' : "") + "</td>" +
      "</tr>";
    }).join("");

    var okN = res.counts.ok + res.counts.warn;
    var summary = byId("cfPreviewSummary");
    if(summary){
      summary.innerHTML =
        '<span class="cf-badge ok">可导入 ' + okN + ' 行</span>' +
        '<span class="cf-badge bad">跳过 ' + res.counts.bad + ' 行</span>' +
        (res.counts.warn ? '<span class="cf-badge warn">自动修正 ' + res.counts.warn + ' 行</span>' : "") +
        '<span class="cf-summary-note">共 ' + res.total + ' 行' +
          (res.total > LIMIT ? '（表格仅显示前 ' + LIMIT + ' 行）' : "") +
          ' · 校验规则：学号 8–12 位数字、批内与现有名单查重、专业为空填「' + EMPTY_MAJOR + '」</span>';
    }

    var issues = res.rows.filter(function(it){ return it.level !== "ok"; }).slice(0, 6);
    var issueBox = byId("cfPreviewIssues");
    if(issueBox){
      issueBox.innerHTML = issues.length
        ? '<div class="cf-issue-title">需注意的行（行号按原始输入，含表头）</div><ul class="cf-issue-list">' +
            issues.map(function(it){ return '<li>第 ' + it.line + ' 行：' + esc(codeList(it)) + "</li>"; }).join("") +
          "</ul>"
        : "";
    }
  }

  function confirmImport(parsed){
    var mapping = readMapping();
    if(mapping.学号 === undefined && mapping.姓名 === undefined){
      toast("请至少指定“学号”或“姓名”列", "warn"); return;
    }
    var mode = "replace";
    var checked = document.querySelector('input[name="cfMode"]:checked');
    if(checked) mode = checked.value;
    if(mode === "append" && !hasRoster()) mode = "replace";

    var existing = mode === "append" ? state.roster.学生.slice() : [];
    var res = analyzeRows(parsed, mapping, existing);

    var list = existing.slice();
    var added = 0;
    res.rows.forEach(function(it){
      if(it.level === "bad") return;   /* 脏数据不入库 */
      list.push({
        序号: it.no || (list.length + 1),
        学号: it.sid,
        姓名: it.name,
        专业: it.major,
        状态: STATUS.indexOf(it.status) > -1 ? it.status : "正常",
        备注: it.remark
      });
      added++;
    });

    if(!added){
      toast("没有可导入的有效行：请确认“学号”列映射是否正确、学号是否为 8–12 位数字", "warn");
      return;
    }
    list.forEach(function(s, i){ s.序号 = i + 1; });
    state.roster.学生 = list;
    state.roster.更新时间 = new Date().toLocaleString("zh-CN");
    saveLocal();
    var json = rosterJson();
    downloadJson(json);
    showImportSuccess(added, res, json);
  }

  function showImportSuccess(added, res, json){
    var skipped = res.rows.filter(function(it){ return it.level === "bad"; });
    var fixed = res.rows.filter(function(it){ return it.level === "warn"; });
    var m = state.modal;
    m.querySelector(".cf-modal-title").textContent = "导入完成";

    var detail = "";
    if(skipped.length){
      detail += '<div class="cf-issue-title">跳过 ' + skipped.length + ' 行（未写入名单）</div><ul class="cf-issue-list">' +
        skipped.slice(0, 10).map(function(it){
          return '<li>第 ' + it.line + ' 行：' + esc(codeList(it)) +
            (it.sid ? "（学号 " + esc(it.sid) + "）" : "") + "</li>";
        }).join("") +
        (skipped.length > 10 ? '<li>… 其余 ' + (skipped.length - 10) + ' 行同类问题，已一并跳过</li>' : "") +
        "</ul>";
    }
    if(fixed.length){
      detail += '<div class="cf-issue-title">自动修正 ' + fixed.length + ' 行</div><ul class="cf-issue-list">' +
        fixed.slice(0, 6).map(function(it){
          return '<li>第 ' + it.line + ' 行：' + esc(codeList(it)) + "</li>";
        }).join("") + "</ul>";
    }

    m.querySelector(".cf-modal-body").innerHTML =
      '<div class="cf-ok"><b>✓ 成功 ' + added + ' 行 / 跳过 ' + skipped.length + ' 行</b>' +
      "<p>已生成 <code>" + REPO_FILE + "</code>，包含序号、学号、姓名、专业（另含状态、备注），并自动下载了一份。</p>" +
      detail +
      '<p class="cf-sub">点击下方「上传到线上仓库」，用有写权限的 GitHub 令牌即可把 <code>' + REPO_FILE + '</code> 直接提交到线上仓库；也可写入本地目录或下载后手动提交。</p></div>' +
      '<pre class="cf-json-preview">' + esc(json.slice(0, 1200)) + (json.length > 1200 ? "\n…" : "") + "</pre>";
    m.querySelector(".cf-modal-foot").innerHTML =
      '<button type="button" class="cf-btn" data-cf-modal="save">上传到线上仓库</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="localSave">写入本地目录</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="download">重新下载 JSON</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="roster">查看全班名单</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>';
    wireFoot();
  }

  /* ---------------- 全班名单与考勤状态 ---------------- */
  function statsHtml(){
    var c = {全部:state.roster.学生.length};
    STATUS.forEach(function(s){ c[s] = 0; });
    state.roster.学生.forEach(function(s){
      var k = STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常";
      c[k]++;
    });
    var keys = ["全部"].concat(STATUS);
    return '<div class="cf-stats">' + keys.map(function(k){
      return '<span class="cf-stat">' + k + " <b>" + c[k] + "</b></span>";
    }).join("") + "</div>";
  }
  function rowsHtml(){
    var kw = state.rosterView.keyword.toLowerCase();
    var filter = state.rosterView.filter;
    var rows = [];
    state.roster.学生.forEach(function(s, i){
      if(filter !== "全部" && (STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常") !== filter) return;
      var hay = [s.序号, s.学号, s.姓名, s.专业, s.备注].join(" ").toLowerCase();
      if(kw && hay.indexOf(kw) < 0) return;
      rows.push({i:i, s:s});
    });
    if(!rows.length) return '<tr><td colspan="6" class="cf-empty">没有符合条件的学生</td></tr>';
    return rows.map(function(r){
      var s = r.s, st = STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常";
      return "<tr>" +
        "<td>" + esc(s.序号) + "</td>" +
        "<td>" + esc(s.学号) + "</td>" +
        "<td><b>" + esc(s.姓名) + "</b></td>" +
        "<td>" + esc(s.专业) + "</td>" +
        '<td><select class="cf-status cf-s-' + STATUS_CODE[st] + '" data-status="' + r.i + '" aria-label="' + esc(s.姓名) + '的考勤状态">' +
          STATUS.map(function(k){ return '<option value="' + k + '"' + (k === st ? " selected" : "") + ">" + k + "</option>"; }).join("") +
        "</select></td>" +
        '<td><input class="cf-remark" data-remark="' + r.i + '" value="' + esc(s.备注) + '" placeholder="备注" aria-label="' + esc(s.姓名) + '的备注"></td>' +
      "</tr>";
    }).join("");
  }
  function refreshRosterRows(){
    var m = state.modal;
    if(!m || m.hidden) return;
    var body = m.querySelector(".cf-modal-body");
    var tbody = byId("cfRosterRows");
    if(!body || !tbody) return;
    tbody.innerHTML = rowsHtml();
    var stats = byId("cfStats");
    if(stats) stats.innerHTML = statsHtml();
    Array.prototype.forEach.call(body.querySelectorAll(".cf-chip"), function(chip){
      chip.classList.toggle("on", chip.getAttribute("data-filter") === state.rosterView.filter);
    });
  }
  function openRoster(){
    state.rosterView = {filter:"全部", keyword:""};
    var body =
      '<div id="cfStats">' + statsHtml() + "</div>" +
      '<div class="cf-toolbar"><input id="cfSearch" class="cf-search" type="search" placeholder="搜索学号 / 姓名 / 专业" aria-label="搜索名单">' +
      '<div class="cf-chips">' + ["全部"].concat(STATUS).map(function(k){
        return '<button type="button" class="cf-chip' + (k === "全部" ? " on" : "") + '" data-filter="' + k + '">' + k + "</button>";
      }).join("") + "</div></div>" +
      '<div class="cf-table-scroll"><table class="cf-table"><thead><tr>' +
        "<th>序号</th><th>学号</th><th>姓名</th><th>专业</th><th>状态</th><th>备注</th>" +
      "</tr></thead><tbody id=\"cfRosterRows\">" + rowsHtml() + "</tbody></table></div>" +
      '<p class="cf-sub" id="cfRepoState"></p>' +
      '<p class="cf-sub">状态与备注保存在本机浏览器；上传到线上仓库后全班可见。更新时间：' + esc(state.roster.更新时间 || "—") + "</p>";
    var foot =
      '<button type="button" class="cf-btn" data-cf-modal="save">上传到线上仓库</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="localSave">写入本地目录</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="download">下载 JSON</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="rebind">换本地目录</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="reload">从仓库载入</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="import">重新导入</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="pick">随机点名</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="exportPack">导出课堂数据包</button>' +
      '<button type="button" class="cf-btn danger" data-cf-modal="clear">清空名单</button>';
    var m = openModal("全班名单 · 考勤标记", body, foot);
    updateRepoState();
    var mb = m.querySelector(".cf-modal-body");
    mb.addEventListener("input", function(e){
      if(e.target.id === "cfSearch"){
        state.rosterView.keyword = e.target.value.trim();
        refreshRosterRows();
      }
      if(e.target.matches && e.target.matches("[data-remark]")){
        var i = parseInt(e.target.getAttribute("data-remark"), 10);
        if(state.roster.学生[i]){
          state.roster.学生[i].备注 = e.target.value;
          state.roster.更新时间 = new Date().toLocaleString("zh-CN");
          saveLocal();
        }
      }
    });
    mb.addEventListener("change", function(e){
      if(!e.target.matches || !e.target.matches("[data-status]")) return;
      var i = parseInt(e.target.getAttribute("data-status"), 10);
      var s = state.roster.学生[i];
      if(!s) return;
      s.状态 = e.target.value;
      s.备注 = s.备注 || "";
      state.roster.更新时间 = new Date().toLocaleString("zh-CN");
      saveLocal();
      e.target.className = "cf-status cf-s-" + (STATUS_CODE[s.状态] || "other");
      refreshRosterRows();
      toast(s.姓名 + " 已标记为“" + s.状态 + "”");
    });
    mb.addEventListener("click", function(e){
      var chip = e.target.closest ? e.target.closest("[data-filter]") : null;
      if(!chip) return;
      state.rosterView.filter = chip.getAttribute("data-filter");
      refreshRosterRows();
    });
  }

  /* ---------------- 云端师生互动 ---------------- */
  function hasCloud(){ return !!cloud(); }
  function liveIdentity(){ return hasCloud() ? cloud().getIdentity() : null; }

  function openLiveEntry(){
    if(!hasCloud()){ toast("互动模块未加载", "warn"); return; }
    var id = liveIdentity();
    if(id){ openLivePanel(); return; }
    var body =
      '<p class="cf-sub">输入课堂号与昵称即可进入；同一课堂号内学生弹幕与答题实时汇聚到教师端（约 2 秒同步）。</p>' +
      '<label class="cf-field"><span>身份</span><select id="cfLiveRole">' +
        '<option value="student">学生（发弹幕 / 答题）</option>' +
        '<option value="teacher">教师（发布题目 / 管理弹幕）</option>' +
      '</select></label>' +
      '<label class="cf-field"><span>课堂号</span><input id="cfLiveRoom" type="text" maxlength="24" value="' + esc(cloud().config.defaultRoom) + '" placeholder="ISAD"></label>' +
      '<label class="cf-field"><span>昵称 / 姓名</span><input id="cfLiveName" type="text" maxlength="40" placeholder="例如：张三"></label>' +
      '<div id="cfTeacherGate" hidden><label class="cf-field"><span>教师口令</span><input id="cfTeacherCode" type="password" autocomplete="off" placeholder="教师演示口令"></label>' +
      '<p class="cf-sub">教师口令仅用于本机切换演示角色，不写入云端、不作安全鉴权。</p></div>';
    var foot =
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">取消</button>' +
      '<button type="button" class="cf-btn" data-cf-modal="liveEnter">进入课堂</button>';
    openModal("进入课堂互动", body, foot);
    var role = byId("cfLiveRole");
    role.addEventListener("change", function(){ byId("cfTeacherGate").hidden = role.value !== "teacher"; });
  }
  function enterLive(){
    var role = byId("cfLiveRole").value;
    var room = byId("cfLiveRoom").value.trim();
    var name = byId("cfLiveName").value.trim();
    if(!name){ toast("请输入昵称", "warn"); return; }
    if(role === "teacher" && !cloud().checkTeacherCode(byId("cfTeacherCode").value)){
      toast("教师口令不正确", "warn"); return;
    }
    cloud().setIdentity(role, room, name);
    startLiveSync();
    openLivePanel();
    toast("已进入课堂：" + (room || cloud().config.defaultRoom));
  }
  function stopLiveSync(){
    if(state.live.dmStop){ state.live.dmStop(); state.live.dmStop = null; }
    if(state.live.qStop){ state.live.qStop(); state.live.qStop = null; }
  }
  function startLiveSync(){
    stopLiveSync();
    var id = liveIdentity();
    if(!id || !hasCloud()) return;
    state.live.lastDm = 0;
    state.live.lastQ = 0;
    state.live.dmStop = cloud().poll(function(){
      return cloud().fetchDanmaku(state.live.lastDm).then(function(rows){
        if(!rows.length) return;
        rows.forEach(function(r){
          state.live.lastDm = Math.max(state.live.lastDm, r.id);
          if(r.visible !== false && (id.role === "teacher" || r.nickname !== id.nickname)) shoot(r.content);
        });
        if(id.role === "teacher") refreshTeacherList();
      });
    });
    state.live.qStop = cloud().poll(function(){
      return cloud().fetchQuestions(state.live.lastQ).then(function(rows){
        if(!rows.length) return;
        rows.forEach(function(r){ state.live.lastQ = Math.max(state.live.lastQ, r.id); });
        if(id.role === "student") showIncomingQuestion(rows[rows.length - 1]);
        else refreshTeacherList();
      });
    });
  }
  function refreshTeacherList(){
    var m = state.modal;
    if(!m || m.hidden) return;
    var box = byId("cfLiveDmList");
    if(box){
      cloud().fetchDanmaku(0, 100).then(function(rows){
        box.innerHTML = rows.length ? rows.slice().reverse().map(function(r){
          return '<div class="cf-dm-row"><span class="cf-dm-nick">' + esc(r.nickname) + "</span>" +
            '<span class="cf-dm-text">' + esc(r.content) + "</span>" +
            (r.visible !== false ? '<button type="button" class="cf-dm-hide" data-hide="' + r.id + '">隐藏</button>' : '<span class="cf-dm-hidden">已隐藏</span>') +
            "</div>";
        }).join("") : '<div class="cf-empty">暂无弹幕</div>';
      }).catch(function(){});
    }
    var qbox = byId("cfLiveQuestionList");
    if(qbox){
      cloud().fetchQuestions(0).then(function(rows){
        qbox.innerHTML = rows.length ? rows.slice().reverse().map(function(r){
          var opts = parseOptions(r.options);
          return '<div class="cf-q-row"><b>#' + r.id + " " + esc(r.stem) + "</b>" +
            '<span class="cf-sub">' + opts.map(function(o, i){ return "ABCD"[i] + ". " + esc(o); }).join(" · ") + "</span>" +
            '<button type="button" class="cf-btn ghost" data-stats="' + r.id + '">答题统计</button>' +
            '<button type="button" class="cf-btn ghost" data-withdraw="' + r.id + '">撤回</button></div>';
        }).join("") : '<div class="cf-empty">暂无已发布题目</div>';
      }).catch(function(){});
    }
  }
  function parseOptions(raw){
    if(Array.isArray(raw)) return raw;
    try { var a = JSON.parse(raw || "[]"); return Array.isArray(a) ? a : []; } catch(e){ return []; }
  }
  function openLivePanel(){
    var id = liveIdentity();
    if(!id) return openLiveEntry();
    if(id.role === "teacher") openTeacherPanel(id);
    else openStudentPanel(id);
  }
  function openTeacherPanel(id){
    var body =
      '<div class="cf-live-head"><span class="cf-badge teacher">教师端</span> 课堂 ' + esc(id.room || cloud().config.defaultRoom) + ' · ' + esc(id.nickname) +
      ' <button type="button" class="cf-btn ghost" data-cf-modal="liveSwitch">切换身份</button></div>' +
      '<h4 class="cf-h4">发布随堂题</h4>' +
      '<label class="cf-field"><span>题干</span><textarea id="cfQStem" rows="2" maxlength="500" placeholder="例如：需求分析阶段的核心产出是什么？"></textarea></label>' +
      '<label class="cf-field"><span>选项（每行一个，A/B/C/D）</span><textarea id="cfQOpts" rows="4" placeholder="需求规格说明书&#10;项目计划&#10;测试报告&#10;用户手册"></textarea></label>' +
      '<label class="cf-field"><span>正确答案</span><select id="cfQAnswer"><option value="0">A</option><option value="1">B</option><option value="2">C</option><option value="3">D</option></select></label>' +
      '<button type="button" class="cf-btn" data-cf-modal="livePublish">发布题目</button>' +
      '<h4 class="cf-h4">弹幕管理</h4><div id="cfLiveDmList" class="cf-live-list"><div class="cf-empty">加载中…</div></div>' +
      '<h4 class="cf-h4">已发布题目</h4><div id="cfLiveQuestionList" class="cf-live-list"><div class="cf-empty">加载中…</div></div>';
    var foot = '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>';
    openModal("课堂互动 · 教师端", body, foot);
    refreshTeacherList();
    var mb = state.modal.querySelector(".cf-modal-body");
    mb.addEventListener("click", function(e){
      var t = e.target;
      if(t.matches && t.matches("[data-hide]")){
        cloud().hideDanmaku(t.getAttribute("data-hide")).then(function(){ toast("已隐藏该弹幕"); refreshTeacherList(); }).catch(function(err){ toast(err.message, "warn"); });
      }
      if(t.matches && t.matches("[data-withdraw]")){
        cloud().withdrawQuestion(t.getAttribute("data-withdraw")).then(function(){ toast("题目已撤回"); refreshTeacherList(); }).catch(function(err){ toast(err.message, "warn"); });
      }
      if(t.matches && t.matches("[data-stats]")) showStats(t.getAttribute("data-stats"));
    });
  }

  /* ===========================================================
     A4：答题统计增强
     ① 各选项人数 + 占比  ② 正确率  ③ 导出 CSV  ④ 无作答空状态
     =========================================================== */
  /* 题目里的正确答案字段名各平台不一，逐个探测，取不到就返回 -1 */
  function correctIndexOf(q){
    if(!q) return -1;
    var cands = [q.answer_index, q.answerIndex, q.correct_index, q.correctIndex, q.answer, q.correct];
    for(var i = 0; i < cands.length; i++){
      var v = cands[i];
      if(v === undefined || v === null || v === "") continue;
      if(typeof v === "string" && /^[A-Da-d]$/.test(v)) return "ABCD".indexOf(v.toUpperCase());
      var n = parseInt(v, 10);
      if(!isNaN(n)) return n;
    }
    return -1;
  }

  /* ===========================================================
     A5：公平考核增强（可复现随机点名 / 防重复作答 / 学情提示）
     =========================================================== */

  /* FNV-1a 32 位哈希：环境无关、结果可复算，用于「可复现」点名 */
  function fnv1a(str){
    var h = 0x811c9dc5;
    for(var i = 0; i < str.length; i++){
      h ^= str.charCodeAt(i);
      h = Math.imul(h, 0x01000193) >>> 0;
    }
    return h >>> 0;
  }

  /* 本地日期 YYYY-MM-DD（种子的一部分，保证「同一天同一课堂」可复现） */
  function todayKey(){
    var d = new Date(), p = function(n){ return (n < 10 ? "0" : "") + n; };
    return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate());
  }

  /* 按种子做确定性洗牌（xorshift32 + Fisher–Yates）：调用顺序固定、跨环境一致 */
  function seededOrder(seedStr, n){
    var arr = [];
    for(var i = 0; i < n; i++) arr.push(i);
    var s = fnv1a(seedStr) || 1;
    function rnd(){
      s ^= (s << 13); s >>>= 0;
      s ^= (s >>> 17);
      s ^= (s << 5);  s >>>= 0;
      return s / 4294967296;
    }
    for(var j = n - 1; j > 0; j--){
      var k = Math.floor(rnd() * (j + 1));
      var t = arr[j]; arr[j] = arr[k]; arr[k] = t;
    }
    return arr;
  }

  function currentRoom(){
    var id = liveIdentity();
    if(id && id.room) return id.room;
    var c = cloud();
    return (c && c.config && c.config.defaultRoom) || "ISAD";
  }
  function maskSid(v){
    var t = String(v == null ? "" : v);
    if(!t) return "";
    if(t.length <= 4) return "****";
    return t.slice(0, 2) + "****" + t.slice(-2);
  }

  function answeredStore(){
    if(state.answered) return state.answered;
    try {
      var raw = localStorage.getItem(ANSWERED_KEY);
      state.answered = raw ? JSON.parse(raw) : {};
    } catch(e){ state.answered = {}; }
    if(!state.answered || typeof state.answered !== "object") state.answered = {};
    return state.answered;
  }
  function answeredOf(room){
    var all = answeredStore();
    if(!all[room] || typeof all[room] !== "object") all[room] = {};
    return all[room];
  }
  function isAnswered(qid){
    return answeredOf(currentRoom())[String(qid)] !== undefined;
  }
  function markAnswered(qid, choice){
    answeredOf(currentRoom())[String(qid)] = parseInt(choice, 10);
    try { localStorage.setItem(ANSWERED_KEY, JSON.stringify(state.answered)); } catch(e){}
  }

  /* 学情提示：纯函数，便于测试 */
  function buildInsight(counts, valid, ansIdx, invalid){
    var out = [];
    if(!valid){
      out.push("暂无可统计的有效作答。");
      return out;
    }
    if(ansIdx >= 0){
      var rate = counts[ansIdx] * 100 / valid;
      if(rate < 50) out.push("正确率 " + rate.toFixed(1) + "%（<50%），建议重讲本题或换一个例子。");
      else if(rate >= 80) out.push("正确率 " + rate.toFixed(1) + "%（≥80%），多数同学已掌握，可进入下一题。");
      var mi = -1, mc = -1;
      for(var i = 0; i < counts.length; i++){
        if(i !== ansIdx && counts[i] > mc){ mc = counts[i]; mi = i; }
      }
      if(mi >= 0 && mc >= 2 && mc >= valid * 0.3){
        out.push("最多人错选 " + (("ABCD"[mi]) || mi) + "（" + mc + " 人，占 " + (mc * 100 / valid).toFixed(1) + "%），建议针对性讲解该选项。");
      }
    } else {
      out.push("该题未设置正确答案，仅统计选项分布。");
    }
    if(invalid) out.push("有 " + invalid + " 份无效选项，未计入正确率分母。");
    return out;
  }

  /* 随机点名：同一课堂、同一天、同一轮次 -> 结果可复算；一轮内不重复 */
  function randomPick(){
    var list = state.roster.学生;
    if(!list.length){ toast("名单为空，请先导入名单", "warn"); return; }
    var room = currentRoom();
    var day = todayKey();
    var seed = room + "|" + day;
    var n = list.length;
    var k = state.pickRound || 0;
    var order = seededOrder(seed, n);
    var idx = order[k % n];
    state.pickRound = k + 1;
    var s = list[idx];

    var body =
      '<div class="cf-pick-name">' + esc(s.姓名) + "</div>" +
      '<p class="cf-sub" style="text-align:center">学号 ' + esc(maskSid(s.学号)) +
        " · 第 " + ((k % n) + 1) + " / " + n + " 位 · 轮内序号 k=" + k + "</p>" +
      '<p class="cf-sub">种子 <code>' + esc(seed) + "</code>：名单不变、课堂号与日期相同，任何人按同一算法（FNV-1a + xorshift + Fisher–Yates）都能复算出同一结果。可复算本身就是公平性的证据。</p>";
    openModal("随机点名", body,
      '<button type="button" class="cf-btn" data-cf-modal="pick">再点一次</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>');
  }

  /* ===========================================================
     A6：课堂数据包导出（过程化数据入仓，加分项）
     · 名单 / 弹幕 / 题目 / 答卷 一次导出为 JSON 文本
     · 学号加盐哈希脱敏；含 schema 版本与字段口径
     =========================================================== */
  var PACK_SCHEMA = "classroom-pack.v1";
  var SID_SALT = "ISAD-2026-classroom";

  function hashSid(sid){
    return ("00000000" + fnv1a(SID_SALT + "|" + String(sid || ""))).slice(-8);
  }

  function classroomPack(){
    var pack = {
      schema: PACK_SCHEMA,
      exported_at: new Date().toISOString(),
      room: currentRoom(),
      privacy: "学号已用加盐哈希脱敏（hashSid = FNV-1a(SALT|学号) 后 8 位）；不含联系方式。",
      counts: {},
      roster: [],
      danmaku: [],
      questions: [],
      answers: []
    };
    var roster = state.roster.学生 || [];
    pack.roster = roster.map(function(s){
      return {
        序号: s.序号,
        学号哈希: hashSid(s.学号),
        姓名: s.姓名,
        专业: s.专业,
        状态: s.状态,
        备注: s.备注
      };
    });
    var c = cloud();
    if(!c){
      pack.exported_at = new Date().toISOString();
      pack.counts = { roster: pack.roster.length, danmaku: 0, questions: 0, answers: 0 };
      pack.note = "云端模块未加载，仅导出名单。";
      return Promise.resolve(pack);
    }
    return Promise.all([
      c.fetchDanmaku(0, 100).catch(function(){ return []; }),
      c.fetchQuestions(0).catch(function(){ return []; })
    ]).then(function(r){
      var dm = r[0] || [], qs = r[1] || [];
      return Promise.all(qs.map(function(q){
        return Promise.all([
          c.fetchAnswers(q.id).catch(function(){ return []; }),
          (typeof c.fetchQuestionKey === "function")
            ? c.fetchQuestionKey(q.id).catch(function(){ return null; })
            : Promise.resolve(null)
        ]).then(function(a){ return { q: q, answers: a[0] || [], key: a[1] }; });
      })).then(function(all){
        var ansN = 0;
        pack.danmaku = dm.map(function(x){
          return { id: x.id, content: x.content, nickname: x.nickname, visible: x.visible, created_at: x.created_at };
        });
        pack.questions = all.map(function(item){
          var q = item.q;
          var row = { id: q.id, stem: q.stem, options: q.options, published: q.published, created_at: q.created_at };
          if(item.key && item.key.answer_index !== undefined && item.key.answer_index !== null) row.answer_index = item.key.answer_index;
          return row;
        });
        pack.answers = [];
        all.forEach(function(item){
          (item.answers || []).forEach(function(a){
            ansN++;
            pack.answers.push({
              id: a.id,
              question_id: a.question_id,
              student: a.display_name,
              choice: a.choice,
              created_at: a.created_at
            });
          });
        });
        pack.counts = { roster: pack.roster.length, danmaku: pack.danmaku.length, questions: pack.questions.length, answers: ansN };
        return pack;
      });
    });
  }

  function exportClassroomPack(){
    classroomPack().then(function(pack){
      var name = "classroom-pack-" + todayKey() + "-" + currentRoom() + ".json";
      var txt = JSON.stringify(pack, null, 2);
      if(downloadText(txt, name, "application/json;charset=utf-8")){
        toast("已导出课堂数据包：" + name + "（" + pack.counts.roster + " 人 / " + pack.counts.answers + " 份答卷）");
      }
    }).catch(function(e){ toast("导出失败：" + ((e && e.message) || e), "warn"); });
  }

  function showStats(qid){
    ensurePreviewStyles();
    var idStr = String(qid);
    var c = cloud();

    var rowsP = c.fetchAnswers(qid).then(function(r){ return r || []; });

    /* 题目元数据：用于显示题干与选项文字 */
    var qP = c.fetchQuestions(0).then(function(qs){
      var hit = null;
      (qs || []).forEach(function(x){ if(String(x.id) === idStr) hit = x; });
      return hit;
    }).catch(function(){ return null; });

    /* 正确答案：优先走教师端专用查询（fetchQuestions 的 select 不含 answer_index） */
    var keyP = (typeof c.fetchQuestionKey === "function")
      ? c.fetchQuestionKey(qid).catch(function(){ return null; })
      : Promise.resolve(null);

    Promise.all([rowsP, qP, keyP]).then(function(arr){
      var rows = arr[0], q = arr[1], key = arr[2];
      if(key && key.answer_index !== undefined && key.answer_index !== null){
        q = q || {};
        q.answer_index = key.answer_index;
      }
      renderStats(qid, q, rows);
    }).catch(function(err){
      toast((err && err.message) || "读取答题记录失败", "warn");
    });
  }

  function renderStats(qid, q, rows){
    var opts = q ? parseOptions(q.options) : [];
    var n = opts.length || 4;
    if(n > 8) n = 8;
    var counts = [];
    for(var i = 0; i < n; i++) counts.push(0);

    var invalid = 0;
    rows.forEach(function(r){
      var c = parseInt(r.choice, 10);
      if(!isNaN(c) && c >= 0 && c < n) counts[c]++;
      else invalid++;
    });

    var total = rows.length;
    var valid = total - invalid;                 /* 正确率分母只算有效作答（见 04 §4.4 口径） */
    var ansIdx = correctIndexOf(q);
    var correctN = ansIdx >= 0 ? (counts[ansIdx] || 0) : -1;
    var rate = (ansIdx >= 0 && valid) ? (correctN * 100 / valid) : 0;

    state.lastStats = {qid:String(qid), q:q, rows:rows};

    var insight = buildInsight(counts, valid, ansIdx, invalid);

    var head =
      '<div class="cf-stats-head"><b>#' + esc(qid) + "</b> " + esc((q && q.stem) || "（题目信息未取到，仅显示作答）") + "</div>" +
      '<p class="cf-sub">共 <b>' + total + "</b> 份作答" +
        (invalid ? "（其中无效选项 " + invalid + " 份）" : "") +
        (ansIdx >= 0
          ? ' · 有效作答 ' + valid + ' 份 · 正确率 <b>' + rate.toFixed(1) + '%</b>（正确答案 ' + "ABCD"[ansIdx] + "，" + correctN + " 人答对）"
          : " · 正确率：该题未设置正确答案") +
      "</p>";

    /* 无作答：空状态，不报错、不画空条 */
    if(!total){
      var emptyBody = head +
        '<div class="cf-stats-empty">本题暂无作答记录<br><span style="font-size:12px">学生端提交后约 2 秒内出现在这里；可稍后再查，或确认题目是否已发布到该课堂号。</span></div>';
      openModal("答题统计", emptyBody,
        '<button type="button" class="cf-btn ghost" data-cf-modal="exportCsv" disabled>导出 CSV</button>' +
        '<button type="button" class="cf-btn ghost" data-cf-modal="liveBack">返回教师端</button>');
      return;
    }

    var bars = counts.map(function(c, i){
      var pct = total ? (c * 100 / total) : 0;
      return '<div class="cf-stat-row' + (i === ansIdx ? " cf-stat-correct" : "") + '">' +
        '<span class="cf-stat-key">' + ("ABCD"[i] || "?") + "</span>" +
        '<span class="cf-stat-bar"><i style="width:' + pct.toFixed(1) + '%"></i></span>' +
        '<span class="cf-stat-num">' + c + " 人 · " + pct.toFixed(1) + "%</span>" +
        (i === ansIdx ? '<span class="cf-tag ok">正确答案</span>' : "") +
      "</div>";
    }).join("");

    var detail = rows.slice(-20).map(function(r){
      var c = parseInt(r.choice, 10);
      var okTag = ansIdx < 0 ? "" : (c === ansIdx ? '<span class="cf-tag ok">对</span>' : '<span class="cf-tag bad">错</span>');
      return '<div class="cf-dm-row"><span class="cf-dm-nick">' +
        esc(r.display_name || r.nickname || r.student_id || "匿名") + "</span>" +
        '<span class="cf-dm-text">' + (isNaN(c) ? "—" : ("ABCD"[c] || String(c))) + "</span>" + okTag + "</div>";
    }).join("");

    var body = head + bars +
      (ansIdx >= 0 ? '<p class="cf-ansline">答对 <b>' + correctN + "</b> / " + valid + " 份有效作答，正确率 <b>" + rate.toFixed(1) + "%</b></p>" : "") +
      (insight.length
        ? '<div class="cf-insight"><b>学情提示</b><ul>' + insight.map(function(s){ return "<li>" + esc(s) + "</li>"; }).join("") + "</ul></div>"
        : "") +
      '<h4 class="cf-h4">作答明细（最近 20 条）</h4><div class="cf-live-list">' + detail + "</div>";

    openModal("答题统计",
      body,
      '<button type="button" class="cf-btn ghost" data-cf-modal="exportCsv" data-qid="' + esc(qid) + '">导出 CSV</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="liveBack">返回教师端</button>');
  }

  function exportStatsCsv(){
    var s = state.lastStats;
    if(!s || !s.rows.length){ toast("暂无可导出的作答记录", "warn"); return; }
    var q = s.q;
    var opts = q ? parseOptions(q.options) : [];
    var ansIdx = correctIndexOf(q);
    var lines = [];

    lines.push(["题目编号", "题干", "作答序号", "学生", "所选选项", "是否正确", "提交时间"].map(csvCell).join(","));
    s.rows.forEach(function(r, i){
      var c = parseInt(r.choice, 10);
      var picked = isNaN(c) ? "" : ("ABCD"[c] + (opts[c] ? ". " + opts[c] : ""));
      var okTxt = ansIdx < 0 ? "" : (c === ansIdx ? "正确" : "错误");
      lines.push([
        s.qid,
        q ? q.stem : "",
        i + 1,
        r.display_name || r.nickname || r.student_id || "",
        picked,
        okTxt,
        r.created_at || r.createdAt || r.inserted_at || ""
      ].map(csvCell).join(","));
    });

    /* 汇总段：便于课后直接看分布，也可整体入仓 */
    var counts = {};
    s.rows.forEach(function(r){ var c = parseInt(r.choice, 10); if(!isNaN(c)) counts[c] = (counts[c] || 0) + 1; });
    lines.push("");
    lines.push(["汇总", "", "", "", "", "", ""].map(csvCell).join(","));
    lines.push(["选项", "人数", "占比", "是否正确答案", "", "", ""].map(csvCell).join(","));
    Object.keys(counts).sort(function(a, b){ return a - b; }).forEach(function(k){
      lines.push([
        "ABCD"[k] || k,
        counts[k],
        (counts[k] * 100 / s.rows.length).toFixed(1) + "%",
        (ansIdx >= 0 && parseInt(k, 10) === ansIdx) ? "是" : "",
        "", "", ""
      ].map(csvCell).join(","));
    });

    /* \uFEFF：BOM，保证 Excel 打开中文不乱码 */
    var csv = "\uFEFF" + lines.join("\r\n");
    var name = "答题统计-第" + s.qid + "题-" + new Date().toISOString().slice(0, 10) + ".csv";
    if(downloadText(csv, name, "text/csv;charset=utf-8")) toast("已导出：" + name);
  }

  function openStudentPanel(id){
    var body =
      '<div class="cf-live-head"><span class="cf-badge">学生端</span> 课堂 ' + esc(id.room || cloud().config.defaultRoom) + ' · ' + esc(id.nickname) +
      ' <button type="button" class="cf-btn ghost" data-cf-modal="liveSwitch">切换身份</button></div>' +
      '<label class="cf-field"><span>发送弹幕到教师端</span><input id="cfLiveDmText" type="text" maxlength="200" placeholder="输入弹幕，回车发送"></label>' +
      '<button type="button" class="cf-btn" data-cf-modal="liveSend">发送弹幕</button>' +
      '<h4 class="cf-h4">当前题目</h4><div id="cfLiveQuestion" class="cf-q-card"><div class="cf-empty">等待教师发布题目…</div></div>' +
      '<p class="cf-sub">弹幕与题目每 2 秒自动同步；无需刷新页面。</p>';
    openModal("课堂互动 · 学生端", body, '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>');
    var f = byId("cfLiveDmText");
    f.addEventListener("keydown", function(e){ if(e.key === "Enter"){ e.preventDefault(); sendLive(); } });
  }
  function sendLive(){
    var f = byId("cfLiveDmText");
    if(!f || !f.value.trim()){ toast("请输入弹幕内容", "warn"); return; }
    var text = f.value.trim();
    cloud().sendDanmaku(text).then(function(){ f.value = ""; shoot(text); f.focus(); }).catch(function(err){ toast(err.message, "warn"); });
  }
  /* A5：作答后锁定该题（已答过的题不再可点），并给出明确提示 */
  function paintQuestion(box, q){
    if(!box || !q) return;
    var opts = parseOptions(q.options);
    var done = isAnswered(q.id);
    var picked = done ? answeredOf(currentRoom())[String(q.id)] : -1;
    box.innerHTML = '<div class="cf-q-stem">#' + q.id + " " + esc(q.stem) + "</div>" +
      opts.map(function(o, i){
        return '<button type="button" class="cf-q-opt' + (i === picked ? " picked" : "") + '"' +
          (done ? " disabled" : "") + ' data-answer="' + q.id + ":" + i + '">' + "ABCD"[i] + ". " + esc(o) + "</button>";
      }).join("") +
      (done ? '<p class="cf-sub cf-answered-tip">本题已作答（' + (("ABCD"[picked]) || "—") + "），不可重复提交。</p>" : "");
  }
  function showIncomingQuestion(q){
    var box = byId("cfLiveQuestion");
    if(!box) return;
    if(state.live.currentQ === q.id) return;
    state.live.currentQ = q.id;
    paintQuestion(box, q);
    var mb = state.modal && state.modal.querySelector(".cf-modal-body");
    if(!mb) return;
    mb.onclick = function(e){
      var b = e.target.closest ? e.target.closest("[data-answer]") : null;
      if(!b) return;
      var parts = b.getAttribute("data-answer").split(":");
      if(isAnswered(parts[0])){ toast("本题已作答，不可重复提交", "warn"); return; }
      cloud().submitAnswer(parts[0], parts[1]).then(function(){
        markAnswered(parts[0], parts[1]);
        toast("已提交答案 " + "ABCD"[parseInt(parts[1], 10)]);
        paintQuestion(box, q);       /* 锁定并回显所选 */
      }).catch(function(err){ toast(err.message, "warn"); });
    };
  }

  /* ---------------- 弹幕 ---------------- */
  function shoot(text){
    var layer = byId("cfDanmaku");
    if(!layer || layer.hidden || !text) return;
    var item = document.createElement("span");
    item.className = "cf-danmaku-item";
    item.textContent = text;
    item.style.top = (6 + Math.random() * 76) + "%";
    item.style.animationDuration = (10 + Math.random() * 5) + "s";
    layer.appendChild(item);
    item.addEventListener("animationend", function(){ item.remove(); });
  }
  function toggleDanmaku(btn){
    state.danmakuOn = !state.danmakuOn;
    var layer = byId("cfDanmaku");
    if(!layer){
      layer = document.createElement("div");
      layer.id = "cfDanmaku";
      layer.className = "cf-danmaku";
      layer.hidden = true;
      layer.setAttribute("aria-hidden", "true");
      document.body.appendChild(layer);
    }
    layer.hidden = !state.danmakuOn;
    if(btn){
      btn.classList.toggle("on", state.danmakuOn);
      btn.setAttribute("aria-pressed", String(state.danmakuOn));
    }
    if(state.danmakuOn){
      shoot("ClassFlow 弹幕已开启");
      state.danmakuTimer = setInterval(function(){
        shoot(SEEDS[Math.floor(Math.random() * SEEDS.length)]);
      }, 2800);
      openDanmakuInput();
    }else{
      clearInterval(state.danmakuTimer);
      state.danmakuTimer = null;
      layer.innerHTML = "";
      toast("弹幕已关闭");
    }
  }
  function openDanmakuInput(){
    var body =
      '<p class="cf-sub">弹幕仅在本机显示，不上传、不共享。输入内容后点击发送。</p>' +
      '<label class="cf-field"><span>弹幕内容</span><input id="cfDanmakuText" type="text" maxlength="60" placeholder="例如：这道题我选 B，对吗？"></label>';
    var foot =
      '<button type="button" class="cf-btn" data-cf-modal="send">发送弹幕</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="stop">关闭弹幕</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭面板</button>';
    openModal("课堂弹幕", body, foot);
    var f = byId("cfDanmakuText");
    f.addEventListener("keydown", function(e){
      if(e.key === "Enter"){
        e.preventDefault();
        if(f.value.trim()){ shoot(f.value.trim()); f.value = ""; f.focus(); }
        else toast("请输入弹幕内容", "warn");
      }
    });
  }

  /* ---------------- 练习入口 ---------------- */
  function openPractice(){
    var titles = [
      "信息系统与智能体概述", "规划与可行性", "需求分析", "总体设计与架构",
      "知识库与提示词", "记忆与多模态", "工作流与多智能体", "低代码与 AI 编程", "实施测试与项目管理"
    ];
    var cards = titles.map(function(t, i){
      var n = i + 1 < 10 ? "0" + (i + 1) : String(i + 1);
      return '<a class="cf-practice-card" href="' + baseHref() + 'ch' + n + '.html"><b>第 ' + n + " 章</b>" + esc(t) + "</a>";
    }).join("");
    var body =
      '<p class="cf-sub">九章练习与实验入口均来自教材现有页面，点击即可打开。</p>' +
      '<div class="cf-practice-grid">' + cards +
        '<a class="cf-practice-card" href="' + baseHref() + 'lab-redesign.html"><b>实验体系</b>抗 AI 代做四机制</a>' +
        '<a class="cf-practice-card" href="' + baseHref() + 'project-packs.html"><b>场景项目包</b>三套贯穿式项目</a>' +
        '<a class="cf-practice-card" href="' + baseHref() + '课程实验环境.html"><b>实验环境</b>平台与工具说明</a>' +
      "</div>";
    openModal("练习入口", body, '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>');
  }

  /* ---------------- 启动 ---------------- */
  document.addEventListener("DOMContentLoaded", function(){
    ensurePreviewStyles();   /* 让无障碍/学情提示样式在首屏即生效 */
    var local = loadLocal();
    if(local) state.roster = local;
    else loadFromRepo(true).catch(function(){});
    initDock();
    if(cloud() && cloud().getIdentity()){
      cloud().ready().then(startLiveSync).catch(function(){});
    }
  });

  /* 供自动化检查使用（A1 校验逻辑可被脚本直接调用） */
  window.ClassFlow = {
    parseText: parseRosterText,
    guessMapping: guessMapping,
    rosterJson: rosterJson,
    getRoster: function(){ return state.roster; },
    isSidValid: isSidValid,
    analyzeRows: analyzeRows,
    correctIndexOf: correctIndexOf,
    /* A5 可测纯函数 */
    fnv1a: fnv1a,
    todayKey: todayKey,
    seededOrder: seededOrder,
    buildInsight: buildInsight,
    isAnswered: isAnswered,
    markAnswered: markAnswered,
    /* A6 数据入仓 */
    hashSid: hashSid,
    classroomPack: classroomPack
  };
})();
