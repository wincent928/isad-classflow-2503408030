/* ===========================================================
   ClassFlow · 《信息系统分析与设计》课堂悬浮条（v2.0 实训改进版）
   功能：名单导入 / 考勤状态标记 / 选课名单.json 生成 · 弹幕 · 云端互动 · 练习入口
   依赖：无（原生 JS）；配套样式见 style.css

   本次迭代改进项（与设计文档 04-详细设计.md 对应）：
   [A1] 名单导入健壮性：学号格式校验（8–12 位数字）、重复学号检测与高亮、
        专业缺省「未填写」、导入汇总「成功 N 行 / 跳过 M 行」及原因明细
   [A2] 云端互动可靠性：按已见最大 id 去重、连续失败 3 次降级暂停轮询、
        页面重新可见时立即补拉一次、单一轮询通道防定时器叠加
   [A3] 教师身份改进：移除前端明文口令比对，改为 SHA-256 摘要校验，
        源码与控制台不出现口令明文，UI 说明安全边界
   [A4] 答题统计增强：各选项人数与占比、正确率、CSV 导出、无作答空状态
   [A5] 课堂数据入仓：考勤 / 弹幕 / 题目 / 答卷四类过程数据导出为 JSON
        写入仓库 data/ 目录（学号默认脱敏），支持本地目录直写与下载兜底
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
  /* [A3] 教师口令仅预置 SHA-256 摘要，明文不写入前端源码；口令由课堂现场公布 */
  var TEACHER_CODE_HASH = "ff2cb246c3e0f2b4d25dcf6a6922cc24fdcba0610d278f893ca14d53ddd6c93a";
  /* [A2] 同步通道参数 */
  var SYNC_INTERVAL = 2000;   /* 轮询间隔 ms */
  var SYNC_MAX_FAIL = 3;      /* 连续失败阈值，达到后降级暂停 */
  var SEEDS = [
    "欢迎来到《信息系统分析与设计》课堂",
    "ClassFlow 弹幕已开启，请文明发言",
    "有疑问可以课后在课程仓库提 Issue",
    "第 1—9 章实验共用同一项目主线",
    "记得保存学习进度与练习证据"
  ];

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
    live: {
      dmChan:null, qChan:null, currentQ:0, dmList:[],
      seenDm:{}, seenQ:{},            /* [A2] 已见消息 id 集合，用于去重 */
      degraded:{dm:false, q:false},   /* [A2] 通道降级标记 */
      visBound:false                  /* [A2] visibilitychange 只绑定一次 */
    },
    lastStats: null                   /* [A4] 最近一次统计，供 CSV 导出 */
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
    try { return decodeURIComponent(location.pathname).indexOf("html教材") > -1 ? "" : "https://dsdh-ar.github.io/ISAD/html教材/"; }
    catch(e){ return "https://dsdh-ar.github.io/ISAD/html教材/"; }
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
  function nowTag(){
    var d = new Date();
    function p(n){ return (n < 10 ? "0" : "") + n; }
    return "" + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + "-" + p(d.getHours()) + p(d.getMinutes());
  }

  /* [A3] SHA-256 摘要：浏览器走 Web Crypto，Node 测试环境走内置 crypto */
  function sha256Hex(text){
    if(typeof window !== "undefined" && window.crypto && window.crypto.subtle && window.crypto.subtle.digest){
      var bytes = new TextEncoder().encode(String(text));
      return window.crypto.subtle.digest("SHA-256", bytes).then(function(buf){
        return Array.prototype.map.call(new Uint8Array(buf), function(b){
          return ("0" + b.toString(16)).slice(-2);
        }).join("");
      });
    }
    if(typeof require === "function" && typeof process !== "undefined" && process.versions && process.versions.node){
      var c = require("crypto");
      return Promise.resolve(c.createHash("sha256").update(String(text), "utf8").digest("hex"));
    }
    return Promise.reject(new Error("当前环境不支持 Web Crypto，无法进行安全校验"));
  }
  /* [A3] 教师口令校验：输入摘要与预置摘要比对，全程不出现明文 */
  function verifyTeacherCode(input){
    return sha256Hex(String(input == null ? "" : input).trim()).then(function(hex){
      /* 常量时间风格比较，避免逐字符短路泄露信息 */
      var a = String(hex), b = TEACHER_CODE_HASH, diff = a.length ^ b.length;
      for(var i = 0; i < a.length && i < b.length; i++){
        diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
      }
      return diff === 0;
    });
  }

  /* [A1] 学号格式校验：8–12 位纯数字 */
  function validateSid(sid){
    var s = trim(sid);
    if(!/^\d{8,12}$/.test(s)) return {ok:false, msg:"须为 8–12 位数字"};
    return {ok:true, msg:""};
  }
  /* [A5] 学号脱敏：保留前 4 位与后 2 位，其余以 * 代替 */
  function maskSid(sid){
    var s = String(sid || "");
    if(/^\d{8,12}$/.test(s)) return s.slice(0, 4) + "****" + s.slice(-2);
    return s ? "（脱敏）" : "";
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

  /* [A1] 纯函数：按列映射与已有名单生成导入计划（含校验与跳过原因），供预览与测试复用 */
  function buildImportPlan(parsed, mapping, existing){
    var list = (existing || []).map(function(s){
      return {序号:s.序号, 学号:String(s.学号 || ""), 姓名:s.姓名 || "", 专业:s.专业 || "", 状态:s.状态 || "正常", 备注:s.备注 || ""};
    });
    var seen = {};
    list.forEach(function(s){ if(s.学号) seen[s.学号] = true; });
    var skipped = [], imported = 0;
    parsed.rows.forEach(function(row, ri){
      var lineNo = parsed.hasHeader ? ri + 2 : ri + 1; /* 文本行号：含表头时数据从第 2 行起 */
      var sid = mapping.学号 !== undefined ? trim(row[mapping.学号]) : "";
      var name = mapping.姓名 !== undefined ? trim(row[mapping.姓名]) : "";
      if(!sid && !name){
        skipped.push({line:lineNo, sid:sid, name:name, reason:"空行（学号与姓名均为空）"});
        return;
      }
      if(mapping.学号 !== undefined){
        var v = validateSid(sid);
        if(!v.ok){ skipped.push({line:lineNo, sid:sid, name:name, reason:"学号非法（第 " + lineNo + " 行：" + v.msg + "）"}); return; }
      }
      if(sid && seen[sid]){
        skipped.push({line:lineNo, sid:sid, name:name, reason:"学号重复（第 " + lineNo + " 行，与已有记录 " + sid + " 重复）"});
        return;
      }
      var major = mapping.专业 !== undefined ? trim(row[mapping.专业]) : "";
      var majorEmpty = !major;
      if(majorEmpty) major = "未填写";
      var rawStatus = mapping.状态 !== undefined ? trim(row[mapping.状态]) : "";
      var remark = mapping.备注 !== undefined ? trim(row[mapping.备注]) : "";
      var no = mapping.序号 !== undefined ? trim(row[mapping.序号]) : "";
      list.push({
        序号: no || (list.length + 1),
        学号: sid || ("—" + (list.length + 1)),
        姓名: name || "（未填）",
        专业: major,
        状态: STATUS.indexOf(rawStatus) > -1 ? rawStatus : "正常",
        备注: remark
      });
      if(sid) seen[sid] = true;
      imported++;
      if(majorEmpty && mapping.专业 !== undefined){
        skipped.push({line:lineNo, sid:sid, name:name, reason:"提示：专业为空，已填「未填写」", note:true});
      }
    });
    list.forEach(function(s, i){ s.序号 = i + 1; });
    return {list:list, imported:imported, skipped:skipped};
  }
  /* [A1] 预览阶段快速体检：按猜测映射标出问题行（仅提示，不阻断） */
  function previewIssues(parsed){
    var g = guessMapping(parsed);
    var seen = {};
    state.roster.学生.forEach(function(s){ if(s.学号 && s.学号.charAt(0) !== "—") seen[String(s.学号)] = true; });
    return parsed.rows.map(function(row, ri){
      var lineNo = parsed.hasHeader ? ri + 2 : ri + 1;
      var issues = [];
      var sid = g.学号 !== undefined ? trim(row[g.学号]) : "";
      var name = g.姓名 !== undefined ? trim(row[g.姓名]) : "";
      if(!sid && !name && (g.学号 !== undefined || g.姓名 !== undefined)){
        issues.push("空行");
        return {line:lineNo, issues:issues};
      }
      if(g.学号 !== undefined && sid){
        if(!validateSid(sid).ok) issues.push("学号非法（须 8–12 位数字）");
        else if(seen[sid]) issues.push("学号重复");
      }
      var major = g.专业 !== undefined ? trim(row[g.专业]) : "";
      if(g.专业 !== undefined && !major) issues.push("专业为空→将填「未填写」");
      if(sid) seen[sid] = true;
      return {line:lineNo, issues:issues};
    });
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
  function downloadText(filename, text, mime){
    try {
      var blob = new Blob([text], {type:(mime || "application/octet-stream") + ";charset=utf-8"});
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(function(){ URL.revokeObjectURL(url); }, 1500);
      return true;
    } catch(e){ return false; }
  }
  function downloadJson(text){ return downloadText(REPO_FILE, text, "application/json"); }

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
        cloud().publishQuestion({stem:stem.value, options:list, answer_index:parseInt(ans.value, 10)}).then(function(){
          toast("题目已发布给学生端"); stem.value = ""; opts.value = ""; refreshTeacherList();
        }).catch(function(err){ toast(err.message, "warn"); });
      }
      else if(a === "liveSend") sendLive();
      else if(a === "liveBack") openTeacherPanel(liveIdentity());
      else if(a === "liveArchive") archiveClassroom();          /* [A5] 课堂数据入仓 */
      else if(a === "statsCsv"){                                 /* [A4] 导出统计 CSV */
        if(state.lastStats && state.lastStats.csv){
          downloadText("答题统计_Q" + state.lastStats.qid + ".csv", state.lastStats.csv, "text/csv");
          toast("已导出答题统计 CSV");
        }
      }
      else if(a === "save") openUploadModal();
      else if(a === "doUpload") performUpload();
      else if(a === "localSave") saveToRepo();
      else if(a === "download"){ downloadJson(rosterJson()); toast("已下载 选课名单.json"); }
      else if(a === "roster") openRoster();
      else if(a === "import") openImport();
      else if(a === "reload") loadFromRepo(false).catch(function(){});
      else if(a === "rebind") saveToRepo(true);  /* 本地目录备用路径 */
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
      '<p class="cf-sub">支持 Excel 复制粘贴（制表符分隔）、<b>.xls / .xlsx</b> 工作簿、CSV / TSV / TXT / JSON 文件；首行可以是表头。导入后生成 <code>选课名单.json</code>。</p>' +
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
  /* [A1] 预览：问题行高亮 + 行内提示列 + 汇总说明 */
  function renderPreview(parsed){
    var box = byId("cfPreview");
    if(!box) return;
    var guess = guessMapping(parsed);
    var issues = previewIssues(parsed);
    var badCount = issues.filter(function(x){ return x.issues.length; }).length;
    var keys = ["序号", "学号", "姓名", "专业", "状态", "备注"];
    var selects = parsed.header.map(function(h, i){
      return '<select data-col="' + i + '" aria-label="第' + (i + 1) + '列映射">' +
        '<option value="">不使用</option>' +
        keys.map(function(k){ return '<option value="' + k + '"' + (guess[k] === i ? " selected" : "") + '>' + k + "</option>"; }).join("") +
        "</select>";
    }).join("");
    var head = "<tr>" + selects + "</tr><tr>" +
      parsed.header.map(function(h){ return "<th>" + esc(h) + "</th>"; }).join("") + "<th>导入体检</th></tr>";
    var body = parsed.rows.slice(0, 8).map(function(row, ri){
      var bad = issues[ri] && issues[ri].issues.length;
      return "<tr" + (bad ? ' class="cf-row-warn"' : "") + ">" +
        row.map(function(c){ return "<td>" + esc(c) + "</td>"; }).join("") +
        '<td class="cf-issue">' + (bad ? esc("第" + issues[ri].line + "行：" + issues[ri].issues.join("；")) : "✓") + "</td>" +
        "</tr>";
    }).join("");
    box.innerHTML =
      '<div class="cf-preview-head">识别到 ' + parsed.rows.length + " 行" +
      (badCount ? ' · <b class="cf-warn-text">' + badCount + ' 行存在提示（黄色标记，导入时将按规则跳过或补全）</b>' : " · 全部行体检通过") +
      " · 请在第一行下拉框确认列对应关系（下方预览前 8 行）</div>" +
      '<div class="cf-table-scroll"><table class="cf-table cf-preview-table"><thead>' + head + "</thead><tbody>" + body + "</tbody></table></div>" +
      '<button type="button" class="cf-btn" id="cfConfirm">确认导入</button>';
    box.hidden = false;
    byId("cfConfirm").addEventListener("click", function(){ confirmImport(parsed); });
    box.scrollIntoView({behavior:"smooth", block:"nearest"});
  }
  /* [A1] 确认导入：统一走 buildImportPlan，展示「成功 N 行 / 跳过 M 行」汇总 */
  function confirmImport(parsed){
    var mapping = {};
    var sels = byId("cfPreview").querySelectorAll("select[data-col]");
    Array.prototype.forEach.call(sels, function(s){
      if(s.value) mapping[s.value] = parseInt(s.getAttribute("data-col"), 10);
    });
    if(mapping.学号 === undefined && mapping.姓名 === undefined){
      toast("请至少指定“学号”或“姓名”列", "warn"); return;
    }
    var mode = "replace";
    var checked = document.querySelector('input[name="cfMode"]:checked');
    if(checked) mode = checked.value;
    if(mode === "append" && !hasRoster()) mode = "replace";
    var existing = mode === "append" ? state.roster.学生 : [];
    var plan = buildImportPlan(parsed, mapping, existing);
    var realSkip = plan.skipped.filter(function(x){ return !x.note; });
    if(!plan.imported){
      toast("没有可导入的有效行，请检查列映射与学号格式", "warn");
      renderSkipDetail(realSkip);
      return;
    }
    state.roster.学生 = plan.list;
    state.roster.更新时间 = new Date().toLocaleString("zh-CN");
    saveLocal();
    var json = rosterJson();
    downloadJson(json);
    showImportSuccess(plan, json);
  }
  function renderSkipDetail(skipped){
    if(!skipped.length) return;
    var rows = skipped.map(function(x){
      return "<tr><td>" + esc(x.line) + "</td><td>" + esc(x.sid || "—") + "</td><td>" + esc(x.name || "—") + "</td><td>" + esc(x.reason) + "</td></tr>";
    }).join("");
    var m = state.modal;
    if(!m || m.hidden) return;
    var box = byId("cfSkipDetail");
    if(box){
      box.innerHTML = '<div class="cf-table-scroll"><table class="cf-table"><thead><tr><th>行号</th><th>学号</th><th>姓名</th><th>原因</th></tr></thead><tbody>' + rows + "</tbody></table></div>";
      box.hidden = false;
    }
  }
  function showImportSuccess(plan, json){
    var skippedAll = plan.skipped;
    var skipped = skippedAll.filter(function(x){ return !x.note; });
    var notes = skippedAll.filter(function(x){ return x.note; });
    var m = state.modal;
    m.querySelector(".cf-modal-title").textContent = "导入完成";
    var skipRows = skipped.map(function(x){
      return "<tr><td>" + esc(x.line) + "</td><td>" + esc(x.sid || "—") + "</td><td>" + esc(x.name || "—") + "</td><td>" + esc(x.reason) + "</td></tr>";
    }).join("");
    m.querySelector(".cf-modal-body").innerHTML =
      '<div class="cf-ok"><b>✓ 导入汇总：成功 ' + plan.imported + " 行 / 跳过 " + skipped.length + " 行</b>" +
      (notes.length ? "<p>" + esc("另处理提示 " + notes.length + " 条：" + notes.map(function(x){ return "第" + x.line + "行 " + x.reason; }).join("；")) + "</p>" : "") +
      "<p>已生成 <code>选课名单.json</code>（专业为空的行已填「未填写」），并自动下载一份。</p></div>" +
      (skipped.length ?
        '<h4 class="cf-h4">跳过明细</h4><div class="cf-table-scroll"><table class="cf-table"><thead><tr><th>行号</th><th>学号</th><th>姓名</th><th>原因</th></tr></thead><tbody>' + skipRows + "</tbody></table></div>" : "") +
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
      '<p class="cf-sub">输入课堂号与昵称即可进入；同一课堂号内学生弹幕与答题汇聚到教师端（默认 ' + (cloud().config.pollInterval / 1000) + " 秒同步，见 A2 可靠性改进）。</p>" +
      '<label class="cf-field"><span>身份</span><select id="cfLiveRole">' +
        '<option value="student">学生（发弹幕 / 答题）</option>' +
        '<option value="teacher">教师（发布题目 / 管理弹幕）</option>' +
      '</select></label>' +
      '<label class="cf-field"><span>课堂号</span><input id="cfLiveRoom" type="text" maxlength="24" value="' + esc(cloud().config.defaultRoom) + '" placeholder="ISAD"></label>' +
      '<label class="cf-field"><span>昵称 / 姓名</span><input id="cfLiveName" type="text" maxlength="40" placeholder="例如：张三"></label>' +
      '<div id="cfTeacherGate" hidden><label class="cf-field"><span>教师口令</span><input id="cfTeacherCode" type="password" autocomplete="off" placeholder="教师口令"></label>' +
      '<p class="cf-sub">🔒 口令仅以 SHA-256 摘要比对，前端源码与控制台均不含明文口令；同一口令重复输入不产生额外提示。' +
      '安全边界说明：本方案防「打开源码即见口令」，防不了口令持有者转赠或重放，生产环境应由服务端鉴权（见 04-详细设计.md 第 4 节）。</p></div>';
    var foot =
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">取消</button>' +
      '<button type="button" class="cf-btn" data-cf-modal="liveEnter">进入课堂</button>';
    openModal("进入课堂互动", body, foot);
    var role = byId("cfLiveRole");
    role.addEventListener("change", function(){ byId("cfTeacherGate").hidden = role.value !== "teacher"; });
  }
  /* [A3] 进入课堂：教师口令走异步摘要校验 */
  function enterLive(){
    var role = byId("cfLiveRole").value;
    var room = byId("cfLiveRoom").value.trim();
    var name = byId("cfLiveName").value.trim();
    if(!name){ toast("请输入昵称", "warn"); return; }
    if(role === "teacher"){
      verifyTeacherCode(byId("cfTeacherCode").value).then(function(ok){
        if(!ok){ toast("教师口令不正确", "warn"); return; }
        cloud().setIdentity(role, room, name);
        startLiveSync();
        openLivePanel();
        toast("已进入课堂：" + (room || cloud().config.defaultRoom));
      }).catch(function(err){ toast(err.message, "warn"); });
      return;
    }
    cloud().setIdentity(role, room, name);
    startLiveSync();
    openLivePanel();
    toast("已进入课堂：" + (room || cloud().config.defaultRoom));
  }
  function stopLiveSync(){
    if(state.live.dmChan){ state.live.dmChan.stop(); state.live.dmChan = null; }
    if(state.live.qChan){ state.live.qChan.stop(); state.live.qChan = null; }
  }
  /* [A2] 同步通道：单一 interval、按 id 去重、连续失败降级暂停、恢复时立即补拉 */
  function makeSyncChannel(kind, fetcher, onData){
    var failures = 0, stopped = false, timer = null;
    function tick(){
      if(stopped) return;
      fetcher().then(function(rows){
        failures = 0;
        if(state.live.degraded[kind]){
          state.live.degraded[kind] = false;
          toast("「" + (kind === "dm" ? "弹幕" : "题目") + "」同步已恢复");
        }
        onData(rows || []);
      }).catch(function(){
        failures++;
        if(failures >= SYNC_MAX_FAIL && !state.live.degraded[kind]){
          state.live.degraded[kind] = true;
          toast("「" + (kind === "dm" ? "弹幕" : "题目") + "」同步连续失败 " + SYNC_MAX_FAIL + " 次，已暂停轮询；切回本页面将自动补拉", "warn");
          pause();
        }
      });
    }
    function pause(){ if(timer){ clearInterval(timer); timer = null; } }
    function resume(){
      if(stopped || timer) return;   /* 防止重复 interval（定时器叠加） */
      tick();                        /* 立即补拉一次 */
      timer = setInterval(tick, SYNC_INTERVAL);
    }
    resume();
    return {
      stop:function(){ stopped = true; pause(); },
      resume:resume,
      isPaused:function(){ return !timer && !stopped; }
    };
  }
  /* [A2] 页面重新可见时补拉并唤醒已降级通道；只绑定一次，防监听器叠加 */
  function bindVisibility(){
    if(state.live.visBound) return;
    state.live.visBound = true;
    document.addEventListener("visibilitychange", function(){
      if(document.visibilityState !== "visible") return;
      var id = liveIdentity();
      if(!id) return;
      if(state.live.dmChan && state.live.dmChan.isPaused()) state.live.dmChan.resume();
      if(state.live.qChan && state.live.qChan.isPaused()) state.live.qChan.resume();
    });
  }
  function startLiveSync(){
    stopLiveSync();                     /* 先停旧通道，确保不叠加 */
    var id = liveIdentity();
    if(!id || !hasCloud()) return;
    bindVisibility();
    state.live.dmChan = makeSyncChannel("dm",
      function(){ return cloud().fetchDanmaku(0, 200); },
      function(rows){
        rows.forEach(function(r){
          if(state.live.seenDm[r.id]) return;   /* [A2] 去重：已见 id 不再上墙 */
          state.live.seenDm[r.id] = true;
          if(r.visible !== false && (id.role === "teacher" || r.nickname !== id.nickname)) shoot(r.content);
        });
        if(id.role === "teacher") refreshTeacherList();
      });
    state.live.qChan = makeSyncChannel("q",
      function(){ return cloud().fetchQuestions(0); },
      function(rows){
        rows.forEach(function(r){
          if(state.live.seenQ[r.id]) return;
          state.live.seenQ[r.id] = true;
        });
        if(id.role === "student"){
          var latest = rows.filter(function(r){ return !state.live.seenQ[r.id + "_shown"]; }).slice(-1)[0] || rows[rows.length - 1];
          if(latest) showIncomingQuestion(latest);
        }
        else refreshTeacherList();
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
    var foot =
      '<button type="button" class="cf-btn" data-cf-modal="liveArchive">归档课堂数据到 data/</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>';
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

  /* [A4] 纯函数：把作答记录转为统计视图与 CSV 文本（选项数与正确答案由题目决定） */
  function buildStatsView(rows, optCount, answerIndex){
    var counts = [];
    for(var i = 0; i < optCount; i++) counts.push(0);
    var total = 0, correct = 0;
    rows.forEach(function(r){
      var c = parseInt(r.choice, 10);
      if(isNaN(c) || c < 0 || c >= optCount) return;
      counts[c]++; total++;
      if(answerIndex >= 0 && c === answerIndex) correct++;
    });
    return {
      total: total,
      correct: correct,
      counts: counts,
      rate: total ? Math.round(correct * 100 / total) : 0,
      correctRate: total ? Math.round(correct * 1000 / total) / 10 : 0
    };
  }
  function csvField(v){
    var s = String(v == null ? "" : v);
    return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }
  function statsCsv(rows, optCount, answerIndex){
    var view = buildStatsView(rows, optCount, answerIndex);
    var lines = [];
    lines.push("统计维度,数值");
    lines.push("作答总数," + view.total);
    if(answerIndex >= 0) lines.push("正确答案," + "ABCD"[answerIndex] + "," + view.correctRate + "%");
    for(var i = 0; i < optCount; i++){
      lines.push("选项" + "ABCD"[i] + "," + view.counts[i] + "人," + (view.total ? Math.round(view.counts[i] * 100 / view.total) : 0) + "%");
    }
    lines.push("");
    lines.push("序号,昵称,选项,提交时间,判定");
    rows.forEach(function(r, i){
      var c = parseInt(r.choice, 10);
      lines.push([
        i + 1,
        csvField(r.display_name),
        isNaN(c) || c < 0 ? "无效" : "ABCD"[c],
        csvField(r.created_at || ""),
        answerIndex >= 0 && !isNaN(c) ? (c === answerIndex ? "正确" : "错误") : ""
      ].join(","));
    });
    return lines.join("\r\n");
  }
  /* [A4] 统计弹窗：各选项人数占比 + 正确率 + CSV 导出 + 空状态 */
  function showStats(qid){
    Promise.all([
      cloud().fetchAnswers(qid),
      cloud().fetchQuestions(0)
    ]).then(function(res){
      var rows = res[0] || [];
      var q = (res[1] || []).filter(function(x){ return String(x.id) === String(qid); })[0];
      var opts = q ? parseOptions(q.options) : [];
      var optCount = Math.max(opts.length, 1);
      var answerIndex = q && q.answer_index !== undefined && q.answer_index !== null ? parseInt(q.answer_index, 10) : -1;
      var view = buildStatsView(rows, optCount, answerIndex);
      if(!view.total){
        /* 空状态：明确提示而不是报错 */
        openModal("答题统计",
          '<div class="cf-empty">题目 #' + esc(qid) + " 暂无作答记录</div><p class=\"cf-sub\">学生提交答案后此处将实时更新（约 " + (SYNC_INTERVAL / 1000) + " 秒）。</p>",
          '<button type="button" class="cf-btn ghost" data-cf-modal="liveBack">返回教师端</button>');
        return;
      }
      var bars = opts.map(function(o, i){
        var n = view.counts[i], pct = Math.round(n * 100 / view.total);
        return '<div class="cf-stat-row"><span class="cf-stat-label">' + "ABCD"[i] + ". " + esc(o) + "</span>" +
          '<span class="cf-bar"><span class="cf-bar-fill" style="width:' + pct + '%"></span></span>' +
          "<b>" + n + "</b> 人（" + pct + "%）</div>";
      }).join("");
      var body =
        '<p class="cf-sub">题目 #' + esc(qid) + " · 共 <b>" + view.total + "</b> 份作答" +
        (answerIndex >= 0 ? " · 正确答案 <b>" + "ABCD"[answerIndex] + "</b> · 正确率 <b>" + view.correctRate + "%</b>（" + view.correct + "/" + view.total + "）" : "") + "</p>" +
        '<div class="cf-stat-block">' + bars + "</div>" +
        '<div class="cf-live-list">' + rows.slice(-20).map(function(r, i){
          var c = parseInt(r.choice, 10);
          var mark = answerIndex >= 0 && !isNaN(c) ? (c === answerIndex ? " ✓" : " ✗") : "";
          return '<div class="cf-dm-row"><span class="cf-dm-nick">' + esc(r.display_name) + '</span><span class="cf-dm-text">' + (isNaN(c) ? "无效" : "ABCD"[c]) + mark + "</span></div>";
        }).join("") + "</div>";
      state.lastStats = {qid:qid, csv:statsCsv(rows, optCount, answerIndex)};
      openModal("答题统计", body,
        '<button type="button" class="cf-btn" data-cf-modal="statsCsv">导出 CSV</button>' +
        '<button type="button" class="cf-btn ghost" data-cf-modal="liveBack">返回教师端</button>');
    }).catch(function(err){
      toast("统计读取失败：" + err.message, "warn");
    });
  }
  function openStudentPanel(id){
    var body =
      '<div class="cf-live-head"><span class="cf-badge">学生端</span> 课堂 ' + esc(id.room || cloud().config.defaultRoom) + ' · ' + esc(id.nickname) +
      ' <button type="button" class="cf-btn ghost" data-cf-modal="liveSwitch">切换身份</button></div>' +
      '<label class="cf-field"><span>发送弹幕到教师端</span><input id="cfLiveDmText" type="text" maxlength="200" placeholder="输入弹幕，回车发送"></label>' +
      '<button type="button" class="cf-btn" data-cf-modal="liveSend">发送弹幕</button>' +
      '<h4 class="cf-h4">当前题目</h4><div id="cfLiveQuestion" class="cf-q-card"><div class="cf-empty">等待教师发布题目…</div></div>' +
      '<p class="cf-sub">弹幕与题目自动同步；每题仅可提交一次，重复提交将被拒绝（考核公平性设计）。</p>';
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
  function showIncomingQuestion(q){
    var box = byId("cfLiveQuestion");
    if(!box) return;
    if(state.live.currentQ === q.id) return;
    state.live.currentQ = q.id;
    var opts = parseOptions(q.options);
    box.innerHTML = '<div class="cf-q-stem">#' + q.id + " " + esc(q.stem) + "</div>" +
      opts.map(function(o, i){
        return '<button type="button" class="cf-q-opt" data-answer="' + q.id + ":" + i + '">' + "ABCD"[i] + ". " + esc(o) + "</button>";
      }).join("");
    var mb = state.modal && state.modal.querySelector(".cf-modal-body");
    if(!mb) return;
    mb.onclick = function(e){
      var b = e.target.closest ? e.target.closest("[data-answer]") : null;
      if(!b) return;
      var parts = b.getAttribute("data-answer").split(":");
      cloud().submitAnswer(parts[0], parts[1]).then(function(){
        toast("已提交答案 " + "ABCD"[parseInt(parts[1], 10)]);
        Array.prototype.forEach.call(box.querySelectorAll(".cf-q-opt"), function(x){ x.classList.remove("picked"); });
        b.classList.add("picked");
      }).catch(function(err){ toast(err.message, "warn"); });
    };
  }

  /* [A5] 课堂数据入仓：考勤 / 弹幕 / 题目 / 答卷四类 JSON 写入仓库 data/ 目录 */
  function archiveClassroom(){
    var id = liveIdentity();
    if(!id || id.role !== "teacher"){ toast("仅教师端可归档课堂数据", "warn"); return; }
    toast("正在收集课堂数据…");
    var tag = nowTag();
    var room = id.room || cloud().config.defaultRoom;
    var attendance = JSON.stringify({
      类型: "考勤记录", 课堂: room, 导出时间: new Date().toLocaleString("zh-CN"),
      隐私说明: "学号已脱敏（前 4 位 + **** + 后 2 位）",
      学生: state.roster.学生.map(function(s, i){
        return {序号: i + 1, 学号: maskSid(s.学号), 姓名: s.姓名, 专业: s.专业, 状态: s.状态, 备注: s.备注};
      })
    }, null, 2);
    cloud().fetchDanmaku(0, 1000).then(function(dms){
      var danmaku = JSON.stringify({
        类型: "弹幕记录", 课堂: room, 导出时间: new Date().toLocaleString("zh-CN"), 条数: dms.length,
        弹幕: dms.map(function(r){ return {id:r.id, 昵称:r.nickname, 内容:r.content, 可见:r.visible !== false, 时间:r.created_at}; })
      }, null, 2);
      return cloud().fetchQuestions(0).then(function(qs){
        var answersAll = [];
        return Promise.all(qs.map(function(q){
          return cloud().fetchAnswers(q.id).then(function(rows){
            answersAll.push({题目id:q.id, 题干:q.stem, 选项:parseOptions(q.options), 正确答案:"ABCD"[q.answer_index] || "", 作答:rows.map(function(r){
              return {昵称:r.display_name, 选项:"ABCD"[r.choice] || r.choice, 时间:r.created_at};
            })});
          });
        })).then(function(){
          var questions = JSON.stringify({
            类型: "题目记录", 课堂: room, 导出时间: new Date().toLocaleString("zh-CN"), 题数: qs.length,
            题目: qs.map(function(q){ return {id:q.id, 题干:q.stem, 选项:parseOptions(q.options), 正确答案:"ABCD"[q.answer_index] || "", 发布时间:q.created_at}; })
          }, null, 2);
          var answers = JSON.stringify({
            类型: "答卷记录", 课堂: room, 导出时间: new Date().toLocaleString("zh-CN"),
            隐私说明: "答卷仅保留昵称，不含学号；教师端导出",
            答卷: answersAll
          }, null, 2);
          writeArchiveFiles([
            {sub:"attendance", name:"考勤_" + tag + ".json", text:attendance},
            {sub:"danmaku", name:"弹幕_" + tag + ".json", text:danmaku},
            {sub:"questions", name:"题目_" + tag + ".json", text:questions},
            {sub:"answers", name:"答卷_" + tag + ".json", text:answers}
          ]);
        });
      });
    }).catch(function(err){ toast("归档失败：" + err.message, "warn"); });
  }
  function writeArchiveFiles(files){
    if(!window.showDirectoryPicker){
      files.forEach(function(f){ downloadText(f.name, f.text, "application/json"); });
      toast("当前浏览器不支持写目录，已下载 " + files.length + " 个归档文件（请手动放入 data/ 对应子目录）", "warn");
      return;
    }
    window.showDirectoryPicker({id:"isad-repo", mode:"readwrite"}).then(function(root){
      return root.getDirectoryHandle("data", {create:true}).then(function(dataDir){
        return Promise.all(files.map(function(f){
          return dataDir.getDirectoryHandle(f.sub, {create:true}).then(function(sub){
            return sub.getFileHandle(f.name, {create:true}).then(function(fh){
              return fh.createWritable().then(function(w){ return w.write(f.text).then(function(){ return w.close(); }); });
            });
          });
        }));
      }).then(function(){
        toast("已归档 " + files.length + " 个文件到 data/（考勤/弹幕/题目/答卷），请用 Git 提交入库");
      });
    }).catch(function(e){
      if(e && e.name === "AbortError"){ toast("已取消归档", "warn"); return; }
      files.forEach(function(f){ downloadText(f.name, f.text, "application/json"); });
      toast("写入目录失败，已改为下载归档文件", "warn");
    });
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
      if(!state.danmakuTimer){                       /* 防定时器叠加 */
        state.danmakuTimer = setInterval(function(){
          shoot(SEEDS[Math.floor(Math.random() * SEEDS.length)]);
        }, 2800);
      }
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

  /* ---------------- 启动（Node 测试环境下跳过 DOM 初始化） ---------------- */
  if(typeof document !== "undefined"){
    document.addEventListener("DOMContentLoaded", function(){
      var local = loadLocal();
      if(local) state.roster = local;
      else loadFromRepo(true).catch(function(){});
      initDock();
      if(cloud() && cloud().getIdentity()){
        cloud().ready().then(startLiveSync).catch(function(){});
      }
    });
  }

  /* 供自动化检查与 Node 测试使用 */
  var api = {
    parseText: parseRosterText,
    guessMapping: guessMapping,
    rosterJson: rosterJson,
    getRoster: function(){ return state.roster; },
    /* 以下为 v2.0 新增导出：纯函数，供测试与复用 */
    validateSid: validateSid,
    buildImportPlan: buildImportPlan,
    previewIssues: previewIssues,
    buildStatsView: buildStatsView,
    statsCsv: statsCsv,
    maskSid: maskSid,
    sha256Hex: sha256Hex,
    verifyTeacherCode: verifyTeacherCode,
    STATUS: STATUS
  };
  if(typeof window !== "undefined") window.ClassFlow = api;
  if(typeof module !== "undefined" && module.exports) module.exports = api;
})();