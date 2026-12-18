/* ===========================================================
   ClassFlowCloud · 云端互动适配层（v2.0 本地 Mock 实现）
   说明：
   - 考试期间禁止写入线上云端生产数据，本文件为教师发放的
     classflow-cloud.js 的「同接口本地 Mock」实现：
     数据保存在浏览器 localStorage，页面刷新不丢失；
     同源多标签页共享数据，可用于教师端 / 学生端双窗口演示。
   - 对外暴露的 8 个云端方法与真实实现签名一致：
     sendDanmaku / fetchDanmaku / hideDanmaku / publishQuestion /
     fetchQuestions / withdrawQuestion / submitAnswer / fetchAnswers
     另保留 ready / poll / getIdentity / setIdentity / clearIdentity。
   - 接入真实云端时，仅需替换本文件为真实适配层（见 07-部署交付.md 第 2 节）。
   公平性设计（对应 04-详细设计.md 第 4 节）：
   - 同一昵称对同一题目仅允许提交一次，重复提交返回明确错误。
   =========================================================== */
(function(){
  "use strict";

  var DATA_KEY = "cf_mock_data_v1";
  var IDENTITY_KEY = "cf_mock_identity_v1";

  var config = { defaultRoom: "ISAD-TEST", pollInterval: 2000 };

  /* ---------------- 存取 ---------------- */
  function load(){
    try {
      var raw = localStorage.getItem(DATA_KEY);
      var d = raw ? JSON.parse(raw) : null;
      if(d && d.seq && Array.isArray(d.danmaku)) return d;
    } catch(e){}
    return { seq:{dm:0, q:0}, danmaku:[], questions:[], answers:[] };
  }
  function save(d){
    try { localStorage.setItem(DATA_KEY, JSON.stringify(d)); } catch(e){}
  }

  function getIdentity(){
    try {
      var raw = sessionStorage.getItem(IDENTITY_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch(e){ return null; }
  }
  function setIdentity(role, room, nickname){
    var id = {role:role === "teacher" ? "teacher" : "student",
      room:String(room || "").trim() || config.defaultRoom,
      nickname:String(nickname || "").trim()};
    try { sessionStorage.setItem(IDENTITY_KEY, JSON.stringify(id)); } catch(e){}
    return id;
  }
  function clearIdentity(){
    try { sessionStorage.removeItem(IDENTITY_KEY); } catch(e){}
  }

  function roomOf(id){ return id && id.room ? id.room : config.defaultRoom; }

  /* ---------------- 弹幕 ---------------- */
  function sendDanmaku(content){
    var id = getIdentity();
    if(!id) return Promise.reject(new Error("尚未进入课堂"));
    var text = String(content || "").trim();
    if(!text) return Promise.reject(new Error("弹幕内容不能为空"));
    var d = load();
    var rec = {
      id: ++d.seq.dm,
      room: roomOf(id),
      nickname: id.nickname,
      content: text.slice(0, 200),
      visible: true,
      created_at: new Date().toISOString()
    };
    d.danmaku.push(rec);
    save(d);
    return Promise.resolve(rec);
  }
  function fetchDanmaku(afterId, limit){
    var id = getIdentity();
    var room = roomOf(id);
    var d = load();
    var rows = d.danmaku.filter(function(r){
      return r.room === room && r.id > (afterId || 0);
    });
    if(limit) rows = rows.slice(0, limit);
    return Promise.resolve(rows);
  }
  function hideDanmaku(dmId){
    var d = load();
    var rec = d.danmaku.filter(function(r){ return String(r.id) === String(dmId); })[0];
    if(!rec) return Promise.reject(new Error("弹幕不存在"));
    rec.visible = false;
    save(d);
    return Promise.resolve(rec);
  }

  /* ---------------- 题目 ---------------- */
  function publishQuestion(payload){
    var id = getIdentity();
    if(!id) return Promise.reject(new Error("尚未进入课堂"));
    if(!payload || !String(payload.stem || "").trim()) return Promise.reject(new Error("题干不能为空"));
    var opts = Array.isArray(payload.options) ? payload.options : [];
    if(opts.length < 2) return Promise.reject(new Error("至少两个选项"));
    var ai = parseInt(payload.answer_index, 10);
    if(isNaN(ai) || ai < 0 || ai >= opts.length) return Promise.reject(new Error("正确答案索引超出选项范围"));
    var d = load();
    var rec = {
      id: ++d.seq.q,
      room: roomOf(id),
      stem: String(payload.stem).slice(0, 500),
      options: opts,
      answer_index: ai,
      withdrawn: false,
      created_at: new Date().toISOString()
    };
    d.questions.push(rec);
    save(d);
    return Promise.resolve(rec);
  }
  function fetchQuestions(afterId){
    var id = getIdentity();
    var room = roomOf(id);
    var d = load();
    return Promise.resolve(d.questions.filter(function(q){
      return q.room === room && q.id > (afterId || 0) && !q.withdrawn;
    }));
  }
  function withdrawQuestion(qId){
    var d = load();
    var rec = d.questions.filter(function(q){ return String(q.id) === String(qId); })[0];
    if(!rec) return Promise.reject(new Error("题目不存在"));
    rec.withdrawn = true;
    save(d);
    return Promise.resolve(rec);
  }

  /* ---------------- 答卷 ---------------- */
  function submitAnswer(qId, choice){
    var id = getIdentity();
    if(!id) return Promise.reject(new Error("尚未进入课堂"));
    var d = load();
    var q = d.questions.filter(function(x){ return String(x.id) === String(qId) && !x.withdrawn; })[0];
    if(!q) return Promise.reject(new Error("题目不存在或已撤回"));
    var c = parseInt(choice, 10);
    var optCount = Array.isArray(q.options) ? q.options.length : 4;
    if(isNaN(c) || c < 0 || c >= optCount) return Promise.reject(new Error("选项无效"));
    /* 公平性：同一昵称同一题只允许一次作答 */
    var dup = d.answers.some(function(a){
      return String(a.qid) === String(qId) && a.display_name === id.nickname;
    });
    if(dup) return Promise.reject(new Error("本题已作答，请勿重复提交"));
    var rec = {
      qid: q.id,
      choice: c,
      display_name: id.nickname,
      created_at: new Date().toISOString()
    };
    d.answers.push(rec);
    save(d);
    return Promise.resolve(rec);
  }
  function fetchAnswers(qId){
    return Promise.resolve(load().answers.filter(function(a){
      return String(a.qid) === String(qId);
    }));
  }

  /* ---------------- 同步 ---------------- */
  /* 通用轮询：立即执行一次 + 定时循环；回调返回 Promise，未决时不叠加下一轮 */
  function poll(fn, interval){
    var timer = null, stopped = false, pending = false;
    function tick(){
      if(stopped || pending) return;
      pending = true;
      Promise.resolve().then(fn).catch(function(){}).then(function(){
        pending = false;
      });
    }
    tick();
    timer = setInterval(tick, interval || config.pollInterval);
    return function stop(){ stopped = true; if(timer){ clearInterval(timer); timer = null; } };
  }
  function ready(){ return Promise.resolve(true); }

  window.ClassFlowCloud = {
    config: config,
    ready: ready,
    poll: poll,
    getIdentity: getIdentity,
    setIdentity: setIdentity,
    clearIdentity: clearIdentity,
    sendDanmaku: sendDanmaku,
    fetchDanmaku: fetchDanmaku,
    hideDanmaku: hideDanmaku,
    publishQuestion: publishQuestion,
    fetchQuestions: fetchQuestions,
    withdrawQuestion: withdrawQuestion,
    submitAnswer: submitAnswer,
    fetchAnswers: fetchAnswers
  };
})();