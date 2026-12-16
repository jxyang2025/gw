/* ============================================================
 * redhead-settings.js —— 套红模板设置对话框逻辑（模仿思享）
 * 左侧模板列表 + 新增/复制/删除/设为当前/重命名；右侧分组参数表单。
 * 数据存加载项目录 gw_redhead.json（localStorage 兜底）。
 * ============================================================ */

var RH = null;      // {version, current, templates:[]}
var RH_SEL = '';    // 当前选中的模板名

// 表单字段 -> 模板属性（text/number/select 直接取 value；checkbox 取 checked）
var RH_FIELDS = {
  name:'name', type:'type', organ:'organ', docNo:'docNo', copyNo:'copyNo',
  secrecy:'secrecy', urgent:'urgent', romanDigits:'romanDigits',
  organFont:'organFont', organSize:'organSize', organColor:'organColor', organBold:'organBold',
  organScale:'organScale', organSpacing:'organSpacing',
  organBefore:'organBefore', organAfter:'organAfter', organLine:'organLine',
  docNoFont:'docNoFont', docNoSize:'docNoSize', docNoBefore:'docNoBefore',
  docNoAfter:'docNoAfter', docNoLine:'docNoLine',
  redLine:'redLine', redLineWeight:'redLineWeight', redLineColor:'redLineColor',
  redLineWidthPct:'redLineWidthPct', blankBeforeTitle:'blankBeforeTitle',
  imprintOn:'imprintOn', imprintFont:'imprintFont', imprintSize:'imprintSize',
  cc:'cc', issueOrgan:'issueOrgan', issueDate:'issueDate'
};
var RH_CHECKBOXES = { romanDigits:1, redLine:1, imprintOn:1 };
var RH_NUMBERS = {
  organSize:1, organScale:1, organSpacing:1, organBefore:1, organAfter:1, organLine:1,
  docNoSize:1, docNoBefore:1, docNoAfter:1, docNoLine:1,
  redLineWeight:1, redLineWidthPct:1, blankBeforeTitle:1, imprintSize:1
};

function rh$(id) { return document.getElementById(id); }
function rhDbg(msg) { var d = rh$('dbg'); if (d) d.textContent = msg; }

function rhInit() {
  RH = GW_LoadRedheads();
  RH_SEL = RH.current || (RH.templates[0] && RH.templates[0].name) || '';
  rhRenderList();
  rhLoadForm(RH_SEL);
  rhBind();
  rhDbg('目录：' + GW_AddonDirPath() + '　模板数：' + RH.templates.length);
}

function rhRenderList() {
  var box = rh$('tplList');
  box.innerHTML = '';
  for (var i = 0; i < RH.templates.length; i++) {
    (function (t) {
      var d = document.createElement('div');
      d.className = 'tpl' + (t.name === RH_SEL ? ' on' : '');
      d.textContent = (t.name === RH.current ? '● ' : '　') + t.name;
      d.addEventListener('click', function () { rhSelect(t.name); });
      box.appendChild(d);
    })(RH.templates[i]);
  }
  rh$('stat').textContent = '当前有 ' + RH.templates.length + ' 个模板：当前生效「' + RH.current + '」';
}

function rhFind(name) {
  for (var i = 0; i < RH.templates.length; i++) if (RH.templates[i].name === name) return RH.templates[i];
  return null;
}

// 切换模板前，先把当前表单写回内存
function rhFlushForm() {
  if (!RH_SEL) return;
  var t = rhFind(RH_SEL);
  if (!t) return;
  for (var id in RH_FIELDS) {
    var el = rh$(id);
    if (!el) continue;
    var prop = RH_FIELDS[id];
    if (RH_CHECKBOXES[id]) t[prop] = !!el.checked;
    else if (RH_NUMBERS[id]) t[prop] = parseFloat(el.value) || 0;
    else t[prop] = el.value;
  }
}

function rhSelect(name) {
  rhFlushForm();
  RH_SEL = name;
  rhLoadForm(name);
  rhRenderList();
}

function rhLoadForm(name) {
  var t = rhFind(name) || {};
  for (var id in RH_FIELDS) {
    var el = rh$(id);
    if (!el) continue;
    var prop = RH_FIELDS[id];
    var v = t[prop];
    if (RH_CHECKBOXES[id]) el.checked = !!v;
    else if (RH_NUMBERS[id]) el.value = (v == null ? '' : v);
    else el.value = (v == null ? '' : v);
  }
}

function rhBind() {
  rh$('btnNew').addEventListener('click', function () {
    rhFlushForm();
    var n = prompt('新模板名称：', '新模板');
    if (!n) return;
    if (rhFind(n)) { alert('同名模板已存在。'); return; }
    var t = GW_CloneObj(GW_DefaultRedhead());
    t.name = n;
    RH.templates.push(t);
    RH_SEL = n;
    rhLoadForm(n); rhRenderList();
  });
  rh$('btnCopy').addEventListener('click', function () {
    rhFlushForm();
    var cur = rhFind(RH_SEL);
    if (!cur) return;
    var n = prompt('复制为新模板名称：', cur.name + '副本');
    if (!n) return;
    if (rhFind(n)) { alert('同名模板已存在。'); return; }
    var t = GW_CloneObj(cur); t.name = n;
    RH.templates.push(t); RH_SEL = n;
    rhLoadForm(n); rhRenderList();
  });
  rh$('btnDelete').addEventListener('click', function () {
    if (RH.templates.length <= 1) { alert('至少保留一个模板。'); return; }
    if (!confirm('确定删除模板「' + RH_SEL + '」？')) return;
    var a = [];
    for (var i = 0; i < RH.templates.length; i++) if (RH.templates[i].name !== RH_SEL) a.push(RH.templates[i]);
    RH.templates = a;
    if (RH.current === RH_SEL) RH.current = a[0].name;
    RH_SEL = RH.current;
    rhLoadForm(RH_SEL); rhRenderList();
  });
  rh$('btnSetCur').addEventListener('click', function () {
    rhFlushForm();
    RH.current = RH_SEL;
    rhRenderList();
    alert('已把「' + RH_SEL + '」设为当前套红模板。');
  });
  rh$('btnRename').addEventListener('click', function () {
    var t = rhFind(RH_SEL);
    if (!t) return;
    var n = prompt('重命名为：', t.name);
    if (!n || n === t.name) return;
    if (rhFind(n)) { alert('同名模板已存在。'); return; }
    t.name = n;
    if (RH.current === RH_SEL) RH.current = n;
    RH_SEL = n;
    rhLoadForm(n); rhRenderList();
  });
  rh$('btnOK').addEventListener('click', function () {
    rhFlushForm();
    var t = rhFind(RH_SEL);
    if (t && t.name !== RH_SEL) t.name = RH_SEL;
    var json = JSON.stringify(RH, null, 1);
    var app = GW_GetApp();
    var log = [];
    var okPaths = [];
    // 候选目录：?dir= 传入的 + 已知本机绝对路径兜底（避免弹窗拿不到 dir 时写不进去）
    var dirs = [];
    try { var d = GW_AddonDirPath(); if (d) dirs.push(d); } catch (e) {}
    dirs.push('C:/Users/admin/AppData/Roaming/Kingsoft/wps/jsaddons/gw_gongwen_1.0.0/');
    var uniq = {}; dirs = dirs.filter(function (x) { if (uniq[x]) return false; uniq[x] = 1; return true; });
    // 写方法名候选
    var methods = ['writeFileString', 'writeTextFile', 'writeFileAsText', 'writeFile'];
    if (!app) log.push('Application 未取得');
    else if (!app.FileSystem) log.push('FileSystem 对象不可用');
    else {
      for (var i = 0; i < dirs.length; i++) {
        var path = dirs[i] + 'gw_redhead.json';
        for (var j = 0; j < methods.length; j++) {
          try {
            if (typeof app.FileSystem[methods[j]] === 'function') {
              app.FileSystem[methods[j]](path, json);
              okPaths.push(path + ' [' + methods[j] + ']');
              break;
            }
          } catch (e2) { log.push(path + ' ' + methods[j] + ' 失败：' + e2.message); }
        }
      }
    }
    // localStorage 兜底
    try { if (window.localStorage) window.localStorage.setItem('gw_redhead', json); } catch (e3) {}
    var msg = okPaths.length
      ? ('✅ 已保存到：\n' + okPaths.join('\n'))
      : ('❌ 文件写入失败。诊断：\n' + log.join('\n') + '\n目录：' + dirs.join(' | '));
    rhDbg(msg);
    alert(msg);
    if (okPaths.length) { try { window.close(); } catch (e4) {} }
  });
  rh$('btnCancel').addEventListener('click', function () {
    try { window.close(); } catch (e) {}
  });
}

try { rhInit(); } catch (e) { rhDbg('初始化失败：' + (e && e.message ? e.message : e)); alert('套红设置初始化失败：' + (e && e.message ? e.message : e)); }
