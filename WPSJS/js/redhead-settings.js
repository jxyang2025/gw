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
  organHead:'organHead', organ2:'organ2', organ2Size:'organ2Size',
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
  organSize:1, organ2Size:1, organScale:1, organSpacing:1, organBefore:1, organAfter:1, organLine:1,
  docNoSize:1, docNoBefore:1, docNoAfter:1, docNoLine:1,
  redLineWeight:1, redLineWidthPct:1, blankBeforeTitle:1, imprintSize:1
};

function rh$(id) { return document.getElementById(id); }
function rhDbg(msg) { var d = rh$('dbg'); if (d) d.textContent = msg; }
// 顶部醒目状态条（alert 在 WPS 弹窗里被屏蔽，必须用页面内元素显示结果）
function rhBar(msg, kind) {
  var b = rh$('savebar'); if (!b) return;
  b.className = kind ? kind : '';
  b.textContent = msg;
  b.style.display = 'block';
}

// —— 自包含的写文件探测：多方法名 × 多路径，写入后立即回读验证 ——
var RH_APP = null;
var RH_WRITE_METHODS = ['writeFileString', 'writeTextFile', 'writeFileAsText', 'writeFile', 'WriteFileString', 'WriteTextFile'];
var RH_READ_METHODS = ['readFileString', 'readTextFile', 'readFile', 'ReadFileString', 'ReadTextFile'];
function rhGetApp() {
  if (RH_APP) return RH_APP;
  var a = null;
  try { if (typeof Application !== 'undefined' && Application) a = Application; } catch (e) {}
  if (!a) { try { if (typeof wps !== 'undefined' && wps && typeof wps.WpsApplication === 'function') a = wps.WpsApplication(); } catch (e2) {} }
  RH_APP = a;
  return a;
}
function rhCandidateDirs() {
  var dirs = [];
  try { var d = GW_AddonDirPath(); if (d) dirs.push(d.replace(/\\/g, '/')); } catch (e) {}
  dirs.push('C:/Users/admin/AppData/Roaming/Kingsoft/wps/jsaddons/gw_gongwen_1.0.0/');
  dirs.push('C:\\Users\\admin\\AppData\\Roaming\\Kingsoft\\wps\\jsaddons\\gw_gongwen_1.0.0\\');
  var uniq = {}, out = [];
  for (var i = 0; i < dirs.length; i++) { var x = dirs[i]; if (uniq[x]) continue; uniq[x] = 1; out.push(x); }
  return out;
}
// 返回 {ok:bool, detail:string}；写入后用任意读方法回读，包含模板名才算成功
function rhWriteVerified(json) {
  var log = [];
  // 通道 0（最可靠）：弹窗把配置交给主加载项写文件——主加载项环境里 Application 一定可用
  try {
    if (window.opener && typeof window.opener.GW_ReceiveRedhead === 'function') {
      var r = window.opener.GW_ReceiveRedhead(json);
      if (r && String(r).indexOf('OK:') === 0) return { ok: true, detail: '主加载项写入 ' + r.slice(3) };
      log.push('opener 通道：' + r);
    } else {
      log.push('opener 通道不可用（无 GW_ReceiveRedhead）');
    }
  } catch (eo) { log.push('opener 通道异常：' + (eo.message || eo)); }
  var app = rhGetApp();
  if (!app) return { ok: false, detail: log.join('；') + '；弹窗自身 Application 未取得' };
  if (!app.FileSystem) return { ok: false, detail: log.join('；') + '；弹窗自身 FileSystem 不可用' };
  // 关键：WPS FileSystem.writeFileString 只接受纯文件名，路径含 "/" 或 "\" 会直接抛错。
  // 所以把纯文件名放在第一位（FileSystem 自带固定工作目录，插件与弹窗通常指向同一目录）。
  var paths = ['gw_redhead.json'];
  var dirs = rhCandidateDirs();
  for (var di = 0; di < dirs.length; di++) paths.push(dirs[di] + 'gw_redhead.json');
  for (var i = 0; i < paths.length; i++) {
    var path = paths[i];
    for (var w = 0; w < RH_WRITE_METHODS.length; w++) {
      var wm = RH_WRITE_METHODS[w];
      if (typeof app.FileSystem[wm] !== 'function') continue;
      try {
        app.FileSystem[wm](path, json);
        // 回读验证
        for (var r = 0; r < RH_READ_METHODS.length; r++) {
          var rm = RH_READ_METHODS[r];
          if (typeof app.FileSystem[rm] !== 'function') continue;
          try {
            var back = app.FileSystem[rm](path);
            if (back && String(back).indexOf('"templates"') >= 0) {
              return { ok: true, detail: path + ' [' + wm + '→' + rm + ' 回读通过]' };
            }
          } catch (er) {}
        }
        // 写入没抛错也回读不到内容——记下来继续试
        log.push(path + ' [' + wm + '] 已调用但回读无内容');
      } catch (e2) { log.push(path + ' [' + wm + '] 抛错：' + (e2.message || e2)); }
    }
  }
  return { ok: false, detail: log.join('；') || '所有方法名/路径均未成功' };
}

function rhInit() {
  RH = GW_LoadRedheads();
  RH_SEL = RH.current || (RH.templates[0] && RH.templates[0].name) || '';
  rhRenderList();
  rhLoadForm(RH_SEL);
  rhBind();
  // 环境自检：无条件显示醒目横幅（带版本号，用来判断是否有缓存）
  var app = rhGetApp();
  var openerOK = !!(window.opener && typeof window.opener.GW_ReceiveRedhead === 'function');
  var env = '【v12-联合发文红头修复】Application=' + (app ? '有' : '无') +
            '；FileSystem=' + (app && app.FileSystem ? '有' : '无') +
            '；主通道opener=' + (openerOK ? '可用✓' : '不可用✗') +
            '；模板数=' + RH.templates.length;
  rhDbg(env);
  rhBar(env + '\n改参数点「确定」后直接生效；若本行不是【v12】开头，说明页面被缓存，请关掉窗口重新点「套红设置」。', openerOK ? 'ok' : 'err');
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

// 文种 → 红头参数预置（从插件 templates/ 的 16 个 dotx 实测提取）
// organHead=红头机关名, organ2=文种标识大字(空=单行), organSize/organ2Size=字号, docNo=发文字号, font=字体
var RH_TYPE_PRESETS = {
  '会议纪要': { organHead:'XX市XX区人民政府', organ2:'专 题 会 议 纪 要', organSize:28, organ2Size:40, docNo:'X府专议〔201X〕X号' },
  '公告':     { organHead:'中共XX市委办公室文件', organ2:'', organSize:60, organ2Size:60, docNo:'X党办发〔201X〕X号' },
  '公报':     { organHead:'中共XX市委员会文件', organ2:'', organSize:60, organ2Size:60, docNo:'' },
  '决定':     { organHead:'共青团XX省委 XX省教育厅 XX省少工委', organ2:'', organSize:42, organ2Size:42, docNo:'XX联发〔XXXX〕XX号' },
  '决议':     { organHead:'中共XX市委员会文件', organ2:'', organSize:60, organ2Size:60, docNo:'' },
  '函':       { organHead:'XX县人民政府文件', organ2:'', organSize:60, organ2Size:60, docNo:'X府函〔201X〕XX号' },
  '命令':     { organHead:'XX省人民政府令', organ2:'', organSize:60, organ2Size:60, docNo:'第1号' },
  '意见':     { organHead:'XX市人民政府文件', organ2:'', organSize:60, organ2Size:60, docNo:'XX发〔XXXX〕X号' },
  '批复':     { organHead:'XX县人民政府文件', organ2:'', organSize:60, organ2Size:60, docNo:'X府函〔XXXX〕XXX号' },
  '报告':     { organHead:'XXX区城市管理局文件', organ2:'', organSize:60, organ2Size:60, docNo:'X城管局报〔201X〕X号' },
  '议案':     { organHead:'中华人民共和国国务院', organ2:'', organSize:60, organ2Size:60, docNo:'' },
  '请示':     { organHead:'中共XX市委员会文件', organ2:'', organSize:60, organ2Size:60, docNo:'X委报〔201X〕X号' },
  '通告':     { organHead:'中共XX市委办公室文件', organ2:'', organSize:60, organ2Size:60, docNo:'X党办发〔XXXX〕X号' },
  '通报':     { organHead:'中共XX市委办公室文件', organ2:'', organSize:60, organ2Size:60, docNo:'X党办发〔XXXX〕X号' },
  '通知':     { organHead:'中共XX市委员会文件', organ2:'', organSize:60, organ2Size:60, docNo:'X党发〔XXXX〕X号' }
};
// 选文种时：自动载入该文种模板的红头参数到表单（用户可再改）
function rhApplyTypePreset(type) {
  var p = RH_TYPE_PRESETS[type];
  if (!p) return;
  if (p.organHead) rh$('organHead').value = p.organHead;
  if (p.organ2 != null) rh$('organ2').value = p.organ2;
  if (p.organSize) rh$('organSize').value = p.organSize;
  if (p.organ2Size) rh$('organ2Size').value = p.organ2Size;
  if (p.docNo != null) rh$('docNo').value = p.docNo;
  if (p.font) rh$('organFont').value = p.font;
  rhBar('已载入「' + type + '」模板的红头参数，请检查后点确定。', 'ok');
}

function rhBind() {
  // 模板类型下拉变化 → 载入对应文种模板的红头参数
  try { rh$('type').addEventListener('change', function () { rhApplyTypePreset(this.value); }); } catch (e) {}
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
    // localStorage 兜底（至少本页刷新不丢）
    try { if (window.localStorage) window.localStorage.setItem('gw_redhead', json); } catch (e3) {}
    var res = rhWriteVerified(json);
    var msg = res.ok
      ? ('✅ 已保存并回读验证：' + res.detail + '\n现在点「一键套红」即可用新参数。')
      : ('❌ 写入失败：' + res.detail + '\n请把本行截图发给开发者。');
    rhBar(msg, res.ok ? 'ok' : 'err');
    rhDbg(msg);
    if (res.ok) { setTimeout(function () { try { window.close(); } catch (e4) {} }, 1200); }
  });
  rh$('btnCancel').addEventListener('click', function () {
    try { window.close(); } catch (e) {}
  });
}

try { rhInit(); } catch (e) { rhDbg('初始化失败：' + (e && e.message ? e.message : e)); alert('套红设置初始化失败：' + (e && e.message ? e.message : e)); }
