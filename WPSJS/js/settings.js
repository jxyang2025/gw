/* ============================================================
 * settings.js —— "一键排版自定义参数设置"对话框逻辑
 * 思享式参数集管理：当前模板下拉 + 恢复默认/改名/删除/新增/另存为/成为当前排版参数
 * 数据存于加载项目录 gw_profiles.json（localStorage 兜底），排版引擎每次运行时读取。
 * ============================================================ */

var MOD_DEFS = [
  ['pageSetup',   '页面设置', '页边距/页眉距（关闭则不动页面设置）'],
  ['grid',        '网格排版', '固定行距（正文28磅/标题32磅）；关闭为单倍行距'],
  ['pageNumbers', '页码排版', '国标页码 — 1 —（4号宋体/单页右空一字/双页左空一字）'],
  ['addressee',   '抬头排版', '主送机关：顶格楷体_GB2312 三号'],
  ['sign',        '落款排版', '署名右空2字、日期右空4字、软回车落款自动拆段'],
  ['attach',      '附件排版', '附件说明段排版'],
  ['table',       '表格排版', '开启后表格内文字也重排为仿宋三号（默认保持表格原样）'],
  ['punctFix',    '修正标点', '正文里夹在汉字间的半角 ; : , 转全角']
];

var __state = null;      // {version,current,profiles}
var __sel = '';          // 当前下拉所选参数集名

function $(id) { return document.getElementById(id); }

// —— 拉取状态并初始化界面 ——
function init() {
  __state = GW_LoadProfiles();
  if (!__state.current || !findProfile(__state.current)) {
    __state.current = __state.profiles[0].name;
  }
  __sel = __state.current;
  renderSel();
  renderMods();
  bind();
  loadIntoForm(__sel);
  // v14：打开设置页即把当前参数推送给排版引擎。WPS 重启后文件若没写成，
  // localStorage（同源跨会话持久）里的参数会在这里自动恢复到内存通道，
  // 保证"重启 WPS → 打开一次参数设置 → 点成为当前参数（或直接关掉）"后自定义参数生效。
  GW_PushProfilesToEngine();
}

function findProfile(name) {
  for (var i = 0; i < __state.profiles.length; i++) {
    if (__state.profiles[i].name === name) return __state.profiles[i];
  }
  return null;
}

function renderSel() {
  var sel = $('profileSel');
  sel.innerHTML = '';
  for (var i = 0; i < __state.profiles.length; i++) {
    var p = __state.profiles[i];
    var opt = document.createElement('option');
    opt.value = p.name;
    opt.textContent = p.name + (p.template ? '（模板）' : '');
    if (p.name === __sel) opt.selected = true;
    sel.appendChild(opt);
  }
  $('btnDelete').disabled = __state.profiles.length <= 1;
}

function renderMods() {
  var box = $('mods');
  box.innerHTML = '';
  for (var i = 0; i < MOD_DEFS.length; i++) {
    var d = MOD_DEFS[i];
    var row = document.createElement('label');
    row.className = 'mod';
    row.innerHTML =
      '<span class="sw"><input type="checkbox" id="mod_' + d[0] + '">' +
      '<span class="track"></span><span class="dot"></span></span>' +
      '<span><span class="nm">' + d[1] + '</span> <span class="ds">' + d[2] + '</span></span>';
    box.appendChild(row);
  }
}

var NUM_FIELDS = ['marginTop', 'marginBottom', 'marginLeft', 'marginRight', 'headerCm', 'footerCm',
                  'sizeTitle', 'sizeBody', 'lineBody', 'lineTitle'];
var TXT_FIELDS = ['fontTitle', 'fontBody', 'fontH1', 'fontH2'];

// —— 把参数集填进表单 ——
function loadIntoForm(name) {
  var p = findProfile(name);
  if (!p) return;
  var c = p.config;
  for (var i = 0; i < NUM_FIELDS.length; i++) {
    var el = $(NUM_FIELDS[i]);
    el.value = (c[NUM_FIELDS[i]] != null) ? c[NUM_FIELDS[i]] : '';
  }
  for (var k = 0; k < TXT_FIELDS.length; k++) {
    $(TXT_FIELDS[k]).value = c[TXT_FIELDS[k]] || '';
  }
  for (var m = 0; m < MOD_DEFS.length; m++) {
    var key = MOD_DEFS[m][0];
    $('mod_' + key).checked = !(c.modules && c.modules[key] === false);
  }
}

// —— 表单读回参数对象 ——
function formToConfig(base) {
  var c = GW_CloneObj(base || GW_DefaultProfileConfig());
  for (var i = 0; i < NUM_FIELDS.length; i++) {
    var v = parseFloat($(NUM_FIELDS[i]).value);
    if (!isNaN(v)) c[NUM_FIELDS[i]] = v;
  }
  for (var k = 0; k < TXT_FIELDS.length; k++) {
    var t = $(TXT_FIELDS[k]).value.replace(/^\s+|\s+$/g, '');
    if (t) c[TXT_FIELDS[k]] = t;
  }
  if (!c.modules) c.modules = {};
  for (var m = 0; m < MOD_DEFS.length; m++) {
    c.modules[MOD_DEFS[m][0]] = $('mod_' + MOD_DEFS[m][0]).checked;
  }
  return c;
}

// v14：把参数集推送到排版引擎（WPS JS 主上下文）的内存通道，一键排版立即读取。
function GW_PushProfilesToEngine() {
  try {
    if (window.opener && typeof window.opener.GW_ReceiveProfiles === 'function') {
      return !!window.opener.GW_ReceiveProfiles(__state);
    }
  } catch (e) { /* opener 不可用 */ }
  return false;
}

function persist() {
  // GW_SaveProfiles 内部：内存通道(主上下文本地)+文件(纯文件名 gw_profiles.json)+localStorage
  var ok = GW_SaveProfiles(__state);
  var pushed = GW_PushProfilesToEngine();
  if (!ok) {
    alert(pushed
      ? '参数已即时生效（内存通道），一键排版/选中快排/格式校验现在就会使用新参数。\n注意：未能写入 gw_profiles.json 文件，WPS 重启后自定义参数不会自动恢复——重新打开一次「参数设置」并点「成为当前排版参数」即可恢复（v14）。\n【v14-参数通道修复】'
      : '提示：参数已保存到本页缓存，但未能推送到排版引擎，也未写入文件。\n请关闭本窗口，彻底退出 WPS 后重开，再进「参数设置」重试。【v14】');
  }
}

function bind() {
  $('profileSel').addEventListener('change', function () {
    __sel = this.value;
    loadIntoForm(__sel);
  });

  $('btnReset').addEventListener('click', function () {
    var p = findProfile(__sel);
    if (!p) return;
    // 预置参数集恢复到 GW_PRESETS 默认；自定义参数集恢复到 config.js 默认
    var def = null;
    for (var i = 0; i < GW_PRESETS.length; i++) {
      if (GW_PRESETS[i].name === p.name) { def = GW_PRESETS[i]; break; }
    }
    p.config = GW_CloneObj(def ? def.config : GW_DefaultProfileConfig());
    loadIntoForm(__sel);
    persist();
    alert('已恢复默认参数：' + __sel);
  });

  $('btnRename').addEventListener('click', function () {
    var p = findProfile(__sel);
    if (!p) return;
    var nn = ($('newName').value || '').replace(/^\s+|\s+$/g, '');
    if (!nn) { alert('请在右下角"新模板名"输入框填写新名称，再点改名。'); return; }
    if (findProfile(nn)) { alert('已存在同名参数集。'); return; }
    var wasCurrent = __state.current === p.name;
    p.name = nn;
    p.builtin = false;
    if (wasCurrent) __state.current = nn;
    __sel = nn;
    $('newName').value = '';
    renderSel();
    persist();
    alert('已改名为「' + nn + '」');
  });

  $('btnDelete').addEventListener('click', function () {
    if (__state.profiles.length <= 1) { alert('至少保留一个参数集。'); return; }
    if (!window.confirm('确定删除参数集「' + __sel + '」吗？')) return;
    var idx = -1;
    for (var i = 0; i < __state.profiles.length; i++) {
      if (__state.profiles[i].name === __sel) { idx = i; break; }
    }
    if (idx < 0) return;
    __state.profiles.splice(idx, 1);
    if (__state.current === __sel) __state.current = __state.profiles[0].name;
    __sel = __state.current;
    renderSel();
    loadIntoForm(__sel);
    persist();
  });

  $('btnAdd').addEventListener('click', function () {
    var nn = ($('newName').value || '').replace(/^\s+|\s+$/g, '');
    if (!nn) { alert('请在右下角"新模板名"输入框填写名称，再点新增。'); return; }
    if (findProfile(nn)) { alert('已存在同名参数集。'); return; }
    var src = findProfile(__sel);
    __state.profiles.push({
      name: nn, builtin: false, template: src ? src.template : '',
      config: formToConfig(src ? src.config : null)
    });
    __sel = nn;
    __state.current = nn;
    $('newName').value = '';
    renderSel();
    persist();
    alert('已新增并启用「' + nn + '」');
  });

  $('btnSaveAs').addEventListener('click', function () {
    var nn = ($('newName').value || '').replace(/^\s+|\s+$/g, '');
    if (!nn) { alert('请填写"新模板名"。'); return; }
    if (findProfile(nn)) { alert('已存在同名参数集，请换一个名字。'); return; }
    var src = findProfile(__sel);
    __state.profiles.push({
      name: nn, builtin: false, template: src ? src.template : '',
      config: formToConfig(src ? src.config : null)
    });
    __sel = nn;
    __state.current = nn;
    $('newName').value = '';
    renderSel();
    persist();
    alert('已另存为「' + nn + '」并设为当前排版参数。');
  });

  $('btnSave').addEventListener('click', function () {
    var p = findProfile(__sel);
    if (!p) return;
    p.config = formToConfig(p.config);
    __state.current = __sel;
    persist();
    alert('已保存。当前排版参数集：「' + __sel + '」，对一键排版/选中快排/格式校验即时生效。');
  });

  $('btnClose').addEventListener('click', function () { window.close(); });
}

try { init(); } catch (e) { alert('参数设置初始化失败：' + (e && e.message ? e.message : e)); }
