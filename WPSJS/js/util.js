/* ============================================================
 * util.js —— WPS JSAPI 枚举常量与工具函数
 * 说明：JSAPI 未内置 wd* 常量，集中在此定义，数值取 Word/WPS 标准枚举。
 * ============================================================ */

// —— 段落对齐 ——
var wdAlignParagraphLeft    = 0;
var wdAlignParagraphCenter  = 1;
var wdAlignParagraphRight   = 2;
var wdAlignParagraphJustify = 3;

// —— 行距规则 ——
var wdLineSpaceSingle       = 0;
var wdLineSpace1pt5         = 1;
var wdLineSpaceDouble       = 2;
var wdLineSpaceAtLeast      = 3;
var wdLineSpaceExactly      = 4;
var wdLineSpaceMultiple     = 5;

// —— 换行符类型 ——
var wdLineBreak             = 6;   // 软回车（手动换行符 ^l），用于标题对称断行

// —— 字体颜色 ——
var wdColorAutomatic        = -16777216; // 自动（通常黑色）
var wdColorBlack            = 0;
var wdColorBlue             = 16711680;  // &H0000FF
var wdColorRed              = 255;       // &H0000FF (BGR)
var wdColorPink             = 16761175;
var wdColorGreen            = 65280;
var wdColorOrange           = 49407;

// —— 粗体 ——
var msoTrue  = -1;
var msoFalse = 0;

// —— 页眉页脚 / 域 ——
var wdHeaderFooterPrimary  = 1;
var wdHeaderFooterFirstPage = 2;
var wdHeaderFooterEvenPages = 3;
var wdFieldPage            = 33;
var wdWithInTable          = 12;        // Range.Information 参数：是否位于表格内
var wdCollapseEnd          = 0;
var wdCollapseStart        = 1;
var wdAlignPageNumberLeft  = 0;
var wdAlignPageNumberCenter= 1;
var wdAlignPageNumberRight = 2;   // v15 修正：Word 枚举 Left=0/Center=1/Right=2，原值 1 实为居中

// —— 取得 Application / ActiveDocument ——
// WPS 客户端 JSAPI 的标准全局对象是 Application，优先用它。
// wps.WpsApplication() 是另一套封装，部分版本返回的对象取不到 ActiveDocument，降为兜底。
function GW_GetApp() {
  try { if (typeof Application !== 'undefined' && Application) return Application; } catch (e) { /* 忽略 */ }
  try {
    if (typeof wps !== 'undefined' && wps && typeof wps.WpsApplication === 'function') {
      var a = wps.WpsApplication();
      if (a) return a;
    }
  } catch (e2) { /* 忽略 */ }
  return null;
}
function GW_GetDoc() {
  var app = GW_GetApp();
  if (!app) return null;
  try { return app.ActiveDocument || null; } catch (e) { return null; }
}

// —— 环境诊断：把关键对象状态拼成文本，随执行报告一起输出 ——
function GW_DiagInfo() {
  var L = [];
  try { L.push('全局 Application：' + ((typeof Application !== 'undefined' && Application) ? '可用' : '不可用')); }
  catch (e) { L.push('全局 Application：读取异常 ' + e.message); }
  try { L.push('wps 对象：' + ((typeof wps !== 'undefined' && wps) ? '可用' : '不可用')); }
  catch (e2) { L.push('wps 对象：读取异常 ' + e2.message); }
  L.push('GW_GetApp()：' + (GW_GetApp() ? '取得' : '未取得'));
  var doc = GW_GetDoc();
  L.push('ActiveDocument：' + (doc ? '取得' : '未取得'));
  if (doc) {
    L.push('文档名：' + (doc.Name || '(未知)'));
    try { L.push('段落总数：' + doc.Paragraphs.Count); }
    catch (e3) { L.push('段落总数：读取失败 ' + e3.message); }
  }
  try { L.push('最后按钮ID：' + (window.__gwLastId || '(未记录)')); } catch (e4) { /* 忽略 */ }
  return L.join('\n');
}

// —— 厘米转磅（优先用 WPS 官方换算，兜底 28.35）——
function GW_Cm(app, cm) {
  try {
    if (app && typeof app.CentimetersToPoints === 'function') {
      return app.CentimetersToPoints(cm);
    }
  } catch (e) { /* 落到兜底 */ }
  return cm * 28.35;
}

// —— 清除段落标记等控制字符，取纯文本 ——
function GW_CleanText(t) {
  return String(t == null ? '' : t).replace(/[\r\n\u0007\v\f]/g, '');
}

// —— 记录一次运行中的错误（供报告/兜底用）——
function GW_Errors() {
  if (!window.__gwErrors) window.__gwErrors = [];
  return window.__gwErrors;
}
function GW_LogError(where, err) {
  var msg = (err && err.message) ? err.message : String(err);
  GW_Errors().push(where + '：' + msg);
  if (typeof console !== 'undefined') console.error('[GW]', where, err);
}
function GW_ClearErrors() { window.__gwErrors = []; }

// —— 恢复全文（含页眉页脚）字体颜色为自动，救急用 ——
function GW_RestoreColor() {
  var doc = GW_GetDoc();
  if (!doc) return false;
  try { doc.Content.Font.Color = wdColorAutomatic; } catch (e) { GW_LogError('恢复正文颜色', e); }
  try {
    var secs = doc.Sections;
    for (var i = 1; i <= secs.Count; i++) {
      var sec = secs.Item(i);
      var hfs = [sec.Headers, sec.Footers];
      for (var k = 0; k < hfs.length; k++) {
        var coll = hfs[k];
        for (var j = 1; j <= coll.Count; j++) {
          try { coll.Item(j).Range.Font.Color = wdColorAutomatic; } catch (e2) { /* 忽略单个页眉页脚 */ }
        }
      }
    }
  } catch (e3) { GW_LogError('恢复页眉页脚颜色', e3); }
  return true;
}

/* ============================================================
 * 参数集（模板）持久化 —— 供"参数设置"对话框与排版引擎共用
 * 存储位置：加载项目录/gw_profiles.json（Application.FileSystem）
 * 读写失败时降级到 localStorage（key: gw_profiles）。
 * ============================================================ */

// —— 加载项目录：
//   本地页面（file://）→ 由 location.href 推导；
//   托管对话框页（https）→ 由打开时的 ?dir= 参数带入（ribbon.js 拼在 URL 上）；
//   都取不到时返回空串（此时参数集退化为 localStorage）。
// Windows 路径规范化：file:///C:/... 去掉 file:// 后会残留 "/C:/" 前导斜杠，
// 这种路径 Documents.Add / FileSystem 都不认。统一去掉前导斜杠、补结尾斜杠。
function GW_NormDir(d) {
  d = String(d == null ? '' : d).replace(/\\/g, '/');
  d = d.replace(/^\/([A-Za-z]:)/, '$1');   // /C:/... -> C:/...
  if (d && !/\/$/.test(d)) d += '/';
  return d;
}
function GW_AddonDirPath() {
  try {
    // 1) 优先取 ?dir= 参数（托管对话框页由 ribbon.js 传入本地加载项目录）
    if (typeof location !== 'undefined' && location.search) {
      var m = String(location.search).match(/[?&]dir=([^&]+)/);
      if (m) return GW_NormDir(decodeURIComponent(m[1]));
    }
    // 2) file:// 页面：从自身路径推导
    var href = (typeof location !== 'undefined' && location.href) ? String(location.href) : '';
    if (/^file:\/\//i.test(href)) {
      var p = decodeURIComponent(href.replace(/^file:\/\//i, '').replace(/[?#].*$/, ''));
      p = p.replace(/[^/]*$/, '');   // 去掉文件名，留目录
      return GW_NormDir(p);
    }
  } catch (e) { /* 忽略 */ }
  return '';
}

function GW_ProfilePath() {
  // v14 修复：FileSystem.writeFileString/readFileString 只接受纯文件名（带 "/" 或 "\" 会报
  // path cannot contains "/" or "\"，真机验证过）。原来拼完整路径导致 gw_profiles.json
  // 永远写不成功、排版引擎侧（无 location，dir 为空）也永远读不到 → 自定义参数不生效。
  // 改为纯文件名，与 gw_redhead.json 同一方案。
  return 'gw_profiles.json';
}

// —— FileSystem 读文本（多方法名兼容）——
function GW_FSReadText(path) {
  if (!path) return null;
  var app = GW_GetApp();
  if (!app || !app.FileSystem) return null;
  var names = ['readFileString', 'readTextFile', 'readFileAsText'];
  for (var i = 0; i < names.length; i++) {
    try {
      if (typeof app.FileSystem[names[i]] === 'function') {
        var t = app.FileSystem[names[i]](path);
        if (t != null && t !== '') return String(t);
        return null;
      }
    } catch (e) { /* 试下一个方法名 */ }
  }
  return null;
}

// —— FileSystem 写文本 ——
function GW_FSWriteText(path, text) {
  if (!path) return false;
  var app = GW_GetApp();
  if (!app || !app.FileSystem) return false;
  var names = ['writeFileString', 'writeTextFile', 'writeFileAsText'];
  for (var i = 0; i < names.length; i++) {
    try {
      if (typeof app.FileSystem[names[i]] === 'function') {
        app.FileSystem[names[i]](path, text);
        return true;
      }
    } catch (e) { /* 试下一个方法名 */ }
  }
  return false;
}

var GW_PROFILES_LS_KEY = 'gw_profiles';

// v14：参数集内存通道（GW_PF_MEM）。设置弹窗通过 window.opener.GW_ReceiveProfiles
// 把参数推到排版引擎所在的 WPS JS 主上下文，一键排版/选中快排/格式校验立即读取。
// 文件读写只是持久化兜底，生效以内存通道为准（与套红 GW_RH_MEM 同一机制）。
var GW_PF_MEM = null;
function GW_ReceiveProfiles(st) {
  try { GW_PF_MEM = st; return true; } catch (e) { return false; }
}

// —— 读取全部参数集：内存通道优先 → 文件 → localStorage → 预置 ——
function GW_LoadProfiles() {
  if (GW_PF_MEM && GW_PF_MEM.profiles && GW_PF_MEM.profiles.length) return GW_PF_MEM;
  var raw = GW_FSReadText(GW_ProfilePath());
  if (!raw) {
    try { raw = window.localStorage ? window.localStorage.getItem(GW_PROFILES_LS_KEY) : null; } catch (e1) { raw = null; }
  }
  if (raw) {
    try {
      var obj = JSON.parse(raw);
      if (obj && obj.profiles && obj.profiles.length) return obj;
    } catch (e2) { /* 损坏则重建 */ }
  }
  return { version: 1, current: '国标默认', profiles: GW_CloneObj(GW_PRESETS) };
}

// —— 保存参数集（内存通道 + 文件 + localStorage；返回是否文件落盘成功）——
function GW_SaveProfiles(obj) {
  var text = JSON.stringify(obj, null, 1);
  GW_PF_MEM = obj;                        // 无论文件成败，本会话立即生效
  var ok = GW_FSWriteText(GW_ProfilePath(), text);
  try { if (window.localStorage) window.localStorage.setItem(GW_PROFILES_LS_KEY, text); } catch (e) { /* 忽略 */ }
  return ok;
}

// —— 取当前生效的参数集对象（找不到就用第一个；找不到预置就新建一个）——
function GW_CurrentProfile() {
  var st = GW_LoadProfiles();
  for (var i = 0; i < st.profiles.length; i++) {
    if (st.profiles[i].name === st.current) return st.profiles[i];
  }
  return st.profiles[0];
}

/* ===== 一键套红：红头模板数据（gw_redhead.json） ===== */
var GW_REDHEAD_LS_KEY = 'gw_redhead';
function GW_RedheadPath() {
  return 'gw_redhead.json';   // v14：同样改纯文件名（带路径 FileSystem 会拒绝）
}
function GW_LoadRedheads() {
  var raw = GW_FSReadText(GW_RedheadPath());
  if (!raw) {
    try { raw = window.localStorage ? window.localStorage.getItem(GW_REDHEAD_LS_KEY) : null; } catch (e1) { raw = null; }
  }
  if (raw) {
    try {
      var obj = JSON.parse(raw);
      if (obj && obj.templates && obj.templates.length) return obj;
    } catch (e2) { /* 损坏则重建 */ }
  }
  return { version: 1, current: '下行文', templates: GW_CloneObj(GW_REDHEAD_PRESETS) };
}
function GW_SaveRedheads(obj) {
  var text = JSON.stringify(obj, null, 1);
  var ok = GW_FSWriteText(GW_RedheadPath(), text);
  try { if (window.localStorage) window.localStorage.setItem(GW_REDHEAD_LS_KEY, text); } catch (e) { /* 忽略 */ }
  return ok;
}
function GW_CurrentRedhead() {
  var st = GW_LoadRedheads();
  for (var i = 0; i < st.templates.length; i++) {
    if (st.templates[i].name === st.current) return st.templates[i];
  }
  return st.templates[0];
}
