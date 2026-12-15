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
var wdAlignPageNumberRight = 1;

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
