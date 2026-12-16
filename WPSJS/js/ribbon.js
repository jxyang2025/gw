/* ============================================================
 * ribbon.js —— 自定义功能区回调
 * 官方文档：函数名固定（OnAddinLoad / OnAction / GetImage / OnGetEnabled / OnGetVisible），
 * 加载项按名称全局查找，故显式挂到 window。
 * ============================================================ */

// 加载项初始化（ribbon.xml 的 onLoad 指定）
function OnAddinLoad(ribbonUI) {
  try { if (typeof wps !== 'undefined') wps.ribbonUI = ribbonUI; } catch (e) { /* 忽略 */ }
  try { if (typeof Application !== 'undefined' && Application) Application.ribbonUI = ribbonUI; } catch (e2) { /* 忽略 */ }
  return true;
}

// 从 onAction 回调参数中稳健取出控件 Id（兼容 WPS 参数顺序颠倒/多参数的情况）
function GW_ControlId() {
  for (var i = 0; i < arguments.length; i++) {
    var a = arguments[i];
    if (a && typeof a === 'object' && a.Id) return a.Id;
  }
  return '';
}

// 打开加载项的网页对话框（参数设置 / 新建公文）
// 真机结论（WPS 12.1.0.21915）：
//   ① ShowDialog 加载 file:// 或 data: 页面 → 沙箱拦截，弹窗空白；
//   ② CreateTaskPane（任务窗格）本地/https 页面均不渲染内容；
//   ③ ShowDialog 加载 https:// 页面 → 正常渲染（思享排版助手即此方案）。
// 故设置页托管在本仓库，经 jsDelivr CDN 直链打开；本地加载项目录
// 通过 ?dir= 传给页面，页面用 Application.FileSystem 读写 gw_profiles.json。
function GW_OpenAddonDialog(page, title, w, h) {
  var app = GW_GetApp();
  if (!app) { alert('无法连接 WPS，请重试。'); return; }
  // 必须用返回 text/html 的托管源：jsDelivr 对 .html 返回 text/plain，弹窗会显示源码文本。
  // GitHub Pages 返回正确的 text/html，弹窗才能渲染成页面。
  var CDN = 'https://jxyang2025.github.io/gw/WPSJS/';
  var u = CDN + page;
  var dir = GW_AddonDirPath();
  // 时间戳强制破缓存：WPS 弹窗内嵌浏览器会缓存托管 JS，导致改了设置页逻辑却不生效
  u += (u.indexOf('?') >= 0 ? '&' : '?') + 'dir=' + encodeURIComponent(dir || '') + '&_t=' + Date.now();
  try {
    app.ShowDialog(u, title, w, h, true);
  } catch (e1) {
    alert('打开窗口失败：' + (e1 && e1.message ? e1.message : e1) +
          '\n（该窗口需要联网加载页面；若多次失败可临时改 js/config.js 后重启 WPS）');
  }
}

// 按钮点击：按控件 Id 分发。WPS 要求回调同步并 return true，否则静默失败。
function OnAction(control) {
  var id = GW_ControlId.apply(null, arguments);
  window.__gwLastId = id;
  try {
    switch (id) {
      case 'btnFormatAll':     GW_FormatAll();      break;
      case 'btnQuickFormat':   GW_QuickFormat();    break;
      case 'btnCheck':         GW_Check();          break;
      case 'btnSettings':      GW_OpenAddonDialog('settings.html', '一键排版自定义参数设置', 940, 660); break;
      case 'btnNewDoc':        GW_OpenAddonDialog('newdoc.html', '新建公文 - 选择文种', 640, 420); break;
      case 'btnRedhead':       GW_ApplyRedhead(); break;
      case 'btnRedSettings':
        // 版本提示：让用户确认加载的是新版 ribbon.js（v12-联合发文多行红头修复）。主加载项里的 alert 可正常显示。
        try { alert('【公文排版助手 v12-联合发文红头修复】\n修复两类残留：①决定.dotx 的多行机关红头是普通红色段落，旧清理只认颜色+字号会漏删，v12 改为字号/颜色/机关名任一命中即清理；②多行机关名不再合并塞进首行导致折行。若没看到此提示请彻底退出 WPS 重开。'); } catch (av) {}
        GW_OpenAddonDialog('redhead.html', '红头模板设置 - 一键套红', 940, 700); break;
      case 'btnRestoreColor':
        GW_RestoreColor();
        alert('已尝试把全文（含页眉页脚）字体颜色恢复为黑色。');
        break;
      default:
        // 正常不输出调试内容；只有 debug=true 才展示参数诊断
        if (typeof GW_CONFIG !== 'undefined' && GW_CONFIG.debug) {
          alert('公文排版：未能识别按钮。\n收到的参数：' + JSON.stringify(Array.prototype.slice.call(arguments)) +
                '\n解析出的 Id：' + id + '\n\n' + (typeof GW_DiagInfo === 'function' ? GW_DiagInfo() : ''));
        } else {
          alert('公文排版：按钮未识别，请彻底退出并重启 WPS 后再试。');
        }
    }
  } catch (e) {
    if (typeof GW_CONFIG !== 'undefined' && GW_CONFIG.debug) {
      alert('操作出错：' + (e && e.message ? e.message : e) +
            '\n\n' + (typeof GW_DiagInfo === 'function' ? GW_DiagInfo() : ''));
    } else {
      alert('操作出错：' + (e && e.message ? e.message : e));
    }
  }
  return true;
}

// 按钮图标：统一指向 images 下的 svg（缺失时 WPS 显示占位图，不影响功能）
function GetImage(control) {
  var id = control && control.Id ? control.Id : '';
  var map = {
    btnFormatAll:   'images/format.svg',
    btnQuickFormat: 'images/quick.svg',
    btnCheck:       'images/check.svg',
    btnRestoreColor:'images/color.svg',
    btnSettings:    'images/settings.svg',
    btnNewDoc:      'images/newdoc.svg',
    btnRedhead:     'images/redhead.svg',
    btnRedSettings: 'images/redset.svg'
  };
  return map[id] || 'images/format.svg';
}

function OnGetEnabled(control) { return true; }
function OnGetVisible(control) { return true; }

// 挂到全局作用域，确保 WPS 能按名称找到
window.OnAddinLoad    = OnAddinLoad;
window.OnAction       = OnAction;
window.GetImage       = GetImage;
window.OnGetEnabled   = OnGetEnabled;
window.OnGetVisible   = OnGetVisible;

/* ============================================================
 * 【内联】一键套红引擎（模仿思享）
 * 说明：WPS 会缓存加载项的 main.js，新增的 js/redhead.js 不会被加载。
 * 故把套红所需全部函数内联进本文件（本文件确定会被 WPS 加载）。
 * 完全自包含：路径/数据读写/默认模板都在这里，不依赖其它文件的新增函数。
 * ============================================================ */
var GW_SR_LS = 'gw_redhead';
// 套红设置弹窗通过 window.opener 传来的配置（内存态，优先于文件/默认值）
var GW_RH_MEM = null;
function GW_SR_Norm(d) {
  d = String(d == null ? '' : d).replace(/\\/g, '/').replace(/^\/([A-Za-z]:)/, '$1');
  if (d && !/\/$/.test(d)) d += '/';
  return d;
}
function GW_SR_Dir() {
  try { if (typeof location !== 'undefined' && location.search) {
    var m = String(location.search).match(/[?&]dir=([^&]+)/);
    if (m) return GW_SR_Norm(decodeURIComponent(m[1]));
  } } catch (e) {}
  try { if (typeof location !== 'undefined' && /^file:\/\//i.test(location.href||'')) {
    var p = decodeURIComponent(String(location.href).replace(/^file:\/\//i,'').replace(/[?#].*$/,''));
    return GW_SR_Norm(p.replace(/[^/]*$/, ''));
  } } catch (e2) {}
  return '';
}
function GW_SR_Path() { var d = GW_SR_Dir(); return d ? d + 'gw_redhead.json' : ''; }
function GW_SR_Default() {
  return { name:'下行文', type:'参考模板', organ:'某某市人民政府', organHead:'某某市人民政府', organ2:'', organ2Size:48, docNo:'某府发〔2026〕8号', copyNo:'', secrecy:'无', urgent:'无',
    organFont:'方正小标宋简体', organSize:48, organBold:false, organColor:'red', organScale:100, organSpacing:0,
    organBefore:70, organAfter:22, organLine:48,
    docNoFont:'仿宋_GB2312', docNoSize:16, docNoBefore:42, docNoAfter:8, docNoLine:28,
    redLine:true, redLineWeight:3, redLineColor:'red', redLineWidthPct:100, blankBeforeTitle:2,
    imprintOn:true, imprintFont:'仿宋_GB2312', imprintSize:14,
    cc:'抄送：张三的单位，李四的单位，王二的单位。', issueOrgan:'某某市人民政府办公室',
    issueDate:'2026年12月5日印发', romanDigits:false };
}
function GW_SR_Color(c) {
  var s = String(c == null ? 'red' : c).toLowerCase();
  return (s === 'black' || s === '黑色') ? 0 : 255;   // wdColorBlack=0 / wdColorRed=255(BGR)
}
function GW_SR_Read() {
  // 最高优先级：弹窗通过 opener 传来的内存配置（不依赖文件写入）
  if (GW_RH_MEM && GW_RH_MEM.templates && GW_RH_MEM.templates.length) return GW_RH_MEM;
  var app = GW_GetApp();
  if (app && app.FileSystem) {
    // 关键：WPS FileSystem.readFileString 只接受纯文件名，带路径分隔符会抛错。
    // 纯文件名放第一位（FileSystem 自带固定工作目录，弹窗写/引擎读指向同一处）。
    var paths = ['gw_redhead.json'];
    var p0 = GW_SR_Path(); if (p0) paths.push(p0);
    paths.push('C:/Users/admin/AppData/Roaming/Kingsoft/wps/jsaddons/gw_gongwen_1.0.0/gw_redhead.json');
    var rmethods = ['readFileString', 'readTextFile', 'readFileAsText'].concat(['readFileString', 'readTextFile']);
    for (var pi = 0; pi < paths.length; pi++) {
      for (var ri = 0; ri < rmethods.length; ri++) {
        try {
          if (typeof app.FileSystem[rmethods[ri]] !== 'function') continue;
          var t = app.FileSystem[rmethods[ri]](paths[pi]);
          if (t) { var o = JSON.parse(t); if (o && o.templates && o.templates.length) return o; }
        } catch (e) {}
      }
    }
  }
  try { var ls = window.localStorage && window.localStorage.getItem(GW_SR_LS); if (ls) {
    var o2 = JSON.parse(ls); if (o2 && o2.templates && o2.templates.length) return o2;
  } } catch (e3) {}
  var d = GW_SR_Default(), u = GW_SR_Default(); u.name = '上行文'; u.docNo = '某府呈〔2026〕12号';
  var b = GW_SR_Default(); b.name = '便函'; b.organ = '某某市人民政府办公室'; b.docNo = '某府办函〔2026〕5号'; b.imprintOn = false;
  return { version:1, current:'下行文', templates:[d, u, b] };
}
function GW_CurrentRedhead() {
  var st = GW_SR_Read();
  for (var i = 0; i < st.templates.length; i++) if (st.templates[i].name === st.current) return st.templates[i];
  return st.templates[0];
}
// 文种 → 版心（厘米）：依据 16 个 dotx 实测，14 个文种国标，会议纪要特殊（左右 2.7 / 页眉 3.7）
function GW_SR_MarginsByType(type) {
  var national = { top:3.7, bottom:3.5, left:2.8, right:2.6, header:1.5, footer:2.8 };
  if (type === '会议纪要') return { top:3.7, bottom:3.5, left:2.7, right:2.7, header:3.7, footer:2.8 };
  return national;
}
function GW_SR_Cm2Pt(app, cm) {
  try { if (app && typeof app.CentimetersToPoints === 'function') return app.CentimetersToPoints(cm); } catch (e) {}
  return cm * 28.35;
}
// 按"模板类型"套用对应文种的版心（页边距/页眉距），不动正文内容。
// 参考模板/原件模板/空：不套版心（保持文档原样）。
function GW_SR_ApplyTemplatePage(doc, type) {
  if (!type || type === '参考模板' || type === '原件模板') return false;
  var app = GW_GetApp();
  var m = GW_SR_MarginsByType(type);
  var secs = doc.Sections;
  for (var i = 1; i <= secs.Count; i++) {
    var ps = secs.Item(i).PageSetup;
    try { ps.TopMargin    = GW_SR_Cm2Pt(app, m.top); }    catch (e) {}
    try { ps.BottomMargin = GW_SR_Cm2Pt(app, m.bottom); } catch (e) {}
    try { ps.LeftMargin   = GW_SR_Cm2Pt(app, m.left); }   catch (e) {}
    try { ps.RightMargin  = GW_SR_Cm2Pt(app, m.right); }  catch (e) {}
    try { ps.HeaderDistance = GW_SR_Cm2Pt(app, m.header); } catch (e) {}
  }
  return true;
}
function GW_SR_InsertStart(doc, text) {
  var rng = doc.Range(0, 0); rng.Text = text + '\r'; return doc.Paragraphs.Item(1);
}
function GW_SR_Append(doc, text) {
  var r = doc.Range(doc.Content.End - 1, doc.Content.End - 1); r.Text = '\r' + text;
  return doc.Paragraphs.Item(doc.Paragraphs.Count - 1);
}
function GW_SR_RedLine(para, t) {
  try {
    var b = para.Format.Borders; b.Enable(true);
    var bot = b.Item(-3); bot.LineStyle = 1; bot.LineWidth = t.redLineWeight || 3; bot.Color = GW_SR_Color(t.redLineColor);
  } catch (e) {
    try { para.Range.Text = '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━';
          para.Range.Font.Color = 255; para.Range.Font.Size = 10; } catch (e2) {}
  }
}
function GW_SR_Organ(para, t, overrideSize) {
  var r = para.Range, pf = para.Format;
  try { r.Font.NameFarEast = t.organFont || '方正小标宋简体'; } catch (e) {}
  try { r.Font.Size = overrideSize || t.organSize || 48; } catch (e) {}
  try { r.Font.Bold = t.organBold ? -1 : 0; } catch (e) {}
  try { r.Font.Color = GW_SR_Color(t.organColor); } catch (e) {}
  try { r.Font.Scaling = t.organScale || 100; } catch (e) {}
  try { r.Font.Spacing = t.organSpacing || 0; } catch (e) {}
  try { pf.Alignment = 1; } catch (e) {}                       // 居中
  try { pf.SpaceBefore = t.organBefore || 70; } catch (e) {}
  try { pf.SpaceAfter = t.organAfter || 22; } catch (e) {}
  try { pf.LineSpacingRule = 4; pf.LineSpacing = t.organLine || 48; } catch (e) {}  // 固定行距
}
function GW_SR_DocNo(para, t) {
  var r = para.Range, pf = para.Format;
  try { r.Font.NameFarEast = t.docNoFont || '仿宋_GB2312'; } catch (e) {}
  try { r.Font.Size = t.docNoSize || 16; } catch (e) {}
  try { pf.Alignment = 1; } catch (e) {}
  try { pf.SpaceBefore = t.docNoBefore || 42; } catch (e) {}
  try { pf.SpaceAfter = t.docNoAfter || 8; } catch (e) {}
  try { pf.LineSpacingRule = 4; pf.LineSpacing = t.docNoLine || 28; } catch (e) {}
}
function GW_SR_Imprint(para, t) {
  var r = para.Range, pf = para.Format;
  try { r.Font.NameFarEast = t.imprintFont || '仿宋_GB2312'; } catch (e) {}
  try { r.Font.Size = t.imprintSize || 14; } catch (e) {}
  try { pf.LineSpacingRule = 4; pf.LineSpacing = 28; } catch (e) {}
}
// ============================================================
// v8：模板红头移植——直接把所选文种 dotx 的红头区（带完整格式：字号/颜色/字距/红线边框）
// 复制到当前文档开头，只替换占位文字，正文保持不变。这样红头 100% 还原模板，
// 彻底解决"代码重画"导致的字被拉散/字号不对/红线变虚线等问题。
// 任何一步失败则降级到原重画逻辑（GW_ApplyRedhead 后半段）。
// ============================================================
var GW_SR_LAST_ERR = '';
function GW_SR_TplPaths(type) {
  var dir = '';
  try { if (typeof GW_SR_Dir === 'function') dir = GW_SR_Dir(); } catch (e) {}
  var p = [];
  function add(x) { if (x && p.indexOf(x) < 0) p.push(x); }
  if (dir) add(dir + 'templates/' + type + '.dotx');
  add('C:/Users/admin/AppData/Roaming/Kingsoft/wps/jsaddons/gw_gongwen_1.0.0/templates/' + type + '.dotx');
  return p;
}
// 替换某段文字但保留段标记（避免整段 Range.Text 赋值破坏格式/合并段落）
function GW_SR_SetParaText(para, text) {
  try {
    var r = para.Range, end = r.End - 1;
    if (end <= r.Start) { r.Text = text; return true; }
    r.Document.Range(r.Start, end).Text = text;
    return true;
  } catch (e) {
    try { para.Range.Text = text; return true; } catch (e2) { return false; }
  }
}
function GW_SR_NormCmp(s) { return String(s == null ? '' : s).replace(/[\s　·、,，.。]/g, ''); }
// 在模板红头区里按"角色"替换占位文字：第一红色大字=发文机关，第二红色大字=文种标识，含〔〕号=发文字号。
// v12：决定.dotx 这类联合发文模板红色大字段有多行（共青团省委/省教育厅/省少工委）。
// 若 organHead 已包含该行名称（用户从预设带入的合并串），就保留模板原行，不再把三个机关名塞进第一段导致折行。
function GW_SR_ReplaceHeadPlaceholders(tplDoc, endPara, t) {
  var paras = tplDoc.Paragraphs, redCount = 0;
  var organSet = t.organHead || t.organ || '';
  var organCmp = GW_SR_NormCmp(organSet);
  var kindSet = t.organ2 || '';
  var kindCmp = GW_SR_NormCmp(kindSet);
  for (var i = 1; i < endPara; i++) {
    var p = paras.Item(i);
    var txt = String(p.Range.Text || '').replace(/[\r\n\x07]/g, '').trim();
    var sz = 0, col = 0;
    try { sz = p.Range.Font.Size; } catch (e) {}
    try { col = p.Range.Font.Color; } catch (e) {}
    if (!txt) continue;
    var pCmp = GW_SR_NormCmp(txt);
    if (/〔|\[/.test(txt) && /号/.test(txt)) { if (t.docNo) GW_SR_SetParaText(p, t.docNo); }
    else if (col === 255 || sz >= 26) {
      redCount++;
      if (redCount === 1 && organSet) {
        if (!(organCmp && pCmp && organCmp.indexOf(pCmp) >= 0)) GW_SR_SetParaText(p, organSet);
      } else if (redCount >= 2 && kindSet) {
        if (!(kindCmp && pCmp && (kindCmp.indexOf(pCmp) >= 0 || pCmp.indexOf(kindCmp) >= 0))) GW_SR_SetParaText(p, kindSet);
      }
      // 第三行及以后：无 organ2 时保留模板原机关名，避免合并串折行
    }
  }
}
// 在 Shape 文本框内查找替换文字（用 Find 保留原字体/字号/颜色格式；直接赋 Text 会丢格式）
function GW_SR_ShapeFindReplace(shp, findText, replText) {
  try {
    var tr = shp.TextFrame.TextRange;
    var f = tr.Find;
    // Execute(FindText,MatchCase,MatchWholeWord,MatchWildcards,MatchSoundsLike,MatchAllWordForms,Forward,Wrap,Format,ReplaceWith,Replace)
    // wdReplaceAll=2；Wrap=1(wdFindContinue)
    if (typeof f.Execute === 'function') {
      try { f.Execute(findText, false, false, false, false, false, true, 1, false, replText, 2); return true; }
      catch (e1) { /* 某些版本参数不同，降级 */ }
      try { f.Text = findText; f.Replacement.Text = replText; f.Execute(undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined, 2); return true; }
      catch (e2) {}
    }
    // 最后降级：直接赋值（会丢格式，但至少文字对）
    tr.Text = replText;
    return true;
  } catch (e) { return false; }
}
// 替换模板红头文本框(Shape)里的占位文字。会议纪要等模板机关名/文种标识是浮动文本框，
// 不在 Paragraphs 里，需单独处理。按"红色大字=机关名、含纪要/文件字样的第二行=文种标识"匹配。
function GW_SR_ReplaceShapeHeads(tplDoc, t) {
  try {
    var organSet = t.organHead || t.organ || '';
    var kindSet = t.organ2 || '';
    var cnt = tplDoc.Shapes.Count;
    for (var i = 1; i <= cnt; i++) {
      var shp = tplDoc.Shapes.Item(i), txt = '';
      try { txt = String(shp.TextFrame.TextRange.Text || '').replace(/[\r\n\x07]/g, '').trim(); } catch (e) { continue; }
      if (!txt) continue;
      var compact = txt.replace(/[\s　]/g, '');
      // 机关名占位：含"人民政府/委员会/办公室/省政府/国务院"等
      if (/人民政府|委员会|办公室|省政府|国务院/.test(compact)) {
        if (organSet && organSet !== txt) GW_SR_ShapeFindReplace(shp, txt, organSet);
      }
      // 文种标识占位：含"会议纪要/文件/公报/通报/请示/批复"等，或第二组红色大字
      else if (/会议纪要|委员会文件|文件$|公报|通报|通告|请示|批复|议案|意见/.test(compact)) {
        if (kindSet && kindSet !== txt) GW_SR_ShapeFindReplace(shp, txt, kindSet);
      }
    }
  } catch (e) {}
}
// 找模板里第一个"标题段"（约22磅、非红色、有文字）——它之前即红头区
function GW_SR_FindTitlePara(doc) {
  var paras = doc.Paragraphs;
  for (var i = 1; i <= paras.Count; i++) {
    var p = paras.Item(i);
    var txt = String(p.Range.Text || '').replace(/[\r\n\x07]/g, '').trim();
    if (!txt) continue;
    var sz = 0, col = 0;
    try { sz = p.Range.Font.Size; } catch (e) {}
    try { col = p.Range.Font.Color; } catch (e) {}
    if (sz >= 20 && sz <= 24 && col !== 255) return i;
  }
  return 0;
}
// 判断当前文档开头已有红头段数（0=无）——用于套红前清掉旧红头。
// v12：决定.dotx 这类联合发文红头是普通红色段落，字号42；WPSJS 下 Font.Color 可能不是255。
// 因此判定放宽为“红色 或 字号>=26 或 文字命中当前模板机关名”，不再强制 col===255 && sz>=26。
function GW_SR_OldHeadEnd(doc, t) {
  var end = 0, seenBig = false, tokens = [];
  function addTok(s) { s = GW_SR_NormCmp(s); if (s && tokens.indexOf(s) < 0) tokens.push(s); }
  if (t) { addTok(t.organHead); addTok(t.organ); addTok(t.organ2); }
  for (var i = 1; i <= Math.min(doc.Paragraphs.Count, 30); i++) {
    var p = doc.Paragraphs.Item(i);
    var txt = String(p.Range.Text || '').replace(/[\r\n\x07]/g, '').trim();
    var col = 0, sz = 0;
    try { col = p.Range.Font.Color; } catch (e) {}
    try { sz = p.Range.Font.Size; } catch (e2) {}
    var pCmp = GW_SR_NormCmp(txt);
    var tokenHit = false;
    for (var k = 0; k < tokens.length; k++) {
      if (pCmp && tokens[k].indexOf(pCmp) >= 0) { tokenHit = true; break; }
    }
    // 红色大字（字号>=26 或颜色为红）或机关名命中：视为旧红头行
    if (((col === 255 || sz >= 26 || tokenHit) && txt)) { seenBig = true; end = i; continue; }
    if (/〔|\[/.test(txt) && /号/.test(txt)) { seenBig = true; end = i; continue; } // 发文字号
    if (/^(份号|秘密|机密|绝密|特急|加急)/.test(txt)) { seenBig = true; end = i; continue; }
    if (!txt) { end = i; continue; }   // 空段：先记为候选，继续往后扫
    break;                              // 遇到有文字但非红头特征＝正文，停止
  }
  return end;
}
// 删除文档开头已有红头区（在套红主入口统一调用，模板移植/降级重画两条路径都先清理，避免叠加）
// v12：WPSJS 下 Range.Delete() 可能静默不生效，失败时降级 Range.Text=''。
function GW_SR_ClearOldHead(doc, t) {
  try {
    var end = GW_SR_OldHeadEnd(doc, t);
    if (end > 0) {
      var r = doc.Range(doc.Paragraphs.Item(1).Range.Start, doc.Paragraphs.Item(end).Range.End);
      GW_SR_DeleteDocRange(doc, r);
    }
    return end;
  } catch (e) { return 0; }
}
function GW_SR_DeleteDocRange(doc, r) {
  try { r.Delete(); return true; } catch (e) {}
  try { r.Text = ''; return true; } catch (e2) {}
  return false;
}
// 清理文末旧版记（抄送/制发机关/印发日期连续段，避免重复套红产生多份版记）
function GW_SR_ClearOldImprint(doc, t) {
  try {
    var vals = [t.cc, t.issueOrgan, t.issueDate], keys = ['抄送', '印发'];
    var n = doc.Paragraphs.Count, start = 0;
    for (var i = n; i >= Math.max(1, n - 8); i--) {
      var txt = String(doc.Paragraphs.Item(i).Range.Text || '').replace(/[\r\n\x07]/g, '').trim();
      var yes = false;
      for (var k = 0; k < vals.length; k++) if (vals[k] && txt === vals[k]) yes = true;
      if (/^抄送/.test(txt) || /印发$/.test(txt) || /(办公室|人民政府|委员会)$/.test(txt)) yes = true;
      if (yes) start = i;
      else if (!txt) { /* 版记间空段跳过 */ }
      else break;
    }
    if (start > 0) doc.Range(doc.Paragraphs.Item(start).Range.Start, doc.Content.End - 1).Delete();
    return start;
  } catch (e) { return 0; }
}
// 清理旧红头文本框（Shape）：会议纪要等模板的红头是浮动 WordArt(Shape type 17)。
// v11：真机截图里右侧选择窗格出现两组 WordArt 10/11，说明旧红头文本框没有被删掉。
// 之前只按文本框文字匹配关键词，WPSJS 下可能读不到 TextFrame.TextRange.Text，导致漏删。
// 现在改为“WordArt 类型/名称优先，文字兜底”：红头必然是艺术字/文本Effect，
// 因此按类型或名称清掉所有旧 WordArt；线条(Type 9)、图片等非文字图形保留。
function GW_SR_IsRedheadShape(shp, t) {
  var typ = -1, name = '', txt = '';
  try { typ = parseInt(shp.Type, 10); } catch (eT) {}
  try { name = String(shp.Name || ''); } catch (eN) {}
  function norm(s) { return String(s || '').replace(/[\s　]/g, ''); }
  try { txt = norm(shp.TextFrame.TextRange.Text); } catch (eX) {}
  // WordArt/艺术字：直接判定为红头文本框（模板红头就是这种对象）
  if (typ === 17) return true;
  if (/^(WordArt|艺术字)/i.test(name)) return true;
  // 文字兜底：普通文本框里若出现机关名/文种标识，也视为旧红头
  if (txt) {
    var tokens = ['人民政府', '会议纪要', '委员会文件', '办公室文件', '委员会', '省政府', '国务院'];
    if (t) {
      if (t.organHead) tokens.push(t.organHead);
      if (t.organ) tokens.push(t.organ);
      if (t.organ2) tokens.push(t.organ2);
    }
    for (var k = 0; k < tokens.length; k++) {
      if (txt.indexOf(norm(tokens[k])) >= 0) return true;
    }
  }
  return false;
}
function GW_SR_ClearRedheadShapes(doc, t) {
  var n = 0;
  try {
    var cnt = doc.Shapes.Count;
    for (var i = cnt; i >= 1; i--) {
      var shp = doc.Shapes.Item(i);
      if (GW_SR_IsRedheadShape(shp, t)) { try { shp.Delete(); n++; } catch (eD) {} }
    }
  } catch (e) {}
  return n;
}
// 主入口：返回 true=模板移植成功（调用方直接 return）；false=降级重画
function GW_SR_ApplyFromTemplate(app, doc, t) {
  var type = t.type || '';
  if (!type || type === '参考模板' || type === '原件模板' || type === '国标通用') return false;
  var paths = GW_SR_TplPaths(type), tplDoc = null;
  for (var i = 0; i < paths.length; i++) {
    try { tplDoc = app.Documents.Open(paths[i], false, true); if (tplDoc) break; } catch (e) {}
  }
  if (!tplDoc) { GW_SR_LAST_ERR = '模板打不开：' + paths.join(' | '); return false; }
  try {
    var endPara = GW_SR_FindTitlePara(tplDoc);
    if (!endPara || endPara < 2) { GW_SR_LAST_ERR = '模板未找到标题段'; return false; }
    GW_SR_ReplaceHeadPlaceholders(tplDoc, endPara, t);
    GW_SR_ReplaceShapeHeads(tplDoc, t);  // 红头大字在文本框(Shape)里，替换机关名/文种标识占位符
    var ps = tplDoc.Paragraphs;
    var headRange = tplDoc.Range(ps.Item(1).Range.Start, ps.Item(endPara - 1).Range.End);
    var fmt = headRange.FormattedText;
    if (!fmt) { GW_SR_LAST_ERR = 'FormattedText 不可用'; return false; }
    var oldEnd = GW_SR_OldHeadEnd(doc, t);
    if (oldEnd > 0) {
      GW_SR_DeleteDocRange(doc, doc.Range(doc.Paragraphs.Item(1).Range.Start, doc.Paragraphs.Item(oldEnd).Range.End));
    }
    doc.Range(0, 0).FormattedText = fmt;
    if (t.imprintOn) {
      if (t.cc) GW_SR_Append(doc, t.cc);
      if (t.issueOrgan) GW_SR_Append(doc, t.issueOrgan);
      if (t.issueDate) GW_SR_Append(doc, t.issueDate);
    }
    return true;
  } catch (e) {
    GW_SR_LAST_ERR = (e && e.message) ? e.message : String(e);
    return false;
  } finally {
    try { tplDoc.Close(false); } catch (eC) {}
  }
}
function GW_ApplyRedhead() {
  var app = GW_GetApp();
  var doc = (typeof GW_GetDoc === 'function') ? GW_GetDoc() : (app ? app.ActiveDocument : null);
  if (!app || !doc) { alert('请先打开要套红的公文文档。'); return; }
  var t = GW_CurrentRedhead();
  if (!t) { alert('没有可用的套红模板，请先在「套红设置」里新增。'); return; }
  // v9修复：先清理开头旧红头 + 文末旧版记（两条路径统一，重复点击只会重套一次，不再叠加成两个红头）
  var cleared = 0;
  try {
    cleared = GW_SR_ClearOldHead(doc, t);
    GW_SR_ClearOldImprint(doc, t);
    GW_SR_ClearRedheadShapes(doc, t);  // 关键：会议纪要等模板红头是文本框(Shape)，不清会越套越多
  } catch (eC) {}
  // 先按"模板类型"套用对应文种的版心（页边距/页眉距），正文内容不变
  try { GW_SR_ApplyTemplatePage(doc, t.type); } catch (ePg) {}
  // v8：优先走"模板红头移植"——把所选文种 dotx 的红头区带格式复制进来，100%还原模板效果
  try {
    if (GW_SR_ApplyFromTemplate(app, doc, t)) {
      alert('已按「' + t.type + '」模板套红：红头直接取自模板，正文保持不变。');
      return;
    }
  } catch (eTpl) { GW_SR_LAST_ERR = (eTpl && eTpl.message) ? eTpl.message : String(eTpl); }
  // 模板移植失败 → 降级到下面的"代码重画"红头逻辑
  try {
    if (t.imprintOn) {
      if (t.cc) GW_SR_Append(doc, t.cc);
      if (t.issueOrgan) GW_SR_Append(doc, t.issueOrgan);
      if (t.issueDate) GW_SR_Append(doc, t.issueDate);
      var n = doc.Paragraphs.Count;
      for (var i = Math.max(1, n - 2); i <= n; i++) { try { GW_SR_Imprint(doc.Paragraphs.Item(i), t); } catch (e2) {} }
    }
    var blank = Math.max(0, parseInt(t.blankBeforeTitle, 10) || 0);
    for (var b = 0; b < blank; b++) GW_SR_InsertStart(doc, '');
    if (t.redLine !== false) { var pL = GW_SR_InsertStart(doc, ''); GW_SR_RedLine(pL, t); }
    var pNo = GW_SR_InsertStart(doc, t.docNo || ''); GW_SR_DocNo(pNo, t);
    // 文种标识大字（如"专 题 会 议 纪 要"）——插在机关名之后、发文字号之前
    if (t.organ2) { var p2 = GW_SR_InsertStart(doc, t.organ2); GW_SR_Organ(p2, t, t.organ2Size); }
    // 红头机关名：优先 organHead，回退 organ（向后兼容旧模板）
    var pOrg = GW_SR_InsertStart(doc, t.organHead || t.organ || ''); GW_SR_Organ(pOrg, t);
    if (t.urgent && t.urgent !== '无') GW_SR_InsertStart(doc, t.urgent);
    if (t.secrecy && t.secrecy !== '无') GW_SR_InsertStart(doc, t.secrecy);
    if (t.copyNo) GW_SR_InsertStart(doc, '份号 ' + t.copyNo);
    // 提示走了降级重画（模板移植未成功），便于定位
    if (t.type && t.type !== '参考模板' && t.type !== '原件模板' && t.type !== '国标通用') {
      alert('提示：模板「' + t.type + '」红头移植未成功，已用代码重画（效果可能与模板有差异）。\n原因：' + (GW_SR_LAST_ERR || '未知') + '\n请把此信息截图发我。');
    }
  } catch (e) { alert('一键套红出错：' + (e && e.message ? e.message : e)); }
}

// —— 供套红设置弹窗通过 window.opener 调用：弹窗若拿不到 Application，委托主加载项写文件 ——
// 返回 'OK:<path>' 表示写入并回读成功；否则返回错误信息字符串。
function GW_ReceiveRedhead(json) {
  try {
    // ① 核心：直接存进内存——套红引擎 GW_SR_Read 会优先读它，确定生效、不依赖任何文件权限
    var obj = JSON.parse(json);
    if (!obj || !obj.templates || !obj.templates.length) return 'ERR: 配置格式无效';
    GW_RH_MEM = obj;
    // ② 附带：尝试写文件供重启后保留（写不进也不影响本次生效）
    var extra = '';
    try {
      var app = GW_GetApp();
      if (app && app.FileSystem) {
        // FileSystem 只接受纯文件名，不能带 "/" 或 "\"（真机报错确认）
        var path = 'gw_redhead.json';
        var wm = ['writeFileString', 'writeTextFile', 'writeFileAsText', 'WriteFileString'];
        for (var i = 0; i < wm.length; i++) {
          if (typeof app.FileSystem[wm[i]] !== 'function') continue;
          try { app.FileSystem[wm[i]](path, json); extra = '（已写文件 ' + wm[i] + '）'; break; } catch (e) {}
        }
      }
    } catch (efs) {}
    return 'OK:已载入内存' + extra;
  } catch (e3) { return 'ERR: ' + (e3.message || e3); }
}
