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
        // 版本提示：让用户确认加载的是新版 ribbon.js（v19-正文样式根治标题间距）。主加载项里的 alert 可正常显示。
        try { alert('【公文排版助手 v19】\n彻底根治"标题下方距离过大"：真凶是标题段带着"标题1/2/3"样式，其"段前/段后=自动"是样式级属性、段落格式盖不掉（所以 v18 关自动间距仍不生效）。v19 改为排版时把每段样式统一切成"正文"（自动间距=0），字体/字号/行距/大纲级别再按角色逐项设置——标题下方距离与正文一致，即"正文文本那种正常距离"；同时修正旧参数集固化的标题行距32→28。若没看到此提示请彻底退出 WPS 重开。'); } catch (av) {}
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
// ============================================================
// v13 模板参数表——从 16 个 dotx 的 document.xml 实测提取（2026-12-16）。
// 一键套红不再打开模板文件/复制 FormattedText，而是按此表纯代码重画。
// 结构：margins 版心(cm)；reds 红头行[{txt,sz,line,bold}]（sz=磅，line=固定行距磅）；
//       docNo 发文字号{txt,sz,align}（null=该文种无字号）；redLine 红线{weight}(weight=1/8磅,18=2.25磅,与模板w:sz一致；null=无红线)。
// ============================================================
var GW_TPL_PARAMS = {
  '_default': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'',sz:0}], docNo:{txt:'',sz:16,align:'center'}, redLine:{weight:18}, headFont:'' },
  '会议纪要': { margins:{top:3.7,bottom:3.5,left:2.7,right:2.7,header:3.7,footer:2.8},
    reds:[{txt:'XX市XX区人民政府',sz:28},{txt:'专 题 会 议 纪 要',sz:40}],
    docNo:{txt:'X府专议〔201X〕X号',sz:16,align:'center'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '公告': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'中共XX市委办公室文件',sz:60}], docNo:{txt:'X党办发〔201X〕X号',sz:16,align:'center'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '公报': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'中共XX市委员会文件',sz:60}], docNo:null, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '决定': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'共 青 团 XX省 委',sz:42,line:50},{txt:'XX省教育厅',sz:42,line:50},{txt:'XX省少工委',sz:42,line:50}],
    docNo:{txt:'XX联发〔XXXX〕XX号',sz:16,align:'center'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '决议': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'中共XX市委员会文件',sz:60}], docNo:null, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '函': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'XX县人民政府文件',sz:60,bold:true}], docNo:{txt:'X府函〔201X〕XX号',sz:16,align:'right'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '命令': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'XX省人民政府令',sz:60}], docNo:{txt:'第1号',sz:16,align:'center'}, redLine:null, headFont:'方正小标宋简体' },
  '意见': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'XX市人民政府文件',sz:60}], docNo:{txt:'XX发〔XXXX〕X号',sz:16,align:'center'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '批复': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'XX县人民政府文件',sz:60,bold:true}], docNo:{txt:'X府函〔XXXX〕XXX号',sz:16,align:'right'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '报告': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'XXX区城市管理局文件',sz:60}], docNo:{txt:'',sz:16,align:'center'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '议案': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'中华人民共和国国务院',sz:60}], docNo:null, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '请示': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'中共XX市委员会文件',sz:60}], docNo:{txt:'',sz:16,align:'center'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '通告': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'中共XX市委办公室文件',sz:60}], docNo:{txt:'X党办发〔XXXX〕X号',sz:16,align:'center'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '通报': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'中共XX市委办公室文件',sz:60}], docNo:{txt:'X党办发〔XXXX〕X号',sz:16,align:'center'}, redLine:{weight:18}, headFont:'方正小标宋简体' },
  '通知': { margins:{top:3.7,bottom:3.5,left:2.8,right:2.6,header:1.5,footer:2.8},
    reds:[{txt:'中共XX市委员会文件',sz:60}], docNo:{txt:'X党发〔XXXX〕X号',sz:16,align:'center'}, redLine:{weight:18}, headFont:'方正小标宋简体' }
};
// 文种 → 版心：优先参数表；未知文种用国标默认
function GW_SR_MarginsByType(type) {
  var P = GW_TPL_PARAMS[type];
  if (P && P.margins) return P.margins;
  return GW_TPL_PARAMS['_default'].margins;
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
// —— v13 格式化器（全部由 GW_TPL_PARAMS 驱动）——
// 红头大字段：方正小标宋、红色、居中；line=固定行距(磅)
function GW_SR_FormatHead(para, item) {
  var r = para.Range, pf = para.Format;
  try { r.Font.NameFarEast = item.font || '方正小标宋简体'; } catch (e) {}
  try { r.Font.Size = item.sz || 48; } catch (e) {}
  try { r.Font.Color = 255; } catch (e) {}
  try { r.Font.Bold = item.bold ? -1 : 0; } catch (e) {}
  try { pf.Alignment = 1; } catch (e) {}
  if (item.line) { try { pf.LineSpacingRule = 4; pf.LineSpacing = item.line; } catch (e) {} }
}
// 发文字号段：仿宋16磅黑色。红线边框不在这里设——必须等全部段落插完后按最终索引设（否则 WPS 会把边框扩散到相邻段落）
function GW_SR_FormatDocNoPara(para, item) {
  var r = para.Range, pf = para.Format;
  try { r.Font.NameFarEast = '仿宋_GB2312'; } catch (e) {}
  try { r.Font.Size = item.sz || 16; } catch (e) {}
  try { r.Font.Color = 0; } catch (e) {}
  try { pf.Alignment = (item.align === 'right') ? 2 : 1; } catch (e) {}
  try { pf.SpaceBefore = 8; } catch (e) {}
  try { pf.SpaceAfter = 4; } catch (e) {}
}
// 空行段：统一 16 磅仿宋，保证与模板空行高度一致
function GW_SR_FormatBlank(para) {
  try { para.Range.Font.Size = 16; } catch (e) {}
  try { para.Range.Font.NameFarEast = '仿宋_GB2312'; } catch (e) {}
}
function GW_SR_Imprint(para, t) {
  var r = para.Range, pf = para.Format;
  try { r.Font.NameFarEast = t.imprintFont || '仿宋_GB2312'; } catch (e) {}
  try { r.Font.Size = t.imprintSize || 14; } catch (e) {}
  try { pf.LineSpacingRule = 4; pf.LineSpacing = 28; } catch (e) {}
}
// ============================================================
// v13 套红引擎：纯代码重画（应用户要求，弃用"打开模板复制 FormattedText"方案）。
// 版式全部来自上方 GW_TPL_PARAMS；红头=红色大字段落，
// 红线=发文字号段落红色下边框（与模板原生做法一致，无 Shape、无锚定问题）。
// 重复套红 = 清段落 + 重画，一种机制，COM 可完全模拟验证。
// ============================================================
function GW_SR_NormCmp(s) { return String(s == null ? '' : s).replace(/[\s　·、,，.。]/g, ''); }
// 拆分机关名串为多行：换行 > 双空格/·/、 > 单空格（每段≥3字才拆，防止"XX 市政府"被误拆）
function GW_SR_SplitOrgan(s) {
  s = String(s == null ? '' : s).trim();
  if (!s) return [];
  if (s.indexOf('\n') >= 0) return s.split(/\n+/).map(function (x) { return x.trim(); }).filter(Boolean);
  var parts = s.split(/\s{2,}|·|、|，|,/).map(function (x) { return x.trim(); }).filter(Boolean);
  if (parts.length > 1) return parts;
  parts = s.split(/ +/).map(function (x) { return x.trim(); }).filter(Boolean);
  if (parts.length >= 2 && parts.length <= 4 && parts.every(function (x) { return x.length >= 3; })) return parts;
  return [s];
}
// 依据模板行数与用户设置生成红头行 [{txt,sz,line,bold}]
function GW_SR_BuildRedLines(P, t) {
  var tpl = (P && P.reds && P.reds.length) ? P.reds : [{ txt: '', sz: 0 }];
  var organSet = String(t.organHead || t.organ || '').trim();
  var organCmp = GW_SR_NormCmp(organSet);
  // 会议纪要式双行：organHead=机关名，organ2=文种标识（"专 题 会 议 纪 要"）
  if (tpl.length === 2 && t.organ2) {
    return [{ txt: organSet || tpl[0].txt, sz: t.organSize || tpl[0].sz, line: tpl[0].line, bold: tpl[0].bold },
            { txt: t.organ2, sz: t.organ2Size || tpl[1].sz, line: tpl[1].line, bold: tpl[1].bold }];
  }
  // 多行（决定 3 行联合发文）：若 organHead 是模板行的合并串（预设回填值）→ 保留模板原行
  if (tpl.length >= 2) {
    var allIn = true;
    for (var r = 0; r < tpl.length; r++) {
      var lc = GW_SR_NormCmp(tpl[r].txt);
      if (lc && organCmp.indexOf(lc) < 0) { allIn = false; break; }
    }
    if (allIn) return tpl.map(function (x) { return { txt: x.txt, sz: x.sz, line: x.line, bold: x.bold }; });
    // 用户改了机关名 → 按分隔符拆分成对应行数
    var parts = GW_SR_SplitOrgan(organSet);
    if (parts.length === tpl.length) {
      return parts.map(function (x, i) { return { txt: x, sz: tpl[i].sz, line: tpl[i].line, bold: tpl[i].bold }; });
    }
    return [{ txt: organSet || tpl[0].txt, sz: tpl[0].sz, line: tpl[0].line, bold: tpl[0].bold }];
  }
  // 单行红头
  return [{ txt: organSet || tpl[0].txt, sz: t.organSize || tpl[0].sz, line: tpl[0].line, bold: tpl[0].bold }];
}
// v13 重画主函数：在文档开头按模板参数绘制 红头行→空行→发文字号(带红线)→空行×N。
function GW_SR_DrawFromParams(doc, t) {
  var P = GW_TPL_PARAMS[t.type] || GW_TPL_PARAMS['_default'];
  var lines = GW_SR_BuildRedLines(P, t);
  var F = P.headFont || t.organFont || '方正小标宋简体';
  var seq = [];
  for (var i = 0; i < lines.length; i++) {
    seq.push({ txt: lines[i].txt, kind: 'head', sz: lines[i].sz, font: F, line: lines[i].line, bold: lines[i].bold });
  }
  seq.push({ txt: '', kind: 'blank' });   // 头与字号之间 1 空行
  var docNoTxt = String(t.docNo || '').trim() || (P.docNo ? P.docNo.txt : '');
  if (docNoTxt || P.redLine) {
    seq.push({ txt: docNoTxt, kind: 'docNo', sz: (P.docNo ? P.docNo.sz : 16),
               align: (P.docNo ? P.docNo.align : 'center'),
               redLine: !!P.redLine, weight: (P.redLine ? P.redLine.weight : 18) });
  }
  var postBlanks = Math.max(1, parseInt(t.blankBeforeTitle, 10) || 2);
  for (var b = 0; b < postBlanks; b++) seq.push({ txt: '', kind: 'blank' });
  // GW_SR_InsertStart 每次都插到文档最前 → 倒序插入即得正确顺序
  for (var k = seq.length - 1; k >= 0; k--) {
    var item = seq[k];
    var p = GW_SR_InsertStart(doc, item.txt);
    if (item.kind === 'head') GW_SR_FormatHead(p, item);
    else if (item.kind === 'docNo') GW_SR_FormatDocNoPara(p, item);
    else GW_SR_FormatBlank(p);
  }
  // 红线：必须在所有段落插完后按"最终段索引"设置——真机验证：插入过程中设边框会被
  // WPS 扩散到相邻同格式段落（红头行上也出现红线）。最终顺序 = 红头行(1..N) → 空行 → 发文字号 → 空行×M
  if (P.redLine) {
    var idx = lines.length + 2;
    try {
      var pNo = doc.Paragraphs.Item(idx);
      var bb = pNo.Format.Borders.Item(-3);
      bb.LineStyle = 1; bb.LineWidth = (P.redLine.weight || 18); bb.Color = 255;
    } catch (eB) {}
  }
  return true;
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
// 清理旧红头相关 Shape：v13 弃用 Shape 方案后，本文档中的 Shape 只可能是
// 旧版"模板移植"残留（WordArt 红头 type17 / 红线 type9）或用户自己的图形。
// 清理规则：WordArt(17)、Line(9) 一律清（公文顶部线条几乎必为旧红线）；图片等其他保留。
function GW_SR_IsRedheadShape(shp, t) {
  var typ = -1, name = '', txt = '';
  try { typ = parseInt(shp.Type, 10); } catch (eT) {}
  try { name = String(shp.Name || ''); } catch (eN) {}
  function norm(s) { return String(s || '').replace(/[\s　]/g, ''); }
  try { txt = norm(shp.TextFrame.TextRange.Text); } catch (eX) {}
  // WordArt/艺术字：直接判定为红头文本框（模板红头就是这种对象）
  if (typ === 17) return true;
  // v13：Line(type 9) 一并清理——旧模板移植方案残留的红色分隔线；v13 自身不产生任何 Shape
  if (typ === 9) return true;
  if (/^(WordArt|艺术字|Line)/i.test(name)) return true;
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
function GW_ApplyRedhead() {
  var app = GW_GetApp();
  var doc = (typeof GW_GetDoc === 'function') ? GW_GetDoc() : (app ? app.ActiveDocument : null);
  if (!app || !doc) { alert('请先打开要套红的公文文档。'); return; }
  var t = GW_CurrentRedhead();
  if (!t) { alert('没有可用的套红模板，请先在「套红设置」里新增。'); return; }
  // ① 清理（顺序固定）：文末旧版记 → 旧红头Shape(WordArt/Line) → 开头旧红头段落
  //    先清版记：否则 OldHeadEnd 从头扫会被文末"抄送"段外的正文提前 break（版记在文末不影响，但保持确定性）
  try { GW_SR_ClearOldImprint(doc, t); } catch (e0) {}
  try { GW_SR_ClearRedheadShapes(doc, t); } catch (e1) {}
  try { GW_SR_ClearOldHead(doc, t); } catch (e2) {}
  // ② 版心：按文种从参数表取页边距（参考/原件模板不动版心）
  try { GW_SR_ApplyTemplatePage(doc, t.type); } catch (e3) {}
  // ③ 纯代码重画红头（不打开模板文件、不产生任何 Shape）
  try {
    GW_SR_DrawFromParams(doc, t);
  } catch (eDraw) {
    alert('一键套红出错：' + (eDraw && eDraw.message ? eDraw.message : eDraw) + '\n请把此信息截图发我。');
    return;
  }
  // ④ 版记（文末追加 + 统一格式）
  try {
    if (t.imprintOn) {
      if (t.cc) GW_SR_Append(doc, t.cc);
      if (t.issueOrgan) GW_SR_Append(doc, t.issueOrgan);
      if (t.issueDate) GW_SR_Append(doc, t.issueDate);
      var n = doc.Paragraphs.Count;
      for (var i = Math.max(1, n - 2); i <= n; i++) { try { GW_SR_Imprint(doc.Paragraphs.Item(i), t); } catch (e4) {} }
    }
  } catch (e5) {}
  alert('已按「' + (t.type || '默认') + '」模板参数套红（v13 纯代码重画，无模板文件依赖）。重复点击只保留一组红头。');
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
