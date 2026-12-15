/* ============================================================
 * format.js —— 公文排版引擎（WPS JSAPI 版）
 * 功能：全文排版 / 选中快排 / 格式校验 / 恢复黑色
 * 原则：全程 try/catch + finally，任何异常都不留蓝色标记。
 * ============================================================ */

// —— 字符是否全部属于中文数字池 ——
function GW_AllIn(s, pool) {
  if (!s || !s.length) return false;
  for (var i = 0; i < s.length; i++) {
    if (pool.indexOf(s.charAt(i)) < 0) return false;
  }
  return true;
}

// —— 带序号段落是否为"真标题"：短 且 无句号/分号 ——
function GW_IsHeadingText(s) {
  if (s.length > GW_RULES.headMaxLen) return false;
  for (var i = 0; i < GW_RULES.endMarks.length; i++) {
    if (s.indexOf(GW_RULES.endMarks.charAt(i)) >= 0) return false;
  }
  return true;
}

// —— 判定段落角色 ——
function GW_GetRole(para) {
  var s = GW_CleanText(para.Range.Text).trim();
  if (!s) return ROLE.EMPTY;
  var r = GW_RULES;

  // 一级标题：中文数字 + 、
  // 注意：VBA 的 InStr 从 1 计数，JS 的 indexOf 从 0 计数，
  // 故 VBA 的 i>1 对应 JS 的 i>0（序号前需有中文数字）。
  var i = s.indexOf(r.h1Sep);
  if (i > 0 && GW_AllIn(s.slice(0, i), r.cnPool) && GW_IsHeadingText(s)) {
    return ROLE.H1;
  }

  // 二级/四级标题：（一）/（1）
  // 同理：VBA 的 end>2 对应 JS 的 end>1（括号内需有内容）。
  if (r.parenL.indexOf(s.charAt(0)) >= 0) {
    var end = s.indexOf(r.parenRFull);
    if (end < 0) end = s.indexOf(r.parenRHalf);
    if (end > 1) {
      var inner = s.substring(1, end);
      if (GW_IsHeadingText(s)) {
        if (GW_AllIn(inner, r.cnPool)) return ROLE.H2;
        if (/^\d+$/.test(inner)) return ROLE.H4;
      }
    }
  }

  // 三级标题：1. / 1． / 1、
  if (/^\d/.test(s) && s.length > 1 && r.h3Seps.indexOf(s.charAt(1)) >= 0) {
    if (GW_IsHeadingText(s)) return ROLE.H3;
  }

  // 附件说明
  if (s.slice(0, r.attachKey.length) === r.attachKey) return ROLE.ATTACH;

  // 落款日期
  if (s.length <= r.headMaxLen && r.datePattern.test(s)) return ROLE.SIGN;

  // 主标题：居中且较短、无编号
  try {
    if (para.Format.Alignment === wdAlignParagraphCenter && s.length <= r.headMaxLen) {
      return ROLE.TITLE;
    }
  } catch (e) { /* 对齐读取失败则跳过 */ }

  return ROLE.BODY;
}

// —— 给一个 Range 套用字体 ——
function GW_SetFont(range, nameFarEast, size, bold, color) {
  var f = range.Font;
  f.NameFarEast = nameFarEast;
  f.Name = GW_CONFIG.fontAscii;
  f.NameAscii = GW_CONFIG.fontAscii;
  f.Size = size;
  if (bold != null) f.Bold = bold ? msoTrue : msoFalse;
  if (color != null) f.Color = color;
}

// —— 给一个段落套用角色格式 ——
function GW_ApplyRole(para, role) {
  var range = para.Range;
  var pf = para.Format;
  var c = GW_CONFIG;

  switch (role) {
    case ROLE.TITLE:
      GW_SetFont(range, c.fontTitle, c.sizeTitle, false, null);
      pf.Alignment = wdAlignParagraphCenter;
      pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = c.lineTitle;
      pf.FirstLineIndent = 0;
      break;
    case ROLE.H1:
      GW_SetFont(range, c.fontH1, c.sizeH1, false, null);
      pf.Alignment = wdAlignParagraphLeft;
      pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = c.lineBody;
      pf.FirstLineIndent = 0;
      break;
    case ROLE.H2:
      GW_SetFont(range, c.fontH2, c.sizeH2, false, null);
      pf.Alignment = wdAlignParagraphLeft;
      pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = c.lineBody;
      pf.FirstLineIndent = 0;
      break;
    case ROLE.H3:
      GW_SetFont(range, c.fontH3, c.sizeH3, true, null);
      pf.Alignment = wdAlignParagraphLeft;
      pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = c.lineBody;
      pf.FirstLineIndent = 0;
      break;
    case ROLE.H4:
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphLeft;
      pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = c.lineBody;
      pf.FirstLineIndent = 0;
      break;
    case ROLE.ATTACH:
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphLeft;
      pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = c.lineBody;
      pf.FirstLineIndent = 0;
      break;
    case ROLE.SIGN:
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphRight;
      pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = c.lineBody;
      pf.FirstLineIndent = 0;
      break;
    case ROLE.BODY:
    default:
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphJustify;
      pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = c.lineBody;
      try { pf.CharacterUnitFirstLineIndent = c.firstLineChars; }
      catch (e) { pf.FirstLineIndent = GW_Cm(GW_GetApp(), 0.74) * c.firstLineChars; }
      break;
  }
  try { pf.SpaceBefore = 0; pf.SpaceAfter = 0; } catch (e2) { /* 忽略 */ }
}

// —— 设置页面（每节）——
function GW_SetupPage(doc) {
  var app = GW_GetApp();
  var c = GW_CONFIG;
  var secs = doc.Sections;
  for (var i = 1; i <= secs.Count; i++) {
    var ps = secs.Item(i).PageSetup;
    ps.TopMargin    = GW_Cm(app, c.marginTop);
    ps.BottomMargin = GW_Cm(app, c.marginBottom);
    ps.LeftMargin   = GW_Cm(app, c.marginLeft);
    ps.RightMargin  = GW_Cm(app, c.marginRight);
  }
}

// ============================================================
// 功能 1：全文排版
// ============================================================
function GW_FormatAll() {
  GW_ClearErrors();
  var doc = GW_GetDoc();
  if (!doc) { alert('请先打开一篇 Word/WPS 文档。'); return; }
  var cnt = 0;
  try {
    GW_SetupPage(doc);
    var paras = doc.Paragraphs;
    for (var i = 1; i <= paras.Count; i++) {
      try {
        var para = paras.Item(i);
        var role = GW_GetRole(para);
        if (role === ROLE.EMPTY) continue;
        GW_ApplyRole(para, role);
        cnt++;
      } catch (e) { GW_LogError('第 ' + i + ' 段', e); }
    }
  } catch (e) { GW_LogError('全文排版', e); }
  finally {
    // 无论成败都恢复颜色，绝不留下蓝色标记
    try { doc.Content.Font.Color = wdColorAutomatic; } catch (e2) { /* 忽略 */ }
  }
  GW_Report('全文排版完成', cnt, doc);
}

// ============================================================
// 功能 2：选中快排
// ============================================================
function GW_QuickFormat() {
  GW_ClearErrors();
  var app = GW_GetApp();
  var doc = GW_GetDoc();
  if (!doc) { alert('请先打开一篇 Word/WPS 文档。'); return; }
  var sel = app.Selection;
  var start, end, cnt = 0;
  try {
    if (!sel || !sel.Range || (sel.Start === sel.End)) {
      alert('请先在文档中选中需要快排的段落，再运行本功能。');
      return;
    }
    start = sel.Start; end = sel.End;
    var paras = sel.Paragraphs;
    for (var i = 1; i <= paras.Count; i++) {
      try {
        var para = paras.Item(i);
        var role = GW_GetRole(para);
        if (role === ROLE.EMPTY) continue;
        GW_ApplyRole(para, role);
        cnt++;
      } catch (e) { GW_LogError('选中第 ' + i + ' 段', e); }
    }
  } catch (e) { GW_LogError('选中快排', e); }
  finally {
    if (start != null && end != null) {
      try { doc.Range(start, end).Font.Color = wdColorAutomatic; } catch (e2) { /* 忽略 */ }
    }
  }
  GW_Report('选中快排完成', cnt, doc);
}

// ============================================================
// 功能 3：格式校验（只读，生成报告文档）
// ============================================================
function GW_Check() {
  GW_ClearErrors();
  var app = GW_GetApp();
  var doc = GW_GetDoc();
  if (!doc) { alert('请先打开一篇 Word/WPS 文档。'); return; }
  var issues = [];
  var c = GW_CONFIG;
  try {
    // 页边距
    var ps = doc.PageSetup;
    var pairs = [
      ['上', ps.TopMargin,    c.marginTop],
      ['下', ps.BottomMargin, c.marginBottom],
      ['左', ps.LeftMargin,   c.marginLeft],
      ['右', ps.RightMargin,  c.marginRight]
    ];
    for (var m = 0; m < pairs.length; m++) {
      var cm = 0;
      try { cm = app.PointsToCentimeters(pairs[m][1]); }
      catch (e) { cm = pairs[m][1] / 28.35; }
      if (Math.abs(cm - pairs[m][2]) > 0.2) {
        issues.push('【页边距】' + pairs[m][0] + '边距 ' + cm.toFixed(2) + 'cm，国标应为 ' + pairs[m][2] + 'cm');
      }
    }

    // 逐段检查正文
    var paras = doc.Paragraphs;
    for (var i = 1; i <= paras.Count; i++) {
      var para = paras.Item(i);
      var t = GW_CleanText(para.Range.Text).trim();
      if (!t || t.length <= GW_RULES.bodyMinLen) continue;
      var role = GW_GetRole(para);
      if (role !== ROLE.BODY) continue;          // 标题/落款等不按正文查
      var f = para.Range.Font;
      if (f.NameFarEast !== c.fontBody) {
        issues.push('【字体】第 ' + i + ' 段正文为「' + f.NameFarEast + '」，应为「' + c.fontBody + '」');
      }
      if (Math.abs(f.Size - c.sizeBody) > 0.5) {
        issues.push('【字号】第 ' + i + ' 段正文为 ' + f.Size + ' 磅，应为 ' + c.sizeBody + ' 磅（三号）');
      }
      var pf = para.Format;
      if (pf.LineSpacingRule !== wdLineSpaceExactly || Math.abs(pf.LineSpacing - c.lineBody) > 0.5) {
        issues.push('【行距】第 ' + i + ' 段正文不是固定 ' + c.lineBody + ' 磅');
      }
      if (issues.length > 200) { issues.push('……问题过多，仅列出前 200 条……'); break; }
    }
  } catch (e) { GW_LogError('格式校验', e); }

  GW_ShowReport(issues);
}

// —— 报告结果：生成一份报告文档（弹窗可能被 WPS 拦截，文档最可靠）——
function GW_Report(title, cnt, doc) {
  var errs = GW_Errors();
  var lines = [
    title,
    '处理段落数：' + cnt,
    '跳过段落数：' + errs.length,
    '',
    '【环境诊断】',
    (typeof GW_DiagInfo === 'function' ? GW_DiagInfo() : '(诊断函数不可用)')
  ];
  if (errs.length) {
    lines.push('', '【错误明细】');
    for (var i = 0; i < Math.min(errs.length, 20); i++) lines.push('· ' + errs[i]);
    if (errs.length > 20) lines.push('……等共 ' + errs.length + ' 处');
  }
  lines.push('', '把本报告内容截图或复制反馈，便于定位问题。');
  GW_ShowReport(lines.join('\n'), title);
  // 同时尝试弹窗（若未被拦截用户可直接看到）
  alert(title + '，共处理 ' + cnt + ' 个段落' + (errs.length ? '，跳过 ' + errs.length + ' 处（详见报告文档）' : '') + '。');
}

// —— 生成报告文档（issues 可为字符串，或问题数组）——
function GW_ShowReport(issues, title) {
  var app = GW_GetApp();
  var text;
  if (typeof issues === 'string') {
    text = issues;
  } else {
    var lines = issues.length ? issues.slice() : ['未发现明显的格式问题（静态规则检查，仅供参考）。'];
    text = (title || '公文格式校验报告') + '\n生成时间：' + new Date().toLocaleString() +
           '\n检查项：页边距 / 正文字体 / 字号 / 行距\n\n' + lines.join('\n');
  }
  if (!app) { alert((title || '报告') + '\n\n' + text); return; }
  try {
    var report = app.Documents.Add();
    report.Content.Text = text;
    var f = report.Content.Font;
    f.NameFarEast = '仿宋_GB2312';
    f.Size = 12;
  } catch (e) {
    alert((title || '报告') + '\n\n' + text);
  }
}
