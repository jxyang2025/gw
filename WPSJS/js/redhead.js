/* ============================================================
 * redhead.js —— 一键套红引擎（模仿思享"一键套红"）
 * 在文档开头插入红头区：份号/密级/紧急 → 发文机关（红头大字）
 *   → 发文字号 → 红色分隔线 → 留空行；文末插入版记。
 * 参数来自当前套红模板 gw_redhead.json（思享式模板管理可改）。
 * 全程 try/catch，静默完成，失败才简要提示。
 * ============================================================ */

// —— 颜色：思享 UI 用中文"红色/黑色"，这里转 JSAPI 常量 ——
function GW_RedColorVal(c) {
  var s = String(c == null ? 'red' : c).toLowerCase();
  if (s === 'black' || s === '黑色' || s === '0') return wdColorBlack;
  return wdColorRed;   // Word/WPS BGR：红 = 255
}

// —— 在文档最前面插入一段，返回该段落对象 ——
function GW_RhInsertStart(doc, text) {
  var rng = doc.Range(0, 0);
  rng.Text = text + '\r';
  return doc.Paragraphs.Item(1);
}

// —— 在文档末尾追加一段 ——
function GW_RhAppend(doc, text) {
  var r = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
  r.Text = '\r' + text;
  return doc.Paragraphs.Item(doc.Paragraphs.Count - 1);
}

// —— 段落画下边框（红色分隔线）——
function GW_RhRedLine(para, t) {
  try {
    var borders = para.Format.Borders;
    borders.Enable(true);
    var bottom = borders.Item(-3);   // wdBorderBottom
    bottom.LineStyle = 1;            // wdLineStyleSingle
    bottom.LineWidth = t.redLineWeight || 3;
    bottom.Color = GW_RedColorVal(t.redLineColor);
  } catch (e) {
    // 边框 API 不可用 → 降级为红色全角横线字符
    try {
      para.Range.Text = '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━';
      para.Range.Font.Color = wdColorRed;
      para.Range.Font.Size = 10;
    } catch (e2) { /* 忽略 */ }
  }
}

// —— 发文机关（红头大字）——
function GW_RhFormatOrgan(para, t) {
  var r = para.Range, pf = para.Format;
  try { r.Font.NameFarEast = t.organFont || '方正小标宋简体'; } catch (e) {}
  try { r.Font.Size = t.organSize || 48; } catch (e) {}
  try { r.Font.Bold = (t.organBold ? msoTrue : msoFalse); } catch (e) {}
  try { r.Font.Color = GW_RedColorVal(t.organColor); } catch (e) {}
  try { r.Font.Scaling = t.organScale || 100; } catch (e) {}
  try { r.Font.Spacing = t.organSpacing || 0; } catch (e) {}
  try { pf.Alignment = wdAlignParagraphCenter; } catch (e) {}
  try { pf.SpaceBefore = t.organBefore || 70; } catch (e) {}
  try { pf.SpaceAfter = t.organAfter || 22; } catch (e) {}
  try { pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = t.organLine || 48; } catch (e) {}
}

// —— 发文字号 ——
function GW_RhFormatDocNo(para, t) {
  var r = para.Range, pf = para.Format;
  try { r.Font.NameFarEast = GW_PickBodyFont(t.docNoFont); } catch (e) {}
  try { r.Font.Size = t.docNoSize || 16; } catch (e) {}
  try { pf.Alignment = wdAlignParagraphCenter; } catch (e) {}
  try { pf.SpaceBefore = t.docNoBefore || 42; } catch (e) {}
  try { pf.SpaceAfter = t.docNoAfter || 8; } catch (e) {}
  try { pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = t.docNoLine || 28; } catch (e) {}
}

// —— 版记段 ——
function GW_RhFormatImprint(para, t) {
  var r = para.Range, pf = para.Format;
  try { r.Font.NameFarEast = GW_PickBodyFont(t.imprintFont); } catch (e) {}
  try { r.Font.Size = t.imprintSize || 14; } catch (e) {}
  try { pf.LineSpacingRule = wdLineSpaceExactly; pf.LineSpacing = 28; } catch (e) {}
}

// —— 一键套红主函数 ——
function GW_ApplyRedhead() {
  var app = GW_GetApp();
  var doc = GW_GetDoc();
  if (!app || !doc) { alert('请先打开要套红的公文文档。'); return; }
  var t = GW_CurrentRedhead();
  if (!t) { alert('没有可用的套红模板，请先在「套红设置」里新增。'); return; }

  // 幂等：开头第一段已是发文机关文字则提示
  try {
    var first = GW_CleanText(doc.Paragraphs.Item(1).Range.Text);
    if (first === (t.organ || '')) {
      alert('本文档看起来已经套红过了。如需重来，请先删掉开头红头区。');
      return;
    }
  } catch (e0) { /* 忽略 */ }

  try {
    // ===== 1. 文末版记（先做，避免影响开头 Range 位置）=====
    if (t.imprintOn) {
      if (t.cc) GW_RhAppend(doc, t.cc);
      if (t.issueOrgan) GW_RhAppend(doc, t.issueOrgan);
      if (t.issueDate) GW_RhAppend(doc, t.issueDate);
      var n = doc.Paragraphs.Count;
      for (var i = Math.max(1, n - 2); i <= n; i++) {
        try { GW_RhFormatImprint(doc.Paragraphs.Item(i), t); } catch (e2) {}
      }
    }

    // ===== 2. 开头红头区（倒序插入：最后插的排最前）=====
    // 期望顺序（上→下）：份号/密级/紧急 → 发文机关 → 发文字号 → 红线 → 空行 → 正文
    var blank = Math.max(0, parseInt(t.blankBeforeTitle, 10) || 0);
    for (var b = 0; b < blank; b++) GW_RhInsertStart(doc, '');
    if (t.redLine !== false) {
      var pLine = GW_RhInsertStart(doc, '');
      GW_RhRedLine(pLine, t);
    }
    var pNo = GW_RhInsertStart(doc, t.docNo || '');
    GW_RhFormatDocNo(pNo, t);
    var pOrg = GW_RhInsertStart(doc, t.organ || '');
    GW_RhFormatOrgan(pOrg, t);
    if (t.urgent && t.urgent !== '无') GW_RhInsertStart(doc, t.urgent);
    if (t.secrecy && t.secrecy !== '无') GW_RhInsertStart(doc, t.secrecy);
    if (t.copyNo) GW_RhInsertStart(doc, '份号 ' + t.copyNo);
  } catch (e) {
    alert('一键套红出错：' + (e && e.message ? e.message : e));
  }
}
