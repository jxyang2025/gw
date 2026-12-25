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

// —— 是否落款日期（支持"2026年12月15日""2026年10月"及中文数字日期）——
function GW_IsDate(s) {
  if (!s || s.length > GW_RULES.headMaxLen) return false;
  return GW_RULES.datePattern.test(s.trim());
}

// —— 是否带标题序号（一、/（一）/1.），用于排除误判大标题 ——
function GW_HasSeqPrefix(s) {
  var r = GW_RULES;
  var i = s.indexOf(r.h1Sep);
  if (i > 0 && GW_AllIn(s.slice(0, i), r.cnPool)) return true;
  if (r.parenL.indexOf(s.charAt(0)) >= 0) return true;
  if (/^\d/.test(s) && s.length > 1 && r.h3Seps.indexOf(s.charAt(1)) >= 0) return true;
  return false;
}

// —— 是否主送机关（抬头）：如"街道各办（所、中队、中心）、各社区：" ——
// 规则：以冒号结尾、短、无句号/分号、不是"……如下："这类正文引导句、不是附件说明、不带标题序号。
function GW_IsAddresseeText(s) {
  var r = GW_RULES;
  if (!s || s.length > (r.addresseeMaxLen || 60)) return false;
  if (!/[：:]$/.test(s)) return false;
  if (/[。；;！？!?]/.test(s)) return false;
  if (/(如下|以下|通知如下|通报如下|报告如下|请示如下|函告如下)[：:]$/.test(s)) return false;
  if (s.slice(0, r.attachKey.length) === r.attachKey) return false;
  if (GW_HasSeqPrefix(s)) return false;
  return true;
}

// —— 判定段落角色（isFirst：是否为文档首个非空段）——
function GW_GetRole(para, isFirst) {
  var s = GW_CleanText(para.Range.Text).trim();
  if (!s) return ROLE.EMPTY;
  var r = GW_RULES;

  // 落款日期（先判，避免"2026年10月"这类短日期被误当标题）
  if (GW_IsDate(s)) return ROLE.SIGN_DATE;

  // 主标题：
  //   ① 文档首个非空段：无序号、无句末标点、非主送机关、长度≤titleMaxLen → 大标题
  //      （真实公文标题常是"两端对齐+首行缩进"而非居中，不能只靠居中判断）
  //   ② 居中且较短（兼容多标题/文内标题）
  var titleLike = s.length <= r.titleMaxLen
      && !/[。；;]/.test(s)
      && !/[：:]$/.test(s)
      && !GW_HasSeqPrefix(s);
  if (titleLike) {
    if (isFirst) return ROLE.TITLE;
    var al = -1;
    try { al = para.Format.Alignment; } catch (e0) { /* 读不到对齐则跳过后备判断 */ }
    if (al === wdAlignParagraphCenter && s.length <= r.headMaxLen) return ROLE.TITLE;
  }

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

  return ROLE.BODY;
}

// ============================================================
// 上下文识别：段落角色数组（含落款署名）+ 落款软回车拆分
// ============================================================

// ============================================================
// 参数集（模板）应用：每次排版前把"当前模板"的参数合并进 GW_CONFIG
// 参数集由"参数设置"对话框管理（gw_profiles.json）
// ============================================================
var __gwProfileName = '';
function GW_ApplyCurrentProfile() {
  try {
    var p = (typeof GW_CurrentProfile === 'function') ? GW_CurrentProfile() : null;
    if (!p || !p.config) return;
    __gwProfileName = p.name || '';
    var c = p.config;
    var keys = ['marginTop', 'marginBottom', 'marginLeft', 'marginRight', 'headerCm', 'footerCm',
                'sizeTitle', 'sizeH1', 'sizeH2', 'sizeH3', 'sizeBody',
                'fontTitle', 'fontH1', 'fontH2', 'fontH3', 'fontBody', 'fontAddressee', 'fontAscii',
                'lineBody', 'lineTitle', 'firstLineChars'];
    for (var i = 0; i < keys.length; i++) {
      if (c[keys[i]] != null) GW_CONFIG[keys[i]] = c[keys[i]];
    }
    // v19 参数迁移：旧参数集固化了过时的标题行距 32 磅（v17 已把默认改为 28），
    // 会把新默认值覆盖回去，导致标题区依旧偏松。这里强制纠正为 28。
    if (GW_CONFIG.lineTitle > 28) GW_CONFIG.lineTitle = 28;
    // v22 字体迁移：旧参数集固化的"仿宋_GB2312"升级为"方正仿宋_GB2312"，
    // 排版时再由 GW_PickBodyFont 按本机字体回退到"仿宋"，避免旧值覆盖新默认。
    if (GW_CONFIG.fontBody === '仿宋_GB2312') GW_CONFIG.fontBody = '方正仿宋_GB2312';
    if (GW_CONFIG.fontH3 === '仿宋_GB2312') GW_CONFIG.fontH3 = '方正仿宋_GB2312';
    if (c.pageNumber) GW_CONFIG.pageNumber = c.pageNumber;
    if (c.modules) GW_CONFIG.modules = c.modules;
    if (c.fontTitleFallbacks && c.fontTitleFallbacks.length) GW_CONFIG.fontTitleFallbacks = c.fontTitleFallbacks;
    if (c.fontBodyFallbacks && c.fontBodyFallbacks.length) GW_CONFIG.fontBodyFallbacks = c.fontBodyFallbacks;
    __gwTitleFontCache = null;   // 字体可能被参数集改了，清缓存
    __gwFontPickCache = {};
  } catch (e) { /* 参数集异常时按 config.js 默认参数排版 */ }
}

// —— 排版模块开关（false = 该模块不处理）——
function GW_Mod() {
  return (GW_CONFIG && GW_CONFIG.modules) || {};
}

// —— 行距：网格排版开 = 固定磅值；关 = 单倍行距 ——
function GW_SetLineSpacing(pf, pts) {
  try {
    if (GW_Mod().grid === false) { pf.LineSpacingRule = wdLineSpaceSingle; pf.LineSpacing = 1; return; }
    pf.LineSpacingRule = wdLineSpaceExactly;
    pf.LineSpacing = pts;
  } catch (e) { /* 忽略 */ }
}

// —— 修正标点：正文里夹在汉字间的半角 ; : , 转全角（Find 通配符，避免误伤数字/英文）——
function GW_FixPunct(para) {
  var pairs = [
    ['([一-龥]);([一-龥])', '\x01；\x02'],
    ['([一-龥]):([一-龥])', '\x01：\x02'],
    ['([一-龥]),([一-龥])', '\x01，\x02']
  ];
  for (var i = 0; i < pairs.length; i++) {
    try {
      var rf = para.Range.Find;
      rf.ClearFormatting();
      rf.Replacement.ClearFormatting();
      var rep = pairs[i][1].replace('\x01', '\\1').replace('\x02', '\\2');
      rf.Execute(pairs[i][0], false, false, true, false, false, true, 1, false, rep, 2);
    } catch (e) { /* 单段失败不中断 */ }
  }
}

// —— 段落是否位于表格单元格内 ——
// 表格单元格会被 doc.Paragraphs 一起枚举出来，其内容常短且居中，
// 若不排除会被误判成"大标题"（小标宋二号），必须整体跳过不排版。
function GW_IsInTable(para) {
  try { if (para.Range.Information(wdWithInTable)) return true; } catch (e) { /* 降级判断 */ }
  try { if (para.Range.Tables && para.Range.Tables.Count > 0) return true; } catch (e2) { /* 降级判断 */ }
  try { return /\x07/.test(para.Range.Text || ''); } catch (e3) { /* 忽略 */ }
  return false;
}

// —— 是否表格题注：紧贴在表格前、居中或"情况表/统计表/一览表/明细表"等典型表题 ——
// 表题不是公文大标题，不能按小标宋二号居中排版（也不按正文首行缩进）。
function GW_IsTableCaption(para, text, nextInTable) {
  if (!nextInTable) return false;
  if (!text || text.length > 40) return false;
  if (/[。；;：:，,！？!?]/.test(text)) return false;
  if (!/(表|清单|明细|统计)$/.test(text)) return false;
  var al = -1;
  try { al = para.Format.Alignment; } catch (e) { /* 忽略 */ }
  if (al === wdAlignParagraphCenter) return true;
  return /(情况表|统计表|一览表|明细表|对比表|汇总表|登记表|排查表|清单|明细)$/.test(text);
}

// —— 统一识别所有段落角色（allowFirstTitle：首个非空段可按标题识别）——
function GW_ComputeRoles(paras, allowFirstTitle) {
  var roles = [];
  var n = paras.Count;
  // 先标记表格内段落：表格内文字一律不参与标题/正文/抬头识别
  var inTable = [];
  for (var t = 1; t <= n; t++) {
    var flag = false;
    try { flag = GW_IsInTable(paras.Item(t)); } catch (e0) { flag = false; }
    inTable.push(flag);
  }
  var firstSeen = false;
  var bodyStarted = false;   // 正文开始后不再识别抬头
  for (var i = 1; i <= n; i++) {
    if (inTable[i - 1]) {
      roles.push(ROLE.TABLE);
      continue;
    }
    var role;
    try {
      role = GW_GetRole(paras.Item(i), allowFirstTitle && !firstSeen);
    } catch (e) { role = ROLE.BODY; }
    if (role !== ROLE.EMPTY) {
      var txt = '';
      try { txt = GW_CleanText(paras.Item(i).Range.Text).trim(); } catch (e1) { /* 忽略 */ }
      // 表格题注：跳过"大标题"判断（居中短句容易误判）
      if (GW_IsTableCaption(paras.Item(i), txt, i < n && inTable[i])) {
        role = ROLE.TABLE_CAPTION;
      } else {
        // 模块开关：抬头关闭时该段不处理（保持原文格式）
        if (role === ROLE.BODY && !bodyStarted && GW_Mod().addressee !== false && GW_IsAddresseeText(txt)) {
          role = ROLE.ADDRESSEE;
        }
        if (role === ROLE.BODY) bodyStarted = true;
      }
      firstSeen = true;
    }
    // 模块开关：落款/附件关闭时保持原文格式不处理
    if ((role === ROLE.SIGN_NAME || role === ROLE.SIGN_DATE) && GW_Mod().sign === false) role = ROLE.SKIP;
    if (role === ROLE.ATTACH && GW_Mod().attach === false) role = ROLE.SKIP;
    roles.push(role);
  }
  // 落款署名：日期段之前的最近非空段（短、无句末/逗号标点、非序号标题）
  for (var k = 0; k < roles.length; k++) {
    if (roles[k] !== ROLE.SIGN_DATE) continue;
    var j = k - 1;
    while (j >= 0 && roles[j] === ROLE.EMPTY) j--;
    if (j >= 0 && roles[j] === ROLE.BODY) {
      var t = GW_CleanText(paras.Item(j + 1).Range.Text).trim();
      if (t.length <= GW_RULES.signMaxLen && !/[。；;，,：:]/.test(t) && GW_Mod().sign !== false) {
        roles[j] = ROLE.SIGN_NAME;
      }
    }
  }
  return roles;
}

// —— 把"署名 + 软回车 + 日期"的落款段拆成两段（段落才能分别右空2字/4字）——
function GW_SplitSoftSigns(doc) {
  var guard = 0;
  while (guard++ < 20) {
    var changed = false;
    var paras = doc.Paragraphs;
    for (var i = 1; i <= paras.Count; i++) {
      var para = paras.Item(i);
      var raw = para.Range.Text || '';
      if (raw.indexOf('\x0b') < 0) continue;
      if (GW_IsInTable(para)) continue;   // 表格单元格内不拆落款
      var segs = raw.split('\x0b');
      if (segs.length !== 2) continue;
      var a = GW_CleanText(segs[0]).trim();
      var b = GW_CleanText(segs[1]).trim();
      if (!GW_IsDate(b)) continue;
      if (!a || a.length > GW_RULES.signMaxLen) continue;
      if (/[。；;]/.test(a) || GW_HasSeqPrefix(a)) continue;
      try {
        // 软回车替换为段落分隔符：拆成"署名段 + 日期段"
        para.Range.Text = a + '\r' + b + '\r';
        changed = true;
      } catch (e) {
        GW_LogError('落款拆分（第 ' + i + ' 段）', e);
      }
      break;
    }
    if (!changed) break;
  }
}

// —— 字体候选解析：按 WPS 已安装字体列表依次取第一个存在的字体 ——
var __gwFontPickCache = {};
var __gwTitleFontCache = null;
function GW_PickFontFromList(list) {
  if (!list || !list.length) return '';
  var key = list.join('|');
  if (__gwFontPickCache[key]) return __gwFontPickCache[key];
  try {
    var app = GW_GetApp();
    var names = app.FontNames;
    var installed = {};
    for (var i = 1; i <= names.Count; i++) {
      try { installed[String(names.Item(i)).toLowerCase()] = true; } catch (e1) { /* 忽略单项 */ }
    }
    for (var k = 0; k < list.length; k++) {
      if (installed[String(list[k]).toLowerCase()]) {
        // 英文名别名统一映射回规范中文名，保证文档字体属性显示"仿宋"
        var hit = (String(list[k]).toLowerCase() === 'fangsong') ? '仿宋' : list[k];
        __gwFontPickCache[key] = hit;
        return hit;
      }
    }
  } catch (e2) { /* 无法枚举字体则用首选 */ }
  __gwFontPickCache[key] = list[0];
  return list[0];
}

// —— 选标题字体：优先配置的"方正小标宋简体"，本机缺失时按候选回退 ——
function GW_PickTitleFont() {
  __gwTitleFontCache = GW_PickFontFromList(
    [GW_CONFIG.fontTitle].concat(GW_CONFIG.fontTitleFallbacks || [])
  );
  return __gwTitleFontCache;
}

// —— 选正文仿宋字体：方正仿宋_GB2312 → 仿宋（含英文名 FangSong）→ 仿宋_GB2312 ——
// 旧参数集里固化的"仿宋_GB2312"同样走这条链，无需用户手动改参数。
function GW_PickBodyFont(preferred) {
  var first = preferred || GW_CONFIG.fontBody || '方正仿宋_GB2312';
  var list;
  if (first === '方正仿宋_GB2312' || first === '仿宋_GB2312' || first === '仿宋' ||
      first === 'FangSong' || first === GW_CONFIG.fontH3 || first === GW_CONFIG.fontBody) {
    list = ['方正仿宋_GB2312', '仿宋', 'FangSong', '仿宋_GB2312'];
  } else {
    list = [first].concat(GW_CONFIG.fontBodyFallbacks || []);
  }
  return GW_PickFontFromList(list);
}

// —— 统一字体解析：仿宋类与标题类走候选链，其他字体原样返回 ——
function GW_ResolveFont(name) {
  if (!name) return name;
  if (name === GW_CONFIG.fontTitle) return GW_PickTitleFont();
  if (name === '方正仿宋_GB2312' || name === '仿宋_GB2312' || name === '仿宋' ||
      name === 'FangSong' || name === GW_CONFIG.fontBody || name === GW_CONFIG.fontH3) {
    return GW_PickBodyFont(name);
  }
  return name;
}

// —— 给一个 Range 套用字体（逐项容错：单个属性失败不中断后续字号/对齐设置）——
function GW_SetFont(range, nameFarEast, size, bold, color) {
  var f = range.Font;
  try { f.NameFarEast = GW_ResolveFont(nameFarEast); } catch (e1) { /* 字体名不可用，不中断 */ }
  try { f.Name = GW_CONFIG.fontAscii; } catch (e2) { /* 忽略 */ }
  try { f.NameAscii = GW_CONFIG.fontAscii; } catch (e3) { /* 忽略 */ }
  try { f.Size = size; } catch (e4) { /* 忽略 */ }
  if (bold != null) { try { f.Bold = bold ? msoTrue : msoFalse; } catch (e5) { /* 忽略 */ } }
  if (color != null) { try { f.Color = color; } catch (e6) { /* 忽略 */ } }
}

// —— 右缩进（按三号字宽折算磅值：2字=32磅、4字=64磅）——
// 注意：WPS 的 CharacterUnitRightIndent 按默认五号字(11磅)折算，三号正文下会偏小，故直接设磅值。
function GW_SetRightChars(pf, chars) {
  try { pf.RightIndent = GW_CONFIG.sizeBody * chars; return; } catch (e) { /* 降级字符单位 */ }
  try { pf.CharacterUnitRightIndent = chars; } catch (e2) { /* 忽略 */ }
}

// —— 标题对称断行（GB/T 9704 7.3.1：回行词意完整、排列对称、长短适宜）——
// 长标题一行放不下时，WPS 会按字数硬折成"22字+6字"的难看长尾。
// 这里在接近中点的"语义边界"插入软回车(^l)，断成字数相近、词意完整的两行。
// 幂等：段落里已有软回车（手工断行或上次排版结果）时跳过，避免重复插入。
function GW_FindTitleBreakPos(text, target) {
  var n = text.length;
  // 保护词组：断点绝不能落在这些词内部（否则出现"11月|份"拆词）。
  // 命中时把断点挪到整词之后。
  var protect = ['月份', '年度', '工作', '报告', '情况', '通知', '意见', '方案',
                 '关于', '以及', '对于', '人民', '政府', '攻坚', '加强', '推进',
                 '整改', '管理', '监管', '防范', '治理', '应急', '生产', '安全',
                 '消防', '建设', '做好', '开展', '进一步', '深入', '持续'];
  var i, k, w, pos = -1;
  // 虚词：这些词之前断行较自然；时间/数量单位：这些词之后断行较自然。
  var beforeWords = ['关于', '的', '和', '及', '与', '并', '在', '对', '为', '把', '从', '向', '等'];
  var afterWords  = ['月份', '年度', '工作', '报告', '情况', '年', '月', '日', '号', '项', '类'];
  var lo = Math.max(1, target - 5), hi = Math.min(n - 1, target + 5);
  for (i = target; i <= hi && pos < 0; i++) {
    for (k = 0; k < beforeWords.length; k++) {
      w = beforeWords[k];
      if (text.substr(i, w.length) === w) { pos = i; break; }
    }
  }
  for (i = target; i >= lo && pos < 0; i--) {
    for (k = 0; k < afterWords.length; k++) {
      w = afterWords[k];
      if (text.substr(i - w.length, w.length) === w) { pos = i; break; }
    }
  }
  if (pos < 0) pos = target;  // 找不到语义边界就用中点
  // 保护词修正：断点若落在保护词内部，挪到整词之后
  for (k = 0; k < protect.length; k++) {
    w = protect[k];
    var idx = text.indexOf(w);
    while (idx >= 0) {
      if (pos > idx && pos < idx + w.length) { pos = idx + w.length; break; }
      idx = text.indexOf(w, idx + 1);
    }
  }
  if (pos < 1) pos = 1;
  if (pos > n - 1) pos = n - 1;
  return pos;
}

function GW_BalanceTitleBreak(para, c) {
  var tb = c.titleBreak;
  if (!tb || tb.enabled === false) return;
  var maxPer = tb.maxPerLine || 18;
  var rng = para.Range;
  var raw = '';
  try { raw = rng.Text; } catch (e0) { return; }
  // 已有软回车 → 幂等跳过（chr11 = \v）
  if (raw.indexOf(String.fromCharCode(11)) >= 0) return;
  var text = raw.replace(/\r/g, '').replace(/\x07/g, '');
  var n = text.length;
  if (n <= maxPer) return;  // 一行放得下，不断
  var pos = GW_FindTitleBreakPos(text, Math.round(n / 2));
  try {
    var doc = GW_GetDoc();
    var ir = doc.Range(rng.Start + pos, rng.Start + pos);
    ir.InsertBreak(wdLineBreak);
  } catch (e) {
    GW_LogError('标题对称断行', e);
  }
}

// —— 给一个段落套用角色格式 ——
function GW_ApplyRole(para, role, prevRole) {
  var range = para.Range;
  var pf = para.Format;
  var c = GW_CONFIG;

  // v19 根治"标题下方距离过大"：从网页粘贴来的文档，段落带着"标题1/标题2/标题3"
  // 样式，这些样式自带"段前/段后=自动"(SpaceAuto=-1)，会自动塞入约一行的空白，
  // 且属于样式级属性，段落直接格式盖不掉。唯一可靠的办法是把段落样式换成"正文"
  // （其段前/段后自动=0），字体/字号/行距/大纲级别再由本函数按角色逐项设置。
  // 必须在设字体之前切样式，否则样式会把字体改回宋体。
  try {
    var curSt = '' + range.Style;
    if (curSt !== '正文' && curSt !== '正文文本' && curSt !== 'Normal') {
      try { range.Style = '正文'; } catch (eS1) {
        try { range.Style = '正文文本'; } catch (eS2) {
          try { range.Style = 'Normal'; } catch (eS3) { /* 忽略 */ }
        }
      }
    }
  } catch (eStyle) { /* 低版本不支持切样式时，退回 v18 的关自动间距方案 */ }

  switch (role) {
    case ROLE.TITLE:
      // 先断行（会插入软回车、改变 Range），再统一设字体/行距，保证两行格式一致
      GW_BalanceTitleBreak(para, c);
      GW_SetFont(para.Range, GW_PickTitleFont(), c.sizeTitle, false, null);
      para.Format.Alignment = wdAlignParagraphCenter;
      GW_SetLineSpacing(para.Format, c.lineTitle);
      para.Format.FirstLineIndent = 0;
      break;
    // v20：层次标题（一、/（一）/1.）按国标与正文一样首行左空二字，不再顶格。
    // 用字符单位缩进（与正文同一方式），失败再退回磅值。对齐保持左对齐。
    case ROLE.H1:
      GW_SetFont(range, c.fontH1, c.sizeH1, false, null);
      pf.Alignment = wdAlignParagraphLeft;
      GW_SetLineSpacing(pf, c.lineBody);
      try { pf.CharacterUnitFirstLineIndent = c.firstLineChars; }
      catch (eI1) { pf.FirstLineIndent = c.sizeBody * c.firstLineChars; }
      break;
    case ROLE.H2:
      GW_SetFont(range, c.fontH2, c.sizeH2, false, null);
      pf.Alignment = wdAlignParagraphLeft;
      GW_SetLineSpacing(pf, c.lineBody);
      try { pf.CharacterUnitFirstLineIndent = c.firstLineChars; }
      catch (eI2) { pf.FirstLineIndent = c.sizeBody * c.firstLineChars; }
      break;
    case ROLE.H3:
      GW_SetFont(range, c.fontH3, c.sizeH3, true, null);
      pf.Alignment = wdAlignParagraphLeft;
      GW_SetLineSpacing(pf, c.lineBody);
      try { pf.CharacterUnitFirstLineIndent = c.firstLineChars; }
      catch (eI3) { pf.FirstLineIndent = c.sizeBody * c.firstLineChars; }
      break;
    case ROLE.H4:
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphLeft;
      GW_SetLineSpacing(pf, c.lineBody);
      try { pf.CharacterUnitFirstLineIndent = c.firstLineChars; }
      catch (eI4) { pf.FirstLineIndent = c.sizeBody * c.firstLineChars; }
      break;
    case ROLE.ADDRESSEE:
      // 主送机关（抬头）：顶格、楷体_GB2312 三号、固定 28 磅、无缩进
      GW_SetFont(range, c.fontAddressee, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphLeft;
      GW_SetLineSpacing(pf, c.lineBody);
      pf.FirstLineIndent = 0;
      try { pf.CharacterUnitFirstLineIndent = 0; } catch (e7) { /* 忽略 */ }
      try { pf.LeftIndent = 0; } catch (e8) { /* 忽略 */ }
      try { pf.HangingPunctuation = false; } catch (e9) { /* 忽略 */ }
      break;
    case ROLE.TABLE_CAPTION:
      // 表格题注：按正文字体字号（仿宋_GB2312 三号 / 固定28磅），保留原对齐，不缩进
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      GW_SetLineSpacing(pf, c.lineBody);
      pf.FirstLineIndent = 0;
      try { pf.CharacterUnitFirstLineIndent = 0; } catch (e10) { /* 忽略 */ }
      break;
    case ROLE.TABLE:
      // 表格排版开关：关 = 保持单元格原样；开 = 单元格文字重排为仿宋三号（保留原对齐）
      if (GW_Mod().table === false) return;
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      GW_SetLineSpacing(pf, c.lineBody);
      pf.FirstLineIndent = 0;
      try { pf.CharacterUnitFirstLineIndent = 0; } catch (eT0) { /* 忽略 */ }
      return;
    case ROLE.SKIP:
      return;   // 模块关闭：保持原文格式
    case ROLE.ATTACH:
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphLeft;
      GW_SetLineSpacing(pf, c.lineBody);
      pf.FirstLineIndent = 0;
      break;
    case ROLE.SIGN_NAME:
      // 发文机关署名：右对齐、右空二字（GB/T 9704 7.3.5）
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphRight;
      GW_SetLineSpacing(pf, c.lineBody);
      pf.FirstLineIndent = 0;
      GW_SetRightChars(pf, 2);
      break;
    case ROLE.SIGN_DATE:
      // 成文日期：右对齐。v21：右空字数改为与署名一致（二字），
      // 使署名与日期两行右端齐平（原右空四字会让日期比署名缩进两字、右端不齐）。
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphRight;
      GW_SetLineSpacing(pf, c.lineBody);
      pf.FirstLineIndent = 0;
      GW_SetRightChars(pf, 2);
      break;
    case ROLE.BODY:
    default:
      GW_SetFont(range, c.fontBody, c.sizeBody, false, null);
      pf.Alignment = wdAlignParagraphJustify;
      GW_SetLineSpacing(pf, c.lineBody);
      try { pf.CharacterUnitFirstLineIndent = c.firstLineChars; }
      catch (e) { pf.FirstLineIndent = c.sizeBody * c.firstLineChars; }
      break;
  }
  // 段前/段后间距统一收口。
  // 关键（v18）：从网页/别处粘贴来的文档，段落可能带着"标题1/标题2"样式，
  // 其"段后=自动"(SpaceAfterAuto=-1)会自动塞入约一行的空白——即便设了 SpaceAfter=0
  // 也不生效（对话框里显示"段后：自动"）。必须先关掉 Auto 模式，间距才由我们掌控。
  // 这也是"标题下方距离过大"的真凶：正文段 SpaceAfterAuto=0 正常，标题段=-1 偏大。
  try {
    try { pf.SpaceBeforeAuto = 0; } catch (eA1) { /* 老版本无此属性 */ }
    try { pf.SpaceAfterAuto  = 0; } catch (eA2) { /* 老版本无此属性 */ }
  } catch (eA) { /* 忽略 */ }

  // v18 大纲级别统一：文档自带的"标题1/标题2"样式级别混乱（同为"一、"却一级二级各一），
  // 由工具按角色强制设定。沿用工程惯例层级（公文标题=1、一、=2、（一）=3…），
  // 正文/落款/落款日期=正文文本(10)。关闭自动断行时样式级别也不再干扰。
  var olLevel = 10;  // 默认正文文本
  if (role === ROLE.TITLE) olLevel = 1;
  else if (role === ROLE.H1) olLevel = 2;
  else if (role === ROLE.H2) olLevel = 3;
  else if (role === ROLE.H3) olLevel = 4;
  else if (role === ROLE.H4) olLevel = 5;
  try { para.OutlineLevel = olLevel; } catch (eOL) { /* 忽略 */ }

  // 落款/抬头与上下文之间空一行（用段前距实现；前一段已是空段则不重复空）
  try {
    var needGap = (role === ROLE.SIGN_NAME || role === ROLE.ADDRESSEE) && prevRole && prevRole !== ROLE.EMPTY;
    pf.SpaceBefore = needGap ? c.lineBody : 0;
    pf.SpaceAfter = 0;
  } catch (e2) { /* 忽略 */ }
}

// —— 设置页面（每节）——
function GW_SetupPage(doc) {
  if (GW_Mod().pageSetup === false) return;   // 页面设置模块关闭：不动页边距
  var app = GW_GetApp();
  var c = GW_CONFIG;
  var secs = doc.Sections;
  for (var i = 1; i <= secs.Count; i++) {
    var ps = secs.Item(i).PageSetup;
    ps.TopMargin    = GW_Cm(app, c.marginTop);
    ps.BottomMargin = GW_Cm(app, c.marginBottom);
    ps.LeftMargin   = GW_Cm(app, c.marginLeft);
    ps.RightMargin  = GW_Cm(app, c.marginRight);
    try { ps.HeaderDistance = GW_Cm(app, c.headerCm != null ? c.headerCm : 1.5); } catch (eH) { /* 忽略 */ }
    // 页脚距由页码模块按"一字线距版心 7mm"设置；页码关闭时用参数集的页脚距
    if (GW_Mod().pageNumbers === false) {
      try { ps.FooterDistance = GW_Cm(app, c.footerCm != null ? c.footerCm : 2.8); } catch (eF) { /* 忽略 */ }
    }
  }
}

// ============================================================
// 国标页码（GB/T 9704-2012 7.5）
//   4号半角宋体阿拉伯数字，数字左右各放一条一字线（— 1 —）；
//   一字线上距版心下边缘 7mm（实测页脚距边界 2.46cm）；
//   单页码居右空一字、双页码居左空一字（启用奇偶页不同）。
// ============================================================

// —— 给一个页脚写入 "— {PAGE} —" 并套用对齐/缩进/字体 ——
// v16 根因修复（COM 隔离实验证实）：PAGE 域渲染成 "- 1 -" 的元凶是【页脚级
// PageNumbers.NumberStyle=57（带划线数字）】——外部公文工具污染过文档页脚。
// 该属性即使 PageNumbers.Count=0 依然生效；v15 用 "Count>0 才设置" 的守卫，
// 而手写域时 Count 恒为 0，修复从未执行（实验：复现 '— - 1 - —'，无条件
// 设 0 后恢复 '— 1 —'）。修复：本函数第一件事就是无条件 NumberStyle=0。
function GW_BuildFooter(ft, isOdd, cfg) {
  // ⓪ 无条件把页码样式设回阿拉伯数字（不管 PageNumbers.Count 是多少）
  try { ft.PageNumbers.NumberStyle = 0; } catch (eNS) { /* 忽略 */ }
  // ① 彻底清空旧页脚
  try { ft.Range.Text = ''; } catch (e0) { /* 忽略 */ }
  try {
    if (ft.Shapes) {
      for (var s = ft.Shapes.Count; s >= 1; s--) {
        try { ft.Shapes.Item(s).Delete(); } catch (eS) { /* 忽略 */ }
      }
    }
  } catch (eSh) { /* 部分版本 HeaderFooter 无 Shapes */ }
  var fontName = cfg.font || '宋体';
  var size = cfg.size || 14;
  var dash = cfg.dash || '—';
  var pre = dash + ' ';
  var post = ' ' + dash;
  var r = ft.Range;
  r.Text = pre + '0' + post;
  // 用 PAGE 域替换占位 0
  try {
    var fr = ft.Range;
    var base = fr.Start;
    fr.Start = base + pre.length;
    fr.End = base + pre.length + 1;
    // Text 传空串：WPS 会自动生成 " PAGE "（传非空会拼成 " PAGE  TEXT "）
    fr.Fields.Add(fr, wdFieldPage, '', false);
  } catch (e) {
    // 降级：用 PageNumbers.Add 生成页码域，再在域前后补一字线（避免裸数字）
    GW_LogError('写入页码域（' + (isOdd ? '单页' : '双页') + '）', e);
    try {
      ft.Range.Text = '';
      var pns = ft.PageNumbers;
      try { pns.NumberStyle = 0; } catch (e1) { /* 阿拉伯数字 */ }
      pns.Add(isOdd ? wdAlignPageNumberRight : wdAlignPageNumberLeft, true);
      // 在生成的页码域前后补一字线
      try {
        var fldPg = ft.Range.Fields.Item(1);
        fldPg.Result.InsertBefore(dash + ' ');
        fldPg.Result.InsertAfter(' ' + dash);
      } catch (eP) { /* 一字线补写失败时仍有页码数字可用 */ }
    } catch (e2) { GW_LogError('降级插入页码', e2); }
  }
  // ② v16：无条件强制页码样式为阿拉伯数字（0），双保险
  try {
    var pnsF = ft.PageNumbers;
    pnsF.NumberStyle = 0;
  } catch (eN) { /* 忽略 */ }
  // 字体：宋体四号、自动黑色
  try {
    var f = ft.Range.Font;
    try { f.NameFarEast = fontName; } catch (e3) { /* 忽略 */ }
    try { f.Name = fontName; } catch (e4) { /* 忽略 */ }
    try { f.NameAscii = fontName; } catch (e5) { /* 忽略 */ }
    try { f.Size = size; } catch (e6) { /* 忽略 */ }
    try { f.Color = wdColorAutomatic; } catch (e7) { /* 忽略 */ }
  } catch (e8) { /* 忽略 */ }
  // 对齐与"空一字"：单页右对齐右缩进一字；双页左对齐左缩进一字
  try {
    var pf = ft.Range.ParagraphFormat;
    pf.Alignment = isOdd ? wdAlignParagraphRight : wdAlignParagraphLeft;
    pf.FirstLineIndent = 0;
    try { pf.CharacterUnitFirstLineIndent = 0; } catch (e9) { /* 忽略 */ }
    try {
      var oddChars = cfg.oddRightChars != null ? cfg.oddRightChars : 1;
      var evenChars = cfg.evenLeftChars != null ? cfg.evenLeftChars : 1;
      pf.RightIndent = isOdd ? size * oddChars : 0;
      pf.LeftIndent = isOdd ? 0 : size * evenChars;
    } catch (e10) { /* 忽略 */ }
    try { pf.SpaceBefore = 0; pf.SpaceAfter = 0; } catch (e11) { /* 忽略 */ }
  } catch (e12) { /* 忽略 */ }
}

// —— 按国标设置全文页码（每节）——
function GW_SetupPageNumbers(doc) {
  if (GW_Mod().pageNumbers === false) return;   // 页码模块关闭
  var app = GW_GetApp();
  var cfg = GW_CONFIG.pageNumber || {};
  if (cfg.enable === false) return;
  var secs = doc.Sections;
  for (var i = 1; i <= secs.Count; i++) {
    try {
      var sec = secs.Item(i);
      var ps = sec.PageSetup;
      try { ps.FooterDistance = GW_Cm(app, cfg.footerDistanceCm != null ? cfg.footerDistanceCm : 2.46); } catch (e0) { /* 忽略 */ }
      try { ps.OddAndEvenPagesHeaderFooter = true; } catch (e1) { /* 忽略 */ }
      try { ps.DifferentFirstPageHeaderFooter = !!cfg.skipFirstPage; } catch (e2) { /* 忽略 */ }
      // v16 保险：三类页脚（奇/首/偶）全部无条件把页码样式设回阿拉伯数字，
      // 防止外部工具遗留的 NumberStyle=57（带划线数字）把 PAGE 域渲染成 "- 1 -"
      for (var fk = 1; fk <= 3; fk++) {
        try { sec.Footers.Item(fk).PageNumbers.NumberStyle = 0; } catch (eNS) { /* 忽略 */ }
      }
      // 奇偶页页脚：Item(1)=奇数页（单页），Item(3)=偶数页（双页）
      GW_BuildFooter(sec.Footers.Item(wdHeaderFooterPrimary), true, cfg);
      GW_BuildFooter(sec.Footers.Item(wdHeaderFooterEvenPages), false, cfg);
      if (cfg.skipFirstPage) {
        try { sec.Footers.Item(wdHeaderFooterFirstPage).Range.Text = ''; } catch (e3) { /* 忽略 */ }
      }
    } catch (e) {
      GW_LogError('第 ' + i + ' 节页码', e);
    }
  }
}

// ============================================================
// 功能 1：全文排版
// ============================================================
function GW_FormatAll() {
  GW_ClearErrors();
  GW_ApplyCurrentProfile();   // 应用当前模板参数集
  var doc = GW_GetDoc();
  if (!doc) { alert('请先打开一篇 Word/WPS 文档。'); return; }
  var cnt = 0;
  try {
    GW_SetupPage(doc);
    GW_SetupPageNumbers(doc);
    GW_SplitSoftSigns(doc);
    var paras = doc.Paragraphs;
    var roles = GW_ComputeRoles(paras, true);
    // v19：空段落也带"标题X"样式时，其"段前/段后=自动"会撑开标题与正文的距离。
    // 主循环会 continue 跳过空段，这里单独把它们切成"正文"样式并清零自动间距。
    for (var e = 1; e <= paras.Count; e++) {
      if (roles[e - 1] !== ROLE.EMPTY) continue;
      try {
        var ep = paras.Item(e);
        var est = '' + ep.Range.Style;
        if (est !== '正文' && est !== '正文文本' && est !== 'Normal') {
          try { ep.Range.Style = '正文'; } catch (eST) { /* 忽略 */ }
        }
        try { ep.Format.SpaceBeforeAuto = 0; } catch (eB) { /* 忽略 */ }
        try { ep.Format.SpaceAfterAuto  = 0; } catch (eA) { /* 忽略 */ }
        ep.Format.SpaceBefore = 0;
        ep.Format.SpaceAfter  = 0;
      } catch (eEmpty) { /* 忽略 */ }
    }
    for (var i = 1; i <= paras.Count; i++) {
      try {
        var role = roles[i - 1];
        if (!role || role === ROLE.EMPTY || role === ROLE.SKIP) continue;
        if (role !== ROLE.TABLE) GW_ApplyRole(paras.Item(i), role, i > 1 ? roles[i - 2] : null);
        else GW_ApplyRole(paras.Item(i), role, null);   // 表格排版开：重排单元格
        if (role === ROLE.BODY && GW_Mod().punctFix) GW_FixPunct(paras.Item(i));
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
  GW_ApplyCurrentProfile();   // 应用当前模板参数集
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
    var roles = GW_ComputeRoles(paras, false);
    // v19：选中范围内的空段同样清掉标题样式的自动间距
    for (var e = 1; e <= paras.Count; e++) {
      if (roles[e - 1] !== ROLE.EMPTY) continue;
      try {
        var ep = paras.Item(e);
        var est = '' + ep.Range.Style;
        if (est !== '正文' && est !== '正文文本' && est !== 'Normal') {
          try { ep.Range.Style = '正文'; } catch (eST) { /* 忽略 */ }
        }
        try { ep.Format.SpaceBeforeAuto = 0; } catch (eB) { /* 忽略 */ }
        try { ep.Format.SpaceAfterAuto  = 0; } catch (eA) { /* 忽略 */ }
        ep.Format.SpaceBefore = 0;
        ep.Format.SpaceAfter  = 0;
      } catch (eEmpty) { /* 忽略 */ }
    }
    for (var i = 1; i <= paras.Count; i++) {
      try {
        var role = roles[i - 1];
        if (!role || role === ROLE.EMPTY || role === ROLE.SKIP) continue;
        if (role !== ROLE.TABLE) GW_ApplyRole(paras.Item(i), role, i > 1 ? roles[i - 2] : null);
        else GW_ApplyRole(paras.Item(i), role, null);   // 表格排版开：重排单元格
        if (role === ROLE.BODY && GW_Mod().punctFix) GW_FixPunct(paras.Item(i));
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
  GW_ApplyCurrentProfile();   // 校验时同样按当前模板参数为准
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

    // 逐段检查正文 / 抬头（上下文角色：抬头不按正文查）
    var paras = doc.Paragraphs;
    var roles = GW_ComputeRoles(paras, true);
    for (var i = 1; i <= paras.Count; i++) {
      var para = paras.Item(i);
      var t = GW_CleanText(para.Range.Text).trim();
      var role = roles[i - 1];
      if (role === ROLE.TABLE || role === ROLE.TABLE_CAPTION || role === ROLE.SKIP) continue;   // 表格内容/模块关闭段不按正文查
      if (role === ROLE.ADDRESSEE) {
        var fa = para.Range.Font, pfa = para.Format;
        if (fa.NameFarEast !== c.fontAddressee) {
          issues.push('【抬头】第 ' + i + ' 段主送机关为「' + fa.NameFarEast + '」，应为「' + c.fontAddressee + '」');
        }
        if (Math.abs(fa.Size - c.sizeBody) > 0.5) {
          issues.push('【抬头】第 ' + i + ' 段主送机关为 ' + fa.Size + ' 磅，应为 ' + c.sizeBody + ' 磅（三号）');
        }
        if (pfa.Alignment !== wdAlignParagraphLeft || (pfa.FirstLineIndent || 0) > 0.5) {
          issues.push('【抬头】第 ' + i + ' 段主送机关未顶格（应左对齐、无首行缩进）');
        }
        continue;
      }
      if (!t || t.length <= GW_RULES.bodyMinLen) continue;
      if (role !== ROLE.BODY) continue;          // 标题/落款等不按正文查
      var f = para.Range.Font;
      var expectBodyFont = GW_PickBodyFont(c.fontBody);
      if (f.NameFarEast !== expectBodyFont) {
        issues.push('【字体】第 ' + i + ' 段正文为「' + f.NameFarEast + '」，应为「' + expectBodyFont + '」');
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

    // 页码（国标：字线页码、奇偶页左右分列、一字线上距版心下 7mm）
    try {
      var pcfg = c.pageNumber || {};
      if (pcfg.enable !== false) {
        var secs = doc.Sections;
        for (var si = 1; si <= secs.Count; si++) {
          var sec = secs.Item(si);
          var sps = sec.PageSetup;
          var fdc = 0;
          try { fdc = app.PointsToCentimeters(sps.FooterDistance); }
          catch (eP) { fdc = sps.FooterDistance / 28.35; }
          var targetFd = pcfg.footerDistanceCm != null ? pcfg.footerDistanceCm : 2.46;
          if (Math.abs(fdc - targetFd) > 0.2) {
            issues.push('【页码】第 ' + si + ' 节页脚距边界 ' + fdc.toFixed(2) + 'cm，国标应为 ' + targetFd + 'cm');
          }
          if (!sps.OddAndEvenPagesHeaderFooter) {
            issues.push('【页码】第 ' + si + ' 节未启用奇偶页不同（单页码居右、双页码居左）');
          }
          var hasPage = false;
          try {
            var fts = [sec.Footers.Item(wdHeaderFooterPrimary), sec.Footers.Item(wdHeaderFooterEvenPages)];
            for (var fi2 = 0; fi2 < fts.length; fi2++) {
              var fr = fts[fi2].Range;
              if (fr.Fields.Count > 0 || fr.PageNumbers.Count > 0 || /\bPAGE\b/.test(fr.Text)) { hasPage = true; break; }
            }
          } catch (eP2) { /* 忽略 */ }
          if (!hasPage) issues.push('【页码】第 ' + si + ' 节页脚未检测到页码域（应为 — 页码 —）');
        }
      }
    } catch (eP3) { GW_LogError('页码校验', eP3); }
  } catch (e) { GW_LogError('格式校验', e); }

  GW_ShowReport(issues);
}

// —— 报告结果：正常使用静默；仅当 GW_CONFIG.debug=true 或出现跳过错误时才提示 ——
function GW_Report(title, cnt, doc) {
  var errs = GW_Errors();
  if (GW_CONFIG.debug) {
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
    alert(title + '，共处理 ' + cnt + ' 个段落' + (errs.length ? '，跳过 ' + errs.length + ' 处（详见报告文档）' : '') + '。');
    return;
  }
  // 正常模式：成功不弹任何提示/不生成报告文档；有跳过项才简要提示
  if (errs.length) {
    var msg = title + '，但跳过 ' + errs.length + ' 处：\n';
    for (var k = 0; k < Math.min(errs.length, 5); k++) msg += '· ' + errs[k] + '\n';
    if (errs.length > 5) msg += '……等共 ' + errs.length + ' 处\n';
    msg += '\n如需详细诊断请在 config.js 把 debug 改为 true 后重试。';
    alert(msg);
  }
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
           '\n检查项：页边距 / 正文字体 / 字号 / 行距 / 页码\n\n' + lines.join('\n');
  }
  if (!app) { alert((title || '报告') + '\n\n' + text); return; }
  try {
    var report = app.Documents.Add();
    report.Content.Text = text;
    var f = report.Content.Font;
    f.NameFarEast = GW_PickBodyFont();
    f.Size = 12;
  } catch (e) {
    alert((title || '报告') + '\n\n' + text);
  }
}
