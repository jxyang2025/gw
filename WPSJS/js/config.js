/* ============================================================
 * config.js —— 国标参数配置 + 识别规则表（集中可调）
 * 依据 GB/T 9704-2012《党政机关公文格式》
 * 识别规则来自两篇真实公文实测（2026-12-15）：
 *   带序号段落须"字数≤HEAD_MAX_LEN 且不含 END_MARKS 标点"才算标题。
 * ============================================================ */

// —— 国标排版参数 ——
var GW_CONFIG = {
  // 页边距（厘米）：上 下 左 右
  marginTop:    3.7,
  marginBottom: 3.5,
  marginLeft:   2.8,
  marginRight:  2.6,

  // 字号（磅）：二号=22 三号=16 四号=14
  sizeTitle:  22,
  sizeH1:     16,
  sizeH2:     16,
  sizeH3:     16,
  sizeBody:   16,

  // 字体
  fontTitle: '方正小标宋简体',
  fontH1:    '黑体',
  fontH2:    '楷体_GB2312',
  fontH3:    '仿宋_GB2312',
  fontBody:  '仿宋_GB2312',
  fontAscii: 'Times New Roman',

  // 行距（磅）：固定 28 磅（每页 22 行）
  lineBody:   28,
  lineTitle:  32,

  // 首行缩进字符数
  firstLineChars: 2
};

// —— 识别规则表（可调）——
var GW_RULES = {
  headMaxLen:  30,          // 带序号段落的最大标题字数
  endMarks:    '。；;',     // 序号后含这些标点 → 判为正文而非标题
  cnPool:      '一二三四五六七八九十百千零〇', // 中文数字序号池
  h1Sep:       '、',        // 一级标题分隔符
  h3Seps:      '.．、',     // 三级标题分隔符
  parenL:      '（(',       // 二/四级标题左括号
  parenRFull:  '）',        // 右括号（全角）
  parenRHalf:  ')',         // 右括号（半角）
  attachKey:   '附件',      // 附件说明关键词
  datePattern: /年.*月.*日/,// 落款日期模式
  bodyMinLen:  20           // 校验器：疑似正文最小字数
};

// —— 段落角色 ——
var ROLE = {
  TITLE: 'title', H1: 'h1', H2: 'h2', H3: 'h3', H4: 'h4',
  ATTACH: 'attach', SIGN: 'sign', BODY: 'body', EMPTY: 'empty'
};
