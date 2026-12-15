/* ============================================================
 * config.js —— 国标参数配置 + 识别规则表（集中可调）
 * 依据 GB/T 9704-2012《党政机关公文格式》
 * 识别规则来自两篇真实公文实测（2026-12-15）：
 *   带序号段落须"字数≤HEAD_MAX_LEN 且不含 END_MARKS 标点"才算标题。
 * ============================================================ */

// —— 国标排版参数 ——
var GW_CONFIG = {
  // 调试开关：false = 正常使用（排版成功静默、不弹任何调试信息/报告文档）；
  // 排查问题时改为 true，会生成执行报告文档并弹窗。
  debug: false,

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
  // 标题字体候选（当前机器 WPS 字体列表里没有首选时可自动回退，按顺序取第一个已安装的）
  fontTitleFallbacks: ['方正小标宋_GBK', '方正小标宋简体_GBK', '方正大标宋简体'],
  fontH1:    '黑体',
  fontH2:    '楷体_GB2312',
  fontH3:    '仿宋_GB2312',
  fontBody:  '仿宋_GB2312',
  fontAddressee: '楷体_GB2312',   // 主送机关（抬头）：顶格楷体_GB2312 三号
  fontAscii: 'Times New Roman',

  // 行距（磅）：固定 28 磅（每页 22 行）
  lineBody:   28,
  lineTitle:  32,

  // 首行缩进字符数
  firstLineChars: 2,

  // 页码（GB/T 9704-2012 7.5）：
  // 4号半角宋体阿拉伯数字，数字左右各放一条一字线；单页码居右空一字、双页码居左空一字；
  // 一字线上距版心下边缘 7mm —— 本机 WPS 实测 FooterDistance=2.46cm 时横线上缘正好距版心下 7mm。
  pageNumber: {
    enable: true,
    font: '宋体',
    size: 14,             // 四号
    dash: '—',            // 一字线
    oddRightChars: 1,     // 单页码居右空一字
    evenLeftChars: 1,     // 双页码居左空一字
    footerDistanceCm: 2.46,
    skipFirstPage: false  // 国标未要求首页隐藏；需要时可改 true
  }
};

// —— 识别规则表（可调）——
var GW_RULES = {
  headMaxLen:  30,          // 带序号段落的最大标题字数
  titleMaxLen: 50,          // 文档大标题最大字数（长标题也能识别）
  signMaxLen:  30,          // 落款署名/日期最大字数
  addresseeMaxLen: 60,      // 主送机关（抬头）最大字数
  endMarks:    '。；;',     // 序号后含这些标点 → 判为正文而非标题
  cnPool:      '一二三四五六七八九十百千零〇', // 中文数字序号池
  h1Sep:       '、',        // 一级标题分隔符
  h3Seps:      '.．、',     // 三级标题分隔符
  parenL:      '（(',       // 二/四级标题左括号
  parenRFull:  '）',        // 右括号（全角）
  parenRHalf:  ')',         // 右括号（半角）
  attachKey:   '附件',      // 附件说明关键词
  // 落款日期：支持"2026年12月15日""2026年10月""二〇二六年十月"（年月/无日均可）
  datePattern: /^[〇零○O0-9一二三四五六七八九十]{4}\s*年\s*[〇零○0-9一二三四五六七八九十]{1,2}\s*月(\s*[〇零○0-9一二三四五六七八九十]{1,3}\s*日)?$/,
  bodyMinLen:  20           // 校验器：疑似正文最小字数
};

// —— 段落角色 ——
var ROLE = {
  TITLE: 'title', H1: 'h1', H2: 'h2', H3: 'h3', H4: 'h4',
  ADDRESSEE: 'addressee',
  TABLE: 'table', TABLE_CAPTION: 'table_caption',
  ATTACH: 'attach', SIGN_NAME: 'sign_name', SIGN_DATE: 'sign_date',
  SIGN: 'sign_date', BODY: 'body', EMPTY: 'empty'
};
