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

  // 页眉/页脚距边界（厘米）：模板实测值为 1.5 / 2.8；
  // 页码一字线上缘距版心下边缘 7mm 用 2.46，故页码距离单独由 pageNumber.footerDistanceCm 控制
  headerCm: 1.5,
  footerCm: 2.8,

  // 排版模块开关（"参数设置"对话框可改；false = 该模块不处理，保持文档原样）
  modules: {
    grid:      true,   // 网格排版：固定行距 28 磅（false = 不改行距）
    pageSetup: true,   // 页面设置：页边距/页眉页脚距（false = 不动页面设置）
    pageNumbers: true, // 国标页码
    addressee: true,   // 抬头（主送机关）排版
    sign:      true,   // 落款排版
    attach:    true,   // 附件说明排版
    table:     false,  // 表格排版：true = 表格内文字也重排为仿宋三号（默认 false 保持表格原样）
    punctFix:  false   // 修正标点：正文里的半角分号/冒号/逗号（夹在汉字间）转全角
  },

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
  // 正文及三级标题仿宋字体链：优先方正仿宋_GB2312，本机未安装时自动回退「仿宋」
  fontH3:    '方正仿宋_GB2312',
  fontBody:  '方正仿宋_GB2312',
  fontBodyFallbacks: ['仿宋', 'FangSong', '仿宋_GB2312'],
  fontAddressee: '楷体_GB2312',   // 主送机关（抬头）：顶格楷体_GB2312 三号
  fontAscii: 'Times New Roman',

  // 行距（磅）：正文固定 28 磅（每页 22 行）。
  // 标题原为 32 磅，二号字配 32 磅固定行距留白过多、回行后更显松散；
  // GB/T 9704 未对标题行距单列数值，取与正文一致的 28 磅更紧凑协调。
  lineBody:   28,
  lineTitle:  28,

  // 标题回行（GB/T 9704 7.3.1：回行词意完整、排列对称、长短适宜、间距恰当）
  // enabled: 标题一行放不下时自动断成对称两行，避免 WPS 按字数硬折成"22字+6字"
  // maxPerLine: 每行最多字数；超过则断成两行。二号字(22pt)在 A4 版心(约442pt)约排 20 字，
  //             为留居中余量取 18。设为 0 则关闭自动断行。
  titleBreak: {
    enabled: true,
    maxPerLine: 18
  },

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
  SIGN: 'sign_date', BODY: 'body', EMPTY: 'empty', SKIP: 'skip'
};

/* ============================================================
 * 文种模板预置参数集（模仿思享"当前模板"）
 * 依据随插件分发的 16 个 dotx 模板（templates/ 目录）实测提取：14 个文种均为国标版心
 * （上3.7/下3.5/左2.8/右2.6/页眉1.5/页脚2.8），会议纪要左右 2.7。
 * 用户可在"参数设置"对话框里新增/改名/删除/另存为自己的参数集，
 * 全部保存在加载项目录 gw_profiles.json。
 * ============================================================ */
// 模板随插件一起分发：放在加载项目录的 templates/ 子目录，不再依赖桌面《公文模板》文件夹。
// 加载项内部由 file:// 自身路径推导目录；托管对话框页（newdoc/settings）由 ?dir= 传入本地加载项目录。
var GW_TEMPLATE_DIR = ((typeof GW_AddonDirPath === 'function' && GW_AddonDirPath()) || './') + 'templates/';

function GW_CloneObj(o) {
  if (Object.prototype.toString.call(o) === '[object Array]') {
    var a = [];
    for (var i = 0; i < o.length; i++) a.push(GW_CloneObj(o[i]));
    return a;
  }
  var r = {};
  for (var k in o) {
    if (o[k] && typeof o[k] === 'object') r[k] = GW_CloneObj(o[k]);
    else r[k] = o[k];
  }
  return r;
}

// 由当前 GW_CONFIG 派生一份"默认参数集"（不含 debug 运行开关）
function GW_DefaultProfileConfig() {
  var c = GW_CloneObj(GW_CONFIG);
  delete c.debug;
  return c;
}

var GW_SPECIES = ['报告', '公报', '公告', '函', '会议纪要', '决定', '决议', '命令',
                  '批复', '请示', '通报', '通告', '通知', '议案', '意见'];

var GW_PRESETS = [];
GW_PRESETS.push({ name: '国标默认', builtin: true, config: GW_DefaultProfileConfig() });
(function () {
  // 会议纪要：模板实测左右 2.7、页眉距 3.7（版头位于页眉区）
  var c = GW_DefaultProfileConfig();
  c.marginLeft = 2.7; c.marginRight = 2.7; c.headerCm = 3.7;
  GW_PRESETS.push({ name: '会议纪要', builtin: true, template: GW_TEMPLATE_DIR + '会议纪要.dotx', config: c });
})();
for (var _gwI = 0; _gwI < GW_SPECIES.length; _gwI++) {
  var _gwName = GW_SPECIES[_gwI];
  if (_gwName === '会议纪要') continue;
  GW_PRESETS.push({ name: _gwName, builtin: true, template: GW_TEMPLATE_DIR + _gwName + '.dotx', config: GW_DefaultProfileConfig() });
}

/* ============================================================
 * 一键套红 —— 红头模板默认参数（模仿思享"红头模板设置"）
 * 存 gw_redhead.json，与 gw_profiles.json 并列，格式：
 *   { version, current, templates:[{name, organ, docNo, ...}] }
 * ============================================================ */
function GW_DefaultRedhead() {
  return {
    name: '下行文',
    // 版头文字
    organ: '某某市人民政府',        // 发文机关（基础区，兼容旧版）
    organHead: '某某市人民政府',    // 红头大字机关名（优先于 organ）
    organ2: '',                     // 文种标识大字（如"专 题 会 议 纪 要"，空=单行红头）
    organ2Size: 48,                 // 文种标识字号（磅）
    docNo: '某府发〔2026〕8号',      // 发文字号
    copyNo: '',                     // 份号（左空，留空不排）
    secrecy: '无',                  // 密级：无/秘密/机密/绝密
    urgent: '无',                   // 紧急程度：无/特急/加急
    // 发文机关（红头）参数
    organFont: '方正小标宋简体',
    organSize: 48,                  // 思享实测 48 磅（二号大字按宽度自适应）
    organBold: false,
    organColor: 'red',              // red/black
    organScale: 100,                // 字符缩放比例 %
    organSpacing: 0,                // 字间距
    organBefore: 70,                // 段前磅
    organAfter: 22,                 // 段后磅
    organLine: 48,                  // 行距磅
    // 发文字号参数
    docNoFont: '方正仿宋_GB2312',
    docNoSize: 16,
    docNoBefore: 42,
    docNoAfter: 8,
    docNoLine: 28,
    // 红线参数
    redLine: true,                  // 是否画分隔红线
    redLineWeight: 3,               // 粗细（磅，思享默认3）
    redLineColor: 'red',
    redLineWidthPct: 100,           // 线宽比例 %
    blankBeforeTitle: 2,            // 红线到标题空行数
    // 版记
    imprintOn: true,
    imprintFont: '方正仿宋_GB2312',
    imprintSize: 14,                // 四号
    cc: '抄送：张三的单位，李四的单位，王二的单位。',
    issueOrgan: '某某市人民政府办公室',
    issueDate: '2026年12月5日印发',
    // 附加
    romanDigits: false              // 数字用 Times New Roman
  };
}
var GW_REDHEAD_PRESETS = [
  GW_DefaultRedhead(),
  (function () { var t = GW_DefaultRedhead(); t.name = '上行文'; t.organ = '某某市人民政府'; t.docNo = '某府呈〔2026〕12号'; return t; })(),
  (function () { var t = GW_DefaultRedhead(); t.name = '便函'; t.organ = '某某市人民政府办公室'; t.docNo = '某府办函〔2026〕5号'; t.imprintOn = false; return t; })()
];
