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
  if (dir) u += '?dir=' + encodeURIComponent(dir);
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
      case 'btnRedSettings':   GW_OpenAddonDialog('redhead.html', '红头模板设置 - 一键套红', 940, 700); break;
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
