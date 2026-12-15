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

// 按钮点击：按控件 Id 分发。WPS 要求回调同步并 return true，否则静默失败。
function OnAction(control) {
  var id = GW_ControlId.apply(null, arguments);
  window.__gwLastId = id;
  try {
    switch (id) {
      case 'btnFormatAll':     GW_FormatAll();      break;
      case 'btnQuickFormat':   GW_QuickFormat();    break;
      case 'btnCheck':         GW_Check();          break;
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
    btnRestoreColor:'images/color.svg'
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
