/* ============================================================
 * ribbon.js —— 自定义功能区回调
 * 官方文档：函数名固定（OnAddinLoad / OnAction / GetImage / OnGetEnabled / OnGetVisible），
 * 加载项按名称全局查找，故显式挂到 window。
 * ============================================================ */

// 加载项初始化（ribbon.xml 的 onLoad 指定）
function OnAddinLoad(ribbonUI) {
  try { if (typeof wps !== 'undefined') wps.ribbonUI = ribbonUI; } catch (e) { /* 忽略 */ }
  return true;
}

// 按钮点击：按控件 Id 分发
function OnAction(control) {
  var id = control && control.Id ? control.Id : '';
  try {
    switch (id) {
      case 'btnFormatAll':     GW_FormatAll();      break;
      case 'btnQuickFormat':   GW_QuickFormat();    break;
      case 'btnCheck':         GW_Check();          break;
      case 'btnRestoreColor':
        if (GW_RestoreColor()) alert('已将全文（含页眉页脚）字体颜色恢复为黑色。');
        break;
      default:
        console.warn('[GW] 未知按钮：' + id);
    }
  } catch (e) {
    alert('操作出错：' + (e && e.message ? e.message : e));
  }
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
