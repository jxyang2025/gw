/* ============================================================
 * newdoc.js —— "新建公文"对话框：按文种模板 dotx 新建文档
 * ============================================================ */

function _e(id) { return document.getElementById(id); }

function init() {
  var st = GW_LoadProfiles();
  var box = _e('list');
  box.innerHTML = '';
  var shown = 0;
  for (var i = 0; i < st.profiles.length; i++) {
    (function (p) {
      var tpl = p.template || '';
      if (!tpl) return;   // 国标默认等无模板文件的参数集不显示
      var div = document.createElement('div');
      div.className = 'doc';
      div.innerHTML = '<div class="ico">文</div><div class="nm">' + p.name.replace(/（模板）/, '') + '</div>';
      div.addEventListener('click', function () { openTemplate(tpl, p.name); });
      box.appendChild(div);
      shown++;
    })(st.profiles[i]);
  }
  if (!shown) _e('hint').textContent = '没有找到带模板文件的参数集（模板路径在"参数设置"新增参数集时沿用所选参数集的模板）。';
}

// 模板路径统一解析到插件目录下的 templates/：
// 旧版本 gw_profiles.json 里固化的桌面路径、相对路径，都自动重拼，避免依赖桌面文件夹。
function GW_ResolveTemplate(tpl, name) {
  var dir = (typeof GW_AddonDirPath === 'function' && GW_AddonDirPath()) || '';
  var base = name ? String(name).replace(/（模板）/, '').replace(/\.dotx$/, '') : '';
  if (!tpl || /Desktop[\\/]公文模板/i.test(tpl) || /^\.\//.test(tpl) || !/\.dotx$/i.test(tpl)) {
    if (dir && base) return dir + 'templates/' + base + '.dotx';
  }
  return tpl;
}

// 生成候选路径列表：插件目录 templates/ 为首选，其次原始路径、桌面旧路径。
// ShowDialog 弹窗页的 ?dir= 偶发拿不到时，仍尽量尝试多个位置。
function GW_TemplateCandidates(tpl, name) {
  var dir = (typeof GW_AddonDirPath === 'function' && GW_AddonDirPath()) || '';
  var base = name ? String(name).replace(/（模板）/, '').replace(/\.dotx$/, '') : '';
  var c = [];
  function add(p) { if (p && c.indexOf(p) < 0) c.push(p); }
  if (dir && base) {
    add(GW_NormDir(dir) + 'templates/' + base + '.dotx');
    add(GW_NormDir(dir) + base + '.dotx');
  }
  if (tpl) add(String(tpl).replace(/^\/([A-Za-z]:)/, '$1'));
  if (base) add('C:/Users/admin/AppData/Roaming/Kingsoft/wps/jsaddons/gw_gongwen_1.0.0/templates/' + base + '.dotx');
  return c;
}

function openTemplate(tpl, name) {
  var app = GW_GetApp();
  if (!app) { alert('无法连接 WPS，请重试。'); return; }
  var cands = GW_TemplateCandidates(GW_ResolveTemplate(tpl, name), name);
  var errs = [];
  for (var i = 0; i < cands.length; i++) {
    try {
      app.Documents.Add(cands[i], false, true);
      try { window.close(); } catch (e1) { /* 忽略 */ }
      return;
    } catch (e) {
      errs.push(cands[i] + ' → ' + (e && e.message ? e.message : e));
    }
  }
  var dbg = document.getElementById('dbg');
  var info = errs.join('\n');
  if (dbg) dbg.textContent = '模板尝试记录：\n' + info;
  alert('打开「' + name + '」模板失败，已尝试：\n' + info +
        '\n\n当前目录：' + ((typeof GW_AddonDirPath === 'function' && GW_AddonDirPath()) || '(空)') +
        '\n页面地址：' + location.href);
}

try { init(); } catch (e) { alert('新建公文初始化失败：' + (e && e.message ? e.message : e)); }
