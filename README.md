## 公文排版助手 for Word/WPS



根据《党政机关公文格式国家标准》(GB/T 9704—2012)的格式要求，快速设置页面版式、快速设置常用文字格式、插入常用符号、版头、版记、公文页码、红线等。

支持对文字的快速排版，中文首行缩进2字符、删除空白，断句重排等。

支持对文档盖章、可以在文档同目录下生成 PDF/ doc /图片 格式的副本。

可广泛用于各类规范文本的排版。

插件支持 VBA 脚本,可以在此处`VBA Script`文件夹查看和下载vba脚本, 也可到 [VBA脚本讨论组](https://github.com/xkonglong/gw/discussions)
VBA 脚本可以实现自动排版等复杂的且个性化的操作.
![vba](https://gw.xkonglong.com/img/screenshots.gif)

点此查看 [VBA指南](VBA指南.md)

本插件完全免费，承诺不含任何恶意代码。

同步说明：本仓库已同步上游 xkonglong/gw 源码（含 C# VSTO 工程与新增 VBA 脚本），遵循 upstream 的 [MIT 协议](MIT_License.md)。

## 国标配置版（本仓库新增）

在 `公文自动排版2026.vba` 基础上做的**参数国标化/配置化**改造，符合 GB/T 9704-2012：

- `VBA Script/公文自动排版2026_国标配置版.vba` —— 顶部集中配置区，页边距 3.7/3.5/2.8/2.6cm、正文仿宋_GB2312 三号、固定行距 28 磅，识别逻辑与原版权信息保持不变
- `VBA Script/公文选中快排.vba` —— 只重排选中的段落（局部修正），未选中则提示退出，不误改全文；顶部有可调「识别规则表」
- `VBA Script/公文格式校验器.vba` —— 只读扫描页边距/页码/空行/缩进/字体字号/行距/落款，生成问题报告文档；识别规则表与快排同步
- `VBA Script/公文排版一键菜单.vba` —— 三合一入口，运行后弹菜单选 1 全文排版 / 2 选中快排 / 3 格式校验；给同事分发只装这一个文件
- `VBA Script/一键恢复黑色.vba` —— 救急：排版中途出错导致全文变蓝时，运行它立刻恢复黑色（只改颜色，不动其他格式）
- `VBA Script/国标配置版_使用说明.md` —— 全部脚本的用法、参数修改（含**识别规则表调参指南**）、出错处理、改动明细

> 上述脚本已加入**错误兜底**：中途任何一步出错都会自动恢复字体颜色并弹窗报告出错步骤，不会再让文档停留在蓝色标记状态。

## WPSJS 加载项（本仓库新增，不依赖小恐龙）

`WPSJS/` 是一个 **WPS 客户端 JSAPI 加载项**（非 WebOffice 云端版），直接在 WPS 文字里以功能区按钮运行，**无需安装小恐龙插件**：

- 4 个按钮：一键排版 / 选中快排 / 格式校验 / 恢复黑色
- 国标参数与识别规则与 VBA 版一致，集中在 `WPSJS/js/config.js` 可调
- 全程 try/catch/finally，从设计上杜绝"全文变蓝"事故
- 结构：`ribbon.xml` + **`js/main.js`**（入口，WPS 自动生成的 index.html 引用的就是它；根目录再放一份 `main.js` 兼容旧版）+ `js/util|config|format|ribbon.js` + `images/`；**不带 index.html**（WPS 启动时自动生成并引入 `js/main.js`）
- ⚠️ 真机实测坑：如果 `js/main.js` 缺失（只放在根目录），WPS 能正常显示选项卡/按钮但**点击毫无反应**——因为脚本根本没被加载。已真机验证 12.1.0.21915 自动生成的 index 写的是 `src='js/main.js'`。
- 2026-12-15 真机复测修复（真实公文样本）：
  - **大标题**不再只靠"居中"判断——文档首个非空段（无序号/无句末标点/非主送机关）直接识别为大标题，套 `方正小标宋简体` 二号 22 磅、居中、固定 32 磅；字体按本机字体列表自动回退（`方正小标宋_GBK` 等）
  - **落款**：署名与日期同段（软回车）自动拆两段；署名右对齐右缩进 2 字（32 磅）、成文日期右空 4 字（64 磅）、落款前空一行；支持 `2026年10月` 等无"日"日期

详见 [WPSJS 使用说明](WPSJS/使用说明.md)。

### 📦 现成发行包（发给同事用这个）

**[releases/公文排版助手_WPSJS版_v1.0.zip](releases/公文排版助手_WPSJS版_v1.0.zip)** —— 解压即用，同事不用装 Node、不用敲命令：

1. 解压，把 `jsaddons/gw_gongwen_1.0.0` 文件夹整个拷到 **`%APPDATA%\kingsoft\wps\jsaddons\`**
   （即 `C:\Users\你\AppData\Roaming\kingsoft\wps\jsaddons\`；**不是** WPS 安装目录 `AppData\Local\kingsoft\WPS Office\...`）
2. 在 `jsaddons\publish.xml` 的 `<jsplugins>` 内追加一行注册（包内 `③注册片段_publish.xml.txt` 有现成片段，**别删已有的思享排版助手**）：
   ```xml
   <jsplugin name="gw_gongwen" enable="enable_dev" url="file://" type="wps" version="1.0.0"/>
   ```
   UTF-8 保存。WPS 靠这个清单发现加载项，光拷目录不注册不会显示。
3. 完全退出并重启 WPS 文字，功能区出现「公文排版」选项卡

包内 `①先看我_安装说明.md` 有完整步骤与排错。想二次打包运行 `python WPSJS/build_release.py`（产物在仓库根目录）。

> 发行包由 `WPSJS/build_release.py` 生成，源码改动后重跑该脚本即可刷新。



