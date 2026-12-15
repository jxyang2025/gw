# -*- coding: utf-8 -*-
"""构建 WPSJS 加载项发行包：解压后拷目录 + 在 publish.xml 注册即可用。

要点（依据 WPS 官方加载项开发说明 + 本机实测）：
1. 加载项目录在【用户数据目录】%APPDATA%\\kingsoft\\wps\\jsaddons，不是 WPS 程序安装目录。
2. WPS 靠 publish.xml 清单发现加载项 —— 光拷目录不注册不会加载。
3. 加载项目录内【不要自带 index.html】—— WPS 启动会自动生成它来引入 main.js。
4. publish.xml 的 name/version/type 必须与目录名 名称_版本 一致，type=wps 表示文字组件。
"""
import os, zipfile

ROOT = r"C:/Users/admin/WorkBuddy/2026-12-15-10-15-28"
SRC  = os.path.join(ROOT, "gw", "WPSJS")
OUT  = os.path.join(ROOT, "公文排版助手_WPSJS版_v1.0.zip")

ADDON_DIR = "gw_gongwen_1.0.0"   # 离线安装目录名约定：名称_版本号
ADDON_NAME = "gw_gongwen"
ADDON_VER  = "1.0.0"
TOP = "公文排版助手_WPSJS版_v1.0"

# publish.xml 中需要追加的一行（不能整体替换，用户可能已装思享等其它加载项）
PUBLISH_LINE = '    <jsplugin name="{n}" enable="enable_dev" url="file://" type="wps" version="{v}"/>'.format(n=ADDON_NAME, v=ADDON_VER)

PUBLISH_MD = """# 注册片段 —— 复制这一行到 publish.xml

在下面这个文件的 `<jsplugins>` 和 `</jsplugins>` 之间**追加一行**（不要删掉已有的思享排版助手）：

```
{appdata}\\kingsoft\\wps\\jsaddons\\publish.xml
```

要追加的行（name/version 必须与加载项文件夹名 `{addon}` 完全一致）：

```xml
{line}
```

修改后完整的 publish.xml 应类似（保留了原来的思享）：

```xml
<?xml version="1.0" encoding="UTF-8"?>
<jsplugins>
    <jspluginonline name="思享排版助手" url="https://www.sxpaiban.cn/wps/" enable="enable_dev" type="wps" install="https://sxpaiban.cn"/>
    {line}
</jsplugins>
```

> 注意：用 **UTF-8 编码**保存；如果 WPS 正开着，先退出再改，避免被 WPS 启动时改写覆盖。
""".format(appdata=r"%APPDATA%", addon=ADDON_DIR, line=PUBLISH_LINE)

INSTALL_MD = """# 公文排版助手 · WPSJS 版 —— 安装说明（先看我）

> 🔧 **2026-12-15 最新修复版（覆盖更新）**：
> ① 大标题不再只认"居中"——文档首段自动识别为大标题，套 **方正小标宋简体 二号(22磅)居中、固定 32 磅**；
> ② 落款署名与日期同段（软回车换行）会自动拆成两段，分别**右对齐、右空 2 字 / 右空 4 字**，落款前空一行；`2026年10月` 这类无"日"日期也能识别；
> ③ 标题字体按本机字体列表自动回退（首选方正小标宋简体，缺失时用方正小标宋_GBK 等）。
> 之前修过"点击没反应"（回调 return true / 取文档对象兼容 / 自动执行报告文档）。
> **已装旧版的用户**：直接用本包 `jsaddons\\{addon}` 里的文件**覆盖**原目录内容即可，publish.xml **不用改**，然后彻底退出重启 WPS。若重启时弹"加载项已被修改，是否继续加载"，点**确定**。

> 不用装小恐龙、不用装 Node、不用敲命令。4 步装好，重启 WPS 即用。

## ⚠️ 先分清两个目录（最容易搞错）

- ❌ **不是** WPS 的安装目录：
  `C:\\Users\\你\\AppData\\Local\\kingsoft\\WPS Office\\12.1.0.xxxx\\`
  （里面的 office6 / utility / wtoolex 是程序文件，加载项**不放这里**）
- ✅ **是** 用户数据目录：
  `C:\\Users\\你\\AppData\\Roaming\\kingsoft\\wps\\jsaddons\\`

最快打开方式：按 `Win + R`，粘贴 `%APPDATA%\\kingsoft\\wps\\jsaddons` 回车。

## 一、安装（4 步）

1. 解压本压缩包，得到文件夹 **`{top}`**。
2. 打开 `%APPDATA%\\kingsoft\\wps\\jsaddons`（按上面方法打开）；把 `{top}/jsaddons/` 里的文件夹
   **`{addon}`** 整个复制进来。最终层级应是：
   `jsaddons\\{addon}\\ribbon.xml`、`jsaddons\\{addon}\\main.js` ……

   > 加载项目录里**不需要 index.html**，WPS 启动时会自己生成，别手动建。

3. 在 `jsaddons` 目录找到 `publish.xml`（没有就用记事本新建一个），用记事本打开，
   在 `<jsplugins>` 与 `</jsplugins>` 之间**追加一行**（保留已有的思享排版助手，别删）：

   ```xml
   {line}
   ```

   详见包内《③注册片段_publish.xml.txt》。用 **UTF-8** 编码保存。

4. **完全退出并重启 WPS 文字**（任务栏右下角退出进程再开，必须彻底重启）。

## 二、怎么用

打开任意 Word/WPS 文档，功能区会出现「**公文排版**」选项卡，4 个按钮：

| 按钮 | 作用 |
|---|---|
| 一键排版 | 全文按国标（GB/T 9704-2012）排版 |
| 选中快排 | 只重排选中的段落 |
| 格式校验 | 只读扫描问题，生成一份报告文档 |
| 恢复黑色 | 救急：把全文颜色恢复成黑色 |

点击"一键排版"或"选中快排"后，WPS 会**自动新开一份"执行报告"文档**（写明处理了多少段、有无错误和环境诊断）——这是正常的，不是出错。若排版没达到预期，把这份报告内容截图发我即可精准定位。

首次使用建议先拿一篇不重要的公文试一遍。

## 三、常见问题

- **没看到「公文排版」选项卡？** 按顺序查：
  ①目录放对没（`jsaddons\\{addon}\\`，不是 WPS 安装目录）；
  ②`publish.xml` 里加那行没、是不是 UTF-8；
  ③`publish.xml` 的 name/version 和文件夹名 `{addon}` 完全一致；
  ④WPS 是**彻底退出后重启**的。
- **字体不对？** 方正小标宋、仿宋_GB2312、楷体_GB2312 非系统自带，没装会回退成宋体。
- **点了没反应 / 报错？** WPS 里按 `Alt + F12` 打开 JS 控制台看日志。
- **想改字号、页边距、识别规则？** 见《②功能与改参数_使用说明.md》第四节，改 `js/config.js`，重开 WPS 生效。

## 四、卸载

删掉 `publish.xml` 里加的那一行，再删掉 `jsaddons\\{addon}` 文件夹，重启 WPS。
""".format(top=TOP, addon=ADDON_DIR, line=PUBLISH_LINE)

files = []
files.append((INSTALL_MD.encode("utf-8"), os.path.join(TOP, "①先看我_安装说明.md")))
with open(os.path.join(SRC, "使用说明.md"), "rb") as f:
    files.append((f.read(), os.path.join(TOP, "②功能与改参数_使用说明.md")))
files.append((PUBLISH_MD.encode("utf-8"), os.path.join(TOP, "③注册片段_publish.xml.txt")))

# 加载项目录：不再打包 index.html（WPS 自动生成），只放 main.js/ribbon.xml/package.json + js/ + images/
for name in ["main.js", "ribbon.xml", "package.json"]:
    with open(os.path.join(SRC, name), "rb") as f:
        files.append((f.read(), os.path.join(TOP, "jsaddons", ADDON_DIR, name)))
for sub in ["js", "images"]:
    d = os.path.join(SRC, sub)
    for fn in sorted(os.listdir(d)):
        with open(os.path.join(d, fn), "rb") as f:
            files.append((f.read(), os.path.join(TOP, "jsaddons", ADDON_DIR, sub, fn)))

with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
    for data, arc in files:
        z.writestr(arc, data)

print("OK ->", OUT)
for data, arc in files:
    print("  %6d  %s" % (len(data), arc))
