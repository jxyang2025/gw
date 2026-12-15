# -*- coding: utf-8 -*-
"""构建 WPSJS 加载项发行包：解压后把加载项目录拷进 WPS 即可用。"""
import os, zipfile

ROOT = r"C:/Users/admin/WorkBuddy/2026-12-15-10-15-28"
SRC  = os.path.join(ROOT, "gw", "WPSJS")
OUT  = os.path.join(ROOT, "公文排版助手_WPSJS版_v1.0.zip")

# 发行包内部目录名（离线安装约定：名称_版本号）
ADDON_DIR = "gw_gongwen_1.0.0"
TOP = "公文排版助手_WPSJS版_v1.0"

INSTALL_MD = """# 公文排版助手 · WPSJS 版 —— 安装说明（先看我）

> 不用装小恐龙、不用装 Node、不用敲命令。3 步装好，重启 WPS 即用。

## 一、这是给谁用的

给**不会折腾电脑的同事**用的绿色加载项。解压后只有一个动作：复制文件夹。

## 二、安装（3 步）

1. 解压本压缩包，得到文件夹 **`{top}`**。
2. 打开目录 `{top}/jsaddons/`，里面有个文件夹 **`{addon}`**。
3. 把 **`{addon}`** 整个复制到下面这个位置：

   ```
   %APPDATA%\\kingsoft\\wps\\jsaddons\\
   ```

   怎么打开这个位置：按 `Win + R`，粘贴上面那行（含 `%APPDATA%`），回车。
   复制后完整路径应类似：
   `C:\\Users\\你的用户名\\AppData\\Roaming\\kingsoft\\wps\\jsaddons\\{addon}`

4. **重启 WPS 文字**（必须完全退出再打开）。

## 三、怎么用

打开任意 Word/WPS 文档，功能区会多出一个「**公文排版**」选项卡，4 个按钮：

| 按钮 | 作用 |
|---|---|
| 一键排版 | 全文按国标（GB/T 9704-2012）排版 |
| 选中快排 | 只重排选中的段落 |
| 格式校验 | 只读扫描问题，生成一份报告文档 |
| 恢复黑色 | 救急：把全文颜色恢复成黑色 |

首次使用建议先拿一篇不重要的公文试一遍。

## 四、常见问题

- **没看到「公文排版」选项卡？** 确认文件夹放对了位置、层级是 `jsaddons\\{addon}\\index.html`，然后彻底重启 WPS（任务栏右下角退出进程再开）。
- **字体不对？** 方正小标宋、仿宋_GB2312、楷体_GB2312 不是系统自带字体，电脑没装会自动回退成宋体。要效果一致请先装这三个字体。
- **点了没反应 / 报错？** WPS 里按 `Alt + F12` 打开 JS 控制台可看日志。
- **想改字号、页边距、识别规则？** 见包内《使用说明.md》第四节，改 `js/config.js` 里的参数，重开 WPS 生效。

## 五、卸载

删掉 `jsaddons\\{addon}` 文件夹，重启 WPS 即可。
""".format(top=TOP, addon=ADDON_DIR)

files = []
# 1) 安装说明 + 使用说明
files.append((INSTALL_MD.encode("utf-8"), os.path.join(TOP, "①先看我_安装说明.md")))
with open(os.path.join(SRC, "使用说明.md"), "rb") as f:
    files.append((f.read(), os.path.join(TOP, "②功能与改参数_使用说明.md")))

# 2) 加载项目录（保持相对结构）
for name in ["index.html", "main.js", "ribbon.xml", "package.json"]:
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
