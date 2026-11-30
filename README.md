# PPT-Addin ☛[最新版下载页](https://github.com/yuwenhui2020/PPT-Addin/releases)
[![FOSSA Status](https://app.fossa.com/api/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin.svg?type=shield)](https://app.fossa.com/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin?ref=badge_shield)

> 一个用于 **PowerPoint / WPS 演示** 的插件：在幻灯片放映时实时显示网页，也可以从局域网网页控制翻页、点击与文字输入。

> **致开发者和用户**：这几天在用 AI 改进和检查代码漏洞，更新可能较频繁，也可能出现比较丑的界面；等我驯服 AI 先，预计 12 月 2 号完成本程序的集中更新。

---

## 一、使用说明

### 1.1 这是什么 / 为什么做它

想在 PPT 放映时贴一个能点、能输入的网页，现在比想象中麻烦。

微软商店里原来有个 Web Viewer 加载项。微软官方社区有一条真实提问，用户说自己的 Office 365 里这东西 2 月 12 号还能用，13 号打开就弹出"此加载项不再可用"，点进详情是 404。社区的答复也说它已经被停止支持，还附上了一个叫 LiveWeb 的替代品。问题出在加载项本身，跟用户机器没关系。

更早的办法是开发工具里的 Microsoft Web Browser 控件，靠 IE 内核撑着。IE 早就退场，拿它去开现在的网站，CSS Grid、Flexbox、ES6 这些新东西它都不认，轻则排版乱掉，重则直接白屏。

微软支持页建议的 LiveWeb 要下载 .ppam 文件再启用宏，找到它还要费一番功夫。网上能找到的替代插件多是要花钱的。只是想在课堂上放个实时页面，还想让别人免费拿去改，这些门槛就高了。

这个程序就是冲着这个缺口写的。免费开源，装上后在 PPT 里画一个占位框，放映时那个位置就是活的网页。上面这些说法能在微软官方社区的回答和微软支持页里查到，链接放在本章末尾。它能做下面这些事。

- **放映模式下实时显示网页**（自动打开，占位符位置即网页显示区域）
- **Web 控制台**：局域网翻页、普通点击、简易文字输入
- **插入二维码**：直接添加进当前 PPT 页面
- **插入符号**：支持聚焦到当前输入框
- **多显示屏正确显示**：不会放错显示屏
- **占位符内置完整网页代码**：HTML/CSS/JS 全文随 PPT 保存，可再次编辑网址与代码
- **演讲者视图与放映大屏同步显示、同步操控**：控制指令广播到两个窗口的网页覆盖层
- **便携版（免 VSTO 注册）**：托盘常驻、同样的占位符创建/编辑与放映实时网页，支持抗 C 盘还原的开机自启动方案
- **WPS 演示 与 Microsoft PowerPoint 双支持**

### 1.2 为什么选它 / 与同类产品比较

| 对比维度 | PPT-Addin | 部分同类产品 |
|---|---|---|
| 登录与隐私 | 无需登录，不采集任何用户数据 | 需要账号，可能收集使用信息 |
| 网页记录 | 不获取、不记录你添加过的网页 | 可能记录并上传 |
| 控制方式 | 纯局域网，无云端控制 | 可能存在云端管控 |
| 费用 | 完全免费、无广告 | 收费或订阅 |
| 授权 | 任意场景可用，无需征得作者同意 | 需授权或限定场景 |
| 修改与分发 | 完全开放，允许任意形式修改和分发 | 通常限制修改 |
| 稳定性 | 十多个内部版本迭代，无影响正常使用的 bug | —— |

简单说：**免费、开源、不登录、不监控、不云控、随便改**。只要别抹黑，咱们就是好朋友。

### 1.3 使用前提

#### 系统要求

要求 Office 2013 及以上（Microsoft PowerPoint 或 WPS 演示均可），并安装 **.NET Framework 4.6.2** 及以上和 **WebView2 运行时**。目标框架已从 4.8 下调为 **4.6.2**，较老系统也能运行，Win11 同样支持。硬性重点是 Office/WPS 版本需为 2013 及以上。

#### WebView2（不一定是最新版）

- [WebView2 离线安装包](https://msedge.sf.dl.delivery.mp.microsoft.com/filestreamingservice/files/038e5be3-91a2-4c14-b2eb-2fac728c8c2c/MicrosoftEdgeWebView2RuntimeInstallerX86.exe)
- [WebView2 在线安装包](https://go.microsoft.com/fwlink/p/?LinkId=2124703)

#### .NET Framework 4.6.2 及以上

点击 [.NET Framework 4.6.2 下载页](https://dotnet.microsoft.com/zh-cn/download/dotnet-framework/net462) 选择离线或在线安装包。安装工具也会在检测到缺失时自动安装运行库。

### 1.4 第一步：安装（图形安装管理工具，推荐）

点击 [下载页](https://github.com/yuwenhui2020/PPT-Addin/releases) 下载最新的 PowerPointAddIn.zip 并解压，双击 `安装工具.exe`（会自动请求管理员权限）。界面功能：

- **安装**：把插件复制到 `D:\Program Files\PPTAddin\slots\A`（**默认盘符已改为 D**，避免教学机 C 盘自动还原导致升级丢失；D 盘不可用时自动回退），自动写注册表（PowerPoint + WPS）、初始化 Web 控制台端口（8887-8892 的 urlacl 与防火墙）、注册「添加/删除程序」条目；同时把便携版部署到同目录的 `protable\`。安装目录可点「浏览」自由选择，其余相对路径保持不变。
- **修复**：先注销再完整重装（保留已装运行库），适合插件加载异常时使用。
- **检查更新 / 回滚**：见「卸载与更新」。
- **语言**：右上角切换 中文 / English，默认按系统界面语言自动选择；插件 Ribbon、任务窗格标题与控制台文案会随之显示对应语言（共用同一语言偏好）。

旧的 `安装工具.bat` 与 `register-com-addin.bat` 仍然保留，可用于命令行快速安装/注册。

### 1.5 第二步：插入网页与内置 HTML

#### 1.5.1 新建"内置完整网页代码"的占位符（推荐）

1. 在功能区【PPT插件】中点击 **新建HTML占位符**，或在任务窗格点击 **插入网页全文（HTML/CSS/JS）**。
2. 在编辑器里粘贴完整的 HTML / CSS / JavaScript 源码（不是片段，可以包含 `<!DOCTYPE html>`、`<style>`、`<script>`）。**插入模板** 给出最小示例；**插入 CDN 脚本** 可一键加入 jQuery / Chart.js / ECharts / Bootstrap 的 https 地址；**载入本地 HTML** 直接读取本机网页文件；**插入本地资源** 可把 JS/CSS/图片加入代码。
3. 代码非空时自动优先显示内置网页，编辑器不再显示"优先显示内置网页代码"开关；网址可以留空。若代码里需要引用图片/CSS/JS 等外部资源，请填写基准网址（本地 PPT 目录也可），并用 `http://pptaddin.local/文件名` 引用同目录资源。放映时会自动注入 `<base>`：file 基准为 HTML 所在目录、http(s) 基准为原网址、其余为 PPT 目录映射。
4. 点击 **保存**。当前幻灯片会出现一个灰色矩形占位符，拖动/缩放它即可决定放映时网页显示的位置与大小。
5. 保存 PPT。完整网页代码已内置在占位符里，随 PPT 文件一起保存；把 PPT 拷到别的电脑也能直接放映，不依赖外部 HTML 文件。

> 内置代码优先于网址。把代码清空即回退到网址方式加载并正常显示该网页；想减小 PPT 体积时，把大 JS/CSS/图片放到 CDN 或 PPT 同目录，用上面的按钮生成引用即可，不必把资源全文塞进占位符。编辑器顶部代码标签与代码框已修正遮挡，长代码首行可正常看到并向上滚动。

#### 1.5.2 编辑已有的网页占位符

1. 在当前幻灯片上选中那个灰色占位符（若不选，插件会自动处理本页第一个网页占位符）。
2. 点击功能区 **编辑网页代码**，或任务窗格 **编辑网页代码（网址/HTML全文）**。
3. 编辑器会读出该占位符原有的网址和完整 HTML 源码。可直接修改网址、整段代码；清空代码框即改回"仅网址"。
4. 点 **保存** 后，网址与代码都会写回同一个占位符。若正在放映，覆盖层会立即重建，修改当场生效；否则下次进入放映生效。

#### 1.5.3 插入在线网页

把网页链接复制进插件的网址输入框，点击 **添加网页**。

#### 1.5.4 插入本地 HTML / PDF（绝对路径）

用浏览器打开本地文件，把地址栏的 `file:///` 链接粘贴到网址输入框，点击 **添加网页**；也可用"选择文件"按钮选取。

#### 1.5.5 插入本地文件（相对路径，随 PPT 整体移动）

在上一条基础上勾选 **此为相对路径** 再点 **添加网页**，并确保网页文件与 PPT 放在同一目录。移动 PPT 时网页会按新目录自动定位。

#### 1.5.6 多 DPI、多显示器与演讲者视图

- 放映时，插件会为**放映大屏**和**演讲者视图**各创建一个网页覆盖层，二者显示同一份内容，跟随各自窗口翻页。
- 窗口不再按"第 1 个/第 2 个"硬编码判断：优先选择覆盖所在显示器 85% 以上的全屏窗口作为观众大屏，其余按 **DPI 归一化后的客户区面积**排序作为演讲者视图。混合 DPI 双屏下，高 DPI 屏幕上的小窗口不会再被误判为大屏。
- 显示器边界、虚拟桌面与占位符坐标统一使用 Win32 原始物理像素（`MonitorFromWindow` / `GetMonitorInfo` / `GetSystemMetrics`），不与受 DPI 感知模式影响的 WinForms 坐标混用；覆盖层跨到不同缩放比例的副屏后会自动刷新 WebView2 设备缩放，网页不会模糊或跑飞。
- Web 控制台的翻页、点击、开始/结束放映指令会**广播到两个窗口的网页覆盖层**，实现演讲者视图与真实放映大屏同步操控。若点击坐标落在网页覆盖层内，只发送网页语义点击，避免同时触发 PowerPoint 翻页。

### 1.6 放映时的按键（方向键 / ESC 交回 PPT，其余交给网页）

- **现在的按键分配**：
  - **无条件交回 PPT**：`Esc`、`←`、`↑`、`→`、`↓`。无论网页是否正在输入、也无论鼠标是否在网页界面内，翻页与退出放映始终可用。
  - **交给网页**：所有字符输入、空格、回车、Tab、退格、输入法组字，以及 `Ctrl` / `Alt` 组合键（网页内复制粘贴照常可用）。
  - **按输入焦点决定**：`PageUp`、`PageDown`、`Home`、`End`——网页正在文本输入框（`input` / `textarea` / `contenteditable`）中时留给网页；否则交回 PPT，继续兼容发送 `PageUp` / `PageDown` 的翻页笔。
- **原理（v1.0.0.10 起）**：订阅 WebView2 控制器的 `AcceleratorKeyPressed`，直接使用事件自带的虚拟键码。交回时**优先调用 PowerPoint COM 的 `SlideShowView.Next / Previous / First / Last / Exit` 直接翻页或退出**——这是关键修复：真机实验证明，点击网页后放映窗口失焦时，向放映窗口投递 `PostMessage` 按键会被 PowerPoint 忽略（这正是此前"方向键有时失灵"的根因），而 COM 调用在失焦下 100% 有效，且不抢走网页焦点，网页仍可继续输入。COM 不可用时降级到原 `PostMessage` 方案（识别 `screenClass` 全屏画布并重建标准键盘消息）。注入的焦点跟踪脚本通过 `postMessage` 上报网页当前是否有文本输入焦点。共享实现位于 `WebKeyHandoff.cs`，VSTO 与便携版同步生效。
- **为什么不会重复翻页**：按键事件只在 WebView2 持有焦点时触发（由 COM 交回翻页）；焦点本就在放映窗口时按键直接进入 PPT 原生处理，二者天然互斥。COM 动作只在 KeyDown 触发一次，KeyUp 只吞键不翻页。
- 找不到放映窗口且 COM 也不可用时不会吞掉按键，方向键会保留给网页，避免"既没到 PPT 也没到网页"。
- 诊断日志（`%LOCALAPPDATA%\PPT-Addin\webview.log` / `portable.log`）中可看到 `[按键接管] 输入焦点跟踪已注册`、`[按键接管] 订阅成功(COM翻页=启用)` 与 `[按键交回PPT] COM翻页成功 vk=... editing=0/1` 记录。

### 1.7 Web 控制台与网页同步控制

插件内置局域网 Web 控制台，可翻页、普通点击和简易输入（VSTO 版端口 8887/8888/8889，便携版 8897/8898/8899）。

网页侧若要精确同步动画、播放器、白板笔迹等状态，插件通过 WebView2 的 `PostWebMessageAsJson` 发送如下消息：

```json
{
  "type": "pptaddin-control",
  "command": "click",
  "screenX": 1920,
  "screenY": 540,
  "localX": 320,
  "localY": 180
}
```

网页内监听 `window.chrome.webview` 的 `message` 事件，并实现 `window.onPptAddinControl(evt)` 即可接收。未实现时，插件使用内置回退：`click` 会对 `localX/localY` 处的元素调用 `click()`，`next/prev/first/last` 会派发对应方向键事件。

```html
<script>
window.onPptAddinControl = function (evt) {
  if (evt.command === 'next') player.playNext();
  if (evt.command === 'click') highlight(evt.localX, evt.localY);
};
</script>
```

### 1.8 卸载与更新

#### 卸载

打开 [PowerPoint]-[文件] 菜单 - 右下角 [选项] - 左侧 [加载项] - 管理:COM加载项 [转到] - 左侧 [PowerPointAddIn] - 右侧 [删除]。

#### 更新（A/B 无干扰更新）

安装管理工具内置借鉴 AhoChatA 的自动更新机制，并补齐了校验与槽切换：

- 安装目录采用双槽结构：`slots\A` 与 `slots\B`，`current.txt` 记录当前激活槽。
- 点「检查更新」时从 GitHub 读取 `update.json`（版本清单），有新版本则把更新包下载并校验 SHA256 后解压到**非激活槽**，再切换指针与注册表 Manifest。正在放映的 PowerPoint 仍使用旧槽文件，**不会因覆盖正在使用的 DLL 而崩溃**；下次启动 PowerPoint 才加载新版本，全程无干扰。
- 若新版异常，点「回滚到另一槽」即可瞬间切回上一个版本。
- 发布者维护版本清单：`build.bat` 已自动生成带版本号的 ZIP；按 `update.json.template` 填写 `version` / `url` / `sha256` / `notes`，上传到 GitHub 仓库根目录即可。同时更新根目录 `version.md` / `release.md`，并把 `PPTAddinPortable-v<版本>.zip` 传到同名 Release，供安装工具的「便携版下载」面板使用。客户端读取失败（离线/网络错误）会静默跳过，不打扰用户，且每天最多自动检查一次。

也可以手动更新：把新版文件复制到安装目录覆盖，或重新运行安装。

#### 本章背景资料来源

- [微软官方 Q&A 用户反馈 Web Viewer 加载项报错与官方答复](https://learn.microsoft.com/zh-cn/answers/questions/5426229/powerpoint-web-viewer?page=2)
- [微软支持 向幻灯片添加实时网页](https://support.microsoft.com/zh-cn/office/%E5%90%91%E5%B9%BB%E7%81%AF%E7%89%87%E6%B7%BB%E5%8A%A0%E5%AE%9E%E6%97%B6%E7%BD%91%E9%A1%B5-d49870cc-d037-46f9-88b6-8118e9c3949c)

---

## 二、部署与兼容方案

### 2.1 便携版（无需 VSTO 注册，目录 `protable`）

VSTO 安装/注册在受限教学机上往往不可行，因此提供功能对等的独立 WinForms 程序 `PPTAddinPortable.exe`。它不需要管理员权限、不写 COM 加载项注册表，双击即用；构建产物位于包内 `protable\`，安装后位于 `<安装目录>\protable\`。

- **功能与 VSTO 版对齐**：通过 COM 连接正在运行的 PowerPoint / WPS（先 `PowerPoint.Application`，回退 `Kwpp.Application`），读取 `WebViewContainer_` 占位符；支持新建内置 HTML 占位符、编辑已有占位符的网址与 HTML 全文、放映实时网页、按客户区物理像素精确定位、多 DPI/多屏与演讲者视图分别覆盖、控制指令广播。占位符 Tag 格式与 VSTO 版完全一致，同一份 PPT 两端通用。
- **入口**：双击托盘图标打开控制面板（唯一主界面）；重复双击或点托盘菜单「打开控制面板」只会把已打开的窗口恢复并前置，不会创建第二个窗口，前置通过临时 TopMost 切换实现，不会一直锁定置顶。托盘右键也可直接新建/编辑占位符、二维码生成器、特殊符号、开关 Web 控制台、切换语言、退出（二维码与符号工具与 VSTO 任务窗格同款）。便携版 Web 控制台使用独立端口 8897/8898/8899，避免与 VSTO 版 8887/8888/8889 冲突。
- **Office 忙碌重试**：两版的占位符创建与 `Shape.Tags` 读写都通过 `ComRetry.cs` 自动重试 `RPC_E_CALL_REJECTED (0x80010001)` / `RPC_E_SERVERCALL_RETRYLATER (0x8001010A)`，最多 10 秒。这样在 PowerPoint/WPS 正忙（弹模态框、切幻灯片等）时点「添加网页占位符」不会立刻报「被呼叫方拒绝接收呼叫」。
- **与 VSTO 版互斥**：VSTO 插件启动时持有命名互斥体 `Local\PPTAddin_VstoRunning` 并写心跳文件 `vsto-running.signal`（30 秒刷新）；便携版每秒检测，发现信号有效即暂停自己的实时网页覆盖层，避免双层生效。VSTO 退出或异常崩溃后互斥体自动释放、心跳文件 120 秒后过期，便携版自动恢复。
- **开机自启动（抗 C 盘还原）**：开启时在 `protable` 目录生成 `enable-autostart.cmd`，并把带 `/autostart` 参数的 exe 路径写入 HKCU Run 键。**请先关闭系统还原再启用**，这样注册表项才会保留；若日后被还原清掉，可手工运行该脚本补回。
- **取消自启动的正确方式**：取消时**不删除注册表项**（C 盘还原会让删除操作白做甚至行为反转），而是在同目录生成**无后缀哨兵文件 `删除我恢复自启动`**。此后由注册表带 `/autostart` 参数拉起的进程检测到该文件会立即退出，实现开机不自启动；人工双击便携版（不带该参数）仍可正常打开控制面板。想恢复自启动时，**删除该哨兵文件**即可，无需重跑脚本。
- **便携 WebView2 选择**：托盘菜单的 WebView2 项打开同目录 `webview2-portable.config`；默认 `mode=auto` 会按系统在 `Win7_109` / `Win7Plus` 两个固定版目录间选择，无可用目录时回退系统 WebView2。放映一次后菜单直接显示生效或回退结果。

### 2.2 WPS 完整支持（通用 COM 加载项）

构建产物目录中的 `register-com-addin.bat` 是通用 COM 加载项注册脚本，同时为 PowerPoint 与 WPS 演示注册，覆盖当前用户(HKCU)以及 32/64 位注册表位置：

- 双击 `register-com-addin.bat`：仅为当前用户注册（推荐，无需管理员权限）。
- `register-com-addin.bat /all`：额外注册到系统级 32/64 位位置（需以管理员身份运行）。
- `register-com-addin.bat /status`：查看当前注册状态。
- `register-com-addin.bat /uninstall`：卸载所有注册项。

然后在 WPS 中打开 [文件]-[选项]-[信任中心]-[受信任的加载项]-[启用所有第三方 COM 加载项]，勾选并重启 WPS 即可。插件内部已针对 WPS 做兼容处理（以稳定的 SlideID 而非 COM 对象引用管理网页覆盖层，COM/UI 调用统一封送回主线程），可避免重复创建 WebView2 导致的闪烁与闪退。

### 2.3 Win7 / Win8.1 兼容性（重要）

插件本体已降到 .NET Framework 4.6.2，可运行于 Win7 + Office 2013/2016。但 **WebView2 运行时在 Win7/8/8.1 上最高只支持 109.0.1518.78**（110 起要求 Win10+），自动更新版（Evergreen）会升级到不受支持的版本导致网页显示失效。推荐用下面的 **便携内置（固定版）** 方式部署 109 固定版：

- 固定版运行时包名为 `Microsoft.WebView2.FixedVersionRuntime.109.0.1518.78.x64.cab`（或 x86），从 [Microsoft Update Catalog](https://www.catalog.update.microsoft.com/Search.aspx?q=Microsoft.WebView2.FixedVersionRuntime.109.0.1518.78) 搜索下载。
- 在安装管理工具里选"便携内置"，粘贴 CAB 地址或选择本地 CAB，点"下载并安装"即可；管理器会用系统 `expand.exe -F:*` 解包（微软推荐方式），并验证 `msedgewebview2.exe` 存在。
- 若坚持用系统 Evergreen：Win10/11 任意版本可用；Win7/8/8.1 检测到版本 > 109 会被阻止并提示改用固定版。
- 环境卡片与 WebView2 管理面板都会实时显示检测结果与不兼容提示。

### 2.4 WebView2 运行时管理（下载 / 安装控制 / 便携版）

安装管理工具主界面下半部分是 **WebView2 运行时管理面板**，可独立检测、下载、安装 WebView2，不影响插件本身的安装状态：

- **环境检测**：显示系统 Evergreen 版本与架构（x86/x64/per-user）、随包便携固定版版本与目录、当前"有效运行时"及是否兼容；点"刷新检测"随时更新。
- **两种安装方式**：
  - **系统安装（Evergreen）**：默认用微软官方引导程序在线安装（地址 `https://go.microsoft.com/fwlink/p/?LinkId=2124703`），安装后再次检测确认；Win7/8/8.1 上会先弹出兼容性警告。
  - **便携内置（固定版）**：把固定版本 CAB 解包到插件目录的 `WebView2Runtime\`，同时同步到 A/B 两槽——**不写注册表、不依赖系统运行时**，适合无网络/受限环境或 Win7/8/8.1。支持粘贴 Microsoft Update Catalog 的 CAB 下载地址，或点"选择本地CAB"直接选已下载的包。
- **下载控制**：实时显示下载速度（KB/s 或 MB/s）、已下载大小、进度条与阶段说明；可 **暂停 / 继续 / 取消**。已下载部分保存在 `.partial` 文件，支持 HTTP Range **断点续传**；完成后校验 SHA256（如提供），校验通过才原子落地。
- **便携版分发**：`build.bat` 会自动把项目根目录 `WebView2Runtime\` 目录打进分发包（如存在）。接收方无需安装系统 WebView2，插件会自动优先加载包内固定版。部署时会自动执行 `icacls` 授权（ALL APPLICATION PACKAGES 等，微软对固定版的强制要求）。

### 2.5 WebView2 运行时选择（减少安装耗时 / 使用现成运行时）

为避免每次部署都下载安装 WebView2，两版都支持直接使用现成的固定版运行时目录，并在放映后给出明确结果：

- **VSTO 插件**：任务窗格点「WebView2 设置（系统/自定义，查看放映结果）」。可勾选「使用系统 WebView2」或「使用用户自定义 WebView2（固定版目录）」，手工浏览或直接「自动查找已部署的固定版运行时」（检查安装目录、程序目录、LocalAppData）。选择保存在注册表，因为 VSTO DLL 运行时会被临时复制，放程序目录的配置文件不可靠。保存时若未在放映，会立即释放覆盖层并重置共享环境，下次放映生效；若正在放映则提示重启 PowerPoint。
- **便携版**：读取 exe 同目录的 `webview2-portable.config`（找不到时自动写带注释模板）。`mode=auto` 按系统在 `win7=WebView2Runtime\Win7_109`（Win7/8/8.1）与 `win7plus=WebView2Runtime\Win7Plus`（Win10/11）间自动选择；`mode=custom` 用 `custom=` 指定的任意目录；`mode=system` 强制系统 Evergreen。托盘菜单点 WebView2 项可用记事本打开配置，改完重启便携版生效。
- **放映一次后的提示**：VSTO 设置窗体与任务窗格、便携版托盘菜单与控制面板都会显示「用户自定义 WebView2 已生效（版本/目录）」或「自定义失败，已回退系统 WebView2 保底显示（原因）」。自定义目录不存在、缺少 `msedgewebview2.exe`、版本查询为空或环境创建异常时都会自动回退系统运行时，不会白屏。
- **两套便携固定版目录**：`WebView2Runtime\Win7_109`（必须 109.0.1518.78）与 `WebView2Runtime\Win7Plus`（Win7 以上平台可用较新固定版，推荐 1.0.3351.48）。微软 CAB 需自行从 Microsoft Update Catalog 下载，然后用 `WebView2Runtime\extract-cab.bat <CAB路径> win7|win7plus` 解包并自动授权 AppContainer。详见 `WebView2Runtime\README.txt`。
- **原生加载器必须随包分发**：`Microsoft.Web.WebView2.Core.dll` 需要 `runtimes\win-x86|win-x64|win-arm64\native\WebView2Loader.dll`。便携版工程已显式复制这三个 DLL；如果只复制 exe 或漏掉 `runtimes` 子目录，即使系统已装 WebView2 也会误报「未检测到可用的 WebView2 运行时（0x8007007E）」。现在遇到这种情况会在错误详情里直接提示「WebView2Loader.dll 加载失败」，而不是笼统建议重装运行时。

### 2.6 便携版 GitHub 下载（安装工具内）

安装工具新增「便携版下载（GitHub）」面板，版本管理方式与 AhoChatA 一致：

- **版本检查**：点「检查版本」后经 gh-proxy 读取本仓库 `version.md`，用分段数值比较判断是否有新版（缺失段按 -1 计，`1.0 < 1.0.0 < 1.10`）；同时读取 `release.md` 显示更新说明。gh-proxy 返回 GitHub blob 页面时会自动清洗 HTML 提取文件内容；离线或读取失败时静默提示，不影响安装/卸载。
- **下载地址**：自动生成 `https://gh-proxy.org/https://github.com/yuwenhui2020/PPT-Addin/releases/download/v<版本>/PPTAddinPortable-v<版本>.zip`，可在文本框中手工修改；"GitHub 发布页"按钮直达 Releases。
- **ZIP 下载**：复用可暂停下载器（实时速度/进度、断点续传），压缩包落地 `%LOCALAPPDATA%\PPT-Addin\downloads\`，「打开下载目录」可直接查看。下载完解压即用，无需 VSTO 注册。
- **发布者操作**：`build.bat` 每次构建都会按 `version.md` 的版本号生成 `PPTAddinPortable-v<版本>.zip`（含 `protable` 全部文件与 WebView2 目录），把它连同更新的 `version.md` / `release.md` 上传到同名 GitHub Release 即可；版本比较逻辑会自动提示接收方更新。

---

## 三、支持作者

### 3.1 关于开源

本项目完全免费开源，所有功能代码均已开放。如果这个项目对你有帮助，欢迎打赏支持作者，你的鼓励是持续维护的动力。

### 3.2 打赏作者

退款不支持，请确认后扫码。两个二维码分别对应支付宝收款与微信收款，金额随意。插件内也可通过「打赏作者」菜单打开同样的收款二维码窗口（VSTO 版在顶栏「ppt网页插件」菜单与任务窗格中，便携版在系统托盘菜单中）。窗口初始为旧版的 150%，可拖拽窗口边缘继续放大，按 ESC 关闭。

<table>
  <tr>
    <td align="center" width="340">
      <b>支付宝收款</b><br>
      <img src="alipay.jpg" alt="支付宝收款二维码" width="300">
    </td>
    <td align="center" width="340">
      <b>微信收款</b><br>
      <img src="wechat.jpg" alt="微信收款二维码" width="300">
    </td>
  </tr>
</table>

---

## 四、开发者指南

> **本仓库现为全部功能的完整代码**：网页显示、**占位符内置完整 HTML/CSS/JS 源码并可二次编辑**、Web 控制台（局域网翻页/点击/文字输入）、二维码、符号插入、多 DPI/多屏放映、演讲者视图同步操控、PowerPoint 与 WPS 双支持，均在源码中实现，无删减、无占位。编译环境：Visual Studio 2022，目标框架 **.NET Framework 4.6.2**（已由 4.8 下调，兼容更多老系统）。主要技术：WebView2、C#。

### 4.1 编译与构建

命令行快速构建：双击 `build.bat`（默认 Release），也可执行 `build.bat Debug`。**运行完 `build.bat` 即自动生成 `编译好的成品\`，内分 `vsto安装包插件\`（VSTO 安装包）与 `Portable便携版\`（免注册便携版）两个可直接分发的目录，同时在 `编译好的成品\` 根目录生成带版本号的 ZIP 压缩包**（`PPTAddin-VSTO-v<版本>.zip`、`PPTAddinPortable-v<版本>.zip`，以及固定名 `PPTAddinPortable.zip`，版本号取自仓库根目录 `version.md`），每次构建都会清空并刷新它们。这些 ZIP 可直接上传 GitHub Releases，供安装工具内的「便携版下载」面板获取。

脚本会自动定位 MSBuild、在缺失时还原 NuGet 包，同时编译 **VSTO 插件**、**安装工具 `安装工具.exe`（源码工程仍为 SetupManager）** 与 **免注册便携版 PPTAddinPortable**，并把完整可部署包整理到 `tmp\build\<配置>`；该目录不会提交到 GitHub。构建全程静默：**不生成任何 `.pdb`/`.ilk`/`.idb` 调试文件、不在程序集中嵌入调试路径、抑制编译警告**（真正的编译错误仍会中断构建）。便携版产物单独放在包内 `protable\` 目录，与 VSTO 版清晰区分。构建产物包内的 `安装工具.exe` 是安装/卸载/修复/更新与便携版下载的统一入口（已内置 UAC 提权清单，右键「以管理员身份运行」或双击均会请求提权）。

### 4.2 强签名与发行版证书

项目使用自签名证书 **`PPT网页插件发行版`**（`CN=PPT网页插件发行版, O=PPTAddin, OU=发行版, C=CN`）做 VSTO 清单签名：`PPT网页插件发行版.pfx` 用于清单签名，`PPT网页插件发行版密钥.snk` 是同一 RSA 私钥导出的 CAPI PRIVATEKEYBLOB，用于程序集强名称签名。pfx 不带密码，MSBuild 可无人值守完成签名、不会弹出密码输入框。两者**不会上传到 GitHub**（已在 `.gitignore` 中排除）；当前证书 SHA1 指纹为 `9103B9B6C4F2912D34433C79DF48C846866AE576`，需与 `PPT网页插件.csproj` 的 `ManifestCertificateThumbprint` 保持一致。自行编译时可在本地重新生成同名证书与 snk（生成脚本见 `tmp/gen_release_cert.py`，该目录不入库），或在 Visual Studio 项目属性中改用自己的证书。旧证书 `PPT网页插件_TemporaryKey.pfx` / `PowerPointAddIn_TemporaryPublicKey.pfx` / `公开版测试证书.pfx` 仅作历史保留，已不再参与签名。

自签名证书和官方发布证书不同，因此强签名结果与原版不同；源码完全开放，可自行修改编译。

### 4.3 本版本改进说明

- **目标框架从 .NET Framework 4.8 下调为 4.6.2**，依赖包（WebView2 / Newtonsoft.Json / QRCoder）均提供兼容的程序集。
- **全部功能完整开放**：网页显示、局域网 Web 控制台、二维码、符号、多屏放映、WPS 支持，源码无删减。
- **稳定性修复**：Web 控制台监听线程改为带退出标志的安全循环，消除空引用自旋；远程翻页/点击/状态查询统一封送回 STA 主线程，规避跨线程 COM 调用引起的闪退；标签解析、二维码位图、WebSocket、临时文件等资源问题均已修复。
- **WPS 兼容**：网页覆盖层按 SlideID 管理，COM 对象引用不稳定时也不会重复创建；新增通用 COM 加载项注册脚本 `register-com-addin.bat`。
- **构建**：`build.bat` 一键构建，产物自动归集到 `tmp\build\<配置>`。
- **安装管理工具**：新增 net462 WinForms 程序 `安装工具.exe`（源码工程 SetupManager），集成安装/卸载/修复、UAC 提权、安装目录可选、注册表写入（PowerPoint + WPS）、Web 控制台端口初始化、A/B 无干扰更新、GitHub 便携版 ZIP 下载与一键回滚，并提供中英双语（识别系统语言）。
- **插件双语**：Ribbon、任务窗格标题与 Web 控制台文案支持中英双语，与安装管理工具共用语言偏好。
- **Win7 兼容**：针对 WebView2 在旧系统上 109 版本上限做自动检测与提示。
- **WebView2 下载管理**：新增可暂停/继续/取消的下载器，实时显示速度与进度、支持断点续传与 SHA256 校验；新增系统 Evergreen 与便携固定版两种安装方式，便携版随包分发、不依赖系统运行时（详见「WebView2 运行时管理」一节）。
- **占位符内置完整网页代码**：HTML/CSS/JS 全文经 GZip + 大写 Base32 分片保存在形状 Tag 中，避开 PowerPoint 将 Tag 值转为大写导致的破坏；随 PPT 保存、可再次编辑，并保留 URL 回退。
- **直接新建 / 编辑入口**：功能区与任务窗格均可「插入网页全文」「编辑网页代码」，支持修改网址与完整代码并保存；编辑器内置 CDN 脚本、本地资源与本地 HTML 载入按钮。
- **WebView2 内联渲染**：使用 `NavigateToString` 渲染内置 HTML，按内容指纹判断是否重载，避免反复导航白屏；自动注入 `<base>` 并为 file / http(s) / PPT 目录三种基准分别解析相对资源，`http://pptaddin.local/` 映射到 PPT 目录。
- **iOS 风格界面与自适应**：VSTO 任务窗格与便携版控制面板统一改为 iOS 风格圆角分组卡片（浅灰背景、白色卡片、蓝色主按钮、圆角次按钮），随侧栏/窗口宽度自适应；窄侧栏下按钮按文字测量结果自动增高，双行文字不再被截断。极窄侧栏（PowerPoint 允许拖到约 127px）会启用紧凑模式：缩小边距/卡片内边距、预留滚动条宽度、网址与「选择文件」上下排列、二维码/符号与状态链接按实际文字宽度改为两行，卡片标题与过长文字用省略号收尾，内容始终留在可视区域内。便携版控制面板的 `Resize` 也改为 40ms 合并重排 + `SuspendLayout/ResumeLayout`。所有弹窗统一使用项目 `icon.ico`。
- **侧栏拖动重绘优化**：VSTO 任务窗格的 `Resize` 用 40ms 定时器合并高频宽度变化（宽度未变则忽略），布局过程用 `SuspendLayout/ResumeLayout` 一次性提交；四张卡片与标题只创建一次并复用，不再每次拖动都销毁重建 GDI Region；文本高度测量结果按「文字 + 字体 + 宽度」缓存，圆角 Region 按尺寸缓存。拖动侧栏宽度时明显更流畅，无闪烁或卡顿。
- **放映性能优化**：放映监控只在进入幻灯片或占位符编辑后读取一次 Tag 并缓存内容与几何，同页每拍仅做窗口对齐，不再反复解压 HTML/扫描 COM Shapes；内容不变时不重复导航。便携版同样按页缓存占位符内容与几何，位置未变时跳过重复 `SetWindowPos` 与日志写入，放映更流畅。
- **多屏与演讲者视图**：按窗口面积识别大屏/演讲者视图，虚拟桌面范围裁剪，控制指令广播到所有覆盖层，网页可通过 `window.onPptAddinControl` 做精确同步。
- **免注册便携版**：新增 `Portable/` 工程，显示与编辑逻辑从 VSTO 版逐项对齐；支持抗还原自启动哨兵与 VSTO 互斥信号。
- **默认安装盘符改为 D**：规避教学机 C 盘自动还原导致升级失效。
- **WebView2 运行时可选来源**：VSTO 设置界面支持系统 Evergreen / 用户自定义固定版目录，便携版支持同目录配置文件；放映后提示生效或回退系统保底，提供 Win7_109 与 Win7Plus 两套便携固定版目录。
- **放映按键交回（v1.0.0.10）**：方向键与 ESC 无论鼠标是否在网页内都交回 PPT，改用 COM `SlideShowView` 直接翻页，失焦状态下依然有效且不抢网页焦点；其余按键保留给网页。

### 4.4 代码结构与落点

| 文件 | 职责 |
|---|---|
| `PlaceholderHtmlStore.cs` | 占位符 Tag 的读写：URL 大小写安全编码、HTML 压缩/编码/分片/校验。 |
| `WebViewCodeEditorForm.cs` | 网址 + 完整 HTML 双语编辑器（纯代码界面，无 Designer/resx）。 |
| `WebBrowserForm.cs` | WebView2 覆盖层：URL / 内置 HTML 渲染、资源目录映射、控制桥注入、语义消息发送。 |
| `WebKeyHandoff.cs` | 放映按键接管与交回（VSTO 与便携版共用）：虚拟键判定、文本输入焦点跟踪、COM 翻页优先 + PostMessage 兜底。 |
| `ThisAddIn.cs` | 占位符创建/编辑、放映窗口识别、覆盖层定位、向所有覆盖层广播控制。 |
| `WebControl.cs` | 局域网控制台：HTTP/WebSocket 命令解析、STA 封送、广播入口注册。 |
| `Ribbon1.xml` / `Ribbon1.cs` | 功能区按钮与双语标签回调。 |
| `VstoPortableSignal.cs` | 插件运行时向便携版释放互斥信号（命名互斥体 + 心跳文件）。 |
| `Portable/*.cs` | 便携版全部源码：托盘主循环、编辑、覆盖层、Web 控制台、自启动哨兵。 |
| `WebView2RuntimeSettings.cs` | VSTO 的运行时选择注册表设置、固定版目录校验、放映结果记录与文案。 |
| `WebView2SettingsForm.cs` | VSTO 的 WebView2 设置窗体（系统/自定义、浏览/自动查找、结果刷新）。 |
| `WebView2Runtime/` | 两套便携固定版目录（Win7_109 / Win7Plus）与 `extract-cab.bat` 解包授权脚本。 |
| `Portable/WebView2RuntimeSettings.cs` | 便携版同目录配置文件解析（auto/custom/system）与回退结果记录。 |
| `Portable/webview2-portable.config` | 便携版运行时配置文件，构建时复制到 `protable\`。 |
| `SetupManager/*.cs` | `安装工具.exe` 全部源码：安装/卸载/修复、A/B 更新、WebView2 下载、GitHub 便携版下载。 |
| `SetupManager/PortableUpdater.cs` | GitHub `version.md`/`release.md` 读取（gh-proxy + HTML 兜底）、版本比较、Releases ZIP 地址构造与下载。 |
| `version.md` / `release.md` | 仓库根目录的当前版本号与发行说明，供安装工具检查更新与 build.bat 命名 ZIP。 |
| `AppUi.cs` | VSTO 与便携版共用的 iOS 风格组件（`IosCard` / `IosButton` / 文本测量布局）与统一图标加载器 `AppIcon`，两个工程均编译此文件。 |
| `icon.ico` | 项目统一图标（蓝紫边框 + 浏览器窗口 + 幻灯片图表 + 代码/播放徽标），含 16–256 七种尺寸，作为 `安装工具.exe`、PPTAddinPortable.exe 的程序图标、便携版托盘图标及所有弹窗图标。 |

### 4.5 占位符存储格式（形状 Tag）

| Tag 名称 | 含义 |
|---|---|
| `WEBVIEWURL` | 兼容旧版的原始网址。 |
| `WEBVIEWURLB32` | 新版网址的 Base32 编码，避免大写转换破坏路径大小写。 |
| `WEBVIEWHTMLVER` | 内置 HTML 版本，当前为 `1`。 |
| `WEBVIEWHTMLCHUNKS` | HTML 分片数量。 |
| `WEBVIEWHTMLSHA` | HTML 原文 SHA256（大写十六进制），读取时校验。 |
| `WEBVIEWHTML_0001` … | 压缩并 Base32 编码后的 HTML 分片，每片最多 180 字符。 |

读取/写入都应通过 `PlaceholderHtmlStore.ReadHtml` / `WriteHtml` / `GetUrl` / `SetUrl`，不要直接操作 Tag，否则会破坏编码约定。

### 4.6 网页端同步控制协议

消息由 `WebBrowserForm.PostControlEvent` 发出，字段见「1.7 Web 控制台与网页同步控制」的示例。`command` 白名单：`start`、`stop`、`next`、`prev`、`first`、`last`、`click`。

扩展一个新控制命令的步骤：

1. 在 `WebControl.HandlePostCommand` 的 `switch` 中增加命令，并调用 `BroadcastOverlayCommand("你的命令")`。
2. 在 `WebBrowserForm.PostControlEvent` 所发 JSON 中保持同一 `command` 字符串（内部会做字母数字清理）。
3. 在 `ControlBridgeScript` 中增加网页端回退行为，并更新本协议的命令白名单。
4. 在 `ThisAddIn.BroadcastControlToOverlays` 中无需改动（会自动覆盖大屏与演讲者视图）。

### 4.7 调试与验证

- 构建：双击 `build.bat`（默认 Release），同时产出插件、`安装工具.exe` 与便携版，并按 `version.md` 生成发布用 ZIP；产物在 `tmp\build\<配置>`，便携版在 `protable\`，可直接分发的成品在 `编译好的成品\vsto安装包插件\`、`编译好的成品\Portable便携版\` 与 `编译好的成品\PPTAddin*.zip`。构建静默、无调试文件、无警告。
- 诊断日志：`%LOCALAPPDATA%\PPT-Addin\webview.log`，记录 WebView2 初始化、导航、资源失败、JS 异常、控制桥与定位 DPI。
- 版本确认：修改核心逻辑后请递增 `ThisAddIn.BuildMarker`，首次加载会弹出版本提示，便于确认 PowerPoint 加载的是新 DLL。
- 便携版日志：`%LOCALAPPDATA%\PPT-Addin\portable.log`。互斥信号常量在 `VstoPortableSignal.cs` 与 `Portable/VstoSignal.cs` 两处，修改必须同步。
- 回滚点：`62abe43`（便携版显示核心）、`1240a34`（编辑/内置HTML）、`0ecdd94`（控制台/自启动）、`112d565`（互斥信号）、`42248d2`（D 盘安装）、`23309c1`（运行时选择核心）、`a4cc8b3`（VSTO 设置界面）、`d7507ac`（便携版配置）均为独立提交，可用 `git revert` 精确回退。
- 运行时选择协议：`WebView2RuntimeSettings.Select()` 返回 browserExecutableFolder（null 表示系统）；`RecordOutcome()` 持久化/广播结果。修改两套实现（VSTO 与 Portable）时必须保持 `mode`、目录名和回退语义一致。

### 4.8 程序图标

`icon.ico` 是项目统一图标：蓝紫圆角边框内嵌白色浏览器窗口，窗口中是橙色幻灯片图表，底部为代码（`</>`）与绿色播放徽标，寓意"在幻灯片放映中实时呈现网页并可编辑/控制"。含 16、24、32、48、64、128、256 共七种尺寸，保证从小托盘到大图标都清晰。它同时作为 `安装工具.exe`、`PPTAddinPortable.exe` 的窗口/任务栏图标，以及便携版系统托盘图标；构建时由 `build.bat` 复制到 `protable\ico.ico`。VSTO 插件虽是库程序（无独立 exe），但已把同一图标内嵌到 `PowerPointAddIn.dll` 资源（`PPTAddin.icon.ico`），因此编辑网页占位符、WebView2 设置、网页显示窗口、联系作者等所有弹窗都显示该图标；便携版控制面板与 HTML 编辑器同样如此。

---

## 五、免责声明

本产品使用 MIT 开源协议，承诺**永远免费和无广告，以最精简的形式出现在大家眼中**。若有功能建议或是 bug 留言，请提 issue。

### License

[![FOSSA Status](https://app.fossa.com/api/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin.svg?type=large)](https://app.fossa.com/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin?ref=badge_large)
