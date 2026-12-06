# PPT-Addin ☛[最新版下载页](https://github.com/yuwenhui2020/PPT-Addin/releases)
[![FOSSA Status](https://app.fossa.com/api/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin.svg?type=shield)](https://app.fossa.com/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin?ref=badge_shield)

> 给 PowerPoint 和 WPS 演示用的插件。放映幻灯片时，在画面上实时显示一个能点、能输入的网页，也能用手机在同一局域网里遥控翻页。


这份说明按"怎么装上、怎么插入网页、放映时怎么操作、出问题怎么办"的顺序写。照着做就能用，遇到卡住的地方，文末常见问题里大多有答案。

---

## 使用说明书
### 交流反馈QQ群：1136905082

### 1 这是什么，为什么做它

想在 PPT 放映时贴一个能点、能输入的网页，现在比想象中麻烦。

微软商店里原来有个 Web Viewer 加载项。微软官方社区有一条真实提问，用户说自己的 Office 365 里这东西 2 月 12 号还能用，13 号打开就弹出"此加载项不再可用"，点进详情是 404。社区的答复也说它已经被停止支持，还附上了一个叫 LiveWeb 的替代品。问题出在加载项本身，跟用户机器没关系。

更早的办法是开发工具里的 Microsoft Web Browser 控件，靠 IE 内核撑着。IE 早就退场，拿它去开现在的网站，CSS Grid、Flexbox、ES6 这些新东西它都不认，轻则排版乱掉，重则直接白屏。

微软支持页建议的 LiveWeb 要下载 `.ppam` 文件再启用宏，找到它还要费一番功夫。网上能找到的替代插件多是要花钱的。只是想在课堂上放个实时页面，还想让别人免费拿去改，这些门槛就高了。

这个程序就是冲着这个缺口写的。免费开源，装上后在 PPT 里画一个占位框，放映时那个位置就是活的网页。它能做下面这些事。

- **放映时实时显示网页**。占位框在哪，网页就在哪，可以点链接、填表格。
- **局域网遥控**。手机浏览器就能翻页、点击、输入文字。
- **完整网页随 PPT 保存**。HTML、CSS、JavaScript 全文塞进占位框，拷到别的电脑照样放映。
- **多显示器与演讲者视图**。放映大屏和演讲者视图各显示一份，同步翻页。
- **二维码与符号**。直接插进当前幻灯片。
- **两个版本**。VSTO 版装进 PowerPoint，便携版免注册双击即用，同一份 PPT 两端通用。
- **PowerPoint 和 WPS 都支持**。

### 2 装之前先备齐

需要的东西不多，缺了会装不上或者放映时白屏。

**系统**。Office 2013 及以上，Microsoft PowerPoint 或 WPS 演示都行。这是硬条件，再老的 Office 没法用。插件本体针对 .NET Framework 4.6.2 编译，Win7 到 Win11 都能跑。

**.NET Framework 4.6.2**。点[.NET Framework 4.6.2 下载页](https://dotnet.microsoft.com/zh-cn/download/dotnet-framework/net462)选离线或在线包。安装工具检测到缺失时也会自动装。

**WebView2 运行时**。网页靠它渲染。

- [WebView2 离线安装包](https://msedge.sf.dl.delivery.mp.microsoft.com/filestreamingservice/files/038e5be3-91a2-4c14-b2eb-2fac728c8c2c/MicrosoftEdgeWebView2RuntimeInstallerX86.exe)
- [WebView2 在线安装包](https://go.microsoft.com/fwlink/p/?LinkId=2124703)

这里有个坑。Win7、Win8、Win8.1 上的 WebView2 最高只支持 109.0.1518.78，自动更新版会升到 110 以上，插件就白屏了。老系统要走固定版，第 8 章会讲怎么弄。

### 3 装上它

#### 3.1 用安装工具装 VSTO 版

去[下载页](https://github.com/yuwenhui2020/PPT-Addin/releases)下 `PPTAddin-VSTO-v<版本>.zip`，解压后双击 `安装工具.exe`，它自己会请求管理员权限。

界面上几个按钮这么用。

- **安装**。把插件复制到 `D:\Program Files\PPTAddin\slots\A`（默认 D 盘，躲开教学机 C 盘还原导致升级丢失，D 盘不可用会回退），写 PowerPoint 和 WPS 的注册表，初始化控制台端口的 urlacl 和防火墙，再把便携版放到同目录的 `protable\`。安装目录可以点"浏览..."自己改。
- **修复**。先卸载再重装，运行库保留。插件加载不正常时用这个。
- **卸载**。注销所有注册表项和端口规则。默认保留安装目录文件，想连文件一起删，先勾上"卸载时删除安装目录"。
- **检查更新**。从 GitHub 读 `update.json`，有新版就下载到备用槽，下次启动 PowerPoint 生效。
- **回滚到另一槽**。新版有问题时一键切回上一版。
- **刷新环境**。重新检测系统、运行库和当前槽。
- **语言**。下拉选中文或 English，点"刷新文案"让界面文字立刻更新。偏好写进注册表，插件 Ribbon 和任务窗格跟着用同一份设置。

装完打开 PowerPoint，顶部会多出一个**ppt网页插件**选项卡。注意名字就是这个，不是"加载项"。

#### 3.2 用便携版（免注册）

有些教学机不让装 VSTO，就用这个。双击 `PPTAddinPortable.exe` 即可，不要管理员权限，不写 COM 加载项注册表。它自己连正在运行的 PowerPoint 或 WPS，读取占位符。

便携版放在安装目录的 `protable\` 里，也可以单独解压 `PPTAddinPortable-v<版本>.zip` 直接用。

#### 3.3 在 WPS 里启用

构建产物里有 `register-com-addin.bat`，可以同时给 PowerPoint 和 WPS 注册。

- 双击，只给当前用户注册，不用管理员权限，推荐。
- `register-com-addin.bat /all`，额外注册到系统级 32 位和 64 位位置，需要管理员权限。
- `register-com-addin.bat /status`，看注册状态。
- `register-com-addin.bat /uninstall`，卸掉所有注册项。

然后在 WPS 里打开"文件 - 选项 - 信任中心 - 受信任的加载项"，启用第三方 COM 加载项，重启 WPS。

脚本只写 HKCU 下的一处 WPS 白名单；安装工具写四处，覆盖更全。要省事就用安装工具。

#### 3.4 更新与回滚

安装目录是双槽结构，`slots\A` 和 `slots\B`，`current.txt` 记着当前用哪个槽。

点"检查更新"时，新版下载到没在用的那个槽，校验 SHA256 后解压，再切换指针和注册表清单。正在放映的 PowerPoint 还用旧槽的文件，不会被覆盖崩掉，下次启动才加载新版。觉得新版不对，点"回滚到另一槽"切回去。

这里有个容易误会的点。更新包用的是另一套下载代码，支持 SHA256 校验，但不支持断点续传和暂停。断点续传只用在 WebView2 下载和 GitHub 便携版下载上。另外更新只在你点按钮时检查，没有每天自动检查那回事。

### 4 插入第一个网页（VSTO 版）

做完这一步，当前幻灯片上会出现一个灰色矩形，放映时那里就是网页。

#### 4.1 认识任务窗格

启动 PowerPoint 后，右边会出现任务窗格，标题是"网页浏览器"。如果没看到，点功能区里**添加网页**分组下的**面板开关**。

从上往下是这样几块。

- 标题"添加网页"，旁边两个链接"添加二维码？"和"添加符号？"。
- **网页地址 / 本地文件**。输入框上方写着"请输入链接"，旁边有"选择文件"按钮，下面一个"此为相对路径"复选框，最下面"添加网页"按钮。
- **网页全文**。说明文字是"输入网址点【添加网页】，或直接用下方按钮插入完整 HTML 页面。"两个按钮，"插入网页全文（HTML/CSS/JS）"和"编辑网页代码（网址/HTML全文）"。
- **运行时与控制台**。链接"初始化WEB控制台点我"和"有bug？"，按钮"WebView2 设置（系统/自定义，查看放映结果）"，一行 WebView2 状态，按钮"开启控制台"，控制台地址和二维码。
- 最底下是"打赏作者"按钮。

老版本的宽度、高度输入框已经隐藏了。新占位符固定 400×300，插入后自己在幻灯片上拖动调整位置大小。

#### 4.2 用网址插入

在"请输入链接"框里粘贴网页地址，点"添加网页"。

支持 http、https、file 开头的地址。要看本地 HTML 或 PDF，用浏览器打开它，把地址栏那串 `file:///` 链接粘进来，或者点"选择文件"挑一个。

想让网页跟着 PPT 一起移动，勾上"此为相对路径"。前提是 PPT 已经保存到磁盘，而且网页文件放在 PPT 同一目录。没保存就勾，会提示"相对路径功能需要先把 PPT 保存到磁盘"；文件不在同目录，会提示"所选网页不在 PPT 所在目录内"。

#### 4.3 插入完整 HTML

点"插入网页全文（HTML/CSS/JS）"，打开编辑器。这里是干重活的地方。

- **网址**。代码为空时直接显示这个网址；代码非空时它作为相对资源的基准地址。
- **完整网页代码**。粘贴整份 HTML，可以带 `<!DOCTYPE html>`、`<style>`、`<script>`。
- **插入模板**。往代码框填一个最小示例，代码已有内容就追加在后面。
- **插入 CDN 脚本**。弹出菜单，jQuery 3.7.1、Chart.js 4.4.1、ECharts 5.5.0、Bootstrap 5.3.3 CSS、Bootstrap 5.3.3 JS，地址都在 jsdelivr 上。
- **插入本地资源**。挑 JS、CSS、图片、JSON 或字体。文件在 PPT 同目录时会写成 `http://pptaddin.local/文件名`；不在同目录会问你要不要复制一份过来。
- **载入本地 HTML**。读一个本地网页文件进来，用 UTF-8。
- **保存**和**取消**。网址和代码都空时点保存，会提示"请填写网址，或填写内置网页代码"。

代码非空就自动优先显示，把代码清空就回退到网址。编辑器里没有"优先显示内置网页代码"的开关，那个复选框早就隐藏了。

想让 PPT 小一点，就把大 JS、CSS、图片放到 PPT 同目录，用上面的按钮生成引用，别把全文塞进占位框。放映时插件会按内容指纹判断要不要重新导航，不会因为反复翻页白屏。

#### 4.4 编辑已有占位符

在幻灯片上选中那个灰色矩形，点"编辑网页代码"，编辑器会读出原来的网址和代码。改完点保存，网址和代码写回同一个占位符。正在放映时会当场重建覆盖层，立刻生效。

没选中形状也不要紧，插件会处理本页第一个网页占位符。本页根本没有占位符，会提示你先创建一个。

#### 4.5 占位符放哪、多大

创建出来的占位符是浅灰矩形，名字以 `WebViewContainer_` 开头。拖动它决定网页在放映画面里的位置和大小，跟拖普通形状一样。

网页内容的定位按占位符在幻灯片上的坐标和放映画面缩放算，跨显示器、跨不同 DPI 都能对上。

### 5 放映时会发生什么

#### 5.1 实时网页和多屏

按 F5 放映，走到有占位符的那页，网页就自动显示出来。插件每 200 毫秒检查一次当前页，同一页只做位置对齐，内容没变不会重新加载。

放映大屏和演讲者视图各建一个网页覆盖层，显示同一份内容。选哪个当大屏不靠窗口顺序。覆盖率超过 85% 的全屏窗口优先，其余按 DPI 归一化后的面积排序。混合 DPI 双屏下，高 DPI 屏幕上的小窗口不会被当成大屏。

演讲者视图有时候会瞬间消失一下，插件会等大约 2 秒确认，不会一闪就把覆盖层撤掉。

#### 5.2 方向键和 ESC 归谁

网页拿到键盘焦点后，按键容易被 WebView2 吞掉，翻页笔和 ESC 就失灵了。现在的分配是这样。

- **无条件交回 PowerPoint**。ESC、左、上、右、下四个方向键。不管网页是不是正在输入，也不管鼠标在不在网页上，翻页和退出始终管用。
- **留给网页**。所有字符、空格、回车、Tab、退格、输入法组字，还有 Ctrl 和 Alt 组合键，网页里复制粘贴照常。
- **看焦点决定**。PageUp、PageDown、Home、End。网页正在文本框、文本域、下拉框或可编辑区域里输入时留给网页，否则交回 PowerPoint，兼容发这些键的翻页笔。

关键改动在 1.0.0.10 版。真机实验发现，点了网页之后放映窗口失焦，这时候往放映窗口投递模拟按键，PowerPoint 根本不理。所以现在改成直接调 PowerPoint 的 COM 接口翻页，失焦也有效，还不抢网页焦点。COM 不可用才退回投递模拟按键。按下翻一页，抬起只吞键不翻，不会出现一次按键翻两页。

网页这边还会汇报当前有没有输入焦点，代码里管这叫 editing，交回判断就靠它。

放映行为写进 `%LOCALAPPDATA%\PPT-Addin\webview.log`，超过 5MB 会归档成 `webview.old.log`。排查按键问题时翻这个文件，能看到按键交回的记录。

#### 5.3 WebView2 从哪来

任务窗格里点"WebView2 设置（系统/自定义，查看放映结果）"，打开设置窗口。

- **使用系统 WebView2（Evergreen）**。默认选项，跟着系统自动更新。
- **win7** 请下载109版本的[webview2](https://www.catalog.update.microsoft.com/Search.aspx?q=edge-109%20webview2%20x64),选**	适用于基于版本（内部版本 109.0.1518.140）的 x64Microsoft Edge-WebView2 Runtime 版本 109 Update**
- **win10以上用户** 请下载普通的webview2(例如[适用于基于版本（内部版本 131.0.2903.146）的 x64Microsoft Edge-WebView2 Runtime 版本 131 Update](https://www.catalog.update.microsoft.com/Search.aspx?q=edge-131%20webview2%20x64)
- **使用用户自定义 WebView2（固定版目录）**。自己指定一个固定版目录。可以手工浏览，也可以点"自动查找已部署的固定版运行时"，它会在程序目录、安装目录和 LocalAppData 下面找。(也可以在上方这两个地方下载链接文件然后解压充当便携版webview2!

下面有个状态框，显示"上次放映的 WebView2 状态"。选完自定义目录要放映一次再回来看，会告诉你生效了还是回退了系统版，失败原因也写在里面。

按钮有"刷新状态"、"保存设置"、"关闭"。正在放映时保存，会提示关掉 PowerPoint 重开才生效。

### 6 手机当遥控器（Web 控制台）

#### 6.1 打开它

VSTO 版有两个入口，功能区**网页控制**分组里的"Web控制台"，或者任务窗格里的"开启控制台"。第一次用，先点任务窗格里的"初始化WEB控制台点我"，把 urlacl 和防火墙规则配好。之后开启控制台，面板上会出现一条带访问码的地址和一个二维码。点地址或者点二维码，浏览器就打开了。

便携版在托盘菜单点"开启/关闭 Web 控制台"，会弹窗给出带访问码的地址。便携版面板上不显示二维码，别去找。

#### 6.2 访问码这件事

这是最容易卡住的地方。控制台每次开启都会生成一个 6 位随机数字访问码。所有 HTTP 请求和 WebSocket 连接都要验它。

页面本身没有输入访问码的框。码在地址后面的 `?code=` 参数里，扫描二维码或点面板上的链接会自动带上。手写 `http://IP:8888/` 这种光秃秃的地址，会得到 401。关掉再开，码就变了，旧链接和旧二维码作废。

#### 6.3 页面上的东西

打开页面后会看到这些，按从上到下排列。

- 输入框，提示文字"输入文本..."，旁边"发送"按钮，输入框里按回车也能发。
- "屏幕共享"按钮，点了连上之后会变成"停止屏幕共享"。
- 状态区，显示未连接，或者已连接加上当前是第几页共几页，每 5 秒刷一次。
- 画面区，显示电脑屏幕的实时图像。鼠标移动会显示坐标。
- 坐标区，显示坐标点和屏幕分辨率。
- 六个按钮，"开始放映"、"停止放映"、"上一动画"、"下一动画"、"首个页面"、"最后一页"。

页面一打开就自动连屏幕共享和文字通道，不用先点按钮。画面推的是整个虚拟桌面，多显示器会一起进来，缩到宽 1280。这不是远程桌面，也没有单独的截图按钮。

#### 6.4 端口会被顶走

VSTO 版首选 8888（页面）、8887（屏幕共享）、8889（文字输入）。便携版首选 8898、8897、8899。

三个端口只要有一样被占用，就整组往后挪三格，最多试到 9184 以上。所以别在浏览器里硬编码端口，认面板上显示的那条地址。

#### 6.5 点击与文字

在页面画面上点一下，电脑屏幕上对应位置会执行一次左键点击。如果点的地方正好落在网页覆盖层里，就只发一个网页语义点击，不会同时触发 PowerPoint 翻页。

文字输入框发出去的字符，会注入到电脑上**当前前台窗口**。想往哪个软件里打字，先把那个软件切到前台。它不是"往 PPT 文本框里打字"的专用功能。

翻页按钮调的是 PowerPoint 的放映接口。"上一动画"和"下一动画"到底跨不跨页，由 PowerPoint 自己决定。

#### 6.6 手机怎么用

手机和电脑连同一个局域网。扫面板上的二维码，或者把那条带 `?code=` 的地址发到手机浏览器打开。屏幕、翻页按钮、文字输入都能用。

### 7 二维码与符号

#### 7.1 插入二维码

点功能区的"添加二维码"，或者任务窗格标题旁边的"添加二维码？"，右边会出现"二维码生成器"面板。

- 类型下拉只有两项，"文本或网页"和"WiFi"，默认第一个。
- 内容框，WiFi 模式下标签变成 WiFi 名称。
- WiFi 模式下多出一个 WiFi 密码框。
- 按钮"生成二维码"，生成后在下面预览。
- 按钮"添加到PPT"，插进当前幻灯片。

WiFi 二维码用 WPA 格式，拼成 `WIFI:T:WPA;S:名字;P:密码;;`，只支持 WPA。内容或密码为空会提示。没生成就想插入，会提示"请先生成二维码"。

#### 7.2 插入符号

点"添加符号"或"添加符号？"，打开"特殊符号"面板。分类下拉有五类，"常用符号"、"希腊字母"、"数学符号"、"制表符"、"序号符号"。每个符号是个 40×40 的小按钮，点一下插进幻灯片。

先选中一段文本再点符号，符号会加到那段文本末尾。没选文本就新建一个文本框放符号，位置固定在页面 (100,100) 附近，不会跟着鼠标跑。

### 8 便携版怎么用

#### 8.1 托盘菜单

双击托盘图标打开控制面板。菜单从上往下是这样。

- 状态行，比如"正在检测 PowerPoint / WPS..."、"已连接，等待放映"、"正在放映"、"VSTO 插件运行中，便携版无需显示实时网页"。这行不能点。
- 新建内置HTML占位符
- 编辑网页代码（网址/HTML全文）
- 添加网址占位符
- 打开控制面板
- 开启/关闭 Web 控制台
- 一行 WebView2 状态，比如尚未放映，放映一次后可查看 WebView2 实际来源。点这行会用记事本打开配置文件。
- 开机自启动
- 二维码生成器
- 特殊符号
- 打赏作者
- 语言一项，显示中文，点击查看当前设置
- 退出

反复双击托盘图标不会开出第二个窗口，只会把已经打开的那个恢复并前置。关闭控制面板只是关面板，程序还在托盘里。真正退出要点菜单里的"退出"。

#### 8.2 控制面板

窗口标题是"PPTAddin 便携版 - 控制面板"，四张卡片。

- **运行状态**。显示 VSTO 状态和 WebView2 状态。PowerPoint 连接情况不在这里，在托盘菜单第一行。
- **网页占位符**。三个按钮，"插入网页全文（HTML/CSS/JS）"、"编辑网页代码（网址/HTML全文）"、"添加网址占位符"。
- **工具与设置**。"开启/关闭 Web 控制台"按钮，一个"开机自启动"复选框，还有"关闭（继续在托盘运行）"。
- **说明**。三行文字，讲它不需要 VSTO 注册、占位符标签格式和 VSTO 一致、VSTO 在跑时便携版会自动暂停。

#### 8.3 编辑器少了几样东西

便携版编辑器只有"插入模板"、"保存"、"取消"三个按钮。VSTO 版多的"插入 CDN 脚本"、"插入本地资源"、"载入本地 HTML"这三样，便携版没有。代码非空自动优先、清空回退网址，这一点两端一样。

托盘里叫"新建内置HTML占位符"，面板按钮叫"插入网页全文（HTML/CSS/JS）"，点的是同一件事，建的占位符都是 400×300。

#### 8.4 开机自启动

勾选"开机自启动"，会在 `protable` 目录里写一个 `enable-autostart.cmd`，并把带 `/autostart` 参数的程序路径写进 HKCU 的 Run 键。**先把系统还原关掉再启用**，否则注册表项会被还原清掉；真被清了，手工跑一遍那个 cmd 补回来。

取消自启动有个讲究。它**不删注册表项**，而是在同目录生成一个没有后缀的文件，名字叫`删除我恢复自启动`。开机被拉起来的进程看到这个文件就直接退出，等于不开机启动。人工双击程序不受影响。想恢复，把那个文件删掉就行。

#### 8.5 和 VSTO 版互不打架

VSTO 插件跑起来时持有一个命名互斥体，还每 30 秒写一次心跳文件 `vsto-running.signal`。便携版每秒查一次，看到信号有效就收起自己的网页覆盖层。VSTO 退出或者崩了，互斥体自动释放，心跳文件 120 秒后过期，便携版自己恢复。

两个版本可以同时装，不会双层显示。

#### 8.6 WebView2 配置文件

便携版 exe 同目录有个 `webview2-portable.config`，用记事本打开改。默认长这样。

```
# PPTAddin Portable - WebView2 runtime selection
# mode: auto   -> Win7/8/8.1 use win7 fixed runtime, Win10+ use win7plus fixed runtime
# mode: custom -> use the folder specified by custom=
# mode: system -> force the system WebView2 (Evergreen)
# Paths may be absolute or relative to this folder. Invalid folders automatically
# fall back to the system WebView2, and the tray menu shows the result after a show.
mode=auto
win7=WebView2Runtime\Win7_109
win7plus=WebView2Runtime\Win7Plus
custom=
```

`mode=auto` 按系统选，Win7 到 8.1 走 `win7`，Win10 以上走 `win7plus`。`mode=custom` 用 `custom=` 指定的目录。`mode=system` 强制用系统版。目录无效就回退系统 WebView2，不会白屏。

改完要退出并重启便携版才生效。放映一次后，托盘菜单那行状态会告诉你实际用了哪个。

#### 8.7 两套固定版运行时

项目里 `WebView2Runtime\` 放了落地位置。

- `Win7_109\`。Win7、Win8、Win8.1 专用，必须是 109.0.1518.78。
- `Win7Plus\`。Win10、Win11 这些能用较新的固定版，推荐 1.0.3351.48。

源码包不带 `msedgewebview2.exe`，体积和再分发条款的原因。去 [Microsoft Update Catalog](https://www.catalog.update.microsoft.com/Search.aspx?q=Microsoft.WebView2.FixedVersionRuntime.109.0.1518.78) 下固定版 CAB，再用 `WebView2Runtime\extract-cab.bat <CAB完整路径> win7` 或 `win7plus` 解包。脚本会自动用 icacls 给 AppContainer 授权，Win10 以上加载固定版必须要这一步。细节在 `WebView2Runtime\README.txt`。

安装工具的"WebView2 运行时管理"面板里也能干这件事，选"便携内置（固定版，随插件部署）"，贴 CAB 地址或选本地 CAB，点"下载并安装"。它会解包、校验、同步到两个槽，并自动授权。

### 9 常见问题

**装好了，顶部没有"ppt网页插件"选项卡。** 看 PowerPoint 的 COM 加载项列表里有没有 PowerPointAddIn，没有就重新运行安装工具。用 WPS 的话，还要去信任中心启用第三方 COM 加载项再重启。

**放映时网页白屏。** 多半是 WebView2 的问题。任务窗格点"WebView2 设置"，放映一次回来看状态框，里面写了生效还是回退、失败原因。Win7 到 8.1 必须用 109 固定版，不能用自动更新版。

**放映时按方向键不翻页。** 升级到 1.0.0.10 以上。这个版本改用 COM 接口翻页，点了网页失焦也能翻。旧版本投递模拟按键，放映窗口失焦时会被 PowerPoint 忽略。

**控制台页面打不开，返回 401。** 地址少了 `?code=`。用面板上的链接或二维码，别手打。每次重新开启控制台，码都会换。

**手机上打不开控制台。** 确认手机和电脑在同一局域网，地址里的 IP 是电脑的局域网地址。安装时防火墙规则没配上，点面板里的"初始化WEB控制台点我"。端口也可能被顶走了，以面板显示为准。

**勾了相对路径，提示不在同目录。** PPT 要先保存，网页文件要和 PPT 放一起。

**文字输入没反应。** 字符注入到电脑当前前台窗口。先把要输入的那个软件切到前台，再在控制台里发文字。

**便携版和 VSTO 版都装了，网页不显示。** 这是设计如此。VSTO 在跑时便携版会暂停，免得双层。关掉 PowerPoint 或者卸掉 VSTO，便携版自己恢复。

**想知道插件到底在干什么。** 看 `%LOCALAPPDATA%\PPT-Addin\webview.log`，便携版看同目录的 `portable.log`。

---

## 安装工具详解

窗口标题是"PPT 插件安装工具（管理员）"。除了前面讲过的按钮，还有两块面板。

### WebView2 运行时管理

- 安装方式下拉，"系统安装（Evergreen，自动更新）"和"便携内置（固定版，随插件部署）"。
- "选择本地CAB"，挑一个已经下好的 CAB 文件，会自动切到便携内置模式。
- "刷新检测"，看系统版、便携版、有效版本和兼容性。
- "下载并安装"、"暂停"、"继续"、"取消"。

下载支持断点续传，进度存在 `.partial` 文件里，取消后接着下。速度每 0.25 秒刷一次。系统版用微软官方引导程序静默安装；便携版用 `expand.exe` 解包 CAB，再给 AppContainer 授权。

有个细节要说明。面板下载 WebView2 时不校验 SHA256，只有更新 VSTO 包时才按 `update.json` 里的 `sha256` 校验。

### 便携版下载（GitHub）

- "检查版本"。经 gh-proxy 读仓库的 `version.md` 和 `release.md`，分段比版本号，缺的段按 -1 算，所以 `1.0` 小于 `1.0.0`，`1.0.0` 小于 `1.10`。断网时静默提示，不影响别的。
- "下载便携版"。按文本框里的地址下 ZIP，落地在 `%LOCALAPPDATA%\PPT-Addin\downloads\`。
- "打开下载目录"、"GitHub 发布页"。

地址格式是 `https://gh-proxy.org/https://github.com/yuwenhui2020/PPT-Addin/releases/download/v<版本>/PPTAddinPortable-v<版本>.zip`，可以手工改。

这里两套版本比较规则不一样。GitHub 便携版下载缺段按 -1 算，A/B 更新缺段按 0 算。别把两边的判断混在一起看。

### 命令行参数

安装工具支持四个静默参数，`/install`、`/uninstall`、`/repair`、`/rollback`。程序注释里还提到 `/update` 和 `/check`，代码里没有对应分支，别指望它们生效。

---

## 开发者资料

源码就是完整功能，没有删减和占位。编译环境 Visual Studio 2022，目标框架 .NET Framework 4.6.2，主要用 WebView2 和 C#。

### 构建

双击 `build.bat`，默认 Release，也可以 `build.bat Debug`。

脚本会定位 MSBuild、必要时还原 NuGet 包，依次编译 VSTO 插件、`安装工具.exe`（源码工程叫 SetupManager）和便携版。产物整理到 `tmp\build\<配置>`，不入库。构建静默，不生成 `.pdb`、`.ilk`、`.idb`，不嵌调试路径，抑制警告，真错误仍会中断。

成品在 `编译好的成品\`，分 `vsto安装包插件\` 和 `Portable便携版\`，根目录有三个 ZIP。

- `PPTAddin-VSTO-v<版本>.zip`
- `PPTAddinPortable-v<版本>.zip`
- `PPTAddinPortable.zip`，固定名的别名

版本号取自根目录 `version.md` 第一行，缺失时回退 `1.0.0.10`。`SetupManager\update.json.template` 会被复制成 `update.json`，字段是 `version`、`url`、`sha256`、`notes`，其中 url 指向 VSTO 包。发新版时把 ZIP、更新后的 `version.md`、`release.md` 和便携版 ZIP 一起传到同名 Release。

有个小坑。安装工具里内嵌的版本常量还是 1.0.0.9，没跟上 `version.md` 的 1.0.0.10。它只在读不到本机版本时兜底用，不影响正常更新。

### 强签名和证书

VSTO 清单用自签名证书 `PPT网页插件发行版` 签，`CN=PPT网页插件发行版, O=PPTAddin, OU=发行版, C=CN`。`PPT网页插件发行版.pfx` 签清单，不带密码，MSBuild 能无人值守跑完。`PPT网页插件发行版密钥.snk` 是同一把 RSA 私钥导出的 CAPI PRIVATEKEYBLOB，给程序集强名称用。这两个文件不上传 GitHub，证书 SHA1 是 `9103B9B6C4F2912D34433C79DF48C846866AE576`，要和 csproj 里的 `ManifestCertificateThumbprint` 对上。要自己编译，可以本地重新生成同名证书，生成脚本在 `tmp\gen_release_cert.py`。旧的那几个临时证书只作历史保留。

自签名证书和微软官方发布的证书不一样，强签名结果自然也不同。源码开放，随便改。

### 代码放在哪

| 文件 | 干什么 |
|---|---|
| `PlaceholderHtmlStore.cs` | 占位符 Tag 读写，网址大小写安全编码，HTML 压缩、编码、分片、校验 |
| `WebViewCodeEditorForm.cs` | 网址加完整 HTML 的双语编辑器 |
| `WebBrowserForm.cs` | WebView2 覆盖层，渲染、资源映射、控制桥、语义消息 |
| `WebKeyHandoff.cs` | 放映按键接管，虚拟键判定、输入焦点跟踪、COM 翻页优先加 PostMessage 兜底 |
| `WebDisplayHelper.cs` | 放映窗口识别与 DPI 物理像素定位 |
| `ThisAddIn.cs` | 占位符创建编辑、放映监控、覆盖层定位、广播控制 |
| `WebControl.cs` | 局域网控制台，HTTP 与 WebSocket 命令、STA 封送、广播 |
| `WebConsole\index.html` | 控制台页面，CSS 和 JS 全内联，作为嵌入资源返回 |
| `Ribbon1.xml` / `Ribbon1.cs` | 功能区按钮和双语标签回调 |
| `VstoPortableSignal.cs` | VSTO 侧互斥信号，命名互斥体加心跳文件 |
| `Portable\*.cs` | 便携版源码，托盘、编辑、覆盖层、控制台、自启动哨兵 |
| `WebView2RuntimeSettings.cs` | VSTO 运行时选择、固定版校验、放映结果文案 |
| `WebView2SettingsForm.cs` | VSTO 的 WebView2 设置窗体 |
| `AppUi.cs` | 两端共用的 iOS 风格组件和图标加载器，两个工程都编译 |
| `SetupManager\*.cs` | 安装工具全部源码，安装卸载修复、A/B 更新、下载管理 |
| `version.md` / `release.md` | 版本号和发行说明，安装工具检查更新、build.bat 命名 ZIP 都读它 |
| `icon.ico` | 统一图标，16 到 256 共七种尺寸 |

### 占位符怎么存

内容写在形状的 Tag 里，通过 `PlaceholderHtmlStore` 读写，别直接操作 Tag，不然会破坏编码约定。

| Tag | 含义 |
|---|---|
| `WEBVIEWURL` | 兼容旧版的原始网址 |
| `WEBVIEWURLB32` | 新版网址的 Base32 编码，躲开大写转换对路径的破坏 |
| `WEBVIEWHTMLVER` | 内置 HTML 版本，当前是 1 |
| `WEBVIEWHTMLCHUNKS` | HTML 分片数量 |
| `WEBVIEWHTMLSHA` | HTML 原文的 SHA256，大写十六进制，读的时候校验 |
| `WEBVIEWHTML_0001` 起 | 压缩并 Base32 编码后的分片，每片最多 180 字符 |

编码链是 UTF-8 到 GZip 到 RFC4648 Base32。Base32 只用大写字母和数字，PowerPoint 把 Tag 转成大写也不会坏。上限 2000 片，超了会报"网页代码过大"。

所有 Tag 访问都经过 `ComRetry.cs`，遇到 `RPC_E_CALL_REJECTED` 或 `RPC_E_SERVERCALL_RETRYLATER` 会重试，最多约 10 秒。这样 PowerPoint 正忙时点按钮不会立刻报"被呼叫方拒绝接收呼叫"。

### 控制协议

有两条通道，别混。

HTTP `POST /control` 的请求体是 `{"cmd": "..."}`，`cmd` 只有六个，`start`、`stop`、`next`、`prev`、`first`、`last`。返回是纯文本，`OK` 或`已在放映`、`未在放映`这类，虽然 Content-Type 写的是 application/json。未知命令返回 400。

`GET /control?cmd=status` 返回 JSON，字段是 `isInSlideshow`、`currentSlide`、`totalSlides`。

`click` 不在 HTTP 白名单里，它走屏幕共享 WebSocket，`{"action":"click","x":...,"y":...}`。文字输入走另一个 WebSocket，`{"action":"textInput","text":"..."}`。

网页想做精确同步，实现 `window.onPptAddinControl(evt)` 就行。插件通过 `PostWebMessageAsJson` 发消息，字段是这样。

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

网页端可以这么接。

```html
<script>
window.onPptAddinControl = function (evt) {
  if (evt.command === 'next') player.playNext();
  if (evt.command === 'click') highlight(evt.localX, evt.localY);
};
</script>
```

不实现也有回退。`click` 找 `localX/localY` 处的元素调用 `click()`，`next` 和 `right` 派发 ArrowRight，`prev` 和 `left` 派发 ArrowLeft，`first` 和 `home` 派发 Home，`last` 和 `end` 派发 End。坐标取不到时是 -1，回退点击不会执行。

加新命令要改四处，`WebControl.HandlePostCommand` 的 switch、`WebBrowserForm.PostControlEvent` 发的 JSON、`ControlBridgeScript` 的网页回退，还有这份文档的协议段。`ThisAddIn.BroadcastControlToOverlays` 不用动，它会广播到大屏和演讲者视图两边。

### 调试和回滚

- 修改核心逻辑后递增 `ThisAddIn.BuildMarker`，首次加载会弹版本提示，好确认 PowerPoint 加载的是新 DLL。
- 互斥信号常量在 `VstoPortableSignal.cs` 和 `Portable\VstoSignal.cs` 两处，改一处必须同步另一处。
- 运行时选择协议里，`WebView2RuntimeSettings.Select()` 返回 browserExecutableFolder，null 表示用系统版，`RecordOutcome()` 负责记录和广播结果。VSTO 和 Portable 两套实现的 mode、目录名、回退语义要一致。
- 一些独立提交可以精确回退，`62abe43` 便携版显示核心，`1240a34` 编辑和内置 HTML，`0ecdd94` 控制台和自启动，`112d565` 互斥信号，`42248d2` D 盘安装，`23309c1` 运行时选择核心，`a4cc8b3` VSTO 设置界面，`d7507ac` 便携版配置。

### 图标

`icon.ico` 是统一图标，蓝紫圆角边框里嵌白色浏览器窗口，窗口里是橙色幻灯片图表，底部有代码和播放徽标。七种尺寸，从托盘小图标到大图标都清楚。它同时是 `安装工具.exe`、`PPTAddinPortable.exe` 的程序图标和便携版托盘图标。VSTO 是库程序没有独立 exe，但图标嵌进了 `PowerPointAddIn.dll` 资源，所有弹窗都带着它。构建时 `build.bat` 会把它复制成 `protable\ico.ico`。

---

## 支持作者

### 关于开源

完全免费开源，所有功能代码都开着。如果这东西对你有用，欢迎打赏，你的鼓励是持续维护的动力。

### 打赏

退款不支持，请确认后扫码。两个码分别对应支付宝和微信，金额随意。插件里也能打开同样的窗口，VSTO 版在功能区"打赏作者"和任务窗格底部，便携版在托盘菜单。窗口初始是旧版的 150%，可以拖边缘继续放大，按 ESC 关掉。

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

### 有 bug 找谁

任务窗格里点"有bug？"，会打开联系窗口，里面有三个链接，"发送邮件?"、`mailto:yuwenhui2222@163.com`，"QQ消息？"，"软件主页？"。窗口里那个二维码是空的，别扫它，用上面三个链接。有功能建议也可以在 GitHub 提 issue。

---

## 和同类产品比

| 维度 | PPT-Addin | 一些同类产品 |
|---|---|---|
| 登录 | 不用登录，不采集用户数据 | 要账号，可能收集使用信息 |
| 网页记录 | 不获取、不记录你加过的网页 | 可能记录并上传 |
| 控制方式 | 纯局域网，没有云端控制 | 可能有云端管控 |
| 费用 | 免费，没有广告 | 收费或订阅 |
| 授权 | 任意场景可用，不用问作者 | 要授权或限场景 |
| 修改分发 | 完全开放 | 通常限制修改 |
| 稳定性 | 十多个内部版本迭代 | 各不相同 |

简单说，免费、开源、不登录、不监控、不云控、随便改。只要别抹黑，咱们就是好朋友。

---

## 资料来源

背景部分提到的 Web Viewer 加载项停用和官方替代方案，可以在这两处核对。

- [微软官方 Q&A，用户反馈与社区答复](https://learn.microsoft.com/zh-cn/answers/questions/5426229/powerpoint-web-viewer?page=2)
- [微软支持，向幻灯片添加实时网页](https://support.microsoft.com/zh-cn/office/%E5%90%91%E5%B9%BB%E7%81%AF%E7%89%87%E6%B7%BB%E5%8A%A0%E5%AE%9E%E6%97%B6%E7%BD%91%E9%A1%B5-d49870cc-d037-46f9-88b6-8118e9c3949c)

---

## 免责声明与 License

本产品使用 MIT 开源协议，承诺永远免费、无广告，以最精简的形式出现在大家眼中。

### License

[![FOSSA Status](https://app.fossa.com/api/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin.svg?type=large)](https://app.fossa.com/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin?ref=badge_large)
