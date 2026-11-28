# PPT-Addin☛[最新版下载页](https://github.com/yuwenhui2020/PPT-Addin/releases)
[![FOSSA Status](https://app.fossa.com/api/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin.svg?type=shield)](https://app.fossa.com/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin?ref=badge_shield)

### 致开发者
> **本仓库现为全部功能的完整代码**：网页显示、Web 控制台（局域网翻页/点击/文字输入）、二维码、符号插入、多屏放映、PowerPoint 与 WPS 双支持，均在源码中实现，无删减、无占位。

编译环境：Visual Studio 2022，目标框架 **.NET Framework 4.6.2**（已由 4.8 下调，兼容更多老系统）。

命令行快速构建：双击 `build.bat`（默认 Release），也可执行 `build.bat Debug`。
脚本会自动定位 MSBuild、在缺失时还原 NuGet 包，同时编译 **VSTO 插件** 与 **安装管理工具 SetupManager**，并把完整可部署包整理到 `tmp\build\<配置>`；该目录不会提交到 GitHub。

构建产物包内的 `SetupManager.exe` 是安装/卸载/修复/更新的统一入口（已内置 UAC 提权清单，右键「以管理员身份运行」或双击均会请求提权）。

主要用到的东西：WebView2

使用语言：C#

如果需要强签名密钥：123456789

强签名和原版（毕竟是我自己的证书和密钥）不一样，但仍可以自己修改编译（毕竟源码都给出来了）

### 关于开源
本项目完全免费开源，所有功能代码均已开放。

### 这是什么？
这是一个用于PowerPoint和WPS的插件，可以在ppt内显示网页(自动打开)，也可以在局域网的网页中控制换页（需手动打开）
### 已支持的特性
ppt放映模式下的实时网页的显示

web控制台（可局域网翻页，普通点击和简易输入）

插入二维码（直接添加进当前ppt页面）

插入符号（支持聚焦到当前输入）

多显示屏正确显示（不会放错显示屏啦）

wps ppt和ms office powerpoint的支持

### 与同类产品比较
**任意修改**，本产品允许任何形式的修改和分发，只要别抹黑，咱们就是好朋友

**无需登录**，本产品不需要任何登录也不会获取任何有关用户的数据

**没有监控**，本产品不会像某同类产品一样获取并记录用户添加过的网页

**没有云控**，本产品不对用户进行云端控制，连自带控制都是局域网的

**完全免费**，本产品不需要您掏出一分钱即可直接使用

**无需授权**，本产品不需要征得作者的同意即可用于任何场景的使用

**功能正常**，经过十多个内部版本的迭代，目前已经没有会影响正常使用的bug了
### 使用前提条件
##### 系统要求
要求 Office 2013 及以上（Microsoft PowerPoint 或 WPS 演示均可），并安装 .NET Framework 4.6.2 及以上和 WebView2 运行时。
目标框架已从 4.8 下调为 **4.6.2**，因此在较老的系统上也能运行；Win11 同样支持。
硬性重点是 Office/WPS 版本需为 2013 及以上。
##### webview2最新版（其实不一定是最新版）
点击[webview2离线安装包](https://msedge.sf.dl.delivery.mp.microsoft.com/filestreamingservice/files/038e5be3-91a2-4c14-b2eb-2fac728c8c2c/MicrosoftEdgeWebView2RuntimeInstallerX86.exe)下载离线安装包
想在线安装则点击[webview2在线安装包](https://go.microsoft.com/fwlink/p/?LinkId=2124703)下载在线安装包。
##### .NET Framework 4.6.2及以上版本
点击[.NET Framework 4.6.2 下载页](https://dotnet.microsoft.com/zh-cn/download/dotnet-framework/net462)选择离线或在线安装包。
安装工具.bat 也会在检测到缺失时自动安装运行库。
### 配置此插件
##### 安装（图形安装管理工具，推荐）
点击[下载页](https://github.com/yuwenhui2020/PPT-Addin/releases)下载最新的 PowerPointAddIn.zip 并解压，
双击 `SetupManager.exe`（会自动请求管理员权限）。界面功能：

- **安装**：把插件复制到 `C:\Program Files\PPTAddin\slots\A`，自动写注册表（PowerPoint + WPS）、初始化 Web 控制台端口（8887-8892 的 urlacl 与防火墙）、注册「添加/删除程序」条目。安装目录可点「浏览」自由选择，默认即 Program Files 下新建的 `PPTAddin`。
- **修复**：先注销再完整重装（保留已装运行库），适合插件加载异常时使用。
- **卸载**：注销所有注册表项（PowerPoint 32/64 + WPS 白名单）与端口规则；可勾选「卸载时删除安装目录」。系统运行库不会被卸载。
- **检查更新 / 回滚**：见下方 A/B 更新说明。
- **语言**：右上角切换 中文 / English，默认按系统界面语言自动选择；插件 Ribbon、任务窗格标题与控制台文案会随之显示对应语言（共用同一语言偏好）。

旧的 `安装工具.bat` 与 `register-com-addin.bat` 仍然保留，可用于命令行快速安装/注册。

##### Win7 / Win8.1 兼容性（重要）
插件本体已降到 .NET Framework 4.6.2，可运行于 Win7 + Office 2013/2016。但 **WebView2 运行时在 Win7/8/8.1 上最高只支持 109.0.1518.78**（110 起要求 Win10+），自动更新版（Evergreen）会升级到不受支持的版本导致网页显示失效。安装管理工具会自动检测：

- Win10/11：任意已安装 WebView2 版本均可，缺失时尝试静默安装。
- Win7/8/8.1：若检测到版本 > 109，会提示改用 **Fixed Version 109**；请把 `WebView2Fixed109.exe`（微软 Update Catalog 的 109 固定版）放到包内 `runtime\` 目录后重装，安装程序会自动静默安装。
- 环境卡片在界面上实时显示系统版本、.NET/WebView2/Office/WPS 检测结果，不满足时给出提示。
##### WPS 完整支持（通用 COM 加载项）
构建产物目录中的 `register-com-addin.bat` 是通用 COM 加载项注册脚本，同时为 PowerPoint 与 WPS 演示注册，覆盖当前用户(HKCU)以及 32/64 位注册表位置：

- 双击 `register-com-addin.bat`：仅为当前用户注册（推荐，无需管理员权限）。
- `register-com-addin.bat /all`：额外注册到系统级 32/64 位位置（需以管理员身份运行）。
- `register-com-addin.bat /status`：查看当前注册状态。
- `register-com-addin.bat /uninstall`：卸载所有注册项。

然后在 WPS 中打开[文件]-[选项]-[信任中心]-[受信任的加载项]-[启用所有第三方 COM 加载项]，勾选并重启 WPS 即可。
插件内部已针对 WPS 做兼容处理（以稳定的 SlideID 而非 COM 对象引用管理网页覆盖层，COM/UI 调用统一封送回主线程），可避免重复创建 WebView2 导致的闪烁与闪退。
##### 卸载
打开[PowerPoint]-[文件]菜单-右下角[选项]-左侧[加载项]-管理:COM加载项[转到]-左侧[PowerPointAddIn]-右侧[删除]
##### 更新（A/B 无干扰更新）
安装管理工具内置借鉴 AhoChatA 的自动更新机制，并补齐了校验与槽切换：

- 安装目录采用双槽结构：`slots\A` 与 `slots\B`，`current.txt` 记录当前激活槽。
- 点「检查更新」时从 GitHub 读取 `update.json`（版本清单），有新版本则把更新包下载并校验 SHA256 后解压到**非激活槽**，再切换指针与注册表 Manifest。正在放映的 PowerPoint 仍使用旧槽文件，**不会因覆盖正在使用的 DLL 而崩溃**；下次启动 PowerPoint 才加载新版本，全程无干扰。
- 若新版异常，点「回滚到另一槽」即可瞬间切回上一个版本。
- 发布者维护版本清单：把构建产物打包为 ZIP，计算其 SHA256，按 `update.json.template` 填写 `version` / `url` / `sha256` / `notes`，上传到 GitHub 仓库根目录即可。客户端读取失败（离线/网络错误）会静默跳过，不打扰用户，且每天最多自动检查一次。

也可以手动更新：把新版文件复制到安装目录覆盖，或重新运行安装。
### 使用-插入网页
##### 插入在线网页
把想要显示的网页链接直接复制进插件的网址输入框，然后点击“添加网页”
##### 插入本地文件（绝对路径版）
使用浏览器打开本地的html文件或者pdf文件
此时地址栏显示的链接就可以粘贴到插件的网址输入框，然后点击“添加网页”
“此为相对路径”右侧的选择文件也可以添加准确的文件路径，当然这只是添加路径而已
##### 插入本地文件（相对路径版）
只需在上一条的基础上，点击“此为相对路径”即可，
然后点击“添加网页”，当然，记得把文件复制到与ppt同一目录

### 本版本改进说明
- **目标框架从 .NET Framework 4.8 下调为 4.6.2**，依赖包（WebView2 / Newtonsoft.Json / QRCoder）均提供兼容的程序集。
- **全部功能完整开放**：网页显示、局域网 Web 控制台、二维码、符号、多屏放映、WPS 支持，源码无删减。
- **稳定性修复**：Web 控制台监听线程改为带退出标志的安全循环，消除空引用自旋；远程翻页/点击/状态查询统一封送回 STA 主线程，规避跨线程 COM 调用引起的闪退；标签解析、二维码位图、WebSocket、临时文件等资源问题均已修复。
- **WPS 兼容**：网页覆盖层按 SlideID 管理，COM 对象引用不稳定时也不会重复创建；新增通用 COM 加载项注册脚本 `register-com-addin.bat`。
- **构建**：`build.bat` 一键构建，产物自动归集到 `tmp\build\<配置>`。
- **安装管理工具**：新增 net462 WinForms 程序 `SetupManager.exe`，集成安装/卸载/修复、UAC 提权、安装目录可选、注册表写入（PowerPoint + WPS）、Web 控制台端口初始化、A/B 无干扰更新与一键回滚，并提供中英双语（识别系统语言）。
- **插件双语**：Ribbon、任务窗格标题与 Web 控制台文案支持中英双语，与安装管理工具共用语言偏好。
- **Win7 兼容**：针对 WebView2 在旧系统上 109 版本上限做自动检测与提示。

### 免责声明
本产品使用MIT开源协议，承诺**永远免费和无广告，以最精简的形式出现在大家眼中**
若有功能建议或是bug留言，请提issue，

### License
[![FOSSA Status](https://app.fossa.com/api/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin.svg?type=large)](https://app.fossa.com/projects/git%2Bgithub.com%2Fyuwenhui2020%2FPPT-Addin?ref=badge_large)
