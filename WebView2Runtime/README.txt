PPTAddin WebView2 便携固定版运行时目录
========================================

本目录提供两套"免安装 WebView2"固定版（Fixed Version）运行时的落地位置：

  Win7_109\     Win7 / Win8 / Win8.1 专用，必须使用 109.0.1518.78（x86 或 x64 与目标机器匹配）
  Win7Plus\     Win7 以上平台（Win8.1 / Win10 / Win11 等）可用的较新固定版，推荐与 SDK 匹配的 1.0.3351.48 或更新版本

为什么要两套：
  WebView2 在 Win7/8/8.1 上最高只支持 109.0.1518.78；Evergreen（自动更新）运行时会升到
  110+ 导致插件白屏。Win10+ 则可以使用较新的固定版，避免旧版功能缺失。

重要说明：
  由于运行时体积较大且涉及微软再分发条款，源码包不直接附带 msedgewebview2.exe。
  请从 Microsoft Update Catalog 下载固定版 CAB，然后用本目录的 extract-cab.bat 解包到对应子目录：

    extract-cab.bat <CAB 文件完整路径> win7
    extract-cab.bat <CAB 文件完整路径> win7plus

  109 版下载检索：
    https://www.catalog.update.microsoft.com/Search.aspx?q=Microsoft.WebView2.FixedVersionRuntime.109.0.1518.78

  解包后每个目录必须能直接看到 msedgewebview2.exe（或 WebView2Loader.dll）。
  脚本已自动用 icacls 给 ALL APPLICATION PACKAGES / ALL RESTRICTED APPLICATION PACKAGES 授权，
  这是 Win10+ 加载固定版运行时的必要条件。

使用方式：
  * 便携版：编辑 protable\webview2-portable.config，默认 mode=auto 会按操作系统自动选择
    Win7_109 或 Win7Plus；也可 mode=custom 指定任意目录。放映一次后托盘菜单会显示生效或回退。
  * VSTO 插件：任务窗格点"WebView2 设置"，勾选"使用用户自定义 WebView2"，浏览到上述目录；
    放映一次返回设置界面即可看到"已生效"或"已回退系统 WebView2"以及失败原因。
  * 无效或加载失败的自定义目录都会自动回退系统 WebView2 保底显示，不会导致白屏无法放映。

English summary:
  Two fixed-version runtime folders: Win7_109 (Windows 7/8/8.1, build 109.0.1518.78 max)
  and Win7Plus (newer fixed version for Win10/11). Download the fixed-version CAB from
  Microsoft Update Catalog and run extract-cab.bat <cab> win7|win7plus. The portable edition
  picks the right folder via webview2-portable.config (mode=auto); the VSTO edition points
  to a folder in its task-pane settings. Failed custom runtimes fall back to system WebView2.
