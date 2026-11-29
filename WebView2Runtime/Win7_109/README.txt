Win7 专用固定版 WebView2 运行时（109.0.1518.78）
====================================================

适用系统：Windows 7 / Windows 8 / Windows 8.1（含 Office 2013 / 2016 与 WPS）。
原因：WebView2 从 110 起不再支持这些系统，Evergreen 自动更新会导致网页覆盖层白屏。

准备方法：
  1. 在 Microsoft Update Catalog 搜索并下载以下 CAB（位数与目标电脑一致）：
     Microsoft.WebView2.FixedVersionRuntime.109.0.1518.78.x64.cab
     Microsoft.WebView2.FixedVersionRuntime.109.0.1518.78.x86.cab
  2. 在本目录的上一级运行：extract-cab.bat <cab 完整路径> win7
  3. 确认本目录（或其一级子目录）出现 msedgewebview2.exe。

使用：
  便携版 webview2-portable.config 默认 mode=auto，旧系统自动指向 win7=WebView2Runtime\Win7_109。
  VSTO 插件在"WebView2 设置"里浏览到本目录即可（Optional：也可选择父目录 WebView2Runtime，
  程序会按当前系统自动挑选 Win7_109 子目录）。
