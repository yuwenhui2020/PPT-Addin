Win7 以上平台固定版 WebView2 运行时（Win7Plus）
====================================================

适用系统：Windows 8.1 / Windows 10 / Windows 11 等支持较新 WebView2 的平台。
推荐版本：与项目 SDK 一致的 1.0.3351.48 固定版，或微软发布的其他较新固定版。

准备方法：
  1. 在 Microsoft Update Catalog 搜索对应版本的 FixedVersionRuntime CAB：
     例如 Microsoft.WebView2.FixedVersionRuntime.1.0.3351.48.x64.cab
  2. 在本目录的上一级运行：extract-cab.bat <cab 完整路径> win7plus
  3. 确认本目录（或其一级子目录）出现 msedgewebview2.exe。

使用：
  便携版 webview2-portable.config 默认 mode=auto，Win10+ 自动指向
  win7plus=WebView2Runtime\Win7Plus。VSTO 插件在"WebView2 设置"里浏览到本目录即可。

安全提示：
  解包脚本会自动给目录授权 ALL APPLICATION PACKAGES 与 ALL RESTRICTED APPLICATION PACKAGES，
  否则 Win10+ 上 WebView2 初始化会失败。
