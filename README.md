# NWAFU 校园网 v3.0

双击根目录的 **NWAFU校园网.exe**。请保留旁边的三个 DLL。窗口左上显示 NWAFU 校园网和版本号。支持 64 位 Windows、.NET Framework 4.8 和 Edge WebView2。

## 使用

- 左侧可立即检查、开启或暂停自动检查。关闭窗口后程序留在托盘，点「退出程序」才会退出。重新双击会打开已有窗口。
- 首页显示首选账号和密码。「管理账号」可添加、编辑、移除和调整最多四个已获授权的账号。上移和下移立即保存。密码直接显示，共享屏幕前请关闭窗口。
- 点击「保存设置」保存检查间隔和开机启动选项。凭据保存在 Windows 凭据管理器。设置、连接顺序和诊断日志位于 %LOCALAPPDATA%\NWAFUAutoLogin。
- 仅在 NWAFU 网络下认证。遇到账号占用或提交后外网复测失败时，按顺序尝试备用账号。认证拒绝或异常跳转时暂停。连续失败会延长检查间隔。

## 开发

使用 Visual Studio 2022 Build Tools 的 Roslyn 编译器和 Microsoft.Web.WebView2 SDK。可用 -Sdk 指定解压后的 SDK 目录。运行 .\build_release.ps1 在根目录构建。运行 .\build_release.ps1 -Test 执行离线测试，需 Node.js 18+。测试界面使用模拟账号。

Clash Verge Rev 可按需合并 [直连脚本](extras/clash-verge.js)。历史版本仅通过 GitHub 提交历史和 archive 分支维护。
