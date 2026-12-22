# NWAFU 校园网 · Windows 客户端

打开 **release/v2/NWAFUAutoLogin.exe**。如果使用 ZIP，先完整解压到固定目录，保留同目录的 3 个 DLL。支持 64 位 Windows 10 / 11，需 .NET Framework 4.8 和 Edge WebView2 运行时。无需安装 Python、Selenium 或 EdgeDriver。

## 使用

1. 核对校园网账号，按需修改密码和检查间隔。密码框留空会沿用同一账号已保存的密码。切换账号必须输入新密码。
2. 如需开机启动，勾选「开机自启」，点「保存设置」。Windows 登录后，程序会在托盘运行。移动程序后请重新保存设置。
3. 点「开启自动检查」。默认每 60 秒一次，范围为 5 至 86400 秒。「立即检查」可单独执行一次。两项操作都会先保存面板上的修改。
4. 关闭窗口会收进托盘。点击托盘图标或重新双击程序可以打开面板。暂停会保留到下次启动。「退出程序」会结束本次运行。

认证页和联网检查均跳过系统代理，不退出 Clash。页面在提交前出现网络加载失败或 12 秒仍未加载时，等待 5 秒再重新检查 Wi-Fi 和联网状态，最多立即重试一次。TUN 仍可能接管网络和 DNS。

仅在 Wi-Fi 名称为 NWAFU 时检测连通性。已联网就跳过登录。若需认证，程序在隐藏的 WebView2 中打开学校原有的认证地址，提交前再次核对网络和 HTTPS 域名。认证被明确拒绝或遇到异常跳转时自动暂停。其他失败按 1、2、4、8、16 分钟逐步延长重试时间，且不会短于设置的间隔。

## 数据和故障处理

- 账号密码保存在 Windows 凭据管理器。首次使用会尝试读取旧版凭据和认证探测间隔。清除账号会一并删除该应用的新旧版凭据。
- 检查间隔和开启状态在 %LOCALAPPDATA%\NWAFUAutoLogin\client.json 中。开机启动使用当前用户的 Run 启动项。初次使用默认暂停，开机启动读取系统已有设置。
- 如果无法读取 Wi-Fi，请检查无线网卡、WLAN 服务和 Windows 定位权限。如果无法完成认证，请核对校园网连接和 [WebView2 运行时](https://developer.microsoft.com/microsoft-edge/webview2/)。
- 旧版代码位于 legacy，旧版发行包位于 release/legacy。不要同时运行两版。

## 开发

使用 Visual Studio 2022 Build Tools 的 Roslyn 编译器和 Microsoft.Web.WebView2 SDK（测试版本 1.0.2365.46）。构建脚本可指定解压后的 NuGet 包目录，也可使用本机已有的兼容 SDK。

```powershell
.\build_release.ps1
.\build_release.ps1 -Sdk 'C:\SDK\Microsoft.Web.WebView2.1.0.2365.46'
.\build_release.ps1 -Test
.\build_release.ps1 -Test -WebViewTest
```

常规测试使用 Node.js 18+ 模拟页面，另测设置迁移、隐藏轮询和暂停。系统接口测试只使用临时测试凭据，权限不可用时会标明跳过。可选的 WebView2 集成测试需要正常桌面会话，使用本地模拟页面和测试账号。两类测试均不会向学校提交真实凭据或更改开机启动项。

## Clash Verge Rev 可选配置

在「订阅 → 全局扩展脚本」中使用 [clash-verge.js](extras/clash-verge.js)。若已有脚本，请将函数内的逻辑合并到原脚本返回配置之前。保存后，在规则列表中确认第一条为 `DOMAIN,portal.nwafu.edu.cn,DIRECT`。

保持规则模式即可切换代理节点。脚本为认证域名指定系统 DNS，在默认 Fake-IP 黑名单模式下排除该域名。全局代理模式不遵循这条分流规则。无需关闭 Clash 或虚拟网卡。
