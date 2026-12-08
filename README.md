## 安装和使用说明：

1. 将整个存储库复制到安装目录，例如 “D:\Program Files\Windows_Proxy_Toggler”。
   也可以使用其他目录，脚本会自动以所在目录作为安装目录。
2. 双击安装目录下的 “toggle_proxy_on_off.vbs” 运行一次。
   它会自动：
   - 在开始菜单创建 “Aproxy” 快捷方式；
   - 在“启动”文件夹创建开机自启项，登录后自动启动托盘程序；
   - 启动常驻托盘图标，实时显示真实的代理开关状态。
3. 之后直接点击 “Aproxy” 快捷方式即可打开和关闭系统代理，也可以直接操作托盘图标。
   注意：首次运行 `toggle_proxy_on_off.vbs` 会切换一次代理开关；如果只想创建快捷方式和启动托盘，
   可在命令行运行 `wscript toggle_proxy_on_off.vbs --sync`。

## 托盘图标（常驻）

托盘程序由 `tray_proxy_toggler.ps1` 实现，登录后隐藏运行，不会弹出控制台窗口。

- 托盘图标会每隔几秒读取一次真实的 `ProxyEnable` 注册表值。无论你是点击快捷方式、
  重启电脑，还是在 Windows 设置/其他代理软件里修改了代理，托盘图标都会自动同步。
- **单击托盘图标**：直接打开/关闭代理（快速双击也只会切换一次，不会来回翻转）。
- **右键菜单**：
  - 打开代理 / 关闭代理（根据当前状态变化）
  - 开机时自动打开代理（勾选项，直接写回配置文件）
  - 应用配置并开启代理（把地址、端口、白名单写入 Windows，并打开代理）
  - 立即刷新状态
  - 打开配置文件
  - 重建开始菜单图标和启动项（开始菜单图标被删除后可用它恢复）
  - 卸载本工具（确认后自动删除快捷方式、启动项、配置和程序目录）
  - 退出
- 只允许运行一个托盘实例；如果手动“退出”了，再次点击 “Aproxy” 快捷方式即可重新启动。
- 托盘日志位于 `%APPDATA%\Windows_Proxy_Toggler\tray.log`，仅在出错时写入。

## 配置文件

配置文件位于：`%APPDATA%\Windows_Proxy_Toggler\config.ini`
（首次运行时自动从安装目录的 `config.ini` 模板复制，可右键托盘图标选择“打开配置文件”）。

```ini
[Settings]
; 登录 Windows 时是否自动打开代理：1 = 是，0 = 否（保持上次状态）
AutoEnableOnStartup=0

; 是否隐藏任务栏通知区域图标：1 = 隐藏，0 = 显示（默认）
; 隐藏后程序仍在后台运行，Aproxy 快捷方式仍可切换代理
HideTrayIcon=0

; 代理地址和端口（写成 主机:端口），例如 127.0.0.1:7897
; 留空表示不修改 Windows 里已有的地址/端口
ProxyServer=127.0.0.1:7897

; 不走代理的白名单，用英文分号 ; 分隔
; 留空表示不修改 Windows 里已有的白名单
ProxyOverride=localhost;127.*;10.*;172.16.*;172.17.*;<local>

; “请勿将代理服务器用于本地(Intranet)地址”
; 1 = 勾选，0 = 取消，留空 = 不修改
BypassLocal=

; 托盘检查代理状态的间隔（秒），范围 1-60，建议 2-5
CheckIntervalSeconds=2
```

编辑保存后，可在托盘右键菜单点击 **“应用配置并开启代理”** 立即写入并打开代理；
下次点击托盘图标打开代理时，也会自动先把 `ProxyServer` / `ProxyOverride` 写入系统。

## 卸载

任选一种方式：

1. 右键托盘图标 → **卸载本工具**，确认后会请求管理员权限并自动删除。
2. 双击安装目录下的 `uninstall.vbs`，确认后自动删除。

卸载会删除：

- 托盘程序和整个安装目录
- 开始菜单 `Aproxy` 快捷方式
- 开机启动项
- `%APPDATA%\Windows_Proxy_Toggler`（配置和日志）

Windows 的系统代理设置（`ProxyEnable` / `ProxyServer` / `ProxyOverride`）不会被修改。

如果卸载失败，日志位于 `%TEMP%\Windows_Proxy_Toggler_uninstall.log`。

## 恢复被删除的开始菜单图标

右键托盘图标 → **重建开始菜单图标和启动项**，会自动重新创建：

- 开始菜单 `Aproxy` 快捷方式（图标随当前代理状态）
- 开机启动项

如果托盘图标也被隐藏（`HideTrayIcon=1`），可将配置改回 `0`，或直接运行安装目录下的
`toggle_proxy_on_off.vbs --sync` 来重建快捷方式和启动托盘。

## 文件说明

| 文件 | 作用 |
| --- | --- |
| `toggle_proxy_on_off.vbs` | 点击快捷方式时切换代理、刷新图标、创建快捷方式/自启项 |
| `tray_proxy_toggler.ps1` | 常驻托盘程序，负责图标显示、状态同步和右键菜单 |
| `start_tray.vbs` | 隐藏启动托盘程序，避免弹出 PowerShell 窗口 |
| `uninstall.vbs` | 卸载入口，确认后请求管理员权限 |
| `uninstall.ps1` | 实际执行删除操作（快捷方式、启动项、配置、程序目录） |
| `.installed` | 安装标记，首次运行时自动生成，用于卸载时识别安装目录 |
| `config.ini` | 配置模板（首次运行复制到 `%APPDATA%`） |
| `icons/on.ico`、`icons/off.ico` | 代理开/关图标 |

> 注意：如果系统限制了 PowerShell 脚本运行，`start_tray.vbs` 已经使用
> `-ExecutionPolicy Bypass` 启动，无需手动修改系统策略。

## 特别感谢
> ElectricRCAircraftGuy：[https://github.com/ElectricRCAircraftGuy/Windows_Proxy_Toggler)
