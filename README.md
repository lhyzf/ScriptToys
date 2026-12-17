# ScriptToys

一个基于 WPF 和 PowerShell 7 的轻量脚本执行器，可将长时间运行的脚本与一次性脚本集中到一个紧凑窗口中。

## 界面预览

程序跟随 Windows 应用主题，并针对亮色和暗色主题提供适配。

| 亮色主题 | 暗色主题 |
| --- | --- |
| ![亮色主题](docs/screenshots/light.png) | ![暗色主题](docs/screenshots/dark.png) |

## 功能

- 通过 `config.json` 配置定时任务和手动任务
- 启动、停止长时间运行的脚本，并显示实时状态
- 内置多标签输出面板，支持自动滚动、快捷操作和状态提示
- 支持 `.ps1`、`.bat`、`.cmd`、快捷方式及其他可执行文件
- 运行时热重载任务配置和 UI 函数，非法更新会自动回滚
- 窗口和控件跟随 Windows 亮色/暗色主题
- 无控制台窗口启动

## 环境要求

- Windows 10/11
- [PowerShell 7](https://aka.ms/powershell)
- .NET Desktop Runtime（由 PowerShell 自带或系统安装）

## 运行

进入项目目录后，可直接双击启动：

```text
ScriptRunner\main_gui.vbs
```

也可以从 PowerShell 启动以查看诊断错误：

```powershell
pwsh -NoLogo -NoProfile -File .\ScriptRunner\main_ui.ps1
```

程序通常跟随 Windows 应用主题。需要临时固定亮色或暗色主题时，可设置环境变量后启动：

```powershell
$env:SCRIPTRUNNER_THEME = 'Light' # 可选：Light、Dark、System
pwsh -NoProfile -File .\ScriptRunner\main_ui.ps1
```

## 配置任务

任务定义位于 `ScriptRunner\config.json`：

```json
{
  "ui": {
    "useBuiltInOutput": true,
    "outputEncoding": "GBK"
  },
  "longRunning": [
    {
      "title": "定时任务",
      "displayName": "启动定时任务",
      "stopDisplayName": "停止定时任务",
      "scriptPath": "scripts/ScheduledTask.ps1",
      "autoStart": true
    }
  ],
  "oneTime": [
    {
      "title": "手动任务",
      "displayName": "执行任务",
      "scriptPath": "scripts/Task.ps1"
    }
  ]
}
```

- `longRunning`：显示为启动/停止切换按钮，适合持续运行的脚本。
- `oneTime`：显示为单次执行按钮，同名任务会自动归入一个分组。
- `autoStart`：程序启动时自动执行长时间任务。
- `scriptPath`：相对于 `ScriptRunner` 目录的脚本路径，也可包含命令行参数。
- `useBuiltInOutput`：为 `true` 时，在窗口内捕获并显示输出。
- `outputEncoding`：设置子进程输出编码；中文 PowerShell 输出可使用 `GBK`。

修改并保存配置后，运行中的界面会自动校验并应用更改。修改主窗口主体或窗口启动器需要重新启动程序。

## 目录说明

```text
ScriptRunner\
├── main_gui.vbs          # 无控制台窗口启动器
├── main_ui.ps1           # WPF 主窗口
├── config.json           # 任务与输出配置
├── scripts\              # 示例定时任务和手动任务
├── ui\                   # 可热重载的 UI 模块
└── tests\                # UI 热重载测试
docs\screenshots\         # README 运行截图
```

UI 模块约定与扩展方法见 [ScriptRunner/ui/README.md](ScriptRunner/ui/README.md)。

## 测试

```powershell
pwsh -NoProfile -STA -File .\ScriptRunner\tests\ui_hot_reload.ps1
```

## 许可证

本项目采用 [MIT License](LICENSE)。
