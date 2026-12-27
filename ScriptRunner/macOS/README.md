# ScriptRunner for macOS

在访达中双击 [main_gui.command](main_gui.command) 启动。它使用 macOS 自带的 JavaScript for Automation 和 AppKit，首次运行也无需编译。访达会同时打开终端窗口。也可以从仓库根目录执行：

```sh
./ScriptRunner/macOS/main_gui.command
```

| 亮色主题 | 暗色主题 |
| --- | --- |
| ![macOS 亮色主题](../../docs/screenshots/macos-light.png) | ![macOS 暗色主题](../../docs/screenshots/macos-dark.png) |

## 任务与输出

- macOS 读取并监听启动器同目录下的 [config.json](config.json)。窗口右上角的文件夹按钮可在访达中定位此文件。
- `longRunning` 中的任务支持启动和停止。`autoStart` 为 `true` 时随程序启动。第一个示例在运行期间每天本地时间 18:00 执行 [Task.sh](../scripts/Task.sh)。
- `oneTime` 中 `title` 相同的手动任务共用一个输出标签，操作区分别显示各任务的状态。一次只能运行一个手动任务。
- 同一标签内再次执行任务时，保留历史输出，按本地时间插入“新一轮运行”分隔行。每个标签最多保留最近 128,000 个字符。关闭标签会清除该标签的历史，退出窗口会停止运行中的任务。
- 运行时从配置中删除任务，仍在运行的进程会列在操作区底部的“配置中已移除的任务”中。可根据名称和 PID 找到并停止进程。进程结束后，输出标签仍可查看和关闭。

## 任务配置

脚本路径相对于 `ScriptRunner/macOS/` 解析。例如，以下配置运行 `ScriptRunner/scripts/Task.sh`：

```json
{
  "ui": {
    "useBuiltInOutput": true,
    "outputEncoding": "UTF-8"
  },
  "oneTime": [
    {
      "id": "example",
      "title": "手动任务",
      "displayName": "执行任务",
      "scriptPath": "../scripts/Task.sh"
    }
  ]
}
```

- `scriptPath` 可包含命令行参数，含空格的文件名请用双引号包住。
- 支持 `.sh`、`.bash`、`.zsh`、`.py`、`.ps1` 和可执行文件。Python 和 PowerShell 脚本需要对应的 `python3` 或 `pwsh`。
- `outputEncoding` 指定输出编码，默认为 UTF-8。任务级设置优先于全局配置。
- 同类型任务可用唯一的 `id` 在配置热重载时关联运行中的进程。手动任务改组后，已有输出保留在原组，下次运行时写入新组。

## 热重载

运行时保存配置或 [ui.js](ui.js) 后约一秒内生效。界面脚本可修改布局、样式、控件和点击处理。程序先构建新控件，再替换原界面，保留任务进程、输出和选中的标签。配置校验或界面构建出错时，窗口底部显示错误，修正并保存即可恢复。

[main.js](main.js) 负责窗口、事件和热重载，[tasks.js](tasks.js) 负责配置与进程管理。修改这两个文件后需要重新启动。

## 测试

在仓库根目录执行：

```sh
cd ScriptRunner
osascript -l JavaScript macOS/tests/macOS.js
```

测试会在临时目录写入无效的界面和配置，以检查回滚行为。通过时最后一行显示“macOS UI 热重载与任务测试通过”。
