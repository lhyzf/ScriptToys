// Run with osascript -l JavaScript macOS/tests/macOS.js from ScriptRunner.
ObjC.import('AppKit')

function test() {
    function check(condition, message) {
        if (!condition) throw Error(message)
    }

    function write(path, value) {
        check($(value).writeToFileAtomicallyEncodingError(path, true, $.NSUTF8StringEncoding, null), path)
    }

    function waitFor(condition) {
        const deadline = Date.now() + 5000
        while (!condition()) {
            check(Date.now() < deadline, '超时 ' + condition)
            $.NSRunLoop.currentRunLoop.runUntilDate($.NSDate.dateWithTimeIntervalSinceNow(0.03))
            tick()
        }
    }

    const ui = readSource('macOS/ui.js')
    const fm = $.NSFileManager.defaultManager
    const root = fm.currentDirectoryPath
    const tmp = $.NSTemporaryDirectory().stringByAppendingPathComponent($.NSUUID.UUID.UUIDString)
    check(fm.createDirectoryAtPathWithIntermediateDirectoriesAttributesError(
        tmp.stringByAppendingPathComponent('macOS'), true, $({}), null), '临时目录')
    try {
        check(fm.changeCurrentDirectoryPath(tmp), '切换目录')
        const task = {title: '示例', scriptPath: '../example.sh'}
        const config = JSON.stringify({
            ui: {outputEncoding: 'UTF-8'},
            longRunning: [{...task, autoStart: true}, task],
            oneTime: [
                {title: '手动任务', scriptPath: '"test script.sh" "a b"'},
                {title: '手动任务', scriptPath: '/bin/echo 第二项'}
            ]
        })
        write('macOS/ui.js', ui)
        write('macOS/config.json', config)
        write('example.sh', 'echo 定时任务; sleep 60')
        write('macOS/test script.sh', "printf '%s' \"$1\"; printf '\\344' >&2; sleep 0.2; printf '\\270\\255'; exit 7")
        setupWindow()
        tick()
        check(jobs.length === 4 && sessions.size === 1, '配置或自动启动失败 ' + warning.stringValue.js)
        const first = sessions.get(selected)
        const pid = first.task.processIdentifier
        waitFor(() => view.log.string.js.includes('定时任务'))
        check(fm.createDirectoryAtPathWithIntermediateDirectoriesAttributesError(
            'Windows', true, $({}), null), '创建独立的 Windows 目录')
        write('Windows/config.json', '{')
        nextCheck = 0
        tick()
        check(warning.hidden && jobs.length === 4 && first.task.running, 'Windows 配置错误不影响 Mac')
        write('Windows/config.json', '{"longRunning":[]}')
        nextCheck = 0
        tick()
        check(jobs.length === 4 && !modelFor(jobs).retired.length, 'Mac 忽略 Windows 配置更新')
        const visible = view.tasks.documentVisibleRect
        check(Math.abs(visible.origin.y + visible.size.height - view.tasks.documentView.frame.size.height) < 1,
            '首次加载应显示第一组任务')
        view.header.performClick(null)
        tick()
        check(!view.tasks && view.log.string.js === first.output, '折叠后保留输出')
        view.header.performClick(null)
        tick()
        check(view.tasks && first.task.running, '展开后保留运行状态')
        check(jobs[0].id !== jobs[1].id, '重复任务标识')
        check(modelFor(jobs).groups.length === 3, '同名定时任务独立分组')
        function manualButton(title) {
            const controls = view.tasks.documentView.subviews
            for (let i = 0; i < Number(controls.count); i++) {
                const control = controls.objectAtIndex(i)
                if (control.isKindOfClass($.NSButton) && control.title.js === title) return control
            }
            throw Error('缺少手动任务按钮 ' + title)
        }
        manualButton('test script.sh').performClick(null)
        tick()
        const manual = sessions.get(selected)
        check(manual !== first && runningManual() === manual, '手动任务启动')
        check(!manualButton('echo').enabled && !modelFor(jobs).retired.length, '同组其他任务禁用')
        waitFor(() => !manual.running)
        check(manual.output === 'a b中' && manual.status === '退出码 7', '分段输出 ' + manual.output)

        write('macOS/ui.js', ui.replace('任务操作', '热重载成功'))
        waitFor(() => view.header.title.js.includes('热重载成功'))
        check(view.log.string.js === manual.output && sessions.get(selected) === manual, '输出和标签保留')
        const good = view
        for (const broken of ['return {', 'throw Error("构建失败")', 'return {}']) {
            write('macOS/ui.js', broken)
            nextCheck = 0
            tick()
            check(!warning.hidden && view === good, '错误 UI 回滚')
        }
        write('macOS/ui.js', ui)
        write(configPath, '{')
        nextCheck = 0
        tick()
        check(!warning.hidden && view === good && jobs.length === 4, '错误配置回滚')
        const removed = JSON.stringify({...JSON.parse(config), longRunning: []})
        write(configPath, removed)
        waitFor(() => warning.hidden && jobs.length === 2)
        check(first.task.running && first.task.processIdentifier === pid && sessions.size === 2, '进程保留')
        const retired = modelFor(jobs).retired
        check(retired.length === 1 && retired[0].pid === pid, '只列出已移除且仍在运行的任务')
        write(configPath, config)
        waitFor(() => jobs.length === 4)
        check(!modelFor(jobs).retired.length && first.task.processIdentifier === pid, '恢复配置时复用进程')
        write(configPath, removed)
        waitFor(() => jobs.length === 2)
        const rows = view.tasks.documentView.subviews
        let stopButton
        for (let i = 0; i < Number(rows.count); i++) {
            const control = rows.objectAtIndex(i)
            if (control.isKindOfClass($.NSButton) && control.title.js === '停止') stopButton = control
        }
        check(stopButton, '已移除的任务提供停止按钮')
        stopButton.performClick(null)
        waitFor(() => !first.running)
        check(first.status === '已停止' && !modelFor(jobs).retired.length, '停止后清理分组')
        check(sessions.get(selected) === manual, '停止其他任务时保留当前标签')
        modelFor(jobs).current[0].click()
        tick()
        waitFor(() => !sessions.get(selected).running)
        check(/^a b中\n--- 新一轮运行: \d{4}-\d\d-\d\d \d\d:\d\d:\d\d ---\na b中$/.test(view.log.string.js),
            '无换行的历史记录与新一轮输出分行显示')
        const history = view.log.string.js
        manualButton('echo').performClick(null)
        tick()
        waitFor(() => !sessions.get(selected).running)
        const group = modelFor(jobs)
        check(group.tabs.length === 2 && group.tabs[1].active, '同组任务复用输出标签')
        check(view.log.string.js.startsWith(history + '\n--- 新一轮运行: ') &&
            view.log.string.js.endsWith('---\n第二项\n'), '同组任务保留历史')
        check(group.current[0].status === '退出码 7' && group.current[1].status === '已完成', '任务状态独立')
        group.tabs[1].close()
        write(configPath, config)
        waitFor(() => jobs.length === 4)
        toggle(jobs[0])
        tick()
        waitFor(() => view.log.string.js.endsWith('---\n定时任务\n'))
        check(view.log.string.js.startsWith(first.output + '--- 新一轮运行: '), '定时任务重启保留历史')
        toggle(jobs[0])
        waitFor(() => !sessions.get(selected).running)
        modelFor(jobs).tabs[0].close()
        toggle(jobs[0])
        tick()
        waitFor(() => view.log.string.js === first.output)
        toggle(jobs[0])
        waitFor(() => !sessions.get(selected).running)
        write('no-permission', 'echo 1')
        write('invalid-interpreter', '#!/missing-interpreter\n')
        check(fm.setAttributesOfItemAtPathError({NSFilePosixPermissions: 0o700}, 'invalid-interpreter', null),
            '设置测试文件权限')
        check(fm.isExecutableFileAtPath('invalid-interpreter'), '测试文件可执行')
        for (const scriptPath of ['missing-program', 'no-permission', 'macOS', 'invalid-interpreter']) {
            const item = parseConfig(JSON.stringify({oneTime: [{scriptPath}]}))[0]
            toggle(item)
            tick()
            const failed = sessions.get(selected)
            check(!failed.running && view.log.string.js.includes(scriptPath) &&
                failed.status === '启动失败', '启动失败提示 ' + scriptPath)
        }
        toggle(jobs[3])
        waitFor(() => !sessions.get(selected).running)
        check(sessions.get(selected).status === '已完成' && view.log.string.js === '第二项\n', '关闭标签后重新执行')
        console.log('macOS UI 热重载与任务测试通过')
    } finally {
        shutdown()
        fm.changeCurrentDirectoryPath(root)
        fm.removeItemAtPathError(tmp, null)
    }
}

function run() {
    const main = $.NSString.stringWithContentsOfFileEncodingError('macOS/main.js', 4, null).js
    new Function(main + '\n(' + test.toString() + ')()')()
}
