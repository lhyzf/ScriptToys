// Loaded once. Processes and output belong to the runner, independent of the view.
ObjC.bindFunction('getpgid', ['int', ['int']])
ObjC.bindFunction('kill', ['int', ['int', 'int']])

function commandFor(item, directory) {
    const input = item.scriptPath
    if (typeof input !== 'string' || input.includes('\0')) throw Error('scriptPath 无效')
    const args = []
    let word = null
    let quote = null
    let escaped = false
    for (const ch of input) {
        if (escaped) {
            escaped = false
        } else if (ch === '\\' && quote !== "'") {
            escaped = true
            continue
        } else if (ch === quote) {
            quote = null
            continue
        } else if (!quote && (ch === '"' || ch === "'")) {
            quote = ch
            word = word || ''
            continue
        } else if (!quote && /\s/.test(ch)) {
            if (word !== null) args.push(word)
            word = null
            continue
        }
        word = (word || '') + ch
    }
    if (word !== null) args.push(word)
    if (escaped || quote || !args[0]) throw Error('scriptPath 格式错误 ' + input)
    const path = args.shift()
    if (!path.trim()) throw Error('脚本路径无效')
    const file = $(path).stringByStandardizingPath
    const absolute = file.isAbsolutePath ? file.js : directory.stringByAppendingPathComponent(file).stringByStandardizingPath.js
    const interpreters = new Map([
        ['sh', ['/bin/sh']], ['bash', ['/bin/bash']], ['zsh', ['/bin/zsh']],
        ['py', ['/usr/bin/env', 'python3', '-u']], ['ps1', ['/usr/bin/env', 'pwsh', '-NoProfile', '-File']]
    ])
    const prefix = interpreters.get(file.pathExtension.js.toLowerCase()) || []
    return { name: file.lastPathComponent.js, argv: prefix.concat(absolute, args) }
}

function encodingFor(options, fallback) {
    const name = options.outputEncoding
    if (name == null) return fallback
    const code = /^\d+$/.test(name)
        ? $.CFStringConvertWindowsCodepageToEncoding(Number(name))
        : $.CFStringConvertIANACharSetNameToEncoding($(String(name)))
    if (code === 0xffffffff || code === -1) throw Error('未知输出编码 ' + name)
    return $.CFStringConvertEncodingToNSStringEncoding(code)
}

function validate(item) {
    if (!item || typeof item !== 'object' || Array.isArray(item)) throw Error('需要 JSON 对象')
    for (const key of ['autoStart', 'useBuiltInOutput']) {
        if (item[key] != null && typeof item[key] !== 'boolean') throw Error(key + ' 必须为布尔值')
    }
    for (const key of ['title', 'displayName', 'stopDisplayName', 'id']) {
        if (item[key] != null && typeof item[key] !== 'string') throw Error(key + ' 必须为字符串')
    }
}

function parseConfig(source, relativeDirectory = '.') {
    const directory = $.NSFileManager.defaultManager.currentDirectoryPath.stringByAppendingPathComponent(relativeDirectory)
    const config = JSON.parse(source.replace(/^\uFEFF/, ''))
    validate(config)
    const ui = config.ui ?? {}
    validate(ui)
    const encoding = encodingFor(ui, $.NSUTF8StringEncoding)
    const jobs = []
    const counts = new Map()
    for (const kind of ['longRunning', 'oneTime']) {
        const items = config[kind] ?? []
        if (!Array.isArray(items)) throw Error(kind + ' 必须为数组')
        for (const item of items) {
            validate(item)
            const command = commandFor(item, directory)
            const name = item.displayName || command.name
            const title = item.title || name
            const stop = item.stopDisplayName || '停止'
            const explicit = (item.id || '').trim().toLowerCase()
            const key = JSON.stringify(explicit ? [kind, explicit] : [kind, title, name, stop, command.argv])
            const index = counts.get(key) || 0
            if (explicit && index) throw Error('重复的任务 id ' + explicit)
            counts.set(key, index + 1)
            jobs.push({
                id: key + ':' + index, title, name, stop, argv: command.argv,
                continuous: kind === 'longRunning', autoStart: kind === 'longRunning' && item.autoStart,
                capture: item.useBuiltInOutput ?? ui.useBuiltInOutput ?? true,
                encoding: encodingFor(item, encoding)
            })
        }
    }
    return jobs
}

function nextRun(history) {
    if (history === undefined) return ''
    const now = new Date()
    const pad = n => String(n).padStart(2, '0')
    const date = [now.getFullYear(), now.getMonth() + 1, now.getDate()].map(pad).join('-')
    const time = [now.getHours(), now.getMinutes(), now.getSeconds()].map(pad).join(':')
    const newline = history && !history.endsWith('\n') ? '\n' : ''
    return history + newline + '--- 新一轮运行: ' + date + ' ' + time + ' ---\n'
}

class Session {
    constructor(job, observer, history) {
        this.job = job
        this.output = ''
        this.append(nextRun(history))
        this.running = false
        this.pending = $.NSMutableData.new
        const task = this.task = $.NSTask.new
        task.launchPath = job.argv[0]
        task.arguments = job.argv.slice(1)
        task.standardInput = $.NSFileHandle.fileHandleWithNullDevice
        let pipe
        if (job.capture) {
            pipe = $.NSPipe.pipe
            task.standardOutput = pipe
            task.standardError = pipe
        }
        const file = $(job.argv[0])
        if (!$.NSFileManager.defaultManager.isExecutableFileAtPath(file) ||
            $.NSURL.fileURLWithPath(file).hasDirectoryPath) {
            this.status = '启动失败'
            this.append('文件不存在或缺少执行权限 ' + job.argv[0])
            return
        }
        // Reading the NSError out parameter through JXA can crash osascript on launch failure.
        if (!task.launchAndReturnError(Ref())) {
            this.status = '启动失败'
            this.append('无法启动 ' + job.argv[0])
            return
        }
        this.running = true
        this.status = '运行中'
        const pid = task.processIdentifier
        this.target = $.getpgid(pid) === pid ? -pid : pid
        if (pipe) {
            this.reader = pipe.fileHandleForReading
            this.observer = observer
            $.NSNotificationCenter.defaultCenter.addObserverSelectorNameObject(
                observer, 'dataReady:', $.NSFileHandleDataAvailableNotification, this.reader)
            this.reader.waitForDataInBackgroundAndNotify
        }
    }

    append(text) {
        this.output = (this.output + text).slice(-128000)
    }

    read() {
        const bytes = this.reader.availableData
        this.pending.appendData(bytes)
        // Retain an incomplete character when the pipe splits a multibyte sequence.
        const length = Number(this.pending.length)
        const eof = Number(bytes.length) === 0
        let text
        for (let tail = 0; tail <= Math.min(eof ? 0 : 3, length); tail++) {
            const chunk = this.pending.subdataWithRange($.NSMakeRange(0, length - tail))
            text = $.NSString.alloc.initWithDataEncoding(chunk, this.job.encoding).js
            if (text != null) {
                this.pending = this.pending.subdataWithRange($.NSMakeRange(length - tail, tail)).mutableCopy
                break
            }
        }
        if (text == null) {
            text = $.NSString.alloc.initWithDataEncoding(this.pending, $.NSISOLatin1StringEncoding).js
            this.pending = $.NSMutableData.new
        }
        this.append(text)
        if (!eof) {
            this.reader.waitForDataInBackgroundAndNotify
        } else {
            $.NSNotificationCenter.defaultCenter.removeObserverNameObject(
                this.observer, $.NSFileHandleDataAvailableNotification, this.reader)
            this.reader = null
        }
    }

    stop(force = false) {
        if (!this.running || (this.deadline && !force)) return
        if (this.target < 0 || this.task.running) $.kill(this.target, force ? 9 : 15)
        this.deadline = Date.now() + 1500
        this.status = '正在停止'
    }

    refresh() {
        if (!this.running) return false
        if (this.deadline && Date.now() >= this.deadline) this.stop(true)
        if (this.task.running || this.reader) return false
        if (this.deadline && this.target < 0 && $.kill(this.target, 0) === 0) return false
        const code = this.task.terminationStatus
        this.status = this.deadline ? '已停止' : (code ? '退出码 ' + code : '已完成')
        this.running = false
        return true
    }
}

return { parseConfig, Session }
