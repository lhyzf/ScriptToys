// AppKit uses bottom-left coordinates. The task list is laid out from its top edge.
const rect = $.NSMakeRect
const top = height - 21
const root = $.NSView.alloc.initWithFrame(rect(0, 0, width, height))
const content = $.NSView.alloc.initWithFrame(rect(0, 21, width, top))
const inset = 11
const padded = width - 2 * inset
const hasOutput = model.tabs.length > 0

function color(light, dark) {
    const hex = model.dark ? dark : light
    return $.NSColor.colorWithSRGBRedGreenBlueAlpha(
        (hex >> 16) / 255, ((hex >> 8) & 255) / 255, (hex & 255) / 255, 1)
}

const canvas = color(0xf3f3f3, 0x202020)
const panel = color(0xf6f6f6, 0x262626)
const surface = color(0xfbfbfb, 0x2c2c2c)
const border = color(0xdfdfdf, 0x1c1c1c)
const outline = color(0xd8d8d8, 0x414141)
const start = color(0xdcebdd, 0x306b48)
const stop = color(0xf1dede, 0x7c3434)

function box(parent, frame, fill, stroke = null, radius = 5) {
    const shape = $.NSBox.alloc.initWithFrame(frame)
    shape.boxType = $.NSBoxCustom
    shape.titlePosition = $.NSNoTitle
    shape.fillColor = fill
    shape.borderWidth = stroke ? 1 : 0
    shape.borderColor = stroke || $.NSColor.clearColor
    shape.cornerRadius = radius
    parent.addSubview(shape)
}

function label(parent, title, frame, size = 13) {
    const field = $.NSTextField.labelWithString(title)
    field.font = $.NSFont.systemFontOfSize(size)
    field.frame = frame
    field.lineBreakMode = $.NSLineBreakByTruncatingTail
    parent.addSubview(field)
    return field
}

function button(parent, title, frame, click) {
    const control = $.NSButton.buttonWithTitleTargetAction(title, target, 'clicked:')
    control.bordered = false
    control.contentTintColor = $.NSColor.labelColor
    control.font = $.NSFont.systemFontOfSize(13)
    control.frame = frame
    control.tag = actions.push(click) - 1
    control.lineBreakMode = $.NSLineBreakByTruncatingTail
    control.toolTip = title
    parent.addSubview(control)
    return control
}

function actionButton(parent, job, x, y, maxWidth) {
    const fill = job.running ? stop : (job.continuous ? start : surface)
    const w = Math.min(maxWidth, Math.max(80, 12 + labelWidth(job.label)))
    const frame = rect(x, y, w, 27)
    box(parent, frame, fill, outline)
    const control = button(parent, job.label, frame, job.click)
    control.enabled = !job.disabled
    control.toolTip = job.path
    return w
}

function action(parent, job, x, y, available) {
    const w = actionButton(parent, job, x, y, available - 115)
    if (job.status) {
        label(parent, '状态: ' + job.status, rect(x + w + 14, y + 4, available - w - 14, 19))
    }
}

function labelWidth(title) {
    return Math.ceil($.NSTextField.labelWithString(title).fittingSize.width)
}

function retiredRow(list, task, y) {
    const pid = '(PID: ' + task.pid + ')'
    const status = '状态: ' + task.status
    const pidWidth = labelWidth(pid)
    const statusWidth = labelWidth(status)
    const nameWidth = Math.min(labelWidth(task.title), list.frame.size.width - pidWidth - statusWidth - 125)
    let x = 14
    label(list, task.title, rect(x, y + 4, nameWidth, 19)).toolTip = task.title
    x += nameWidth + 3
    label(list, pid, rect(x, y + 4, pidWidth, 19))
    x += pidWidth + 10
    label(list, status, rect(x, y + 4, statusWidth, 19))
    const frame = rect(x + statusWidth + 8, y, 48, 27)
    box(list, frame, surface, outline)
    button(list, '停止', frame, task.stop).enabled = !task.stopping
}

function scroll(frame, horizontal = false) {
    const area = $.NSScrollView.alloc.initWithFrame(frame)
    area.scrollerStyle = $.NSScrollerStyleOverlay
    area.hasHorizontalScroller = horizontal
    area.hasVerticalScroller = !horizontal
    area.autohidesScrollers = true
    area.drawsBackground = false
    content.addSubview(area)
    return area
}

function icon(parent, name, title, frame, click) {
    const control = button(parent, '', frame, click)
    control.image = $.NSImage.imageWithSystemSymbolNameAccessibilityDescription(name, title)
    control.imagePosition = $.NSImageOnly
    control.toolTip = title
    return control
}

box(root, root.bounds, canvas, null, 0)
root.addSubview(content)
let tasks, log
const split = hasOutput ? Math.max(158, Math.round(top * 0.34)) : 0
const headerY = top - 49
if (model.expanded) {
    box(content, rect(inset, split, padded, headerY - split + 6), panel, border)
    tasks = scroll(rect(inset + 2, split + 2, padded - 4, headerY - split - 2))
    const groups = model.groups
    const retired = model.retired || []
    const retiredHeight = retired.length ? 77 + retired.length * 36 : 0
    const total = groups.reduce((height, group) => height + 77 + group.length * 36, retiredHeight)
    let y = Math.max(total, tasks.contentSize.height)
    const list = $.NSView.alloc.initWithFrame(rect(0, 0, tasks.contentSize.width, y))
    tasks.documentView = list
    for (const group of groups) {
        y -= 44
        label(list, group[0].title, rect(9, y, padded - 36, 29), 21)
        y -= 11
        for (const job of group) {
            y -= 36
            action(list, job, 20, y, padded - 52)
        }
        y -= 22
    }
    if (retired.length) {
        label(list, '配置中已移除的任务', rect(9, y - 44, padded - 36, 29), 21)
        y -= 55
        for (const task of retired) {
            y -= 36
            retiredRow(list, task, y)
        }
    }
}

box(content, rect(inset, headerY, padded, 39), surface, border)
const header = button(content, '任务操作', rect(inset + 11, headerY, padded - 90, 39), model.collapse)
header.alignment = $.NSTextAlignmentLeft
icon(content, 'folder', '在访达中显示配置', rect(width - 85, headerY + 5, 32, 29), model.reveal)
icon(content, model.expanded ? 'chevron.up' : 'chevron.down', model.expanded ? '收起' : '展开',
     rect(width - 46, headerY + 5, 30, 29), model.collapse)

if (hasOutput) {
    const bar = (model.expanded ? split : headerY) - 17
    const tabs = scroll(rect(inset, bar - 35, padded, 35), true)
    const strip = $.NSView.alloc.initWithFrame(rect(0, 0, padded, 35))
    tabs.documentView = strip
    let x = 0
    let activeTab
    for (const tab of model.tabs) {
        const w = Math.min(220, labelWidth(tab.title) + 60)
        if (tab.active) box(strip, rect(x, -6, w, 41), surface, border, 8)
        const dot = tab.running ? $.NSColor.systemBlueColor :
            (tab.status === '已完成' ? $.NSColor.systemGreenColor :
                (tab.status === '已停止' ? $.NSColor.systemGrayColor : $.NSColor.systemRedColor))
        box(strip, rect(x + 8, 12, 10, 10), dot)
        const control = button(strip, tab.title, rect(x + 20, 1, w - 48, 33), tab.select)
        control.toolTip = tab.title + ' · ' + tab.status
        if (tab.active) activeTab = control
        const close = icon(strip, 'xmark', '关闭标签', rect(x + w - 28, 7, 22, 21), tab.close)
        close.enabled = !tab.running
        x += w + 4
    }
    strip.setFrameSize($.NSMakeSize(Math.max(x, padded), 35))
    if (activeTab) activeTab.scrollRectToVisible(activeTab.bounds)

    box(content, rect(inset, 0, padded, bar - 34), panel, border)
    const shortcuts = scroll(rect(inset + 10, bar - 73, padded - 140, 35), true)
    const row = $.NSView.alloc.initWithFrame(rect(0, 0, shortcuts.contentSize.width, 35))
    shortcuts.documentView = row
    let offset = 0
    for (const job of model.current) {
        offset += actionButton(row, job, offset, 5, shortcuts.contentSize.width - 115) + 10
    }
    const status = '状态: ' + model.status
    const statusWidth = labelWidth(status) + 4
    label(row, status, rect(offset, 9, statusWidth, 19))
    row.setFrameSize($.NSMakeSize(Math.max(shortcuts.contentSize.width, offset + statusWidth), 35))
    const follow = $.NSButton.checkboxWithTitleTargetAction('自动滚动', target, 'clicked:')
    follow.frame = rect(width - 113, bar - 67, 94, 25)
    follow.tag = actions.push(model.toggleFollow) - 1
    follow.state = model.follow ? 1 : 0
    content.addSubview(follow)

    box(content, rect(inset + 4, 4, padded - 8, bar - 82), surface, outline)
    const output = scroll(rect(inset + 6, 6, padded - 12, bar - 86))
    log = $.NSTextView.alloc.initWithFrame(rect(0, 0, output.contentSize.width, output.contentSize.height))
    log.editable = false
    log.richText = false
    log.backgroundColor = surface
    log.textColor = $.NSColor.labelColor
    log.verticallyResizable = true
    log.autoresizingMask = $.NSViewWidthSizable
    log.textContainer.widthTracksTextView = true
    log.textContainerInset = $.NSMakeSize(6, 6)
    log.font = $.NSFont.monospacedSystemFontOfSizeWeight(12, 0)
    output.documentView = log
}
return { root, tasks, log, header }
