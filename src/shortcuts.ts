// Settings, keyboard dispatch and menu hints share the same assignments.
export const shortcutBindings = [
  ['undoKey', '撤销', 'undo', 'Ctrl+Z'],
  ['redoKey', '恢复（重做）', 'redo', 'Ctrl+Y'],
  ['saveKey', '保存', 'save', 'Ctrl+S'],
  ['saveAsKey', '另存为', 'as', 'Ctrl+Shift+S'],
  ['openKey', '打开文件', 'open', 'Ctrl+O'],
  ['newKey', '新建文档', 'docx', 'Ctrl+N'],
  ['closeKey', '关闭当前文件', 'close', 'Ctrl+W'],
  ['searchKey', '全局搜索', 'find', 'Ctrl+K'],
  ['settingKey', '设置', '设置', 'Ctrl+,'],
] as const
export type ShortcutKey = (typeof shortcutBindings)[number][0]
type Assignments = Record<ShortcutKey, string>
export const shortcutDefaults = Object.fromEntries(
  shortcutBindings.map(([id, , , key]) => [id, key]),
) as Assignments

export const redoAlternative = 'Ctrl+Shift+Z'
export const fixedShortcuts = [
  ['文档内查找', 'Ctrl+F'],
  ['全选', 'Ctrl+A'],
  ['复制', 'Ctrl+C'],
  ['粘贴', 'Ctrl+V'],
  ['剪切', 'Ctrl+X'],
  ['表格自动求和', 'Alt+='],
] as const
const reserved = new Map<string, string>([
  ...fixedShortcuts.map(([label, key]) => [key, label] as const),
  [redoAlternative, '恢复（重做）'],
  ['Alt+F4', '关闭窗口'],
])

export function shortcutConflict(p: Assignments, id: ShortcutKey, value: string) {
  return reserved.get(value) || shortcutBindings.find(([key]) => key !== id && p[key] === value)?.[1]
}

export function menuKeys(p: Assignments): Record<string, string> {
  return {
    ...Object.fromEntries(shortcutBindings.map(([id, , action]) => [action, p[id]])),
    findHere: 'Ctrl+F',
  }
}

type KeyEvent = Pick<KeyboardEvent, 'key' | 'ctrlKey' | 'shiftKey' | 'altKey'>
export function chord(e: KeyEvent) {
  if (
    !(e.ctrlKey || e.altKey) ||
    ['Control', 'Alt', 'Shift', 'Meta', 'AltGraph', 'Dead', 'Process', 'Unidentified'].includes(e.key)
  )
    return ''
  const key = e.key === ' ' ? 'Space' : e.key.length === 1 ? e.key.toUpperCase() : e.key
  return [e.ctrlKey && 'Ctrl', e.shiftKey && 'Shift', e.altKey && 'Alt', key].filter(Boolean).join('+')
}

export function shortcutAction(p: Assignments, key: string) {
  if (key === 'Ctrl+F') return 'findHere'
  // Preserve existing custom bindings set before the secondary redo key was introduced.
  return (
    shortcutBindings.find(([id]) => p[id] === key)?.[2] ??
    (key === redoAlternative ? 'redo' : undefined)
  )
}

export function isHistoryKey(key: string) {
  return key === shortcutDefaults.undoKey || key === shortcutDefaults.redoKey || key === redoAlternative
}
