import React, { useState } from 'react'
import { DocxEditor, useFontFamily } from '@docx-editor.dev/react'
import { chineseFont, useChineseFonts } from './wordFonts'

const Family = DocxEditor.Toolbar.FontFamily

function FontButton({ zh }: { zh: boolean }) {
  const { value } = useFontFamily()
  const font = value && chineseFont(value)
  const display = font ? (zh ? font.label : font.family) : value || '—'
  return (
    <Family.Trigger asChild>
      <button type="button" aria-label={(zh ? '字体' : 'Font') + ' ' + display}>
        <span>{display}</span>
      </button>
    </Family.Trigger>
  )
}

// This component mounts only while the menu is open, so each search starts empty.
function FontList({ zh, className }: { zh: boolean; className?: string }) {
  const { value, options } = useFontFamily()
  const local = useChineseFonts()
  const [query, setQuery] = useState('')
  const selected = value && chineseFont(value)
  const fonts = new Map<string, string>()
  for (const { family } of local) fonts.set(family.toLowerCase(), family)
  for (const name of options) {
    const family = chineseFont(name)?.family ?? name
    const key = family.toLowerCase()
    if (!fonts.has(key)) fonts.set(key, name)
  }
  const search = query.trim().toLowerCase().replaceAll(' ', '')
  const matches = Array.from(fonts.values()).filter((name) => {
    const font = chineseFont(name)
    return [font?.label, font?.family ?? name].some((s) =>
      s?.toLowerCase().replaceAll(' ', '').includes(search),
    )
  })
  const label = zh ? '搜索字体' : 'Search fonts'
  function onKeyDown(e: React.KeyboardEvent<HTMLDivElement>) {
    if (e.nativeEvent.isComposing) return
    const items = Array.from(e.currentTarget.querySelectorAll<HTMLButtonElement>('[role=option]'))
    const index = items.indexOf(e.target as HTMLButtonElement)
    if (e.key === 'Enter' && index === -1) {
      e.preventDefault()
      items[0]?.click()
    } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault()
      const next = index + (e.key === 'ArrowDown' ? 1 : -1)
      if (next < 0) e.currentTarget.querySelector('input')?.focus()
      else items[next]?.focus()
    }
  }
  return (
    <div className={className} onKeyDown={onKeyDown}>
      <input
        autoFocus
        type="search"
        className="docx-toolbar__font-search"
        aria-label={label}
        placeholder={zh ? '搜索中文或英文字体名' : label}
        value={query}
        onChange={(e) => setQuery(e.target.value)}
      />
      <div
        role="listbox"
        aria-label={zh ? '字体' : 'Font'}
        className="docx-toolbar__font-options"
        key={search}
      >
        {matches.map((name) => {
          const font = chineseFont(name)
          const family = font?.family ?? name
          const display = zh && font ? font.label : family
          const alias = font && (zh ? family : font.label)
          const current =
            value && (selected ? font === selected : name.toLowerCase() === value.toLowerCase())
          return (
            <Family.Item key={name} value={current ? value : family}>
              <span className="wordFontRow">
                <span style={{ fontFamily: family }}>{display}</span>
                {alias && <small>{alias}</small>}
              </span>
            </Family.Item>
          )
        })}
      </div>
      {!matches.length && (
        <div className="wordFontEmpty" role="status">
          {zh ? '未找到匹配的字体' : 'No matching fonts'}
        </div>
      )}
    </div>
  )
}

// Keep the built-in trigger, popup lifecycle, selection command and editor refocus.
export function wordFontPicker(lang: string) {
  const zh = lang === 'zh-CN'
  return (
    <Family>
      <FontButton zh={zh} />
      <Family.Content asChild className="wordFontMenu">
        <FontList zh={zh} />
      </Family.Content>
    </Family>
  )
}
