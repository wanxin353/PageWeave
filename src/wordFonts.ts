import { useEffect, useState } from 'react'

// Store a real family name in OOXML. Localized labels are only for display and lookup.
export const chineseFonts = {
  SimSun: '宋体',
  SimHei: '黑体',
  KaiTi: '楷体',
  FangSong: '仿宋',
  'Microsoft YaHei': '微软雅黑',
  DengXian: '等线',
  NSimSun: '新宋体',
  LiSu: '隶书',
  YouYuan: '幼圆',
  STSong: '华文宋体',
  STZhongsong: '华文中宋',
  STXihei: '华文细黑',
  STKaiti: '华文楷体',
  STFangsong: '华文仿宋',
  STXingkai: '华文行楷',
  STLiti: '华文隶书',
  STXinwei: '华文新魏',
  STHupo: '华文琥珀',
  STCaiyun: '华文彩云',
  FZShuTi: '方正舒体',
  FZYaoti: '方正姚体',
}

const families = Object.entries(chineseFonts).map(([family, label]) => ({ family, label }))
const aliases = new Map<string, (typeof families)[number]>()
for (const entry of families) {
  aliases.set(entry.family.toLowerCase(), entry)
  aliases.set(entry.label, entry)
}
export function chineseFont(name: string) {
  return aliases.get(name.toLowerCase())
}

// Probe only known local names. Do not enumerate the user's fonts or embed any font files.
let detected: Promise<typeof families> | undefined
let installed: typeof families = []
function detect() {
  return (detected ??= Promise.all(
    families.map(async ({ family, label }) => {
      try {
        await new FontFace('PageWeaveProbe', 'local("' + family + '"), local("' + label + '")').load()
        return true
      } catch {
        return false
      }
    }),
  ).then((available) => (installed = families.filter((_, i) => available[i]))))
}
export function useChineseFonts() {
  const [fonts, setFonts] = useState(installed)
  useEffect(() => {
    let active = true
    detect().then((fonts) => {
      if (active) setFonts(fonts)
    })
    return () => {
      active = false
    }
  }, [])
  return fonts
}
