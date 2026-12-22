import { api } from './core'

// Collect all pages, including pages the editor has not mounted yet.
let printing = false
export async function printDoc(root: HTMLElement, editor: any) {
  if (printing) throw Error('已有文档正在导出')
  if (!editor) throw Error('请等文档加载完成再导出')
  const mount = document.createElement('div'),
    style = document.createElement('style')
  const viewer = root.querySelector<HTMLElement>('.docx-editor__scroll-container')!
  const previous = viewer.scrollTop
  const delay = () => new Promise((r) => setTimeout(r, 60))
  printing = true
  try {
    mount.className = 'printOnly docx-editor'
    let css =
      '@media print {body #root{display:none!important} html,body,body .printOnly{display:block!important;height:auto!important;max-height:none!important;overflow:visible!important;background:white!important;margin:0!important;padding:0!important}body .printOnly .docx-page{position:relative!important;left:0!important;top:0!important;box-shadow:none!important;margin:0!important;transform:none!important;overflow:hidden!important;break-inside:avoid;break-after:page;print-color-adjust:exact;-webkit-print-color-adjust:exact}body .printOnly .docx-page:last-child{break-after:auto}}'
    const count = editor.getTotalPages()
    if (!count) throw Error('文档还在排版中，请稍后再试')
    for (let i = 0; i < count; i++) {
      const selector = '.docx-page[data-page-index="' + i + '"][data-materialized="true"]'
      if (!root.querySelector(selector)) editor.scrollToPage(i + 1)
      for (let tries = 0; !root.querySelector(selector) && tries < 40; tries++) await delay()
      const page = root.querySelector<HTMLElement>(selector)
      if (!page) throw Error('第 ' + (i + 1) + ' 页尚未渲染，已停止导出')
      const printed = page.cloneNode(true) as HTMLElement
      printed
        .querySelectorAll(
          '[class*="overlay"],.docx-table-furniture,.docx-table-select-layer,.docx-caret,[contenteditable=false][role=button]',
        )
        .forEach((e) => e.remove())
      printed.style.page = 'sheet' + i
      css +=
        '@page sheet' +
        i +
        '{size:' +
        Math.ceil(parseFloat(page.style.width)) +
        'px ' +
        Math.ceil(parseFloat(page.style.height)) +
        'px;margin:0}'
      mount.appendChild(printed)
    }
    style.textContent = '.printOnly{display:none}' + css
    document.head.appendChild(style)
    document.body.appendChild(mount)
    await document.fonts.ready
    await Promise.all(Array.from(mount.querySelectorAll('img')).map((i) => i.decode()))
    return await api('print')
  } finally {
    style.remove()
    mount.remove()
    viewer.scrollTop = previous
    printing = false
  }
}
