import { init } from '@embedpdf/pdfium'
import { PDFDocument, rgb } from 'pdf-lib'
import fontkit from '@pdf-lib/fontkit'
let engine: ReturnType<typeof init> | undefined
let font: Promise<ArrayBuffer> | undefined
async function pdfium() {
  return (engine ??= fetch('pdfium.wasm')
    .then((r) => r.arrayBuffer())
    .then((wasmBinary) => init({ wasmBinary } as any))
    .then((x) => {
      x.PDFiumExt_Init()
      return x
    }))
}
export type Box = {
  index: number
  type: number
  x: number
  y: number
  w: number
  h: number
  text: string
  size: number
}
async function withDoc<T>(
  bytes: Uint8Array,
  fn: (p: Awaited<ReturnType<typeof init>>, doc: number, mem: any) => T,
) {
  const p = await pdfium(),
    mem = p.pdfium as any,
    ptr = mem.wasmExports.malloc(bytes.length)
  mem.HEAPU8.set(bytes, ptr)
  const doc = p.FPDF_LoadMemDocument(ptr, bytes.length, '')
  try {
    if (!doc) throw Error('PDF 无法打开，请确认文件未损坏且未加密')
    return fn(p, doc, mem)
  } finally {
    if (doc) p.FPDF_CloseDocument(doc)
    mem.wasmExports.free(ptr)
  }
}
export async function analyze(bytes: Uint8Array) {
  return withDoc(bytes, (p, d, m) => {
    const ptr = m.wasmExports.malloc(32)
    try {
      return Array.from({ length: p.FPDF_GetPageCount(d) }, (_, i) => {
        const pg = p.FPDF_LoadPage(d, i)
        if (!pg) throw Error('无法读取第 ' + (i + 1) + ' 页')
        const w = p.FPDF_GetPageWidthF(pg),
          h = p.FPDF_GetPageHeightF(pg),
          rot = p.FPDFPage_GetRotation(pg)
        const tp = p.FPDFText_LoadPage(pg),
          objects: Box[] = []
        try {
          const read = (len: number, cb: (n: number) => void) => {
            if (!len || len > 20000000) return ''
            const s = m.wasmExports.malloc(len + 4)
            try {
              m.HEAPU8.fill(0, s, s + len + 4)
              cb(s)
              return m.UTF16ToString(s)
            } finally {
              m.wasmExports.free(s)
            }
          }
          const count = p.FPDFText_CountChars(tp),
            text = read((count + 1) * 2, (s) => p.FPDFText_GetText(tp, 0, count, s))
          for (let j = 0; j < p.FPDFPage_CountObjects(pg); j++) {
            const o = p.FPDFPage_GetObject(pg, j),
              type = p.FPDFPageObj_GetType(o)
            if (
              (type !== 1 && type !== 3) ||
              !p.FPDFPageObj_GetBounds(o, ptr, ptr + 4, ptr + 8, ptr + 12)
            )
              continue
            let [x, y, x1, y1] = m.HEAPF32.slice(ptr / 4, ptr / 4 + 4)
            const len = type === 1 ? p.FPDFTextObj_GetText(o, tp, 0, 0) : 0
            const t = read(len, (s) => p.FPDFTextObj_GetText(o, tp, s, len))
            const size = type === 1 && p.FPDFTextObj_GetFontSize(o, ptr) ? m.HEAPF32[ptr / 4] : 12
            objects.push({ index: j, type, x, y, w: x1 - x, h: y1 - y, text: t, size })
          }
          return { w, h, text, objects, rot }
        } finally {
          p.FPDFText_ClosePage(tp)
          p.FPDF_ClosePage(pg)
        }
      })
    } finally {
      m.wasmExports.free(ptr)
    }
  })
}
export async function renderPage(bytes: Uint8Array, num: number, canvas: HTMLCanvasElement, zoom = 1.7) {
  return withDoc(bytes, (p, d, m) => {
    const pg = p.FPDF_LoadPage(d, num)
    if (!pg) throw Error('页面无效')
    const w = p.FPDF_GetPageWidthF(pg),
      h = p.FPDF_GetPageHeightF(pg),
      s = Math.min(zoom, 3800 / Math.max(w, h))
    const W = (canvas.width = Math.ceil(w * s)),
      H = (canvas.height = Math.ceil(h * s))
    const bitmap = p.FPDFBitmap_Create(W, H, 1)
    try {
      if (!bitmap) throw Error('页面太大')
      p.FPDFBitmap_FillRect(bitmap, 0, 0, W, H, 0xffffffff)
      p.FPDF_RenderPageBitmap(bitmap, pg, 0, 0, W, H, 0, 17)
      const ptr = p.FPDFBitmap_GetBuffer(bitmap)
      const ctx = canvas.getContext('2d')!,
        im = ctx.createImageData(W, H)
      im.data.set(m.HEAPU8.subarray(ptr, ptr + W * H * 4))
      ctx.putImageData(im, 0, 0)
    } finally {
      p.FPDFBitmap_Destroy(bitmap)
      p.FPDF_ClosePage(pg)
    }
  })
}
async function remove(bytes: Uint8Array, num: number, o: Box) {
  return withDoc(bytes, (p, d, m) => {
    const pg = p.FPDF_LoadPage(d, num),
      writer = p.PDFiumExt_OpenFileWriter()
    try {
      const obj = p.FPDFPage_GetObject(pg, o.index)
      if (!obj || p.FPDFPageObj_GetType(obj) !== o.type || !p.FPDFPage_RemoveObject(pg, obj))
        throw Error('无法可靠修改此对象，请另存副本')
      p.FPDFPageObj_Destroy(obj)
      if (!p.FPDFPage_GenerateContent(pg) || !p.FPDF_SaveAsCopy(d, writer, 2))
        throw Error('无法重新生成 PDF 页面')
      const n = p.PDFiumExt_GetFileWriterSize(writer),
        ptr = m.wasmExports.malloc(n)
      try {
        p.PDFiumExt_GetFileWriterData(writer, ptr, n)
        return new Uint8Array(m.HEAPU8.slice(ptr, ptr + n))
      } finally {
        m.wasmExports.free(ptr)
      }
    } finally {
      p.PDFiumExt_CloseFileWriter(writer)
      p.FPDF_ClosePage(pg)
    }
  })
}
export async function blankPdf(letter = false) {
  const doc = await PDFDocument.create()
  doc.addPage(letter ? [612, 792] : [595.28, 841.89])
  return doc.save()
}
export async function modify(bytes: Uint8Array, num: number, op: any) {
  const { obj, x, y, kind, text, size = 15 } = op
  const source = obj ? await remove(bytes, num, obj) : bytes
  const doc = await PDFDocument.load(source),
    page = doc.getPage(num)
  if (kind === 'add') doc.insertPage(num + 1, [page.getWidth(), page.getHeight()])
  if (kind === 'delete') {
    if (doc.getPageCount() === 1) throw Error('请至少保留一页')
    doc.removePage(num)
  }
  if (kind === 'merge') {
    const from = await PDFDocument.load(op.bytes)
    for (const pg of await doc.copyPages(from, from.getPageIndices())) doc.addPage(pg)
  }
  if (kind === 'image') {
    const image = await (op.png ? doc.embedPng(op.bytes) : doc.embedJpg(op.bytes))
    const w = Math.min(op.width || 180, Math.max(5, page.getWidth() - x)),
      h = (w * image.height) / image.width
    page.drawImage(image, { x, y: Math.max(0, y - h), width: w, height: h })
  }
  if (kind === 'highlight')
    page.drawRectangle({ x, y, width: op.w, height: op.h, color: rgb(1, 0.84, 0.03), opacity: 0.38 })
  if (kind === 'ink')
    for (let i = 1; i < op.points.length; i++)
      page.drawLine({
        start: op.points[i - 1],
        end: op.points[i],
        thickness: 1.8,
        color: rgb(0.08, 0.3, 0.46),
      })
  if (text) {
    doc.registerFontkit(fontkit)
    const buf = await (font ??= fetch('regular.ttf').then((r) => r.arrayBuffer()))
    const face = await doc.embedFont(buf, { subset: false })
    const chars = new Set(face.getCharacterSet())
    for (const char of text)
      if (!chars.has(char.codePointAt(0)!)) throw Error('内置字体不支持字符 “' + char + '”，未改动原件')
    const width = face.widthOfTextAtSize(text, size)
    const scaled = Math.min(size, (size * (page.getWidth() - x - 2)) / width)
    if (scaled < 4) throw Error('此处空间不足，请换个位置')
    page.drawText(text, {
      x,
      y,
      size: scaled,
      font: face,
      color: kind === 'note' ? rgb(0.82, 0.28, 0.1) : rgb(0.09, 0.12, 0.17),
    })
  }
  const result = await doc.save()
  if (obj && text) {
    const now = (await analyze(result))[num].text.replace(/\s+/g, '')
    if (!now.includes(text.replace(/\s+/g, ''))) throw Error('无法验证新文字，已保留原件')
  }
  return result
}
