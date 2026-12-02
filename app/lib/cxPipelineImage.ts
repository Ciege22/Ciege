// Draws the Construction Pipeline charts + their callouts into one PNG, so the
// page can put a ready-to-paste picture on the clipboard (or download it) for
// the "email to my boss" button. Browser-only (canvas). The picture holds
// counts only — no HOP names, sites or coordinates — and goes to the person's
// own clipboard / downloads folder, never to a server.

export interface ImageSection {
  title: string
  svg: SVGSVGElement
  headline: string
  lines: string[]
  totalsLine: string
}

const FONT = 'Calibri, Arial, Helvetica, sans-serif'
const W = 1000
const SCALE = 2
const CHART_H = 340
const TITLE_H = 34

function svgToImage(svg: SVGSVGElement): Promise<HTMLImageElement> {
  const clone = svg.cloneNode(true) as SVGSVGElement
  clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg')
  clone.setAttribute('width', String(W))
  clone.setAttribute('height', String(CHART_H))
  clone.setAttribute('font-family', FONT)
  const xml = new XMLSerializer().serializeToString(clone)
  const url = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(xml)
  return new Promise((resolve, reject) => {
    const img = new Image()
    img.onload = () => resolve(img)
    img.onerror = () => reject(new Error('Could not draw the chart'))
    img.src = url
  })
}

export async function renderPipelineImage(title: string, sections: ImageSection[]): Promise<Blob> {
  const images = await Promise.all(sections.map(s => svgToImage(s.svg)))

  const HEADER_H = 56
  const LINE_H = 22
  const boxH = (s: ImageSection) => 16 + 22 + s.lines.length * LINE_H + LINE_H + 16
  const totalH = HEADER_H + sections.reduce((h, s) => h + TITLE_H + CHART_H + boxH(s) + 20, 0)

  const canvas = document.createElement('canvas')
  canvas.width = W * SCALE
  canvas.height = totalH * SCALE
  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('Canvas is not available')
  ctx.scale(SCALE, SCALE)

  ctx.fillStyle = '#FFFFFF'
  ctx.fillRect(0, 0, W, totalH)

  // Navy title bar, same look as the slides.
  ctx.fillStyle = '#124191'
  ctx.fillRect(0, 0, W, HEADER_H)
  ctx.fillStyle = '#FFFFFF'
  ctx.font = `bold 24px ${FONT}`
  ctx.textBaseline = 'middle'
  ctx.fillText(title, 24, HEADER_H / 2)

  let y = HEADER_H
  sections.forEach((s, i) => {
    // Chart title, centered like the slide's chart heading.
    ctx.fillStyle = '#124191'
    ctx.font = `bold 18px ${FONT}`
    ctx.textAlign = 'center'
    ctx.textBaseline = 'middle'
    ctx.fillText(s.title, W / 2, y + TITLE_H / 2 + 4)
    ctx.textAlign = 'left'
    y += TITLE_H

    ctx.drawImage(images[i], 0, y, W, CHART_H)
    y += CHART_H

    const h = boxH(s)
    ctx.fillStyle = '#F8FAFC'
    ctx.fillRect(24, y, W - 48, h)
    ctx.fillStyle = '#00A0B0'
    ctx.fillRect(24, y, 5, h)

    ctx.textBaseline = 'top'
    ctx.fillStyle = '#4472C4'
    ctx.font = `bold 14px ${FONT}`
    ctx.fillText(s.headline, 44, y + 14)
    ctx.fillStyle = '#1F2937'
    ctx.font = `14px ${FONT}`
    s.lines.forEach((ln, li) => ctx.fillText('•  ' + ln, 44, y + 14 + 24 + li * LINE_H))
    ctx.font = `bold 14px ${FONT}`
    ctx.fillText(s.totalsLine, 44, y + 14 + 24 + s.lines.length * LINE_H)

    y += h + 20
  })

  return new Promise((resolve, reject) => {
    canvas.toBlob(b => (b ? resolve(b) : reject(new Error('Could not make the picture'))), 'image/png')
  })
}
