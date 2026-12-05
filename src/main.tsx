import { StrictMode, useMemo, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import type ExcelJS from 'exceljs'
import './style.css'

type UploadKey = 'source' | 'template'
type Uploads = Record<UploadKey, File | null>
type Publication = { sequence: number; name: string; url: string }
type SourceCell = { value: unknown; numFmt: string | undefined }
type ArticleMetadata = {
  url: string
  socialPost: boolean
  platform: 'facebook' | 'instagram' | 'x' | ''
  title: string
  publishedAt: string
  error: string
}
type MatchResult = {
  publication: Publication
  sourceB: SourceCell
  sourceC: SourceCell
  sourceD: SourceCell
  sourceE: SourceCell
  sourceF: SourceCell
  sourceG: SourceCell
  articleTitle: string
  articleDate: Date | null
  metadataError: string
  matched: boolean
}
type Preview = { results: MatchResult[]; workbook: ExcelJS.Workbook; sheetName: string }
type TemplateFileHandle = {
  getFile: () => Promise<File>
  createWritable: () => Promise<{
    write: (data: ArrayBuffer) => Promise<void>
    close: () => Promise<void>
  }>
}
type FilePickerWindow = Window & {
  showOpenFilePicker?: (options: {
    multiple?: boolean
    types?: { description: string; accept: Record<string, string[]> }[]
  }) => Promise<TemplateFileHandle[]>
}

const EMPTY_UPLOADS: Uploads = { source: null, template: null }
const TEMPLATE_FIRST_DATA_ROW = 5
const TEMPLATE_COLUMNS = {
  publication: 2,
  sourceB: 10,
  sourceC: 11,
  sourceD: 12,
  sourceE: 13,
  sourceF: 14,
  sourceG: 15,
  link: 16,
  articleDate: 3,
  articleTitle: 5,
}

const normalize = (value: unknown) =>
  String(value ?? '').normalize('NFKC').toLocaleLowerCase().replace(/[^\p{L}\p{N}]/gu, '')

const hasFacebookTwitterSuffix = (name: string) => /facebook\s*x\s*twitter\s*$/i.test(name)
const socialPlatform = (publication: Publication): ArticleMetadata['platform'] => {
  try {
    const hostname = new URL(publication.url).hostname.toLowerCase()
    if (['facebook.com', 'fb.watch'].some((domain) => hostname === domain || hostname.endsWith(`.${domain}`))) {
      return 'facebook'
    }
    if (
      hostname === 'instagram.com' ||
      hostname.endsWith('.instagram.com') ||
      hostname === 'instagr.am' ||
      hostname.endsWith('.instagr.am')
    ) return 'instagram'
    if (['x.com', 'twitter.com'].some((domain) => hostname === domain || hostname.endsWith(`.${domain}`))) {
      return 'x'
    }
  } catch {
    return ''
  }
  return ''
}
const isSocialPost = (publication: Publication) =>
  Boolean(socialPlatform(publication)) || hasFacebookTwitterSuffix(publication.name)
const articleMetadataKey = (url: string, socialPost: boolean) =>
  `${socialPost ? 'social-post' : 'page-title'}\u0000${url}`

function excelDate(value: string) {
  const dateOnly = value.match(/^(\d{4})-(\d{2})-(\d{2})$/)
  const date = dateOnly
    ? new Date(Date.UTC(Number(dateOnly[1]), Number(dateOnly[2]) - 1, Number(dateOnly[3])))
    : new Date(value)
  return Number.isNaN(date.getTime()) ? null : date
}

async function loadArticleMetadata(publications: Publication[]) {
  const articles = [...new Map(
    publications
      .filter(({ url }) => Boolean(url))
      .map((publication) => {
        const article = {
          url: publication.url,
          socialPost: isSocialPost(publication),
          platform: socialPlatform(publication),
        }
        return [articleMetadataKey(article.url, article.socialPost), article] as const
      }),
  ).values()]
  const metadataByUrl = new Map<string, ArticleMetadata>()
  if (articles.length === 0) return metadataByUrl

  for (let offset = 0; offset < articles.length; offset += 10) {
    const batch = articles.slice(offset, offset + 10)
    try {
      const response = await fetch('/api/article-metadata', {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ articles: batch }),
      })
      const payload = await response.json() as { results?: ArticleMetadata[]; error?: string }
      if (!response.ok || !Array.isArray(payload.results)) {
        throw new Error(payload.error || `HTTP ${response.status}`)
      }
      for (const result of payload.results) {
        metadataByUrl.set(articleMetadataKey(result.url, result.socialPost), result)
      }
    } catch (caught) {
      const message = caught instanceof Error
        ? `เชื่อมต่อ backend เพื่ออ่านหน้าเว็บไม่สำเร็จ (${caught.message})`
        : 'เชื่อมต่อ backend เพื่ออ่านหน้าเว็บไม่สำเร็จ'
      for (const article of batch) {
        metadataByUrl.set(articleMetadataKey(article.url, article.socialPost), {
          ...article,
          title: '',
          publishedAt: '',
          error: message,
        })
      }
    }
  }
  return metadataByUrl
}

function plainValue(value: unknown): unknown {
  if (value && typeof value === 'object') {
    if ('result' in value) return value.result
    if ('richText' in value && Array.isArray(value.richText)) {
      return value.richText.map((item) => ('text' in item ? item.text : '')).join('')
    }
    if ('text' in value && typeof value.text === 'string') return value.text
  }
  return value
}

const cellText = (value: unknown) => String(plainValue(value) ?? '').trim()
const headerText = (value: unknown) => cellText(value).toLocaleLowerCase().replace(/[^a-z]/g, '')

function fitHeadlineToCell(headline: string, sheet: ExcelJS.Worksheet) {
  if (!headline) return ''

  const column = sheet.getColumn(TEMPLATE_COLUMNS.articleTitle)
  const cell = sheet.getRow(TEMPLATE_FIRST_DATA_ROW).getCell(TEMPLATE_COLUMNS.articleTitle)
  const font = cell.font
  const canvas = document.createElement('canvas')
  const context = canvas.getContext('2d')
  const columnWidth = Math.max(10, ((column.width ?? 8.43) * 7 - 8) * 0.85)
  if (context) {
    context.font = `${font?.italic ? 'italic ' : ''}${font?.bold ? 'bold ' : ''}${((font?.size ?? 11) * 4) / 3}px ${JSON.stringify(font?.name ?? 'Calibri')}`
  }
  const fits = (value: string) =>
    context
      ? context.measureText(value).width <= columnWidth
      : Array.from(value).length <= Math.floor(columnWidth / 7)
  const lines: string[] = []
  let line = ''
  let truncated = false

  for (const token of headline.match(/\s+|[^\s]+/gu) ?? []) {
    if (/^\s+$/u.test(token)) {
      if (line) line += ' '
      continue
    }

    if (fits(`${line}${token}`)) {
      line += token
      continue
    }

    if (line) {
      lines.push(line.trimEnd())
      line = ''
    }
    if (lines.length === 2) {
      truncated = true
      break
    }

    let remaining = token
    while (remaining && !fits(remaining)) {
      const characters = Array.from(remaining)
      let fittingLength = 0
      while (fittingLength < characters.length && fits(characters.slice(0, fittingLength + 1).join(''))) {
        fittingLength += 1
      }
      if (fittingLength === 0) break
      line = characters.slice(0, fittingLength).join('')
      remaining = characters.slice(fittingLength).join('')
      if (remaining) {
        lines.push(line)
        line = ''
        if (lines.length === 2) {
          truncated = true
          break
        }
      }
    }
    if (truncated) break
    if (remaining) line = remaining
    else if (!line && lines.length < 2) line = token
  }

  if (line) lines.push(line.trimEnd())
  if (lines.length > 2) {
    lines.length = 2
    truncated = true
  }
  if (!truncated) return lines.join('\n')

  let lastLine = lines[1] ?? lines[0] ?? ''
  const previousLine = lines.length > 1 ? lines[0] : ''
  while (lastLine && !fits(`${lastLine}…`)) {
    const words = lastLine.trimEnd().split(/\s+/u)
    if (words.length > 1) {
      words.pop()
      lastLine = words.join(' ')
    } else {
      lastLine = Array.from(lastLine).slice(0, -1).join('')
    }
  }
  return [previousLine, `${lastLine}…`].filter(Boolean).join('\n')
}

function getWorksheetRows(sheet: ExcelJS.Worksheet) {
  return Array.from({ length: sheet.rowCount }, (_, rowIndex) => {
    const row = sheet.getRow(rowIndex + 1)
    return Array.from({ length: sheet.columnCount }, (_, columnIndex) =>
      plainValue(row.getCell(columnIndex + 1).value),
    )
  })
}

function excelCellValue(value: unknown): ExcelJS.CellValue {
  const plain = plainValue(value)
  if (
    typeof plain === 'string' ||
    typeof plain === 'number' ||
    typeof plain === 'boolean' ||
    plain instanceof Date
  ) return plain
  return cellText(plain)
}

function getSourceCell(sheet: ExcelJS.Worksheet, rowIndex: number, columnIndex: number): SourceCell {
  const cell = sheet.getRow(rowIndex + 1).getCell(columnIndex + 1)
  return { value: plainValue(cell.value), numFmt: cell.numFmt }
}

function writeSourceCell(target: ExcelJS.Cell, source: SourceCell) {
  target.value = excelCellValue(source.value)
  if (typeof plainValue(source.value) === 'number' && source.numFmt) {
    target.numFmt = source.numFmt
  }
}

function parsePublications(text: string): Publication[] {
  const lines = text.replace(/^\uFEFF/, '').split(/\r?\n/)
  const publications: Publication[] = []
  let current: Publication | null = null

  for (const rawLine of lines) {
    const line = rawLine.trim()
    const entry = line.match(/^\s*(?:\d+\s*[.)]|[-*•])\s*(.*?)\s*$/)
    if (entry) {
      if (current) publications.push(current)
      current = { sequence: publications.length + 1, name: '', url: '' }
    }

    if (!current || !line) continue

    const content = entry ? entry[1] : line
    const urlMatch = content.match(/https?:\/\/\S+/i)
    const name = urlMatch ? content.slice(0, urlMatch.index).trim() : content.trim()
    const url = urlMatch?.[0] ?? ''

    if (name && !current.url) current.name = `${current.name} ${name}`.trim()
    if (url) current.url += url
    else if (current.url && !entry) current.url += content
  }
  if (current) publications.push(current)
  return publications
    .filter(({ name }) => name.length > 0)
    .map((publication, index) => ({ ...publication, sequence: index + 1 }))
}

function findHeader(
  rows: unknown[][],
  requiredHeaders: string[],
): { rowIndex: number; columns: Map<string, number> } | null {
  for (let rowIndex = 0; rowIndex < Math.min(rows.length, 100); rowIndex += 1) {
    const columns = new Map<string, number>()
    rows[rowIndex].forEach((value, index) => {
      const key = headerText(value)
      if (key && !columns.has(key)) columns.set(key, index)
    })
    if (requiredHeaders.every((header) => columns.has(header))) {
      return { rowIndex, columns }
    }
  }
  return null
}

function readSourceRecords(workbook: ExcelJS.Workbook) {
  for (const sheet of workbook.worksheets) {
    const rows = getWorksheetRows(sheet)
    const header = findHeader(rows, ['publication'])
    if (!header) continue

    return { sheetName: sheet.name, sheet, rows, header }
  }
  throw new Error('ไม่พบคอลัมน์ Publication ในไฟล์ Excel ต้นทาง')
}

function findTargetSheet(workbook: ExcelJS.Workbook) {
  for (const sheet of workbook.worksheets) {
    const rows = getWorksheetRows(sheet)
    const header = findHeader(rows, ['publication', 'potentialreach', 'link'])
    if (header) return { sheetName: sheet.name, sheet, rows, header }
  }
  throw new Error('ไม่พบหัวตาราง Publication, Potential Reach และ Link ในไฟล์ Excel ปลายทาง')
}

function isTotalRow(row: unknown[]) {
  return row.some((value) => /^total\b/i.test(cellText(value)))
}

type FormulaSnapshot = {
  row: number
  column: number
  formula: string
  result: ExcelJS.CellFormulaValue['result']
  shareType?: 'array'
  ref?: string
}

type FormulaCellValue = ExcelJS.CellFormulaValue & {
  sharedFormula?: string
  shareType?: 'shared' | 'array'
  ref?: string
}

function getColumnNumber(address: string) {
  const columnLetters = address.match(/^[A-Z]+/i)?.[0]
  if (!columnLetters) throw new Error(`ไม่สามารถระบุคอลัมน์ของเซลล์ ${address} ได้`)
  return Array.from(columnLetters.toLocaleUpperCase()).reduce(
    (column, letter) => column * 26 + letter.charCodeAt(0) - 64,
    0,
  )
}

function translateFormulaReferences(
  formula: string,
  rowOffset: number,
  columnOffset: number,
  worksheetName: string,
) {
  const formulaParts = formula.split(/("(?:[^"]|"")*")/g)
  const references = /(^|[^A-Z0-9_.])((?:'(?:[^']|'')+'|[A-Z_][A-Z0-9_.]*)!)?(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)(?![A-Z0-9_])/gi

  return formulaParts.map((part, index) => {
    if (index % 2 === 1) return part
    return part.replace(
      references,
      (reference, prefix, sheet, absoluteColumn, letters, absoluteRow, rowText, offset, source) => {
        if (source[offset + reference.length] === '(' || !isCurrentSheetReference(sheet, worksheetName)) {
          return reference
        }
        const column = getColumnNumber(`${letters}1`)
        if (column > 16384) return reference
        const nextColumn = absoluteColumn
          ? column
          : column + columnOffset
        const nextRow = absoluteRow
          ? Number(rowText)
          : Number(rowText) + rowOffset
        return `${prefix}${sheet ?? ''}${absoluteColumn}${columnLetters(nextColumn)}${absoluteRow}${nextRow}`
      },
    )
  }).join('')
}

function isCurrentSheetReference(sheetReference: string | undefined, worksheetName: string) {
  if (!sheetReference) return true
  const referencedName = sheetReference.slice(0, -1)
  const unquotedName = referencedName.startsWith("'")
    ? referencedName.slice(1, -1).replace(/''/g, "'")
    : referencedName
  return unquotedName.toLocaleLowerCase() === worksheetName.toLocaleLowerCase()
}

function columnLetters(column: number) {
  let current = column
  let letters = ''
  while (current > 0) {
    current -= 1
    letters = String.fromCharCode(65 + current % 26) + letters
    current = Math.floor(current / 26)
  }
  return letters
}

function adjustFormulaForInsertedRows(
  formula: string,
  insertionRow: number,
  rowOffset: number,
  worksheetName: string,
) {
  const formulaParts = formula.split(/("(?:[^"]|"")*")/g)
  const references = /(^|[^A-Z0-9_.])((?:'(?:[^']|'')+'|[A-Z_][A-Z0-9_.]*)!)?(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)(?![A-Z0-9_])/gi

  return formulaParts.map((part, index) => {
    if (index % 2 === 1) return part
    return part.replace(
      references,
      (reference, prefix, sheet, absoluteColumn, letters, absoluteRow, rowText, offset, source) => {
        if (source[offset + reference.length] === '(' || !isCurrentSheetReference(sheet, worksheetName)) {
          return reference
        }
        const column = getColumnNumber(`${letters}1`)
        if (column > 16384) return reference

        const row = Number(rowText)
        const beforeReference = source.slice(0, offset + prefix.length)
        const isRangeEnd = /:\s*$/.test(beforeReference)
        const nextRow = row >= insertionRow
          ? row + rowOffset
          : isRangeEnd && row === insertionRow - 1
            ? row + rowOffset
            : row

        return `${prefix}${sheet ?? ''}${absoluteColumn}${letters}${absoluteRow}${nextRow}`
      },
    )
  }).join('')
}

function getFormulaCellValue(
  sheet: ExcelJS.Worksheet,
  cell: ExcelJS.Cell,
): FormulaCellValue | null {
  const value = cell.value as FormulaCellValue
  if (!value || typeof value !== 'object') return null
  if (typeof value.formula === 'string') return value

  if (typeof value.sharedFormula === 'string') {
    const masterCell = sheet.getCell(value.sharedFormula)
    const masterValue = masterCell.value as FormulaCellValue
    if (typeof masterValue.formula !== 'string') return null
    const rowOffset = cell.fullAddress.row - masterCell.fullAddress.row
    const columnOffset = getColumnNumber(cell.address) - getColumnNumber(masterCell.address)
    return {
      formula: translateFormulaReferences(masterValue.formula, rowOffset, columnOffset, sheet.name),
      result: value.result,
    }
  }
  return null
}

function prepareFormulasForRowInsertion(sheet: ExcelJS.Worksheet) {
  const snapshots: FormulaSnapshot[] = []
  sheet.eachRow({ includeEmpty: true }, (row) => {
    row.eachCell({ includeEmpty: true }, (cell) => {
      if (!cell.formulaType) return

      const formulaValue = getFormulaCellValue(sheet, cell)
      if (!formulaValue?.formula) {
        throw new Error(`ไม่สามารถอ่านสูตรในเซลล์ ${cell.address} ได้ จึงไม่สามารถเพิ่มแถวโดยรักษาสูตรเดิมได้`)
      }

      snapshots.push({
        row: row.number,
        column: getColumnNumber(cell.address),
        formula: formulaValue.formula,
        result: formulaValue.result,
        ...(formulaValue.shareType === 'array' ? { shareType: 'array' as const } : {}),
        ...(formulaValue.ref ? { ref: formulaValue.ref } : {}),
      })
    })
  })

  for (const snapshot of snapshots) {
    sheet.getRow(snapshot.row).getCell(snapshot.column).value = {
      formula: snapshot.formula,
      result: snapshot.result,
    }
  }

  return snapshots
}

function restoreMovedFormulas(
  sheet: ExcelJS.Worksheet,
  snapshots: FormulaSnapshot[],
  insertionRow: number,
  rowOffset: number,
) {
  for (const snapshot of snapshots) {
    const movedRow = snapshot.row >= insertionRow ? snapshot.row + rowOffset : snapshot.row
    const cell = sheet.getRow(movedRow).getCell(snapshot.column)
    const formulaValue: ExcelJS.CellFormulaValue & { shareType?: 'array'; ref?: string } = {
      formula: adjustFormulaForInsertedRows(snapshot.formula, insertionRow, rowOffset, sheet.name),
      result: snapshot.result,
    }
    if (snapshot.shareType === 'array') {
      formulaValue.shareType = 'array'
      if (snapshot.ref) {
        formulaValue.ref = adjustFormulaForInsertedRows(snapshot.ref, insertionRow, rowOffset, sheet.name)
      }
    }
    cell.value = formulaValue
  }
}

function copyDataRow(
  sheet: ExcelJS.Worksheet,
  sourceRowNumber: number,
  targetRowNumber: number,
  columnCount: number,
  formulas: FormulaSnapshot[],
) {
  const sourceRow = sheet.getRow(sourceRowNumber)
  const targetRow = sheet.getRow(targetRowNumber)
  if (sourceRow.height !== undefined) targetRow.height = sourceRow.height

  for (let column = 1; column <= columnCount; column += 1) {
    const sourceCell = sourceRow.getCell(column)
    const targetCell = targetRow.getCell(column)
    targetCell.style = structuredClone(sourceCell.style)
    if (sourceCell.numFmt) targetCell.numFmt = sourceCell.numFmt
    if (sourceCell.dataValidation) {
      targetCell.dataValidation = structuredClone(sourceCell.dataValidation)
    }
  }

  const sourceFormulas = formulas.filter((formula) => formula.row === sourceRowNumber)
  for (const formula of sourceFormulas) {
    targetRow.getCell(formula.column).value = {
      formula: translateFormulaReferences(
        formula.formula,
        targetRowNumber - sourceRowNumber,
        0,
        sheet.name,
      ),
      result: formula.result,
    }
  }
}

function UploadCard({
  number,
  title,
  description,
  accept,
  file,
  onChange,
  onSelectTemplate,
}: {
  number: string
  title: string
  description: string
  accept: string
  file: File | null
  onChange: (file: File | null) => void
  onSelectTemplate?: () => void
}) {
  const inputRef = useRef<HTMLInputElement>(null)
  const [dragging, setDragging] = useState(false)

  return (
    <div
      className={`upload-card${dragging ? ' is-dragging' : ''}${file ? ' has-file' : ''}`}
      onDragOver={(event) => {
        event.preventDefault()
        setDragging(true)
      }}
      onDragLeave={() => setDragging(false)}
      onDrop={(event) => {
        event.preventDefault()
        setDragging(false)
        const dropped = event.dataTransfer.files[0]
        if (dropped) onChange(dropped)
      }}
    >
      <div className="upload-card-heading">
        <span className="step-number">{number}</span>
        <div>
          <h3>{title}</h3>
          <p>{description}</p>
        </div>
      </div>
      <input
        ref={inputRef}
        className="visually-hidden"
        type="file"
        accept={accept}
        onChange={(event) => onChange(event.target.files?.[0] ?? null)}
      />
      <button
        className="drop-zone"
        type="button"
        onClick={() => onSelectTemplate ? onSelectTemplate() : inputRef.current?.click()}
      >
        {file ? (
          <>
            <span className="file-icon">XLS</span>
            <span className="file-name">{file.name}</span>
            <span className="file-size">{(file.size / 1024).toFixed(0)} KB · คลิกเพื่อเปลี่ยนไฟล์</span>
          </>
        ) : (
          <>
            <span className="upload-icon" aria-hidden="true">↑</span>
            <span className="drop-primary">วางไฟล์ที่นี่ หรือ <span>เลือกไฟล์</span></span>
            <span className="drop-secondary">รองรับไฟล์ .xlsx</span>
          </>
        )}
      </button>
      {onSelectTemplate && (
        <p className="file-edit-note">เลือกไฟล์เพื่อบันทึกการแก้ไขกลับไฟล์เดิม</p>
      )}
    </div>
  )
}

function App() {
  const [uploads, setUploads] = useState<Uploads>(EMPTY_UPLOADS)
  const [publicationText, setPublicationText] = useState('')
  const [templateHandle, setTemplateHandle] = useState<TemplateFileHandle | null>(null)
  const [preview, setPreview] = useState<Preview | null>(null)
  const [error, setError] = useState('')
  const [busy, setBusy] = useState(false)
  const [saving, setSaving] = useState(false)
  const [saveMessage, setSaveMessage] = useState('')
  const sourceInspection = useRef(0)

  const ready = Boolean(uploads.source && uploads.template && publicationText.trim())
  const canWriteTemplate = typeof (window as FilePickerWindow).showOpenFilePicker === 'function'
  const missing = useMemo(
    () => preview?.results.filter((result) => !result.matched) ?? [],
    [preview],
  )
  const missingArticleMetadata = useMemo(
    () => preview?.results.filter((result) => !result.articleTitle || !result.articleDate) ?? [],
    [preview],
  )

  function setFile(key: UploadKey, file: File | null, handle: TemplateFileHandle | null = null) {
    setSaveMessage('')
    const extension = file?.name.split('.').pop()?.toLocaleLowerCase()
    if (file && extension !== 'xlsx') {
      setUploads((current) => ({ ...current, [key]: null }))
      if (key === 'template') setTemplateHandle(null)
      if (key === 'source') {
        sourceInspection.current += 1
      }
      setError('รองรับไฟล์ Excel นามสกุล .xlsx เท่านั้น')
      return
    }
    setUploads((current) => ({ ...current, [key]: file }))
    if (key === 'template') setTemplateHandle(handle)
    setPreview(null)
    setSaveMessage('')
    setError('')
    if (key === 'source' && file) {
      const inspection = ++sourceInspection.current
      void import('exceljs').then(({ default: ExcelJS }) => file.arrayBuffer().then((buffer) => {
        const workbook = new ExcelJS.Workbook()
        return workbook.xlsx.load(buffer)
      })).then((workbook) => {
        const source = readSourceRecords(workbook)
        if (source.sheet.columnCount < 7) {
          throw new Error('ไฟล์ข้อมูลสำนักข่าวต้องมีข้อมูลในคอลัมน์ A ถึง G')
        }
        if (inspection !== sourceInspection.current) return
      }).catch((caught: unknown) => {
        if (inspection !== sourceInspection.current) return
        setError(caught instanceof Error ? caught.message : 'ไม่สามารถอ่านไฟล์ Excel ต้นทางได้')
      })
    } else if (key === 'source') {
      sourceInspection.current += 1
    }
  }

  function updatePublicationText(value: string) {
    setPublicationText(value)
    setPreview(null)
    setSaveMessage('')
    setError('')
  }

  async function selectTemplateForEditing() {
    const picker = (window as FilePickerWindow).showOpenFilePicker
    if (!picker) return
    try {
      const [handle] = await picker({
        multiple: false,
        types: [{
          description: 'Excel workbook',
          accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] },
        }],
      })
      if (!handle) return
      setFile('template', await handle.getFile(), handle)
    } catch (caught) {
      if (caught instanceof DOMException && caught.name === 'AbortError') return
      setError(caught instanceof Error ? `เปิดไฟล์แบบฟอร์มไม่สำเร็จ: ${caught.message}` : 'เปิดไฟล์แบบฟอร์มไม่สำเร็จ')
    }
  }

  async function processFiles() {
    if (!uploads.source || !uploads.template || !publicationText.trim()) return
    setBusy(true)
    setError('')
    setSaveMessage('')
    setPreview(null)

    try {
      const { default: ExcelJS } = await import('exceljs')
      const [sourceBuffer, templateBuffer] = await Promise.all([
        uploads.source.arrayBuffer(),
        uploads.template.arrayBuffer(),
      ])
      const sourceBook = new ExcelJS.Workbook()
      const templateBook = new ExcelJS.Workbook()
      await Promise.all([sourceBook.xlsx.load(sourceBuffer), templateBook.xlsx.load(templateBuffer)])
      const source = readSourceRecords(sourceBook)
      if (source.sheet.columnCount < 7) {
        throw new Error('ไฟล์ข้อมูลสำนักข่าวต้องมีข้อมูลในคอลัมน์ A ถึง G')
      }

      const sourceMap = new Map<string, {
        sourceB: SourceCell
        sourceC: SourceCell
        sourceD: SourceCell
        sourceE: SourceCell
        sourceF: SourceCell
        sourceG: SourceCell
      }>()
      for (let rowIndex = source.header.rowIndex + 1; rowIndex < source.rows.length; rowIndex += 1) {
        const name = cellText(source.rows[rowIndex][source.header.columns.get('publication')!])
        const key = normalize(name)
        if (key && !sourceMap.has(key)) {
          sourceMap.set(key, {
            sourceB: hasFacebookTwitterSuffix(name)
              ? { value: '', numFmt: undefined }
              : getSourceCell(source.sheet, rowIndex, 1),
            sourceC: getSourceCell(source.sheet, rowIndex, 2),
            sourceD: getSourceCell(source.sheet, rowIndex, 3),
            sourceE: getSourceCell(source.sheet, rowIndex, 4),
            sourceF: getSourceCell(source.sheet, rowIndex, 5),
            sourceG: getSourceCell(source.sheet, rowIndex, 6),
          })
        }
      }

      const publications = parsePublications(publicationText)
      if (publications.length === 0) {
        throw new Error('ไม่พบรายการข่าวในช่องข้อความ (ตัวอย่าง: 1. ชื่อสำนักข่าว URL หรือ - ชื่อสำนักข่าว URL)')
      }
      const articleMetadata = await loadArticleMetadata(publications)

      const target = findTargetSheet(templateBook)
      const startRow = TEMPLATE_FIRST_DATA_ROW - 1
      const websiteColumn = 0
      const totalRowIndex = target.rows.findIndex(
        (row, index) => index >= startRow && isTotalRow(row),
      )
      if (totalRowIndex < 0) {
        throw new Error('ไม่พบแถว TOTAL ในไฟล์แบบฟอร์ม จึงไม่สามารถระบุขอบเขตแถวข้อมูลเพื่อเติมข้อมูลได้')
      }

      const totalRowNumber = totalRowIndex + 1
      const lastDataRowNumber = totalRowNumber - 1
      const existingRows = Math.max(0, lastDataRowNumber - TEMPLATE_FIRST_DATA_ROW + 1)
      const extraRows = publications.length - existingRows
      if (extraRows > 0) {
        if (lastDataRowNumber < TEMPLATE_FIRST_DATA_ROW) {
          throw new Error('ไม่พบแถวข้อมูลตัวอย่างก่อน TOTAL สำหรับใช้สร้างแถวใหม่')
        }

        const insertionRow = totalRowNumber
        const sampleRowNumber = lastDataRowNumber
        const columnCount = Math.max(target.sheet.columnCount, TEMPLATE_COLUMNS.link)
        const formulaSnapshots = prepareFormulasForRowInsertion(target.sheet)
        target.sheet.spliceRows(
          insertionRow,
          0,
          ...Array.from({ length: extraRows }, () => Array<null>(columnCount).fill(null)),
        )
        restoreMovedFormulas(target.sheet, formulaSnapshots, insertionRow, extraRows)
        for (let offset = 0; offset < extraRows; offset += 1) {
          const insertedRowNumber = insertionRow + offset
          copyDataRow(target.sheet, sampleRowNumber, insertedRowNumber, columnCount, formulaSnapshots)
          target.sheet.getRow(insertedRowNumber).getCell(websiteColumn + 1).value =
            existingRows + offset + 1
        }
        templateBook.calcProperties.fullCalcOnLoad = true
      }

      const results = publications.map((publication) => {
        const key = normalize(publication.name)
        const matchedRecord = sourceMap.get(key)
        const socialPost = isSocialPost(publication)
        const metadata = articleMetadata.get(articleMetadataKey(publication.url, socialPost))
        return {
          publication,
          sourceB: matchedRecord?.sourceB ?? { value: '', numFmt: undefined },
          sourceC: matchedRecord?.sourceC ?? { value: '', numFmt: undefined },
          sourceD: matchedRecord?.sourceD ?? { value: '', numFmt: undefined },
          sourceE: matchedRecord?.sourceE ?? { value: '', numFmt: undefined },
          sourceF: matchedRecord?.sourceF ?? { value: '', numFmt: undefined },
          sourceG: matchedRecord?.sourceG ?? { value: '', numFmt: undefined },
          articleTitle: metadata?.title ?? '',
          articleDate: metadata?.publishedAt ? excelDate(metadata.publishedAt) : null,
          metadataError: metadata?.error ?? (publication.url ? 'ไม่พบข้อมูลจากหน้าเว็บ' : 'ไม่มีลิงก์ในรายการข่าว'),
          matched: matchedRecord !== undefined,
        }
      })

      results.forEach(({
        publication,
        sourceB,
        sourceC,
        sourceD,
        sourceE,
        sourceF,
        sourceG,
        articleTitle,
        articleDate,
      }, index) => {
        const row = startRow + index
        const targetRow = target.sheet.getRow(row + 1)
        targetRow.getCell(websiteColumn + 1).value = publication.sequence
        targetRow.getCell(TEMPLATE_COLUMNS.publication).value = publication.name
        const articleDateCell = targetRow.getCell(TEMPLATE_COLUMNS.articleDate)
        articleDateCell.value = articleDate ?? ''
        if (articleDate) articleDateCell.numFmt = '[$-409]d mmm yyyy'
        const articleTitleCell = targetRow.getCell(TEMPLATE_COLUMNS.articleTitle)
        articleTitleCell.value = fitHeadlineToCell(articleTitle, target.sheet)
        articleTitleCell.alignment = { ...articleTitleCell.alignment, wrapText: true }
        writeSourceCell(targetRow.getCell(TEMPLATE_COLUMNS.sourceB), sourceB)
        writeSourceCell(targetRow.getCell(TEMPLATE_COLUMNS.sourceC), sourceC)
        writeSourceCell(targetRow.getCell(TEMPLATE_COLUMNS.sourceD), sourceD)
        writeSourceCell(targetRow.getCell(TEMPLATE_COLUMNS.sourceE), sourceE)
        writeSourceCell(targetRow.getCell(TEMPLATE_COLUMNS.sourceF), sourceF)
        writeSourceCell(targetRow.getCell(TEMPLATE_COLUMNS.sourceG), sourceG)
        targetRow.getCell(TEMPLATE_COLUMNS.link).value = publication.url
      })

      setPreview({ results, workbook: templateBook, sheetName: target.sheetName })
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : 'เกิดข้อผิดพลาดขณะอ่านไฟล์ กรุณาตรวจสอบไฟล์อีกครั้ง')
    } finally {
      setBusy(false)
    }
  }

  async function getOutputBuffer() {
    if (!preview) return
    return preview.workbook.xlsx.writeBuffer()
  }

  async function saveIntoTemplate() {
    if (!templateHandle || !preview) return
    const confirmed = window.confirm(
      `ยืนยันบันทึกการแก้ไขทับไฟล์เดิม “${uploads.template?.name ?? ''}”? จะเติมชื่อที่ B, วันที่เผยแพร่ที่ C, หัวข้อที่ E, ข้อมูลจากไฟล์แรกลง J-O และลิงก์ลง P เริ่มแถว 5`,
    )
    if (!confirmed) return
    setSaving(true)
    setError('')
    try {
      const data = await getOutputBuffer()
      if (!data) return
      const writable = await templateHandle.createWritable()
      await writable.write(data)
      await writable.close()
      setUploads((current) => ({
        ...current,
        template: current.template
          ? new File([data], current.template.name, { type: current.template.type })
          : null,
      }))
      setSaveMessage('บันทึกการแก้ไขลงในไฟล์แบบฟอร์มเดิมเรียบร้อยแล้ว')
    } catch (caught) {
      setError(caught instanceof Error ? `บันทึกทับไฟล์เดิมไม่สำเร็จ: ${caught.message}` : 'บันทึกทับไฟล์เดิมไม่สำเร็จ')
    } finally {
      setSaving(false)
    }
  }

  async function downloadFile() {
    if (!preview) return
    try {
      const data = await getOutputBuffer()
      if (!data) return
      const blob = new Blob([data], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      })
      const url = URL.createObjectURL(blob)
      const anchor = document.createElement('a')
      anchor.href = url
      anchor.download = `${uploads.template?.name.replace(/\.xlsx$/i, '') ?? 'publications'}-filled.xlsx`
      anchor.click()
      window.setTimeout(() => URL.revokeObjectURL(url), 1000)
    } catch (caught) {
      setError(caught instanceof Error ? `สร้างไฟล์ Excel ไม่สำเร็จ: ${caught.message}` : 'สร้างไฟล์ Excel ไม่สำเร็จ')
    }
  }

  return (
    <main className="page-shell">
      <header className="topbar">
        <a className="brand" href="#" aria-label="PressFill หน้าหลัก">
          <span className="brand-mark">P</span>
          <span>press<span className="brand-accent">fill</span></span>
        </a>
        <span className="topbar-note"><span className="privacy-dot" /> ไฟล์อยู่ในเครื่อง · URL ส่งให้ backend อ่าน</span>
      </header>

      <section className="hero">
        <div className="hero-copy">
          <span className="eyebrow"><span className="eyebrow-line" /> เครื่องมือจัดการข้อมูลสื่อ</span>
          <h1>จับคู่ข่าว เติมข้อมูล<br /><span>ได้ในไม่กี่วินาที</span></h1>
          <p>อัปโหลดไฟล์ Excel และรายการข่าวของคุณ<br className="desktop-break" /> เราจะจับคู่ชื่อสำนักข่าวและจัดข้อมูลลงในไฟล์ให้โดยอัตโนมัติ</p>
          <div className="hero-points">
            <span><i>✓</i> จับคู่ชื่อให้อัตโนมัติ</span>
            <span><i>✓</i> ไฟล์ไม่ถูกส่งขึ้นเซิร์ฟเวอร์</span>
          </div>
        </div>
        <div className="hero-art" aria-hidden="true">
          <div className="orbit orbit-one" />
          <div className="orbit orbit-two" />
          <div className="sheet sheet-back"><span /><span /><span /><span /><span /><span /></div>
          <div className="sheet sheet-front">
            <div className="sheet-top"><span /><span /><span /></div>
            <div className="sheet-head"><b>Publication</b><b>Potential Reach</b></div>
            <div className="sheet-row"><span>Travel Media</span><strong>35,000</strong></div>
            <div className="sheet-row"><span>Global News</span><strong>42,500</strong></div>
            <div className="sheet-row"><span>Press Daily</span><strong>18,200</strong></div>
            <div className="sheet-row"><span>Market Wire</span><strong>63,000</strong></div>
            <div className="sheet-check">✓</div>
          </div>
          <span className="sparkle sparkle-a">✳</span><span className="sparkle sparkle-b">✳</span>
        </div>
      </section>

      <section className="workspace">
        <div className="section-heading">
          <div><span className="section-kicker">เริ่มต้นใช้งาน</span><h2>เตรียมไฟล์ของคุณ</h2></div>
          <span className="required-note"><span>*</span> ต้องเตรียมข้อมูลให้ครบทั้ง 3 ส่วน</span>
        </div>

        <div className="upload-grid">
          <UploadCard
            number="01"
            title="ข้อมูลสำนักข่าว"
            description="ชื่อ Publication อยู่คอลัมน์ A · ค่าที่ใช้จากคอลัมน์ B และ C"
            accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            file={uploads.source}
            onChange={(file) => setFile('source', file)}
          />
          <UploadCard
            number="02"
            title="ไฟล์แบบฟอร์ม"
            description="ไฟล์เดิมที่จะเติมข้อมูล โดยคงรูปแบบและชีตไว้"
            accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            file={uploads.template}
            onChange={(file) => setFile('template', file)}
            onSelectTemplate={canWriteTemplate ? selectTemplateForEditing : undefined}
          />
          <div className="upload-card publication-card">
            <div className="upload-card-heading">
              <span className="step-number">03</span>
              <div>
                <h3>รายการข่าว</h3>
                <p>วางชื่อสำนักข่าวและ URL เพื่อจับคู่ข้อมูล</p>
              </div>
            </div>
            <textarea
              className="publication-input"
              aria-label="รายการข่าว"
              placeholder={'1. eGlobal Travel Media\nhttps://eglobaltravelmedia.com.au/...\n\n2. Travel Daily Media\nhttps://www.traveldailymedia.com/...'}
              value={publicationText}
              onChange={(event) => updatePublicationText(event.target.value)}
              spellCheck={false}
            />
            <p className="publication-input-note">ระบบจะเรียงเลขใหม่ต่อเนื่องตามลำดับรายการก่อนลง Excel เช่น 1, 2, 4, 5 → 1, 2, 3, 4</p>
          </div>
        </div>

        <div className="action-row">
          <p><span className="lock-icon">⌑</span> เรียงลำดับใหม่ 1–N · วันที่ C · หัวข้อ E · ชื่อ B · ข้อมูล J-O · Link P</p>
          <button className="process-button" type="button" disabled={!ready || busy} onClick={processFiles}>
            {busy ? 'กำลังจับคู่ข้อมูล…' : 'จับคู่และเติมข้อมูล'}
            {!busy && <span aria-hidden="true">→</span>}
          </button>
        </div>

        {error && <div className="alert alert-error" role="alert"><span>!</span><p>{error}</p></div>}

        {preview && (
          <div className="result-panel" aria-live="polite">
            <div className="result-heading">
              <span className={`result-icon${missing.length || missingArticleMetadata.length ? ' result-icon-warning' : ''}`}>{missing.length || missingArticleMetadata.length ? '!' : '✓'}</span>
              <div>
                <h3>{missing.length || missingArticleMetadata.length ? 'ประมวลผลเสร็จแล้ว — มีข้อมูลบางส่วนที่อ่านไม่พบ' : 'จับคู่ข้อมูลสำเร็จ!'}</h3>
                <p>จับคู่ชื่อได้ {preview.results.length - missing.length} จาก {preview.results.length} รายการ · อ่านหัวข้อและวันที่ได้ {preview.results.length - missingArticleMetadata.length} รายการ · ชีต “{preview.sheetName}”</p>
              </div>
              {templateHandle ? (
                <div className="result-actions">
                  <button className="download-button overwrite-button" type="button" disabled={saving} onClick={saveIntoTemplate}>
                    <span aria-hidden="true">↻</span> {saving ? 'กำลังบันทึก…' : 'บันทึกทับไฟล์เดิม'}
                  </button>
                  <button className="copy-button" type="button" onClick={downloadFile}>ดาวน์โหลดสำเนา</button>
                </div>
              ) : (
                <button className="download-button" type="button" onClick={downloadFile}>
                  <span aria-hidden="true">↓</span> ดาวน์โหลดไฟล์ที่เติมแล้ว
                </button>
              )}
            </div>
            {saveMessage && <p className="save-message" role="status">{saveMessage}</p>}
            {!templateHandle && (
              <p className="copy-note">เบราว์เซอร์นี้ไม่รองรับการบันทึกทับไฟล์โดยตรง จึงดาวน์โหลดสำเนาที่คงแบบฟอร์มเดิมไว้แทน</p>
            )}
            {missing.length > 0 && (
              <div className="missing-list">
                <p>ไม่พบชื่อในไฟล์แรก จึงเว้นค่าในคอลัมน์ J/K ไว้:</p>
                <ul>{missing.map(({ publication }, index) => <li key={`${publication.name}-${index}`}>{publication.name}</li>)}</ul>
              </div>
            )}
            {missingArticleMetadata.length > 0 && (
              <div className="missing-list metadata-list">
                <p>อ่านหัวข้อหรือวันที่จากลิงก์ไม่สำเร็จ จึงเว้นช่อง C หรือ E:</p>
                <ul>
                  {missingArticleMetadata.map(({ publication, articleTitle, articleDate, metadataError }, index) => {
                    const missingFields = [
                      !articleDate && 'วันที่',
                      !articleTitle && 'หัวข้อ',
                    ].filter(Boolean).join('และ')
                    return (
                      <li key={`${publication.name}-metadata-${index}`}>
                        {publication.name} — {metadataError || `ไม่พบ${missingFields}`}
                      </li>
                    )
                  })}
                </ul>
              </div>
            )}
          </div>
        )}
      </section>
      <footer className="footer"><span>press<span className="brand-accent">fill</span></span><span>จัดการข้อมูลสื่อให้ง่ายขึ้น</span></footer>
    </main>
  )
}

createRoot(document.getElementById('app')!).render(
  <StrictMode>
    <App />
  </StrictMode>,
)
