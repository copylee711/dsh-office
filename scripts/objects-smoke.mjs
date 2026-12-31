// Native Word OLE embedded object acceptance test. Only creates files in its own temp folder.
// node scripts/objects-smoke.mjs [--wps]
import { execFileSync, spawn } from 'node:child_process'
import { existsSync, mkdtempSync, rmSync, statSync, unlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import assert from 'node:assert/strict'

const suite = process.argv.includes('--wps') ? 'wps' : 'microsoft'
const dir = mkdtempSync(join(tmpdir(), `dsh-objects-${suite}-`))
const doc = join(dir, 'acceptance.docx')
const xlsx = join(dir, 'data.xlsx')
const txt = join(dir, 'notes.txt')
const png = join(dir, 'chart.png')
const badBat = join(dir, 'evil.bat')
const exe = join(dir, 'helper.exe')

const refs = ['System', 'System.Core', 'Microsoft.CSharp', 'System.Drawing', 'System.Windows.Forms', 'System.Web.Extensions']
execFileSync('C:\\Windows\\Microsoft.NET\\Framework64\\v4.0.30319\\csc.exe', ['-nologo', '-debug:pdbonly', '-target:exe', `-out:${exe}`, ...refs.map(r => `-r:${r}.dll`), resolve('helper/OfficeHelper.cs')])

writeFileSync(txt, 'Embedded text attachment for OLE Package check.\r\n', 'utf8')
writeFileSync(badBat, '@echo off\r\necho blocked\r\n', 'utf8')

// Seed data.xlsx (via Excel COM) and chart.png (via System.Drawing)
const seed = join(dir, 'seed.ps1')
writeFileSync(seed, `
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$bmp = New-Object System.Drawing.Bitmap(120, 80)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.Clear([System.Drawing.Color]::SteelBlue)
$g.Dispose()
$bmp.Save('${png.replaceAll("'", "''")}', [System.Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()

$excel = New-Object -ComObject '${suite === 'wps' ? 'ket.Application' : 'Excel.Application'}'
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $null
try {
  $wb = $excel.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1)
  $ws.Cells.Item(1,1).Value2 = 'Metric'
  $ws.Cells.Item(1,2).Value2 = 'Q1'
  $ws.Cells.Item(1,3).Value2 = 'Q2'
  $ws.Cells.Item(2,1).Value2 = 'Revenue'
  $ws.Cells.Item(2,2).Value2 = 120
  $ws.Cells.Item(2,3).Value2 = 185
  $ws.Cells.Item(3,1).Value2 = 'Total'
  $ws.Cells.Item(3,2).Formula = '=SUM(B2:C2)'
  $wb.SaveAs('${xlsx.replaceAll("'", "''")}', 51)
  $wb.Close($false)
} finally { try { $excel.Quit() } catch {} }
`, 'utf8')
execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', seed], { timeout: 60000 })

const child = spawn(exe, [], { env: { ...process.env, DSH_OFFICE_SUITE: suite, DSH_OFFICE_DEBUG: '1' }, windowsHide: true })
let buffer = '', next = 0, ready
const pending = new Map(), started = new Promise(r => { ready = r })
const call = (cmd, args = {}) => new Promise((resolveCall, reject) => {
  const id = ++next
  const timer = setTimeout(() => { pending.delete(id); reject(Error(`timeout: ${cmd}`)) }, 90000)
  pending.set(id, reply => { clearTimeout(timer); pending.delete(id); reply.ok ? resolveCall(reply.result) : reject(Error(JSON.stringify(reply))) })
  child.stdin.write(JSON.stringify({ cmd, app: 'word', doc, ...args, id }) + '\n')
})
child.stdout.on('data', b => {
  buffer += b
  for (let i; (i = buffer.indexOf('\n')) >= 0;) {
    const line = buffer.slice(0, i); buffer = buffer.slice(i + 1)
    if (!line.trim()) continue
    const reply = JSON.parse(line)
    if (reply.event === 'ready') ready()
    else pending.get(reply.id)?.(reply)
  }
})
child.stderr.on('data', b => process.stderr.write(b))

const edit = async (...ops) => {
  const result = await call('edit', { ops, typing: false, follow: false, card: false })
  assert.equal(result.failed, undefined, JSON.stringify(result))
  assert.ok(result.done.every(s => !s.includes('IGNORED')), JSON.stringify(result))
  return result
}
const read = (extra = {}) => call('read', { full: true, ...extra })
const failure = async (code, ...ops) => {
  const result = await call('edit', { ops, typing: false, follow: false, card: false })
  assert.equal(result.failed?.code, code, JSON.stringify(result))
  return result
}

try {
  await started
  await call('open', { path: doc, show: false })

  // 1. Write body and embed Excel workbook as content (link: false, width: "8cm") + anchor
  await edit({
    op: 'insert_paragraphs',
    items: [
      { text: '实验报告', style: 'Heading 1' },
      { text: '第一段正文。' },
      { text: '分节：嵌入对象' },
      { text: '结束段落。' },
    ],
  })

  // Error & security guards must reject without mutating paragraph count
  const beforeErrors = (await read()).paragraphs
  await failure('BAD_ARGS', { op: 'insert_object', path: join(dir, 'nope.xlsx') })
  await failure('BAD_ARGS', { op: 'insert_object', path: badBat })
  await failure('BAD_ARGS', { op: 'insert_object', path: dir })
  await failure('BAD_ARGS', { op: 'insert_object', path: xlsx, link: true })
  await failure('BAD_ARGS', { op: 'insert_object', path: xlsx, display: 'bogus' })
  await failure('ANCHOR_MISMATCH', { op: 'insert_object', path: xlsx, para: 3, expect: '错的开头', where: 'after' })
  assert.equal((await read()).paragraphs, beforeErrors, 'Failed insert_object calls must not add paragraphs')

  // Embed .xlsx as content after paragraph 3
  const rContent = await edit({
    op: 'insert_object',
    path: xlsx,
    link: false,
    para: 3,
    expect: '分节：嵌入对象',
    where: 'after',
    width: '8cm',
  })
  assert.ok(rContent.done[0].includes('Excel.Sheet.12'), rContent.done[0])
  assert.ok(rContent.done[0].includes('content'), rContent.done[0])

  // 2. Embed .xlsx as icon with custom label + .txt (no content OLE server -> Package) + normal picture after OLE objects
  const rIcon = await edit({
    op: 'insert_object',
    path: xlsx,
    display: 'icon',
    iconLabel: '实验原始数据.xlsx',
    where: 'end',
  })
  assert.ok(rIcon.done[0].includes('icon'), rIcon.done[0])

  const rTxt = await edit({
    op: 'insert_object',
    path: txt,
    where: 'end',
  })
  assert.ok(rTxt.done[0].includes('Package'), rTxt.done[0])

  // Insert an ordinary picture AFTER the OLE objects to verify InlineShape.Type separation
  await edit({
    op: 'insert_image',
    path: png,
    caption: '示例配图',
    width: '5cm',
    where: 'end',
  })

  // 3. Verify office_read distinguishes OLE objects from pictures
  let r = await read()
  const contentItem = r.items.find(it => it.objects?.some(o => o.progId === 'Excel.Sheet.12' && o.display === 'content'))
  const iconItem = r.items.find(it => it.objects?.some(o => o.progId === 'Excel.Sheet.12' && o.display === 'icon' && o.label === '实验原始数据.xlsx'))
  const txtItem = r.items.find(it => it.objects?.some(o => o.progId === 'Package'))
  const picItem = r.items.find(it => it.pictures === 1 && !it.objects)
  assert.ok(contentItem, `Missing content Excel OLE in read: ${JSON.stringify(r.items)}`)
  assert.equal(contentItem.objects[0].kind, 'embedded')
  assert.equal(contentItem.objects[0].type, 'Excel worksheet')
  assert.equal(contentItem.objects[0].name, 'data.xlsx')
  assert.ok(iconItem, `Missing icon Excel OLE in read: ${JSON.stringify(r.items)}`)
  assert.ok(txtItem, `Missing Package OLE in read: ${JSON.stringify(r.items)}`)
  assert.ok(picItem, `Missing picture in read: ${JSON.stringify(r.items)}`)

  // set_image must refuse OLE object paragraph, and image: 1 must resize the picture (NOT the earlier OLE object)
  await failure('NOT_FOUND', { op: 'set_image', para: contentItem.i, width: '6cm' })
  await failure('NOT_FOUND', { op: 'set_image', image: 2, width: '6cm' })
  const resized = await edit({ op: 'set_image', image: 1, width: '6cm' })
  assert.ok(resized.done[0].includes('6 ×'), resized.done[0])

  // set_text must refuse paragraph holding an OLE object
  await failure('BAD_ARGS', { op: 'set_text', para: contentItem.i, expect: '', text: 'overwrite' })

  // fill_gaps regression check (must not crash or corrupt OLE objects)
  await edit({ op: 'fill_gaps' })

  // Render preview check
  const renderOut = join(dir, 'page1.png')
  const rendered = await call('render', { page: 1, width: 800, out: renderOut })
  assert.ok(existsSync(renderOut) && statSync(renderOut).size > 1000, JSON.stringify(rendered))

  // Save and inspect OOXML zip structure
  await call('save')
  await call('close', { save: true })

  // Verify OOXML zip contents: word/embeddings/*, <w:object>, <o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" DrawAspect="Content" / "Icon">, no External rel
  const inspectScript = join(dir, 'inspect.ps1')
  writeFileSync(inspectScript, `
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead('${doc.replaceAll("'", "''")}')
try {
  $embeds = @($zip.Entries | Where-Object { $_.FullName -like 'word/embeddings/*' })
  if ($embeds.Count -lt 3) { throw "Expected >= 3 embeddings, got $($embeds.Count)" }
  $xlsxEmbed = $embeds | Where-Object { $_.FullName -like '*.xlsx' } | Select-Object -First 1
  if (-not $xlsxEmbed) { throw "Expected embedded .xlsx in word/embeddings/" }
  # Verify embedded xlsx itself is a valid zip containing sheet1.xml with our cell values
  $ms = New-Object System.IO.MemoryStream
  $s = $xlsxEmbed.Open(); $s.CopyTo($ms); $s.Dispose(); $ms.Position = 0
  $inner = New-Object System.IO.Compression.ZipArchive($ms)
  $sheetEntry = $inner.GetEntry('xl/worksheets/sheet1.xml')
  if (-not $sheetEntry) { throw "Embedded xlsx missing xl/worksheets/sheet1.xml" }
  $sheetXml = (New-Object System.IO.StreamReader($sheetEntry.Open())).ReadToEnd()
  if ($sheetXml -notmatch 'SUM\\(B2:C2\\)') { throw "Embedded xlsx missing formula SUM(B2:C2)" }
  $inner.Dispose(); $ms.Dispose()

  $docXml = (New-Object System.IO.StreamReader($zip.GetEntry('word/document.xml').Open())).ReadToEnd()
  if ($docXml -notmatch '<w:object') { throw "document.xml missing <w:object>" }
  if ($docXml -notmatch 'Type="Embed"[^>]*ProgID="Excel\\.Sheet\\.12"[^>]*DrawAspect="Content"') { throw "document.xml missing Embed Excel.Sheet.12 Content" }
  if ($docXml -notmatch 'Type="Embed"[^>]*ProgID="Excel\\.Sheet\\.12"[^>]*DrawAspect="Icon"') { throw "document.xml missing Embed Excel.Sheet.12 Icon" }
  if ($docXml -notmatch 'Type="Embed"[^>]*ProgID="Package"') { throw "document.xml missing Embed Package" }

  $relsXml = (New-Object System.IO.StreamReader($zip.GetEntry('word/_rels/document.xml.rels').Open())).ReadToEnd()
  if ($relsXml -match 'TargetMode="External"') { throw "Unexpected External relationship in document.xml.rels" }
  Write-Output "ZIP_OK embeddings=$($embeds.Count)"
} finally { $zip.Dispose() }
`, 'utf8')
  const zipOut = execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', inspectScript], { encoding: 'utf8', timeout: 30000 })
  assert.ok(zipOut.includes('ZIP_OK'), zipOut)

  // 4. Delete source files, reopen document, verify objects survive roundtrip, edit another paragraph, save again
  unlinkSync(xlsx)
  unlinkSync(txt)
  await call('open', { path: doc, show: false })
  r = await read()
  assert.equal(r.items.filter(it => it.objects?.length).length, 3, 'All 3 OLE objects must survive after deleting source files and reopening')
  assert.ok(r.items.some(it => it.objects?.some(o => o.progId === 'Excel.Sheet.12' && o.display === 'content' && o.name === 'data.xlsx')))
  assert.ok(r.items.some(it => it.objects?.some(o => o.progId === 'Excel.Sheet.12' && o.display === 'icon' && o.label === '实验原始数据.xlsx')))

  // Edit another paragraph and re-save
  await edit({ op: 'set_text', para: 2, expect: '第一段正文。', text: '第一段正文（二次编辑后）。' })

  // Verify nested insert_object inside insert_paragraphs + delete_range reporting removed objects
  const txt2 = join(dir, 'extra.txt')
  writeFileSync(txt2, 'extra attachment', 'utf8')
  await edit({
    op: 'insert_paragraphs',
    where: 'end',
    items: [
      { text: '附件说明：' },
      { op: 'insert_object', path: txt2, display: 'icon', iconLabel: '补充材料.txt' },
    ],
  })
  r = await read()
  const extraItem = r.items.find(it => it.objects?.some(o => o.label === '补充材料.txt'))
  assert.ok(extraItem, 'Nested insert_object inside insert_paragraphs failed')
  const del = await edit({ op: 'delete_range', para: extraItem.i, expect: '' })
  assert.ok(del.done[0].includes('1 embedded/linked object(s) removed'), del.done[0])

  await call('save')
  await call('close', { save: true })

  // Re-verify zip still has the 3 embedded objects intact after second edit & save
  const zipOut2 = execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', inspectScript], { encoding: 'utf8', timeout: 30000 })
  assert.ok(zipOut2.includes('ZIP_OK'), zipOut2)

  // 5. Verify Word batch Undo (Ctrl+Z) removes an insert_object batch in one step
  const undoDoc = join(dir, 'undo-check.docx')
  const undoScript = join(dir, 'undo-check.ps1')
  writeFileSync(undoScript, `
$ErrorActionPreference='Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false; $word.DisplayAlerts = 0
$d = $null
try {
  $d = $word.Documents.Add()
  $d.Content.Text = "Before undo\`r"
  $d.SaveAs2('${undoDoc.replaceAll("'", "''")}', 16)
  $d.Close(0)
} finally { try { $word.Quit() } catch {} }
`, 'utf8')
  execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', undoScript], { timeout: 60000 })
  await call('open', { path: undoDoc, show: true })
  const undoEdit = await call('edit', {
    doc: undoDoc,
    ops: [
      { op: 'insert_paragraphs', where: 'end', items: [{ text: 'Batch heading' }] },
      { op: 'insert_object', path: txt2, display: 'icon', iconLabel: 'undo.txt', where: 'end' },
    ],
    typing: false,
    follow: false,
    card: false,
  })
  assert.equal(undoEdit.failed, undefined, JSON.stringify(undoEdit))
  // Trigger a single Undo via Word COM on the same open doc and verify the whole batch reverts
  const undoRun = join(dir, 'undo-run.ps1')
  writeFileSync(undoRun, `
$ErrorActionPreference='Stop'
$word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
$d = $null
foreach ($item in $word.Documents) { if ($item.FullName -eq '${undoDoc.replaceAll("'", "''")}') { $d = $item; break } }
if (-not $d) { throw "undo-check.docx not open in Word" }
if ($d.InlineShapes.Count -ne 1) { throw "Expected 1 InlineShape before Undo, got $($d.InlineShapes.Count)" }
[void]$d.Undo(1)
if ($d.InlineShapes.Count -ne 0) { throw "Expected 0 InlineShapes after single Undo, got $($d.InlineShapes.Count)" }
Write-Output "UNDO_OK"
`, 'utf8')
  const undoOut = execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', undoRun], { encoding: 'utf8', timeout: 30000 })
  assert.ok(undoOut.includes('UNDO_OK'), undoOut)
  await call('close', { doc: undoDoc, save: false })

  console.log(`PASS objects (${suite})`)
} finally {
  try { await call('close', { save: false }) } catch {}
  child.stdin.end()
  await new Promise(resolveExit => {
    const t = setTimeout(() => { try { child.kill() } catch {} resolveExit() }, 5000)
    child.once('exit', () => { clearTimeout(t); resolveExit() })
  })
  try { rmSync(dir, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 }) } catch {}
}
