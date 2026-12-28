// Native Word comment acceptance. Only creates documents in its own temp folder.
// node scripts/comments-smoke.mjs [--wps]
import { execFileSync, spawn } from 'node:child_process'
import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import assert from 'node:assert/strict'

const suite = process.argv.includes('--wps') ? 'wps' : 'microsoft'
const dir = mkdtempSync(join(tmpdir(), `dsh-comments-${suite}-`))
const doc = join(dir, 'acceptance.docx')
const exe = join(dir, 'helper.exe')
const refs = ['System', 'System.Core', 'Microsoft.CSharp', 'System.Drawing', 'System.Windows.Forms', 'System.Web.Extensions']
execFileSync('C:\\Windows\\Microsoft.NET\\Framework64\\v4.0.30319\\csc.exe', ['-nologo', '-debug:pdbonly', '-target:exe', `-out:${exe}`, ...refs.map(r => `-r:${r}.dll`), resolve('helper/OfficeHelper.cs')])
const seed = join(dir, 'seed.ps1')
writeFileSync(seed, `
$ErrorActionPreference='Stop'
$app=New-Object -ComObject '${suite === 'wps' ? 'kwps.Application' : 'Word.Application'}'
$d=$null
try {
 $d=$app.Documents.Add()
 $d.Content.Text="Anchor one, repeat first, repeat second." + [Environment]::NewLine + "Anchor two." + [Environment]::NewLine
 $h=$d.Sections.Item(1).Headers.Item(1).Range
 $h.Text="Logo"+[char]9+"Company"
 $h.ParagraphFormat.Alignment=0
 Add-Type -AssemblyName System.Drawing
 $bmp=New-Object System.Drawing.Bitmap(12,12)
 $logo=Join-Path $PSScriptRoot 'logo.png'
 $bmp.Save($logo,[System.Drawing.Imaging.ImageFormat]::Png)
 $bmp.Dispose()
 $h.End=$h.End-1
 $h.Collapse(0)
 [void]$h.InlineShapes.AddPicture($logo,$false,$true,$h)
 $d.SaveAs2('${doc.replaceAll("'", "''")}',16)
} finally { if($d){$d.Close(0)}; ${suite === 'microsoft' ? 'try {$app.Quit()} catch {}' : ''} }
`, 'utf8')
execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', seed], { timeout: 60000 })
const child = spawn(exe, [], { env: { ...process.env, DSH_OFFICE_SUITE: suite, DSH_OFFICE_DEBUG: '1' }, windowsHide: true })
let buffer = '', next = 0, ready
const pending = new Map(), started = new Promise(r => { ready = r })
const call = (cmd, args = {}) => new Promise((resolveCall, reject) => {
 const id = ++next, timer = setTimeout(() => { pending.delete(id); reject(Error(`timeout: ${cmd}`)) }, 90000)
 pending.set(id, reply => { clearTimeout(timer); pending.delete(id); reply.ok ? resolveCall(reply.result) : reject(Error(JSON.stringify(reply))) })
 child.stdin.write(JSON.stringify({ cmd, doc, ...args, id }) + '\n')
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
 const result = await call('edit', {ops, typing:false, follow:false, card:false})
 assert.equal(result.failed, undefined, JSON.stringify(result))
 assert.ok(result.done.every(s => !s.includes('IGNORED')), JSON.stringify(result))
 return result
}
const read = (extra = {}) => call('read', {full:true, ...extra})
const failure = async (code, ...ops) => {
 const result = await call('edit', {ops})
 assert.equal(result.failed?.code, code, JSON.stringify(result))
}
try {
 await started
 await call('open', { path:doc, show:false })
 let r = await read()
 assert.deepEqual(r.comments, [])
 await edit({op:'insert_comment',para:1,expect:'Anchor one',find:'repeat',occurrence:2,text:'First comment.'})
 r = await read()
 assert.equal(r.comments.length, 1)
 assert.equal(r.comments[0].text, 'First comment.')
 assert.equal(r.comments[0].scope.trim(), 'repeat')
 assert.equal(r.comments[0].para, 1)
 const all = await read({from:2,count:1,comments:true})
 assert.equal(all.comments.length, 1, 'comments:true returns comments outside the paragraph window')
 await failure('ANCHOR_MISMATCH',{op:'edit_comment',comment:1,expect:'wrong',text:'should not apply'})
 await edit({op:'edit_comment',comment:1,expect:'First comment.',text:'Edited comment.'})
 r = await read({comments:true})
 assert.equal(r.comments[0].text, 'Edited comment.')
 await edit({op:'insert_comment',para:2,expect:'Anchor two.',text:'Whole paragraph comment.'})
 r = await read({comments:true})
 assert.equal(r.comments.length, 2)
 assert.equal(r.comments[1].scope.trim(), 'Anchor two.')
 assert.equal(r.comments[1].para, 2)
 assert.deepEqual((await read({from:2,count:1})).comments.map(c => c.i), [2])
 await failure('BAD_ARGS',{op:'delete_comment',comment:2,expect:''})
 await failure('NOT_FOUND',{op:'insert_comment',para:1,expect:'Anchor one',find:'.',occurrence:2,text:'wrong paragraph'})
 await call('save')
 await call('close',{save:true})
 await call('open',{path:doc,show:false})
 r = await read({comments:true})
 assert.equal(r.comments.length, 2)
 assert.equal(r.comments[0].text, 'Edited comment.')
 await edit({op:'delete_comment',comment:1,expect:'Edited comment.'})
 r = await read({comments:true})
 assert.equal(r.comments.length, 1)
 assert.equal(r.comments[0].text, 'Whole paragraph comment.')
 await call('save')
 await failure('COMPLEX_HEADER',{op:'header',text:'Do not clear logo'})
 await failure('NO_HEADINGS',{op:'insert_toc',where:'start'})
 assert.equal((await read({statistics:true,from:2,count:1})).statistics.words,2)
 await edit({op:'section_break',para:2,expect:'Anchor two.'})
 r = await read()
 assert.equal(r.sections,2)
 assert.ok(r.items.some(i => i.sectionBreak === 2), JSON.stringify(r))
 const second = r.items.find(i => i.text.startsWith('Anchor two.')).i
 await edit({op:'header',section:2,replace:true,text:'New header'}, {op:'header',section:2,text:'Changed'}, {op:'page_numbers',section:2,start:1})
 await failure('COMPLEX_HEADER',{op:'header',section:1,text:'Still protected'})
 await edit({op:'page_break',para:second,expect:'Anchor two.'})
 assert.ok((await read()).items.some(i => i.pageBreakBefore))
 const preview = await call('render',{page:1,width:480,out:join(dir,'check.png')})
 assert.equal(preview.unsaved,true)
 await edit({op:'format_text',para:1,expect:'Anchor one',style:'Heading 1'})
 await edit({op:'insert_toc',where:'start'})
 await failure('TOC_EXISTS',{op:'insert_toc',where:'start'})
 await call('save')
 await call('close',{save:true})
 const verify = join(dir,'verify.ps1')
 writeFileSync(verify, `
 $ErrorActionPreference='Stop'
 Add-Type -AssemblyName System.IO.Compression.FileSystem
 $zip=[IO.Compression.ZipFile]::OpenRead((Join-Path $PSScriptRoot 'acceptance.docx'))
 try {
   $headers=foreach ($e in $zip.Entries | Where-Object FullName -like 'word/header*.xml') {
     $reader=[IO.StreamReader]::new($e.Open())
     try { $reader.ReadToEnd() } finally { $reader.Dispose() }
   }
   $original=$headers | Where-Object { $_ -match 'Logo' }
   if (!$original -or $original -notmatch '<w:tab\\s*/>' -or $original -notmatch '<w:drawing') { throw 'Lost header content' }
   $changed=$headers | Where-Object { $_ -match 'Changed' }
   if (!$changed -or $changed -match '<w:jc w:val="center"') { throw 'Wrong header alignment' }
 } finally { $zip.Dispose() }
 `)
 execFileSync('powershell.exe',['-NoProfile','-ExecutionPolicy','Bypass','-File',verify])
 console.log('PASS',suite,dir)
} finally {
 try { await call('close',{save:true}) } catch {}
 child.stdin.end()
}
