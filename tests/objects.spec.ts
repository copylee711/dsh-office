import { execFileSync } from 'node:child_process'
import { mkdtempSync, mkdirSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { describe, expect, it } from 'vitest'

describe.skipIf(process.platform !== 'win32')('native helper Word OLE object validation', () => {
  it('validates paths, blocks executable/script files, and maps OLE ProgIDs before COM', () => {
    const dir = mkdtempSync(join(tmpdir(), 'dsh-ole-validate-'))
    try {
      const safe = join(dir, 'data.xlsx')
      const txt = join(dir, 'notes.txt')
      const bat = join(dir, 'run.bat')
      const ps1 = join(dir, 'script.PS1')
      const exeFile = join(dir, 'tool.exe')
      const subDir = join(dir, 'folder')
      writeFileSync(safe, 'placeholder')
      writeFileSync(txt, 'hello')
      writeFileSync(bat, '@echo off')
      writeFileSync(ps1, 'Write-Host hi')
      writeFileSync(exeFile, 'MZ')
      mkdirSync(subDir)

      const source = join(dir, 'ObjectTests.cs')
      const exe = join(dir, 'tests.exe')
      writeFileSync(source, String.raw`
using System;
using System.IO;
using System.Reflection;
class ObjectTests {
 static MethodInfo Method(string name) { return typeof(Program).GetMethod(name, BindingFlags.Static | BindingFlags.NonPublic); }
 static string ValidatePath(string p) { return (string)Method("ValidateObjectPath").Invoke(null, new object[] { p }); }
 static string ValidateDisplay(string d) { return (string)Method("ValidateObjectDisplay").Invoke(null, new object[] { d }); }
 static string TypeLabel(string id) { return (string)Method("OleTypeLabel").Invoke(null, new object[] { id }); }
 static void ExpectBadPath(string p, string reason) {
  try { ValidatePath(p); }
  catch (TargetInvocationException e) { if (e.InnerException is Fail) return; throw; }
  throw new Exception("Expected failure (" + reason + ") for: " + p);
 }
 static void ExpectBadDisplay(string d) {
  try { ValidateDisplay(d); }
  catch (TargetInvocationException e) { if (e.InnerException is Fail) return; throw; }
  throw new Exception("Expected failure for display: " + d);
 }
 public static void Main(string[] args) {
  string dir = args[0];
  if (ValidatePath(Path.Combine(dir, "data.xlsx")) != Path.GetFullPath(Path.Combine(dir, "data.xlsx"))) throw new Exception("xlsx rejected");
  if (ValidatePath(Path.Combine(dir, "notes.txt")) != Path.GetFullPath(Path.Combine(dir, "notes.txt"))) throw new Exception("txt rejected");
  ExpectBadPath("", "empty");
  ExpectBadPath("   ", "blank");
  ExpectBadPath(Path.Combine(dir, "missing.xlsx"), "missing");
  ExpectBadPath(Path.Combine(dir, "folder"), "directory");
  ExpectBadPath(Path.Combine(dir, "run.bat"), "bat");
  ExpectBadPath(Path.Combine(dir, "script.PS1"), "ps1");
  ExpectBadPath(Path.Combine(dir, "tool.exe"), "exe");
  if (ValidateDisplay(null) != "content") throw new Exception("default display");
  if (ValidateDisplay("  CONTENT ") != "content") throw new Exception("content display");
  if (ValidateDisplay("icon") != "icon") throw new Exception("icon display");
  ExpectBadDisplay("preview");
  ExpectBadDisplay("linked");
  if (TypeLabel("Excel.Sheet.12") != "Excel worksheet") throw new Exception("excel label");
  if (TypeLabel("Word.Document.12") != "Word document") throw new Exception("word label");
  if (TypeLabel("PowerPoint.Slide.12") != "PowerPoint presentation") throw new Exception("ppt label");
  if (TypeLabel("Package") != "OLE package") throw new Exception("package label");
  if (TypeLabel("Custom.Unknown.1") != null) throw new Exception("unknown label");
  Console.WriteLine("PASS native object validation");
 }
}`)
      const csc = join(process.env.SystemRoot ?? 'C:\\Windows', 'Microsoft.NET', 'Framework64', 'v4.0.30319', 'csc.exe')
      execFileSync(csc, ['-nologo', '-main:ObjectTests', '-target:exe', `-out:${exe}`, ...['System', 'System.Core', 'Microsoft.CSharp', 'System.Drawing', 'System.Windows.Forms', 'System.Web.Extensions'].map(r => `-r:${r}.dll`), resolve('helper/OfficeHelper.cs'), source])
      expect(execFileSync(exe, [dir], { encoding: 'utf8' })).toContain('PASS native object validation')
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  }, 30000)
})
