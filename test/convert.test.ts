import type { ExecFileSyncOptionsWithStringEncoding } from 'node:child_process'
import { execFileSync } from 'node:child_process'
import { existsSync, mkdtempSync, realpathSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import process from 'node:process'
import { afterAll, describe, expect, it } from 'vitest'
import { officePaths, venvPython } from '../src/python'

const PACKAGE_ROOT = new URL('..', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/u, '$1')
const CLI = join(PACKAGE_ROOT, 'python', 'office_cli.py')
const SANDBOX = mkdtempSync(join(tmpdir(), 'dsh-office-convert-'))

function pythonPath(): string | undefined {
  const candidates = [process.env.DSH_OFFICE_PYTHON, venvPython(officePaths().venv), 'python3', 'python']
  return candidates.find(candidate => candidate != null && (candidate.includes('/') || candidate.includes('\\') ? existsSync(candidate) : true))
}

const python = pythonPath()
const sample = (name: string) => join(PACKAGE_ROOT, 'public', 'samples', name)

/**
 * A bare `python3` on PATH is not enough: the helper imports the document
 * libraries. The unit-test job has neither, so ask the interpreter itself.
 */
function pythonHas(modules: readonly string[]): boolean {
  if (python == null)
    return false
  try {
    execFileSync(python, ['-c', modules.length === 0 ? 'import sys' : `import ${modules.join(', ')}`], { stdio: 'ignore' })
    return true
  }
  catch {
    return false
  }
}

const interpreterRuns = pythonHas([])
const hasDocx = pythonHas(['docx'])
const hasOpenpyxl = pythonHas(['openpyxl'])

/**
 * Resolve the platform's naming of a path: the temp root is a symlink on macOS
 * (`/var` → `/private/var`) and can carry short names on Windows, so a managed
 * output must be compared by location rather than by the string it arrived in.
 */
function canonical(path: string): string {
  try {
    return realpathSync.native(path)
  }
  catch {
    return path
  }
}

interface CliRun {
  status: number
  stdout: string
  stderr: string
}

function runCli(args: readonly string[], env: NodeJS.ProcessEnv = {}): CliRun {
  const options: ExecFileSyncOptionsWithStringEncoding = {
    encoding: 'utf8',
    env: { ...process.env, ...env },
    stdio: ['ignore', 'pipe', 'pipe'],
  }
  try {
    return { status: 0, stdout: execFileSync(python!, [CLI, ...args], options), stderr: '' }
  }
  catch (error) {
    const failure = error as { status?: number, stdout?: string, stderr?: string }
    return { status: failure.status ?? 1, stdout: failure.stdout ?? '', stderr: failure.stderr ?? '' }
  }
}

afterAll(() => rmSync(SANDBOX, { recursive: true, force: true }))

describe.skipIf(!interpreterRuns || !existsSync(sample('sample.docx')))('convert', () => {
  it.skipIf(!hasDocx)('writes plain text from a docx without the renderer', () => {
    const out = join(SANDBOX, 'report.txt')
    const run = runCli(['convert', '--input', sample('sample.docx'), '--to', 'txt', '--out', out])
    expect(run.status).toBe(0)
    const report = JSON.parse(run.stdout) as { target: string, renderer: string, bytes: number }
    expect(report.target).toBe('txt')
    expect(report.renderer).toBe('python')
    expect(report.bytes).toBeGreaterThan(0)
  })

  it.skipIf(!hasOpenpyxl)('writes csv from a workbook and names the sheet', () => {
    const out = join(SANDBOX, 'report.csv')
    const run = runCli(['convert', '--input', sample('sample.xlsx'), '--to', 'csv', '--out', out])
    expect(run.status).toBe(0)
    expect((JSON.parse(run.stdout) as { output: string }).output).toBe(out)
  })

  it('rejects a target the helper cannot write', () => {
    const run = runCli(['convert', '--input', sample('sample.docx'), '--to', 'doc', '--out', join(SANDBOX, 'x.doc')])
    expect(run.status).not.toBe(0)
    expect(run.stderr).toContain('unsupported conversion target')
  })

  it.skipIf(!hasOpenpyxl)('stores a temporary output under the managed directory', () => {
    const home = join(SANDBOX, 'home')
    const run = runCli(
      ['convert', '--input', sample('sample.xlsx'), '--to', 'csv', '--temp'],
      { USERPROFILE: home, HOME: home, DSH_OFFICE_OWNER: 'session-test' },
    )
    expect(run.status).toBe(0)
    const output = (JSON.parse(run.stdout) as { output: string }).output
    expect(canonical(dirname(output))).toBe(canonical(join(home, '.dsh', 'office', 'outputs', 'session-test')))
    expect(existsSync(output)).toBe(true)
  })
})
