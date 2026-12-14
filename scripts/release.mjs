#!/usr/bin/env node
/**
 * Build, zip, version and publish one release.
 *
 *   npm run release patch        # 0.1.0 -> 0.1.1
 *   npm run release minor
 *   npm run release major
 *   npm run release 1.2.3        # set an exact version
 *   npm run release patch -- --dry-run
 *
 * The steps: bump `package.json`, `package-lock.json` and `public/manifest.json`; run the build; zip
 * `dist` into `release/courier-<version>.zip` with `manifest.json` at the top of the archive; commit
 * the bump; tag it; push; and create the GitHub release with the zip attached. Needs a clean tree,
 * the `gh` command, and `gh auth login` done once.
 *
 * `--dry-run` does the bump, build and zip, then puts the version files back and deletes the zip, so
 * nothing is committed, tagged or published.
 */
import { execFileSync } from 'node:child_process'
import { existsSync, mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { zipDirectory } from './zip.mjs'

const root = fileURLToPath(new URL('..', import.meta.url))

const args = process.argv.slice(2)
const dryRun = args.includes('--dry-run')
const bump = args.find((arg) => !arg.startsWith('-')) ?? 'patch'

const VERSION_FILES = ['package.json', 'package-lock.json', 'public/manifest.json']

function run(command, commandArgs) {
  return execFileSync(command, commandArgs, { cwd: root, encoding: 'utf8', stdio: 'pipe' })
}

function runInherit(command, commandArgs) {
  execFileSync(command, commandArgs, { cwd: root, stdio: 'inherit' })
}

function fail(message) {
  console.error(`\n✖ ${message}`)
  process.exit(1)
}

function nextVersion(current, kind) {
  if (/^\d+\.\d+\.\d+$/.test(kind)) return kind
  const [major, minor, patch] = current.split('.').map(Number)
  if (kind === 'major') return `${major + 1}.0.0`
  if (kind === 'minor') return `${major}.${minor + 1}.0`
  if (kind === 'patch') return `${major}.${minor}.${patch + 1}`
  fail(`Unknown version step "${kind}". Use patch, minor, major or an exact version such as 1.2.3.`)
}

/** Write the version into the three files that carry it. Returns the old text so it can go back. */
function writeVersions(version) {
  const saved = new Map()
  for (const file of VERSION_FILES) {
    const path = join(root, file)
    const before = readFileSync(path, 'utf8')
    saved.set(file, before)
    const json = JSON.parse(before)
    json.version = version
    if (json.packages && json.packages['']) json.packages[''].version = version
    writeFileSync(path, `${JSON.stringify(json, null, 2)}\n`)
  }
  return saved
}

function restoreVersions(saved) {
  for (const [file, text] of saved) writeFileSync(join(root, file), text)
}

function notes(version, commit) {
  return `Courier ${version}, built from commit ${commit}.

The zip holds the unpacked Manifest V3 extension: \`manifest.json\` sits at the top of the archive.

## Install

1. Unzip \`courier-${version}.zip\` to a folder you will keep.
2. Open \`chrome://extensions\`, turn on **Developer mode**, choose **Load unpacked** and pick that folder.
3. Register an Entra application and paste its client ID in Settings. The README has the steps and
   the exact redirect URI.

Chrome 116 or newer. This build is not signed and is not in the Chrome Web Store.
`
}

const dirty = run('git', ['status', '--porcelain', '--untracked-files=no']).trim()
if (dirty) fail(`Commit or stash your changes first:\n${dirty}`)

const current = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8')).version
const version = nextVersion(current, bump)
const tag = `v${version}`

if (run('git', ['tag', '--list', tag]).trim()) fail(`Tag ${tag} already exists.`)
try {
  run('gh', ['auth', 'status'])
} catch {
  fail('The gh command is not ready. Install it and run `gh auth login`.')
}

console.log(`Courier ${current} → ${version}${dryRun ? ' (dry run)' : ''}`)

const saved = writeVersions(version)
const zipPath = join(root, 'release', `courier-${version}.zip`)

try {
  console.log('\n› Build')
  runInherit('npm', ['run', 'build'])

  console.log('\n› Zip')
  if (!existsSync(join(root, 'dist', 'manifest.json'))) fail('The build left no dist/manifest.json.')
  mkdirSync(join(root, 'release'), { recursive: true })
  zipDirectory(join(root, 'dist'), zipPath)
  console.log(`  release/courier-${version}.zip (${(statSync(zipPath).size / 1024).toFixed(1)} kB)`)

  if (dryRun) {
    restoreVersions(saved)
    rmSync(zipPath)
    console.log('\nDry run: version files put back, zip deleted. Nothing committed, tagged or published.')
    process.exit(0)
  }

  console.log('\n› Commit')
  runInherit('git', ['add', ...VERSION_FILES])
  runInherit('git', ['commit', '-m', `Release ${tag}`])

  console.log('\n› Tag and push')
  runInherit('git', ['tag', '-a', tag, '-m', `Courier ${version}`])
  runInherit('git', ['push'])
  runInherit('git', ['push', 'origin', tag])

  console.log('\n› GitHub release')
  const commit = run('git', ['rev-parse', '--short', 'HEAD']).trim()
  const notesFile = join(root, 'release', `notes-${version}.md`)
  writeFileSync(notesFile, notes(version, commit))
  try {
    runInherit('gh', [
      'release',
      'create',
      tag,
      zipPath,
      '--title',
      `Courier ${version}`,
      '--notes-file',
      notesFile
    ])
  } finally {
    rmSync(notesFile, { force: true })
  }

  console.log(`\n✔ https://github.com/waidesoper/courier-mail/releases/tag/${tag}`)
} catch (error) {
  restoreVersions(saved)
  rmSync(zipPath, { force: true })
  fail(error.message ?? String(error))
}
