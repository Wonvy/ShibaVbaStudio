#!/usr/bin/env node
/**
 * Syncs a SemVer version string (e.g. "0.2.0" or "v0.2.0") across:
 *   - package.json
 *   - Cargo.toml ([workspace.package] version)
 *   - src-tauri/tauri.conf.json
 *
 * Usage: node scripts/sync-version.mjs 0.2.0
 */
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const __dirname = path.dirname(fileURLToPath(import.meta.url))
const rootDir = path.resolve(__dirname, '..')

const rawArg = (process.argv[2] || '').trim()
const version = rawArg.replace(/^v/i, '')

if (!/^\d+\.\d+\.\d+(-[0-9A-Za-z.-]+)?$/.test(version)) {
  console.error(`Invalid SemVer version: "${rawArg}". Expected format like 0.2.0 or v0.2.0`)
  process.exit(1)
}

// 1. package.json
const pkgPath = path.join(rootDir, 'package.json')
const pkg = JSON.parse(fs.readFileSync(pkgPath, 'utf8'))
pkg.version = version
fs.writeFileSync(pkgPath, JSON.stringify(pkg, null, 2) + '\n', 'utf8')

// 2. src-tauri/tauri.conf.json
const tauriConfPath = path.join(rootDir, 'src-tauri', 'tauri.conf.json')
const tauriConf = JSON.parse(fs.readFileSync(tauriConfPath, 'utf8'))
tauriConf.version = version
fs.writeFileSync(tauriConfPath, JSON.stringify(tauriConf, null, 2) + '\n', 'utf8')

// 3. Cargo.toml ([workspace.package] version = "...")
const cargoPath = path.join(rootDir, 'Cargo.toml')
const cargoRaw = fs.readFileSync(cargoPath, 'utf8')
const cargoNext = cargoRaw.replace(
  /(\[workspace\.package\][\s\S]*?\bversion\s*=\s*")[^"]+(")/,
  `$1${version}$2`
)
if (cargoNext === cargoRaw && !cargoRaw.includes(`version = "${version}"`)) {
  console.error('Failed to locate [workspace.package] version in Cargo.toml')
  process.exit(1)
}
fs.writeFileSync(cargoPath, cargoNext, 'utf8')

console.log(`Synced ShibaVBA Studio version -> ${version} (package.json, Cargo.toml, src-tauri/tauri.conf.json)`)
