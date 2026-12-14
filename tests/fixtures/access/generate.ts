// tests/fixtures/access/generate.ts
// Writes the Access databases in this folder. Run: npm run fixtures:access
// Needs Java 11 or later. Downloads Jackcess and its two dependencies from
// Maven Central into node_modules/.cache/jackcess, then runs Generate.java.

import { execFileSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, writeFileSync } from 'node:fs'
import { delimiter, dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const HERE = dirname(fileURLToPath(import.meta.url))
const CACHE = join(HERE, '../../../node_modules/.cache/jackcess')

// Pinned by SHA-256 so a changed download fails instead of running.
const JARS = [
  ['com/healthmarketscience/jackcess/jackcess/4.0.8/jackcess-4.0.8.jar', 'bb84e5c7367dedf3a5cea7ad2d37e6874bb688f9003edb92749ef032be25671e'],
  ['org/apache/commons/commons-lang3/3.17.0/commons-lang3-3.17.0.jar', '6ee731df5c8e5a2976a1ca023b6bb320ea8d3539fbe64c8a1d5cb765127c33b4'],
  ['commons-logging/commons-logging/1.3.4/commons-logging-1.3.4.jar', 'bc2dfe32f1ef06509e6a065144c1adf7b420eabf11a87f30bd127f8faa332016'],
] as const

mkdirSync(CACHE, { recursive: true })
const classpath: string[] = []
for (const [path, sha] of JARS) {
  const file = join(CACHE, path.split('/').pop()!)
  if (!existsSync(file)) {
    const res = await fetch(`https://repo1.maven.org/maven2/${path}`)
    if (!res.ok) throw new Error(`download ${path}: HTTP ${res.status}`)
    const bytes = Buffer.from(await res.arrayBuffer())
    const got = createHash('sha256').update(bytes).digest('hex')
    if (got !== sha) throw new Error(`${path}: SHA-256 ${got}, expected ${sha}`)
    writeFileSync(file, bytes)
  }
  classpath.push(file)
}

execFileSync('java', ['-cp', classpath.join(delimiter), join(HERE, 'Generate.java'), HERE], { stdio: 'inherit' })
