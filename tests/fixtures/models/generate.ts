// tests/fixtures/models/generate.ts
// Realistic multi-sheet, multi-file Excel models for testing and playing with Tangle.
// Run: npm run fixtures:models   (or: node tests/fixtures/models/generate.ts)
//
// Every set is a folder of workbooks that reference each other the way real
// models do. See README.md in this folder for what each set exercises.
// Output is deterministic: the same code writes byte-identical files.
//
// TANGLE_LARGE_LOANS=5000 node tests/fixtures/models/generate.ts --large-only
// writes a much bigger loan portfolio for manual stress testing (#31); the
// committed one uses the default size.

import { mkdirSync, rmSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { tmpdir } from 'node:os'
import { Book, addr, colName, ref, toXlsx, type Sheet, type Style, type Value } from './xlsx-writer.ts'

const OUT = dirname(fileURLToPath(import.meta.url))

// ── Helpers ──────────────────────────────────────────────────────────────────

function rng(seed: number): () => number {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) >>> 0
    let t = a
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

const round = (x: number, d = 0) => Math.round(x * 10 ** d) / 10 ** d
const range = (n: number, from = 0) => Array.from({ length: n }, (_, i) => i + from)

/** `'[File.xlsx]Sheet'!A1` — an external reference written by filename. */
const ext = (file: string, sheet: string, cells: string) => ref(sheet, cells, file)
const R = (sheet: string, cells: string) => ref(sheet, cells)

interface Manifest {
  [set: string]: { [file: string]: { sheets: number; formulas: number; tables: number; names: number } }
}
const manifest: Manifest = {}

function writeSet(set: string, books: Book[]): void {
  const dir = join(OUT, set)
  rmSync(dir, { recursive: true, force: true })
  mkdirSync(dir, { recursive: true })
  manifest[set] = {}
  for (const b of books) {
    writeFileSync(join(dir, b.file), toXlsx(b).bytes)
    manifest[set][b.file] = {
      sheets: b.sheets.length,
      formulas: b.formulaCount(),
      tables: b.sheets.reduce((n, s) => n + s.tables.length, 0),
      names: b.names.length,
    }
  }
  const total = books.reduce((n, b) => n + b.formulaCount(), 0)
  console.log(`[${set}] ${books.length} workbooks, ${total} formula cells`)
}

/** Title block used at the top of most sheets. */
function title(s: Sheet, text: string, sub?: string): void {
  s.set('A1', text, 'bold')
  if (sub) s.set('A2', sub)
}

// ═════════════════════════════════════════════════════════════════════════════
// 1. P&C loss reserving (actuarial-reserving/)
// ═════════════════════════════════════════════════════════════════════════════

const AYS = range(10, 2016) // accident years 2016..2025, rows 5..14
const DEV = range(10).map((i) => (i + 1) * 12) // 12..120 months, columns C..L
const PAID_PATTERN = [0.22, 0.47, 0.66, 0.79, 0.875, 0.93, 0.962, 0.981, 0.992, 1]
const INC_PATTERN = [0.58, 0.79, 0.89, 0.94, 0.968, 0.983, 0.991, 0.996, 0.999, 1]
const CLAIMS = 'Claims-Data.xlsx'
const ASSUMP = 'Assumptions.xlsx'
const RESERVING = 'Reserving-Model.xlsx'

function triangleSheet(b: Book, name: string, values: (number | null)[][], note: string): Sheet {
  const s = b.sheet(name)
  title(s, name, note)
  s.row('A4', ['Accident Year', 'Earned Premium', ...DEV.map((d) => `${d}`)], 'bold')
  AYS.forEach((ay, i) => {
    s.set(`A${5 + i}`, ay)
    s.set(`B${5 + i}`, `=INDEX(EarnedPremium,${i + 1})`)
    values[i].forEach((v, j) => s.set(addr(2 + j, 5 + i), v, 'money'))
  })
  s.set('A15', 'Total', 'bold')
  s.fill('C15:L15', '=SUM(C5:C14)', 'money')
  return s
}

function makeClaimsData(): Book {
  const r = rng(11)
  const b = new Book(CLAIMS)
  const premium = AYS.map((_, i) => round(18_000_000 * 1.06 ** i * (0.95 + r() * 0.1), -3))
  const ultimate = premium.map((p) => p * (0.62 + r() * 0.12))
  const paid: (number | null)[][] = []
  const incurred: (number | null)[][] = []
  const counts: (number | null)[][] = []
  AYS.forEach((_, i) => {
    const known = 10 - i
    paid.push(DEV.map((_, j) => (j < known ? round(ultimate[i] * PAID_PATTERN[j] * (0.97 + r() * 0.06), 0) : null)))
    incurred.push(DEV.map((_, j) => (j < known ? round(ultimate[i] * INC_PATTERN[j] * (0.98 + r() * 0.05), 0) : null)))
    counts.push(DEV.map((_, j) => (j < known ? Math.round((ultimate[i] / 14_000) * Math.min(1, 0.7 + j * 0.06)) : null)))
  })

  // Ledger first: the claim-level table everything else summarizes.
  const ledger = b.sheet('Ledger')
  const lobs = ['Commercial Auto', 'General Liability', 'Workers Comp']
  const rows: Value[][] = range(300).map((i) => {
    const ay = AYS[Math.floor(r() * 10)]
    const paidAmt = round(5000 + r() * 90_000, 2)
    return [`CLM-${String(100001 + i)}`, ay, lobs[Math.floor(r() * 3)], 45_000 + Math.floor(r() * 3600), paidAmt, round(r() * 60_000, 2), null, null]
  })
  ledger.table({
    name: 'ClaimsLedger',
    topLeft: 'A1',
    columns: ['ClaimID', 'AccidentYear', 'LOB', 'ReportDate', 'PaidToDate', 'CaseReserve', 'Incurred', 'Status'],
    rows,
    styles: ['text', 'text', 'text', 'date', 'money', 'money', 'money', 'text'],
    calculated: {
      Incurred: '=ClaimsLedger[[#This Row],[PaidToDate]]+ClaimsLedger[[#This Row],[CaseReserve]]',
      Status: '=IF(ClaimsLedger[[#This Row],[CaseReserve]]=0,"Closed","Open")',
    },
  })
  ledger.width('A', 14).width('C', 20)

  triangleSheet(b, 'Paid Triangle', paid, 'Cumulative paid losses by accident year and development age (months)')
  triangleSheet(b, 'Incurred Triangle', incurred, 'Cumulative case-incurred losses')
  triangleSheet(b, 'Claim Counts', counts, 'Cumulative reported claim counts')

  const ex = b.sheet('Exposure')
  title(ex, 'Earned exposure by accident year')
  ex.row('A4', ['Accident Year', 'Earned Premium', 'Vehicle Years', 'Ledger Claims', 'Ledger Incurred', 'Ledger LR', 'Open Claims'], 'bold')
  AYS.forEach((ay, i) => {
    const row = 5 + i
    ex.set(`A${row}`, ay)
    ex.set(`B${row}`, premium[i], 'money')
    ex.set(`C${row}`, Math.round(premium[i] / 1450))
    ex.set(`D${row}`, `=COUNTIFS(Ledger!B:B,A${row})`)
    ex.set(`E${row}`, `=SUMIFS(ClaimsLedger[Incurred],ClaimsLedger[AccidentYear],A${row})`, 'money')
    ex.set(`F${row}`, `=IFERROR(E${row}/B${row},0)`, 'pct')
    ex.set(`G${row}`, `=COUNTIFS(ClaimsLedger[AccidentYear],A${row},ClaimsLedger[Status],"Open")`)
  })
  ex.set('A15', 'Total', 'bold')
  ex.fill('B15:E15', '=SUM(B5:B14)', 'money')

  b.name('EarnedPremium', 'Exposure!$B$5:$B$14')
  b.name('PaidTri', "'Paid Triangle'!$C$5:$L$14", { comment: 'Cumulative paid, AY x dev' })
  b.name('IncTri', "'Incurred Triangle'!$C$5:$L$14")
  b.name('LedgerAY', 'OFFSET(Ledger!$B$2,0,0,COUNTA(Ledger!$A:$A)-1,1)', { comment: 'Dynamic range: grows with the ledger' })
  b.name('ValYear', '2025')
  return b
}

function makeReservingAssumptions(): Book {
  const r = rng(12)
  const b = new Book(ASSUMP)
  const c = b.sheet('Control')
  title(c, 'Reserving control panel')
  c.column('A3', ['Valuation date', 'Company', 'Line of business', 'Scenario', 'Apply discounting', 'Currency', 'Selected tail (workbook)'])
  c.set('B3', 46022, 'date')
  c.set('B4', 'Northwind Mutual (illustrative)')
  c.set('B5', 'Commercial Auto')
  c.set('B6', 'Base')
  c.set('B7', true)
  c.set('B8', 'USD')
  c.set('B9', '=Tail', 'factor')

  const elr = b.sheet('ELR')
  title(elr, 'A priori expected loss ratios')
  elr.row('A4', ['Accident Year', 'Initial ELR', 'Source', 'Trended ELR'], 'bold')
  AYS.forEach((ay, i) => {
    elr.row(`A${5 + i}`, [ay, round(0.64 + r() * 0.08, 3), i < 6 ? 'Pricing study 2021' : 'Plan 2024'])
    elr.set(`D${5 + i}`, `=B${5 + i}*(1+Trend)^(ValYearA-A${5 + i})`, 'pct')
  })
  elr.set('F2', 'Tail used here (sheet scope):')
  elr.set('G2', '=Tail', 'factor')

  const tail = b.sheet('Tail Factors')
  title(tail, 'Tail factors by line of business')
  tail.table({
    name: 'TailFactors',
    topLeft: 'A4',
    columns: ['LOB', 'Paid Tail', 'Incurred Tail', 'Source'],
    rows: [
      ['Commercial Auto', 1.012, 1.004, 'Industry benchmark'],
      ['General Liability', 1.045, 1.015, 'Curve fit (inverse power)'],
      ['Workers Comp', 1.085, 1.03, 'Industry benchmark'],
      ['Property', 1.0, 1.0, 'Short tail'],
    ],
    styles: ['text', 'factor', 'factor', 'text'],
  })

  const dc = b.sheet('Discount Curve')
  title(dc, 'Spot rates and payout pattern')
  dc.row('A4', ['Year', 'Base', 'Up 100bp', 'Down 100bp', 'Selected', 'Payout %'], 'bold')
  const payout = [0.32, 0.22, 0.15, 0.1, 0.07, 0.05, 0.035, 0.025, 0.015, 0.01]
  range(10).forEach((i) => {
    const row = 5 + i
    dc.set(`A${row}`, i + 1)
    dc.set(`B${row}`, round(0.038 + i * 0.0012, 4), 'pct')
    dc.set(`C${row}`, `=B${row}+0.01`, 'pct')
    dc.set(`D${row}`, `=MAX(B${row}-0.01,0)`, 'pct')
    dc.set(`E${row}`, `=INDEX(B${row}:D${row},MATCH(Scenario,$B$4:$D$4,0))`, 'pct')
    dc.set(`F${row}`, payout[i], 'pct')
  })
  dc.set('F15', '=SUM(F5:F14)', 'pct')

  const sel = b.sheet('LDF Selections')
  title(sel, 'Actuary LDF overrides (blank = use volume-weighted average)')
  sel.row('C4', DEV.slice(0, 9).map((d, i) => `${d}-${DEV[i + 1]}`), 'bold')
  sel.set('A5', 'Paid').set('A6', 'Incurred')
  sel.set('J5', 1.006, 'factor').set('K5', 1.003, 'factor').set('K6', 1.0, 'factor')
  sel.set('L4', 'Tail', 'bold')
  sel.set('L5', '=Tail', 'factor')

  b.name('ValDate', 'Control!$B$3')
  b.name('Scenario', 'Control!$B$6')
  b.name('DiscountFlag', 'Control!$B$7')
  b.name('Trend', '0.035', { comment: 'Annual loss-ratio trend (constant name)' })
  b.name('ValYearA', 'YEAR(Control!$B$3)')
  b.name('SpotCurve', "'Discount Curve'!$E$5:$E$14")
  b.name('ELR_Table', 'ELR!$A$5:$D$14')
  // Same name three times: workbook scope plus two sheet scopes (B3).
  b.name('Tail', "'Tail Factors'!$B$7")
  b.name('Tail', "'Tail Factors'!$B$5", { scope: 'LDF Selections' })
  b.name('Tail', "'Tail Factors'!$C$5", { scope: 'ELR' })
  return b
}

function makeReservingModel(): Book {
  const b = new Book(RESERVING)

  for (const [sheet, src] of [['Paid Data', 'Paid Triangle'], ['Incurred Data', 'Incurred Triangle']] as const) {
    const s = b.sheet(sheet)
    title(s, sheet, `Linked from ${CLAIMS}`)
    s.row('A4', ['Accident Year', '', ...DEV.map(String)], 'bold')
    s.column('A5', AYS)
    s.fill('C5:L14', `=IF(${ext(CLAIMS, src, 'C5')}="","",${ext(CLAIMS, src, 'C5')})`, 'money')
  }

  for (const [sheet, data, selRow] of [['Paid ATA', 'Paid Data', 5], ['Incurred ATA', 'Incurred Data', 6]] as const) {
    const s = b.sheet(sheet)
    title(s, `${sheet} factors`)
    s.row('C4', DEV.slice(0, 9).map((d, i) => `${d}-${DEV[i + 1]}`), 'bold')
    s.column('A5', AYS.slice(0, 9))
    s.fill('C5:K13', `=IF(${R(data, 'D5')}="","",${R(data, 'D5')}/${R(data, 'C5')})`, 'factor')
    s.set('A16', 'Simple average').set('A17', 'Volume weighted').set('A18', 'Latest 3 years').set('A20', 'Selected', 'bold')
    s.fill('C16:K16', '=IFERROR(AVERAGE(C5:C13),1)', 'factor')
    s.fill(
      'C17:K17',
      `=IFERROR(SUMPRODUCT(--(${R(data, 'D$5:D$14')}<>""),${R(data, 'D$5:D$14')})/SUMPRODUCT(--(${R(data, 'D$5:D$14')}<>""),${R(data, 'C$5:C$14')}),1)`,
      'factor',
    )
    s.fill('C18:K18', '=IFERROR(AVERAGE(OFFSET(C$5,COUNT(C$5:C$13)-3,0,3,1)),C16)', 'factor')
    s.fill('C20:K20', `=IF(ISNUMBER(${ext(ASSUMP, 'LDF Selections', `C$${selRow}`)}),${ext(ASSUMP, 'LDF Selections', `C$${selRow}`)},C17)`, 'factor')
  }

  const cdf = b.sheet('CDFs')
  title(cdf, 'Selected development and cumulative factors')
  cdf.row('C4', [...DEV.slice(0, 9).map((d, i) => `${d}-${DEV[i + 1]}`), 'Tail'], 'bold')
  cdf.set('A5', 'Paid LDF').set('A6', 'Paid CDF', 'bold').set('A8', 'Incurred LDF').set('A9', 'Incurred CDF', 'bold')
  cdf.fill('C5:K5', "='Paid ATA'!C20", 'factor')
  cdf.fill('C8:K8', "='Incurred ATA'!C20", 'factor')
  const tailCol = (col: string) =>
    `=_xlfn.XLOOKUP(LOB,${ext(ASSUMP, 'Tail Factors', '$A$5:$A$8')},${ext(ASSUMP, 'Tail Factors', `$${col}$5:$${col}$8`)},1)`
  cdf.set('L5', tailCol('B'), 'factor').set('L8', tailCol('C'), 'factor')
  cdf.set('L6', '=L5', 'factor').set('L9', '=L8', 'factor')
  cdf.fill('C6:K6', '=C5*D6', 'factor')
  cdf.fill('C9:K9', '=C8*D9', 'factor')

  const cl = b.sheet('Chain Ladder')
  title(cl, 'Chain ladder ultimates')
  cl.row('A4', ['Accident Year', 'Paid to Date', 'Age', 'Paid CDF', 'Paid Ultimate', 'Incurred to Date', 'Incurred CDF', 'Incurred Ultimate'], 'bold')
  cl.column('A5', AYS)
  cl.fill('B5:B14', `=LOOKUP(2,1/(${R('Paid Data', 'C5:L5')}<>""),${R('Paid Data', 'C5:L5')})`, 'money')
  cl.fill('C5:C14', '=(ValYear-A5+1)*12')
  cl.fill('D5:D14', '=INDEX(CDFs!$C$6:$L$6,1,ValYear-A5+1)', 'factor')
  cl.fill('E5:E14', '=B5*D5', 'money')
  cl.fill('F5:F14', `=LOOKUP(2,1/(${R('Incurred Data', 'C5:L5')}<>""),${R('Incurred Data', 'C5:L5')})`, 'money')
  cl.fill('G5:G14', '=INDEX(CDFs!$C$9:$L$9,1,ValYear-A5+1)', 'factor')
  cl.fill('H5:H14', '=F5*G5', 'money')
  cl.set('A15', 'Total', 'bold')
  for (const c of 'BEFH') cl.set(`${c}15`, `=SUM(${c}5:${c}14)`, 'money')

  const bf = b.sheet('BF')
  title(bf, 'Bornhuetter-Ferguson')
  bf.row('A4', ['Accident Year', 'Earned Premium', 'A Priori ELR', 'Expected Loss', '% Unreported', 'BF IBNR', 'BF Ultimate'], 'bold')
  bf.column('A5', AYS)
  bf.fill('B5:B14', `=${ext(CLAIMS, 'Exposure', 'B5')}`, 'money')
  bf.fill('C5:C14', `=VLOOKUP(A5,${ext(ASSUMP, 'ELR', '$A$5:$D$14')},4,FALSE)`, 'pct')
  bf.fill('D5:D14', '=B5*C5', 'money')
  bf.fill('E5:E14', "=1-1/'Chain Ladder'!G5", 'pct')
  bf.fill('F5:F14', '=D5*E5', 'money')
  bf.fill('G5:G14', "='Chain Ladder'!F5+F5", 'money')

  const cc = b.sheet('Cape Cod')
  title(cc, 'Cape Cod (Stanard-Buhlmann)')
  cc.row('A4', ['Accident Year', 'Earned Premium', 'Used-up Premium', 'Incurred', 'Cape Cod IBNR', 'Cape Cod Ultimate'], 'bold')
  cc.column('A5', AYS)
  cc.fill('B5:B14', '=BF!B5', 'money')
  cc.fill('C5:C14', "=B5/'Chain Ladder'!G5", 'money')
  cc.fill('D5:D14', "='Chain Ladder'!F5", 'money')
  cc.fill('E5:E14', '=CapeCodELR*B5*BF!E5', 'money')
  cc.fill('F5:F14', '=D5+E5', 'money')
  cc.set('A16', 'Cape Cod ELR', 'bold').set('B16', '=SUM(D5:D14)/SUM(C5:C14)', 'pct')

  const su = b.sheet('Selected Ultimates')
  title(su, 'Method selection')
  su.set('K3', 'Chain Ladder')
  su.row('A4', ['Accident Year', '', 'CL Paid', 'CL Incurred', 'BF', 'Cape Cod', 'Method', 'Selected', 'Check (CHOOSE)', 'Paid CL via INDIRECT', 'Sheet for INDIRECT'], 'bold')
  su.column('A5', AYS)
  su.fill('C5:C14', "='Chain Ladder'!E5", 'money')
  su.fill('D5:D14', "='Chain Ladder'!H5", 'money')
  su.fill('E5:E14', '=BF!G5', 'money')
  su.fill('F5:F14', "='Cape Cod'!F5", 'money')
  su.column('G5', AYS.map((ay) => (ay <= 2019 ? 'CL Incurred' : ay <= 2023 ? 'Cape Cod' : 'BF')))
  su.fill('H5:H14', '=INDEX(C5:F5,MATCH(G5,$C$4:$F$4,0))', 'money')
  su.fill('I5:I14', '=CHOOSE(MATCH(G5,{"CL Paid","CL Incurred","BF","Cape Cod"},0),C5,D5,E5,F5)-H5', 'money')
  su.fill('J5:J14', `=INDIRECT("'"&$K$3&"'!E"&ROW())`, 'money')

  const ibnr = b.sheet('IBNR Summary')
  title(ibnr, 'Reserve summary', 'All amounts in USD')
  ibnr.row('A4', ['Accident Year', 'Selected Ultimate', 'Paid to Date', 'Case Reserve', 'IBNR', 'Total Reserve'], 'bold')
  ibnr.column('A5', AYS)
  ibnr.fill('B5:B14', '=INDEX(SelectedUlt,ROW()-4)', 'money')
  ibnr.fill('C5:C14', "='Chain Ladder'!B5", 'money')
  ibnr.fill('D5:D14', "='Chain Ladder'!F5-C5", 'money')
  ibnr.fill('E5:E14', '=B5-C5-D5', 'money')
  ibnr.fill('F5:F14', '=D5+E5', 'money')
  ibnr.set('A15', 'Total', 'bold')
  ibnr.fill('B15:F15', '=SUM(B5:B14)', 'money')

  const disc = b.sheet('Discounting')
  title(disc, 'Discounted reserves')
  disc.row('A4', ['', 'Year', 'Payout %', 'Spot Rate', 'Discount Factor', 'Reserve Cash Flow', 'Present Value'], 'bold')
  disc.column('B5', range(10, 1))
  disc.fill('C5:C14', `=INDEX(${ext(ASSUMP, 'Discount Curve', '$F$5:$F$14')},B5)`, 'pct')
  disc.fill('D5:D14', `=INDEX(${ext(ASSUMP, 'Discount Curve', '$E$5:$E$14')},B5)`, 'pct')
  disc.fill('E5:E14', '=(1+D5)^-(B5-0.5)', 'factor')
  disc.fill('F5:F14', '=TotalReserve*C5', 'money')
  disc.fill('G5:G14', '=F5*E5', 'money')
  disc.set('A16', 'Booked reserve', 'bold')
  disc.set('G16', `=IF(${'[' + ASSUMP + ']'}!DiscountFlag,SUM(G5:G14),TotalReserve)`, 'money')

  const chk = b.sheet('Checks')
  title(chk, 'Model checks')
  chk.column('A4', ['IBNR ties to summary', 'Paid data ties to source', 'Factors below 1.000', 'All checks'])
  chk.set('B4', "=ROUND(SUM('IBNR Summary'!E5:E14)-TotalIBNR,2)=0")
  chk.set('B5', `=ROUND(SUM('Paid Data'!C5:L14)-SUM(${ext(CLAIMS, 'Paid Triangle', 'C5:L14')}),0)=0`)
  chk.set('B6', "=COUNTIF('Paid ATA'!C5:K13,\"<1\")")
  chk.set('B7', '=IF(AND(B4,B5),"OK","CHECK")')

  const scratch = b.sheet('_Calc')
  scratch.hidden = 2
  scratch.set('A1', 'Scratch (very hidden)')
  scratch.set('B2', "=SUMPRODUCT('Chain Ladder'!E5:E14,BF!C5:C14)/SUM('Chain Ladder'!E5:E14)", 'pct')

  b.name('LOB', ext(ASSUMP, 'Control', '$B$5'), { comment: 'Points at another workbook' })
  b.name('ValYear', `YEAR(${ext(ASSUMP, 'Control', '$B$3')})`)
  b.name('CapeCodELR', "'Cape Cod'!$B$16")
  b.name('SelectedUlt', "'Selected Ultimates'!$H$5:$H$14")
  b.name('TotalIBNR', "'IBNR Summary'!$E$15")
  b.name('TotalReserve', "'IBNR Summary'!$F$15")
  b.name('PaidCDF', 'CDFs!$C$6:$L$6')
  return b
}

function makeBoardExhibits(): Book {
  const b = new Book('Board-Exhibits.xlsx')
  const e1 = b.sheet('Exhibit 1 - Summary')
  title(e1, 'Exhibit 1: Loss reserve summary')
  e1.set('A3', 'Valuation date').set('B3', `=${ext(ASSUMP, 'Control', 'B3')}`, 'date')
  e1.row('A4', ['Accident Year', 'Selected Ultimate', 'Paid to Date', 'Case Reserve', 'IBNR', 'Total Reserve'], 'bold')
  e1.column('A5', AYS)
  e1.fill('B5:F14', `=${ext(RESERVING, 'IBNR Summary', 'B5')}`, 'money')
  e1.set('A16', 'Total IBNR').set('B16', `=[${RESERVING}]!TotalIBNR`, 'money')
  e1.set('A17', 'Discounted reserve').set('B17', `=${ext(RESERVING, 'Discounting', 'G16')}`, 'money')

  const e2 = b.sheet('Exhibit 2 - Methods')
  title(e2, 'Exhibit 2: Ultimates by method')
  e2.row('A4', ['Accident Year', '', 'CL Paid', 'CL Incurred', 'BF', 'Cape Cod', 'Method', 'Selected'], 'bold')
  e2.column('A5', AYS)
  e2.fill('C5:H14', `=${ext(RESERVING, 'Selected Ultimates', 'C5')}`, 'money')

  const e3 = b.sheet('Exhibit 3 - Paid Triangle')
  title(e3, 'Exhibit 3: Paid development')
  e3.row('A4', ['Accident Year', '', ...DEV.map(String)], 'bold')
  e3.column('A5', AYS)
  e3.fill('C5:L14', `=IF(${ext(CLAIMS, 'Paid Triangle', 'C5')}="","",${ext(CLAIMS, 'Paid Triangle', 'C5')})`, 'money')

  const notes = b.sheet('Notes')
  notes.column('A1', [
    'Notes to the exhibits',
    'Amounts are illustrative and generated for software testing.',
    'Selected method by accident year is set on Reserving-Model.xlsx, Selected Ultimates.',
  ])
  return b
}

// ═════════════════════════════════════════════════════════════════════════════
// 2. Term life pricing (life-pricing/)
// ═════════════════════════════════════════════════════════════════════════════

const MORT = 'Mortality-Tables.xlsx'
const LAPSE = 'Lapse-Expense.xlsx'

function makeMortality(): Book {
  const b = new Book(MORT)
  const ages = range(83, 18) // 18..100, rows 5..87
  for (const [sheet, a, g] of [['Male NS', 0.00022, 0.088], ['Female NS', 0.00014, 0.09]] as const) {
    const s = b.sheet(sheet)
    title(s, `${sheet} select-and-ultimate base rates (illustrative Gompertz-Makeham)`)
    s.row('A4', ['Age', 'qx', 'Ultimate qx'], 'bold')
    ages.forEach((age, i) => {
      const q = Math.min(1, 0.0004 + a * Math.exp(g * (age - 18)))
      s.set(`A${5 + i}`, age)
      s.set(`B${5 + i}`, round(q, 6), 'factor')
      s.set(`C${5 + i}`, `=MIN(1,B${5 + i}*1.03)`, 'factor')
    })
    s.set('B88', 1, 'factor')
  }
  const imp = b.sheet('Improvement')
  title(imp, 'Annual mortality improvement by age band')
  imp.row('A4', ['From Age', 'To Age', 'Male', 'Female'], 'bold')
  ;[[18, 39, 0.012, 0.01], [40, 59, 0.015, 0.012], [60, 79, 0.011, 0.01], [80, 100, 0.006, 0.005]].forEach((r, i) =>
    imp.row(`A${5 + i}`, r),
  )
  const sf = b.sheet('Select Factors')
  title(sf, 'Select factors by policy duration (underwriting wear-off)')
  sf.table({
    name: 'SelectFactors',
    topLeft: 'A4',
    columns: ['Duration', 'Preferred', 'Standard'],
    rows: range(15, 1).map((d) => [d, round(Math.min(1, 0.55 + d * 0.03), 3), round(Math.min(1, 0.7 + d * 0.02), 3)]),
    styles: ['text', 'factor', 'factor'],
  })
  b.name('Ages', "'Male NS'!$A$5:$A$87")
  b.name('QxMale', "'Male NS'!$B$5:$B$87")
  b.name('QxFemale', "'Female NS'!$B$5:$B$87")
  b.name('ImprovementTable', 'Improvement!$A$5:$D$8')
  return b
}

function makeLapseExpense(): Book {
  const b = new Book(LAPSE)
  const l = b.sheet('Lapse')
  title(l, 'Lapse rates by policy year')
  l.row('A4', ['Policy Year', 'Lapse Rate', 'Shock Lapse at Term End'], 'bold')
  range(30, 1).forEach((y, i) => {
    l.row(`A${5 + i}`, [y, round(y === 1 ? 0.08 : y <= 5 ? 0.06 - y * 0.004 : y === 21 ? 0.6 : 0.03, 3)])
  })
  l.set('C25', '=B25', 'pct')
  const e = b.sheet('Expenses')
  title(e, 'Unit expense assumptions')
  e.column('A5', ['Per policy (annual)', '% of premium', 'Expense inflation', 'Acquisition per policy', 'Per 1000 face'])
  e.column('B5', [75, 0.025, 0.025, 350, 0.12])
  const c = b.sheet('Commission')
  title(c, 'Agent commission scale')
  c.table({
    name: 'CommissionScale',
    topLeft: 'A4',
    columns: ['Year', 'Rate'],
    rows: range(10, 1).map((y) => [y, y === 1 ? 0.9 : y <= 5 ? 0.05 : 0.02]),
    styles: ['text', 'pct'],
  })
  b.name('ExpenseInflation', 'Expenses!$B$7')
  b.name('PerPolicyExpense', 'Expenses!$B$5')
  return b
}

function makeTermPricing(): Book {
  const b = new Book('Term-Pricing.xlsx')
  const inp = b.sheet('Inputs')
  title(inp, '20-year level term: pricing inputs')
  const inputs: [string, string | number, string][] = [
    ['Issue age', 35, 'IssueAge'],
    ['Gender (M/F)', 'M', 'Gender'],
    ['Term (years)', 20, 'Term'],
    ['Face amount', 500_000, 'Face'],
    ['Premium per 1000', 0.92, 'PremRate'],
    ['Valuation interest', 0.035, 'ValInterest'],
    ['Earned rate', 0.045, 'EarnedRate'],
    ['Hurdle rate', 0.1, 'HurdleRate'],
    ['Tax rate', 0.21, 'TaxRate'],
    ['Underwriting class', 'Preferred', 'UWClass'],
  ]
  inputs.forEach(([label, v, name], i) => {
    inp.set(`A${4 + i}`, label).set(`B${4 + i}`, v)
    b.name(name, `Inputs!$B$${4 + i}`)
  })

  const years = range(30, 1) // rows 6..35
  const d = b.sheet('Decrements')
  title(d, 'Decrement table')
  d.row('A5', ['Policy Year', 'Attained Age', 'Base qx', 'Improvement', 'Select Factor', 'Final qx', 'Lapse', 'In Force (BOY)', 'Deaths', 'Lapses'], 'bold')
  d.column('A6', years)
  d.fill('B6:B35', '=IssueAge+A6-1')
  d.fill(
    'C6:C35',
    `=IF(Gender="M",INDEX(${ext(MORT, 'Male NS', '$B$5:$B$87')},B6-17),INDEX(${ext(MORT, 'Female NS', '$B$5:$B$87')},B6-17))`,
    'factor',
  )
  d.fill(
    'D6:D35',
    `=(1-LOOKUP(B6,${ext(MORT, 'Improvement', '$A$5:$A$8')},IF(Gender="M",${ext(MORT, 'Improvement', '$C$5:$C$8')},${ext(MORT, 'Improvement', '$D$5:$D$8')})))^(A6-1)`,
    'factor',
  )
  d.fill(
    'E6:E35',
    `=IFERROR(INDEX(${ext(MORT, 'Select Factors', '$B$5:$C$19')},A6,MATCH(UWClass,${ext(MORT, 'Select Factors', '$B$4:$C$4')},0)),1)`,
    'factor',
  )
  d.fill('F6:F35', '=MIN(1,C6*D6*E6)', 'factor')
  d.fill('G6:G35', `=IF(A6>Term,0,INDEX(${ext(LAPSE, 'Lapse', '$B$5:$B$34')},A6))`, 'pct')
  d.set('H6', 1, 'factor')
  d.fill('H7:H35', '=H6-I6-J6', 'factor')
  d.fill('I6:I35', '=H6*F6', 'factor')
  d.fill('J6:J35', '=(H6-I6)*G6', 'factor')

  const cf = b.sheet('Cash Flows')
  title(cf, 'Projected cash flows per policy issued')
  cf.row('A5', ['Policy Year', '', 'Premium', 'Death Claims', 'Expenses', 'Commission', 'Net Cash Flow'], 'bold')
  cf.column('A6', years)
  cf.fill('C6:C35', '=IF(A6>Term,0,Face/1000*PremRate*12*Decrements!H6)', 'money')
  cf.fill('D6:D35', '=IF(A6>Term,0,Face*Decrements!I6)', 'money')
  cf.fill(
    'E6:E35',
    `=IF(A6>Term,0,Decrements!H6*(PerPolicy*(1+${ext(LAPSE, 'Expenses', '$B$7')})^(A6-1)+C6*${ext(LAPSE, 'Expenses', '$B$6')})+IF(A6=1,${ext(LAPSE, 'Expenses', '$B$8')},0))`,
    'money',
  )
  cf.fill(
    'F6:F35',
    `=C6*IFERROR(_xlfn.XLOOKUP(A6,${ext(LAPSE, 'Commission', '$A$5:$A$14')},${ext(LAPSE, 'Commission', '$B$5:$B$14')}),0)`,
    'money',
  )
  cf.fill('G6:G35', '=C6-D6-E6-F6', 'money')
  cf.set('A37', 'PV at hurdle', 'bold')
  cf.fill('C37:G37', '=NPV(HurdleRate,C6:C35)', 'money')

  const res = b.sheet('Reserves')
  title(res, 'Net premium reserve (prospective, per policy issued)')
  res.row('A5', ['Policy Year', 'PV Factor', 'Reserve EOY'], 'bold')
  res.column('A6', years)
  res.fill('B6:B35', '=PV_Factor(ValInterest,A6)', 'factor')
  res.fill(
    'C6:C35',
    "=IF(A6>=Term,0,SUMPRODUCT('Cash Flows'!D7:D$36-'Cash Flows'!C7:C$36,B7:B$36)/B6)",
    'money',
  )

  const pt = b.sheet('Profit Test')
  title(pt, 'Profit test')
  pt.row('A5', ['Policy Year', 'Net Cash Flow', 'Increase in Reserve', 'Investment Income', 'Pre-tax Profit', 'Tax', 'Distributable Earnings'], 'bold')
  pt.column('A6', years)
  pt.fill('B6:B35', "='Cash Flows'!G6", 'money')
  pt.set('C6', '=Reserves!C6', 'money')
  pt.fill('C7:C35', '=Reserves!C7-Reserves!C6', 'money')
  pt.set('D6', "=('Cash Flows'!C6-'Cash Flows'!E6-'Cash Flows'!F6)*EarnedRate", 'money')
  pt.fill('D7:D35', "=(Reserves!C6+'Cash Flows'!C7-'Cash Flows'!E7-'Cash Flows'!F7)*EarnedRate", 'money')
  pt.fill('E6:E35', '=B6-C6+D6', 'money')
  pt.fill('F6:F35', '=MAX(0,E6*TaxRate)', 'money')
  pt.fill('G6:G35', '=E6-F6', 'money')
  pt.set('A37', 'PV distributable earnings', 'bold').set('G37', '=NPV(HurdleRate,G6:G35)', 'money')
  pt.set('A38', 'IRR', 'bold').set('G38', '=IFERROR(IRR(G6:G35),"n/a")', 'pct')
  pt.set('A39', 'Profit margin', 'bold').set('G39', "=G37/'Cash Flows'!C37", 'pct')
  pt.set('A40', 'Breakeven year', 'bold').set('G40', '=IFERROR(MATCH(TRUE,INDEX(SUBTOTAL(9,OFFSET(G6,0,0,ROW(G6:G35)-ROW(G6)+1))>0,0),0),"never")')

  const sens = b.sheet('Sensitivities')
  title(sens, 'Sensitivities')
  sens.row('A4', ['Scenario', 'Shock', 'Profit Margin'], 'bold')
  ;[['Base', 0], ['Mortality +10%', 0.1], ['Lapse -20%', -0.2], ['Expenses +10%', 0.1], ['Interest -50bp', -0.005]].forEach(([n, v], i) => {
    sens.row(`A${5 + i}`, [n, v])
    sens.set(`C${5 + i}`, `=_xlfn.LET(_xlpm.base,'Profit Test'!$G$39,_xlpm.shock,B${5 + i},_xlpm.base*(1-_xlpm.shock))`, 'pct')
  })
  sens.set('A12', 'In-force years (spill)', 'bold')
  sens.array('B12:B41', '=_xlfn._xlws.FILTER(Decrements!A6:A35,Decrements!A6:A35<=Term)')
  sens.set('C12', '=ROWS(_xlfn.ANCHORARRAY(B12))')

  b.name('PerPolicy', ext(LAPSE, 'Expenses', '$B$5'))
  b.name('PV_Factor', '_xlfn.LAMBDA(_xlpm.rate,_xlpm.t,(1+_xlpm.rate)^-_xlpm.t)', { comment: 'LAMBDA: discount factor' })
  b.name('Results', "'Profit Test'!$G$37:$G$40")
  return b
}

// ═════════════════════════════════════════════════════════════════════════════
// 3. Three-statement model with DCF (three-statement/)
// ═════════════════════════════════════════════════════════════════════════════

const DRIVERS = 'Drivers.xlsx'
const OPMODEL = 'Operating-Model.xlsx'
const DCF = 'DCF-Valuation.xlsx'
const PACK = 'Board-Pack.xlsx'
const YEARS = ['FY2024A', 'FY2025A', 'FY2026E', 'FY2027E', 'FY2028E', 'FY2029E', 'FY2030E'] // C..I

function yearHeader(s: Sheet, row = 4): void {
  s.row(`C${row}`, YEARS, 'bold')
}

function makeDrivers(): Book {
  const b = new Book(DRIVERS)
  const m = b.sheet('Macro')
  title(m, 'Macro assumptions')
  yearHeader(m)
  m.set('A5', 'CPI inflation').row('C5', [0.031, 0.027, 0.024, 0.022, 0.021, 0.02, 0.02], 'pct')
  m.set('A6', 'SOFR').row('C6', [0.052, 0.043, 0.036, 0.034, 0.033, 0.033, 0.033], 'pct')
  m.set('A7', 'EUR/USD').row('C7', [1.08, 1.1, 1.11, 1.12, 1.12, 1.12, 1.12])

  const rd = b.sheet('Revenue Drivers')
  title(rd, 'Revenue drivers by segment')
  yearHeader(rd)
  rd.set('B5', 'Growth', 'bold')
  const lines: [number, string, number | null, number, number][] = [
    [6, 'Hardware units', 0.06, 41_000, 43_500],
    [7, 'Hardware ASP', null, 1_150, 1_180],
    [9, 'Software subscribers', 0.14, 88_000, 102_000],
    [10, 'Monthly ARPU', null, 39, 41],
    [12, 'Services hours', 0.04, 210_000, 221_000],
    [13, 'Bill rate', null, 165, 172],
  ]
  for (const [row, label, g, a24, a25] of lines) {
    rd.set(`A${row}`, label).set(`C${row}`, a24).set(`D${row}`, a25)
    if (g !== null) {
      rd.set(`B${row}`, g, 'pct')
      rd.fill(`E${row}:I${row}`, `=D${row}*(1+$B${row})`)
    } else {
      rd.fill(`E${row}:I${row}`, `=D${row}*(1+Macro!E$5)`, 'money')
    }
  }

  const cd = b.sheet('Cost Drivers')
  title(cd, 'Cost drivers')
  yearHeader(cd)
  ;[[6, 'Hardware COGS %', 0.62], [7, 'Software COGS %', 0.18], [8, 'Services COGS %', 0.55], [10, 'S&M % revenue', 0.16], [11, 'R&D % revenue', 0.12]].forEach(
    ([row, label, v]) => {
      cd.set(`A${row}`, label as string)
      cd.row(`C${row}`, YEARS.map(() => v as number), 'pct')
    },
  )
  cd.set('A12', 'G&A ($)').row('C12', [38_000_000, 40_500_000], 'money')
  cd.fill('E12:I12', '=D12*(1+Macro!E$5)', 'money')

  const cx = b.sheet('Capex Plan')
  title(cx, 'Capital expenditure plan')
  yearHeader(cx)
  cx.set('A6', 'Maintenance capex').row('C6', [9e6, 9.5e6, 10e6, 10.4e6, 10.8e6, 11.2e6, 11.6e6], 'money')
  cx.set('A7', 'Growth capex').row('C7', [4e6, 6e6, 12e6, 8e6, 5e6, 4e6, 4e6], 'money')
  cx.set('A8', 'Total capex', 'bold')
  cx.fill('C8:I8', '=C6+C7', 'money')
  cx.set('A10', 'Useful life (years)').set('B10', 7)

  const f = b.sheet('Financing')
  title(f, 'Financing and working capital')
  const fin: [string, number, string][] = [
    ['Tax rate', 0.25, 'TaxRate'],
    ['Minimum cash', 15_000_000, 'MinCash'],
    ['Revolver spread over SOFR', 0.0225, 'RevolverSpread'],
    ['Term loan rate', 0.068, 'TermLoanRate'],
    ['DSO (days)', 52, 'DSO'],
    ['DIO (days)', 71, 'DIO'],
    ['DPO (days)', 48, 'DPO'],
    ['Dividend payout', 0.25, 'PayoutRatio'],
    ['Shares outstanding (m)', 42.5, 'SharesOut'],
  ]
  fin.forEach(([label, v, name], i) => {
    f.set(`A${4 + i}`, label).set(`B${4 + i}`, v)
    b.name(name, `Financing!$B$${4 + i}`)
  })
  f.set('A15', 'Term loan amortization', 'bold')
  yearHeader(f, 14)
  f.row('C15', [0, 0, 5e6, 5e6, 7.5e6, 7.5e6, 10e6], 'money')
  b.name('UsefulLife', "'Capex Plan'!$B$10")
  return b
}

function makeOperatingModel(): Book {
  const b = new Book(OPMODEL)
  const F = (sheet: string, cell: string) => ext(DRIVERS, sheet, cell)

  const cover = b.sheet('Cover')
  title(cover, 'Operating model', 'Three-statement model, FY2024A to FY2030E')
  cover.set('A3', 'Board pack version').set('B3', `=${ext(PACK, 'KPIs', 'B2')}`)
  cover.set('A5', 'Balance check').set('B5', '=IF(Checks!B9,"Balanced","ERROR")')
  cover.set('A7', 'Circularity switch (1 = on)').set('B7', 1)

  const rb = b.sheet('Revenue Build')
  title(rb, 'Revenue build')
  rb.fill('C4:I4', `=${F('Macro', 'C4')}`, 'bold')
  const rev: [number, string, string][] = [
    [6, 'Hardware units', `=${F('Revenue Drivers', 'C6')}`],
    [7, 'Hardware ASP', `=${F('Revenue Drivers', 'C7')}`],
    [8, 'Hardware revenue', '=C6*C7'],
    [10, 'Subscribers', `=${F('Revenue Drivers', 'C9')}`],
    [11, 'Monthly ARPU', `=${F('Revenue Drivers', 'C10')}`],
    [12, 'Software revenue', '=C10*C11*12'],
    [14, 'Services hours', `=${F('Revenue Drivers', 'C12')}`],
    [15, 'Bill rate', `=${F('Revenue Drivers', 'C13')}`],
    [16, 'Services revenue', '=C14*C15'],
    [18, 'Total revenue', '=C8+C12+C16'],
  ]
  for (const [row, label, f] of rev) {
    rb.set(`A${row}`, label, row === 18 ? 'bold' : 'text')
    rb.fill(`C${row}:I${row}`, f, 'money')
  }

  const cb = b.sheet('Cost Build')
  title(cb, 'Cost build')
  cb.fill('C4:I4', "='Revenue Build'!C4", 'bold')
  const costs: [number, string, string][] = [
    [6, 'Hardware COGS', `='Revenue Build'!C8*${F('Cost Drivers', 'C6')}`],
    [7, 'Software COGS', `='Revenue Build'!C12*${F('Cost Drivers', 'C7')}`],
    [8, 'Services COGS', `='Revenue Build'!C16*${F('Cost Drivers', 'C8')}`],
    [9, 'Total COGS', '=SUM(C6:C8)'],
    [11, 'Sales & marketing', `='Revenue Build'!C18*${F('Cost Drivers', 'C10')}`],
    [12, 'Research & development', `='Revenue Build'!C18*${F('Cost Drivers', 'C11')}`],
    [13, 'General & administrative', `=${F('Cost Drivers', 'C12')}`],
    [14, 'Total opex', '=SUM(C11:C13)'],
  ]
  for (const [row, label, f] of costs) {
    cb.set(`A${row}`, label)
    cb.fill(`C${row}:I${row}`, f, 'money')
  }

  const is = b.sheet('Income Statement')
  title(is, 'Income statement')
  is.fill('C4:I4', "='Revenue Build'!C4", 'bold')
  const isLines: [number, string, string, Style?][] = [
    [6, 'Revenue', "='Revenue Build'!C18"],
    [7, 'Cost of goods sold', "='Cost Build'!C9"],
    [8, 'Gross profit', '=C6-C7'],
    [9, 'Gross margin', '=IFERROR(C8/C6,0)', 'pct'],
    [10, 'Operating expenses', "='Cost Build'!C14"],
    [11, 'EBITDA', '=C8-C10'],
    [12, 'Depreciation', "='PP&E Schedule'!C8"],
    [13, 'EBIT', '=C11-C12'],
    [14, 'Interest expense', "='Debt Schedule'!C20"],
    [15, 'Pre-tax income', '=C13-C14'],
    [16, 'Income tax', '=MAX(0,C15*TaxRate)'],
    [17, 'Net income', '=C15-C16'],
  ]
  for (const [row, label, f, st] of isLines) {
    is.set(`A${row}`, label, [8, 11, 17].includes(row) ? 'bold' : 'text')
    is.fill(`C${row}:I${row}`, f, st ?? 'money')
  }

  const wc = b.sheet('Working Capital')
  title(wc, 'Net working capital')
  wc.fill('C4:I4', "='Revenue Build'!C4", 'bold')
  wc.set('A6', 'Accounts receivable').fill('C6:I6', "='Income Statement'!C6*DSO/365", 'money')
  wc.set('A7', 'Inventory').fill('C7:I7', "='Income Statement'!C7*DIO/365", 'money')
  wc.set('A8', 'Accounts payable').fill('C8:I8', "='Income Statement'!C7*DPO/365", 'money')
  wc.set('A9', 'Net working capital', 'bold').fill('C9:I9', '=C6+C7-C8', 'money')
  wc.set('A10', 'Increase in NWC').set('C10', 0, 'money').fill('D10:I10', '=D9-C9', 'money')

  const ppe = b.sheet('PP&E Schedule')
  title(ppe, 'PP&E roll-forward')
  ppe.fill('C4:I4', "='Revenue Build'!C4", 'bold')
  ppe.set('A6', 'Opening net PP&E').set('C6', 61_000_000, 'money').fill('D6:I6', '=C9', 'money')
  ppe.set('A7', 'Capex').fill('C7:I7', `=${F('Capex Plan', 'C8')}`, 'money')
  ppe.set('A8', 'Depreciation').fill('C8:I8', '=(C6+C7/2)/UsefulLife', 'money')
  ppe.set('A9', 'Closing net PP&E', 'bold').fill('C9:I9', '=C6+C7-C8', 'money')

  const debt = b.sheet('Debt Schedule')
  title(debt, 'Debt schedule')
  debt.fill('C4:I4', "='Revenue Build'!C4", 'bold')
  debt.set('A5', 'Term loan', 'bold')
  debt.set('A6', 'Opening').set('C6', 120_000_000, 'money').fill('D6:I6', '=C9', 'money')
  debt.set('A7', 'Mandatory repayment').fill('C7:I7', `=-MIN(C6,${F('Financing', 'C15')})`, 'money')
  debt.set('A9', 'Closing').fill('C9:I9', '=C6+C7', 'money')
  debt.set('A11', 'Revolver', 'bold')
  debt.set('A12', 'Opening').set('C12', 0, 'money').fill('D12:I12', '=C14', 'money')
  debt.set('A13', 'Draw / (repay)').fill('C13:I13', "=MAX(MinCash-'Cash Flow'!C16,-C12)", 'money')
  debt.set('A14', 'Closing').fill('C14:I14', '=C12+C13', 'money')
  debt.set('A18', 'Term loan rate').fill('C18:I18', '=TermLoanRate', 'pct')
  debt.set('A19', 'Revolver rate').fill('C19:I19', `=${F('Macro', 'C6')}+RevolverSpread`, 'pct')
  debt.set('A20', 'Interest expense', 'bold')
  debt.fill('C20:I20', '=IF(CircSwitch=1,AVERAGE(C6,C9)*C18+AVERAGE(C12,C14)*C19,C6*C18+C12*C19)', 'money')

  const eq = b.sheet("Shareholders' Equity")
  title(eq, "Shareholders' equity")
  eq.fill('C4:I4', "='Revenue Build'!C4", 'bold')
  eq.set('A6', 'Opening').set('C6', 95_000_000, 'money').fill('D6:I6', '=C9', 'money')
  eq.set('A7', 'Net income').fill('C7:I7', "='Income Statement'!C17", 'money')
  eq.set('A8', 'Dividends').fill('C8:I8', '=-MAX(0,C7*PayoutRatio)', 'money')
  eq.set('A9', 'Closing', 'bold').fill('C9:I9', '=C6+C7+C8', 'money')

  const bs = b.sheet('Balance Sheet')
  title(bs, 'Balance sheet')
  bs.fill('C4:I4', "='Revenue Build'!C4", 'bold')
  const bsl: [number, string, string][] = [
    [6, 'Cash', "='Cash Flow'!C19"],
    [7, 'Accounts receivable', "='Working Capital'!C6"],
    [8, 'Inventory', "='Working Capital'!C7"],
    [9, 'Net PP&E', "='PP&E Schedule'!C9"],
    [10, 'Goodwill', '=48000000'],
    [11, 'Total assets', '=SUM(C6:C10)'],
    [13, 'Accounts payable', "='Working Capital'!C8"],
    [14, 'Term loan', "='Debt Schedule'!C9"],
    [15, 'Revolver', "='Debt Schedule'!C14"],
    [16, "Shareholders' equity", "='Shareholders'' Equity'!C9"],
    [17, 'Other liabilities (plug for history)', '=C11-SUM(C13:C16)'],
    [18, 'Total liabilities & equity', '=SUM(C13:C17)'],
    [19, 'Check', '=ROUND(C11-C18,0)'],
  ]
  for (const [row, label, f] of bsl) {
    bs.set(`A${row}`, label, [11, 18].includes(row) ? 'bold' : 'text')
    bs.fill(`C${row}:I${row}`, f, 'money')
  }
  // From the first forecast year the plug is held flat, so the check really tests the model.
  bs.fill('E17:I17', '=D17', 'money')

  const cfs = b.sheet('Cash Flow')
  title(cfs, 'Cash flow statement')
  cfs.fill('C4:I4', "='Revenue Build'!C4", 'bold')
  const cfl: [number, string, string][] = [
    [6, 'Net income', "='Income Statement'!C17"],
    [7, 'Depreciation', "='Income Statement'!C12"],
    [8, 'Change in NWC', "=-'Working Capital'!C10"],
    [9, 'Cash from operations', '=SUM(C6:C8)'],
    [11, 'Capex', "=-'PP&E Schedule'!C7"],
    [12, 'Cash from investing', '=C11'],
    [13, 'Term loan repayment', "='Debt Schedule'!C7"],
    [14, 'Dividends', "='Shareholders'' Equity'!C8"],
    [16, 'Cash before revolver', '=C18+C9+C12+C13+C14'],
    [17, 'Revolver draw / (repay)', "='Debt Schedule'!C13"],
    [19, 'Ending cash', '=C16+C17'],
  ]
  for (const [row, label, f] of cfl) {
    cfs.set(`A${row}`, label, [9, 19].includes(row) ? 'bold' : 'text')
    cfs.fill(`C${row}:I${row}`, f, 'money')
  }
  cfs.set('A18', 'Opening cash').set('C18', 22_000_000, 'money').fill('D18:I18', '=C19', 'money')

  const chk = b.sheet('Checks')
  title(chk, 'Integrity checks')
  chk.fill('C4:I4', "='Revenue Build'!C4", 'bold')
  chk.set('A5', 'Balance sheet balances').fill('C5:I5', "=ABS('Balance Sheet'!C19)<1", 'text')
  chk.set('A6', 'Cash above minimum').fill('C6:I6', "='Balance Sheet'!C6>=MinCash-1", 'text')
  chk.set('A7', 'Revolver never negative').fill('C7:I7', "='Debt Schedule'!C14>=0", 'text')
  chk.set('A9', 'All checks pass', 'bold').set('B9', '=AND(C5:I7)')

  b.name('TaxRate', `[${DRIVERS}]Financing!$B$4`)
  b.name('MinCash', `[${DRIVERS}]Financing!$B$5`)
  b.name('RevolverSpread', `[${DRIVERS}]Financing!$B$6`)
  b.name('TermLoanRate', `[${DRIVERS}]Financing!$B$7`)
  b.name('DSO', `[${DRIVERS}]Financing!$B$8`)
  b.name('DIO', `[${DRIVERS}]Financing!$B$9`)
  b.name('DPO', `[${DRIVERS}]Financing!$B$10`)
  b.name('PayoutRatio', `[${DRIVERS}]Financing!$B$11`)
  b.name('UsefulLife', ext(DRIVERS, 'Capex Plan', '$B$10'))
  b.name('CircSwitch', 'Cover!$B$7')
  b.name('EBITDA', "'Income Statement'!$C$11:$I$11")
  b.name('NetDebt', "'Balance Sheet'!$I$14+'Balance Sheet'!$I$15-'Balance Sheet'!$I$6", { comment: 'Formula name' })
  return b
}

function makeDCF(): Book {
  const b = new Book(DCF)
  const O = (sheet: string, cell: string) => ext(OPMODEL, sheet, cell)

  const w = b.sheet('WACC')
  title(w, 'Weighted average cost of capital')
  const wl: [number, string, Value, Style][] = [
    [4, 'Risk-free rate', `=${ext(DRIVERS, 'Macro', 'I6')}+0.01`, 'pct'],
    [5, 'Equity risk premium', 0.055, 'pct'],
    [6, 'Levered beta', `=AVERAGE(PeerComps[Beta])`, 'factor'],
    [7, 'Cost of equity', '=C4+C6*C5', 'pct'],
    [8, 'Pre-tax cost of debt', `=${ext(DRIVERS, 'Financing', 'B7')}`, 'pct'],
    [9, 'After-tax cost of debt', `=C8*(1-${ext(DRIVERS, 'Financing', 'B4')})`, 'pct'],
    [10, 'Target debt / capital', 0.3, 'pct'],
    [12, 'WACC', '=C7*(1-C10)+C9*C10', 'pct'],
    [14, 'Terminal growth', 0.025, 'pct'],
  ]
  for (const [row, label, v, st] of wl) w.set(`A${row}`, label, row === 12 ? 'bold' : 'text').set(`C${row}`, v, st)

  const comps = b.sheet('Comps')
  title(comps, 'Trading comparables')
  const peers = ['Alder Systems', 'Birchway Tech', 'Cedar Devices', 'Dunmore Software', 'Elmfield Group', 'Fernhill Labs', 'Granite Works', 'Hollins Digital']
  const r = rng(31)
  comps.table({
    name: 'PeerComps',
    topLeft: 'A4',
    columns: ['Company', 'EV ($m)', 'EBITDA ($m)', 'Beta', 'EV/EBITDA'],
    rows: peers.map((p) => [p, round(800 + r() * 4000, 0), round(70 + r() * 300, 0), round(0.9 + r() * 0.6, 2), null]),
    styles: ['text', 'money', 'money', 'factor', 'factor'],
    calculated: { 'EV/EBITDA': '=PeerComps[[#This Row],[EV ($m)]]/PeerComps[[#This Row],[EBITDA ($m)]]' },
  })
  comps.set('A14', 'Median', 'bold').set('E14', '=MEDIAN(PeerComps[EV/EBITDA])', 'factor')
  comps.set('A15', 'Mean', 'bold').set('E15', '=AVERAGE(PeerComps[[#Data],[EV/EBITDA]])', 'factor')

  const d = b.sheet('DCF')
  title(d, 'Discounted cash flow (unlevered)')
  d.fill('E4:I4', `=${O('Income Statement', 'E4')}`, 'bold')
  d.set('A6', 'EBITDA').fill('E6:I6', `=${O('Income Statement', 'E11')}`, 'money')
  d.set('A7', 'Less: taxes on EBIT').fill('E7:I7', `=-${O('Income Statement', 'E13')}*${ext(DRIVERS, 'Financing', '$B$4')}`, 'money')
  d.set('A8', 'Less: capex').fill('E8:I8', `=${O('Cash Flow', 'E11')}`, 'money')
  d.set('A9', 'Less: increase in NWC').fill('E9:I9', `=${O('Cash Flow', 'E8')}`, 'money')
  d.set('A12', 'Unlevered free cash flow', 'bold').fill('E12:I12', '=SUM(E6:E9)', 'money')
  d.set('A13', 'Discount factor').fill('E13:I13', '=1/(1+WACC_Rate)^(COLUMN()-COLUMN($D$13)-0.5)', 'factor')
  d.set('A14', 'PV of FCF').fill('E14:I14', '=E12*E13', 'money')
  d.set('A17', 'Sum of PV').set('C17', '=SUM(E14:I14)', 'money')
  d.set('A18', 'Terminal value (Gordon)').set('C18', '=I12*(1+TGR)/(WACC_Rate-TGR)', 'money')
  d.set('A19', 'Terminal value (exit multiple)').set('C19', '=I6*Comps!E14', 'money')
  d.set('A20', 'Blended terminal value').set('C20', '=AVERAGE(C18:C19)', 'money')
  d.set('A21', 'PV of terminal value').set('C21', '=C20*I13', 'money')
  d.set('A23', 'Enterprise value', 'bold').set('C23', '=C17+C21', 'money')
  d.set('A24', 'Less: net debt').set('C24', `=[${OPMODEL}]!NetDebt`, 'money')
  d.set('A25', 'Equity value', 'bold').set('C25', '=C23-C24', 'money')
  d.set('A26', 'Value per share').set('C26', `=C25/(${ext(DRIVERS, 'Financing', 'B12')}*1000000)`, 'money')

  const s = b.sheet('Sensitivity')
  title(s, 'Enterprise value: WACC vs terminal growth')
  s.row('B5', [0.015, 0.02, 0.025, 0.03, 0.035], 'pct')
  s.column('A6', [0.075, 0.085, 0.095, 0.105, 0.115], 'pct')
  s.fill(
    'B6:F10',
    '=SUMPRODUCT(DCF!$E$12:$I$12,1/(1+$A6)^{0.5,1.5,2.5,3.5,4.5})+DCF!$I$12*(1+B$5)/($A6-B$5)/(1+$A6)^4.5',
    'money',
  )

  b.name('WACC_Rate', 'WACC!$C$12')
  b.name('TGR', 'WACC!$C$14')
  return b
}

function makeBoardPack(): Book {
  const b = new Book(PACK)
  const k = b.sheet('KPIs')
  title(k, 'Board KPIs')
  k.set('A2', 'Version').set('B2', 'v2026.03')
  k.fill('C4:I4', `=${ext(OPMODEL, 'Income Statement', 'C4')}`, 'bold')
  k.set('A5', 'Revenue').fill('C5:I5', `=${ext(OPMODEL, 'Income Statement', 'C6')}`, 'money')
  k.set('A6', 'EBITDA').fill('C6:I6', `=${ext(OPMODEL, 'Income Statement', 'C11')}`, 'money')
  k.set('A7', 'EBITDA margin').fill('C7:I7', '=IFERROR(C6/C5,0)', 'pct')
  k.set('A8', 'Ending cash').fill('C8:I8', `=${ext(OPMODEL, 'Balance Sheet', 'C6')}`, 'money')
  k.set('A10', 'Enterprise value').set('C10', `=${ext(DCF, 'DCF', 'C23')}`, 'money')
  k.set('A11', 'Value per share').set('C11', `=${ext(DCF, 'DCF', 'C26')}`, 'money')
  const dash = b.sheet('Dashboard')
  title(dash, 'One-page dashboard')
  dash.set('A4', 'Revenue CAGR FY25-FY30').set('B4', '=(KPIs!I5/KPIs!D5)^(1/5)-1', 'pct')
  dash.set('A5', 'Average EBITDA margin').set('B5', '=AVERAGE(KPIs!E7:I7)', 'pct')
  dash.set('A6', 'Model status').set('B6', `=${ext(OPMODEL, 'Cover', 'B5')}`)
  return b
}

// ═════════════════════════════════════════════════════════════════════════════
// 4. Annual budget with monthly sheets (annual-budget/)
// ═════════════════════════════════════════════════════════════════════════════

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
const DEPTS = ['Sales', 'Marketing', 'Engineering', 'G&A', 'Operations'] // C..G
const LINES = ['Revenue', 'Salaries & benefits', 'Headcount', 'Rent', 'Travel', 'Software', 'Marketing programs', 'Total opex', 'Contribution'] // rows 5..13
const BUDGET = 'Budget-FY2026.xlsx'
const ACTUALS = 'Actuals-FY2026.xlsx'

function monthFrame(s: Sheet, label: string): void {
  title(s, label, 'FY2026, USD')
  s.row('A4', ['Line item', '', ...DEPTS, 'Total'], 'bold')
  s.column('A5', LINES)
  s.fill('H5:H13', '=SUM(C5:G5)', 'money')
}

function makeBudget(): Book {
  const b = new Book(BUDGET)
  const r = rng(41)
  const a = b.sheet('Assumptions')
  title(a, 'Budget assumptions')
  const asm: [string, number, string, Style][] = [
    ['Salary inflation (from April)', 0.04, 'SalaryInflation', 'pct'],
    ['Benefits load', 0.22, 'BenefitsLoad', 'pct'],
    ['Annual rent', 1_200_000, 'AnnualRent', 'money'],
    ['Base monthly revenue', 2_500_000, 'BaseRevenue', 'money'],
    ['Monthly revenue growth', 0.015, 'Growth', 'pct'],
    ['Marketing % of revenue', 0.08, 'MktgPct', 'pct'],
    ['Travel per head per month', 650, 'TravelPerHead', 'money'],
    ['Software per head per month', 180, 'SoftwarePerHead', 'money'],
  ]
  asm.forEach(([label, v, name, st], i) => {
    a.set(`A${5 + i}`, label).set(`C${5 + i}`, v, st)
    b.name(name, `Assumptions!$C$${5 + i}`)
  })
  a.set('A14', 'Rent share by department', 'bold')
  ;[0.3, 0.1, 0.35, 0.15, 0.1].forEach((v, i) => a.row(`A${15 + i}`, [DEPTS[i], v]))
  a.set('B20', '=SUM(B15:B19)', 'pct')
  b.name('RentShare', 'Assumptions!$A$15:$B$19')

  const hc = b.sheet('Headcount')
  hc.hidden = 1 // salary data is kept out of sight
  title(hc, 'Headcount plan')
  hc.table({
    name: 'Staff',
    topLeft: 'A4',
    columns: ['EmpID', 'Role', 'Dept', 'Grade', 'BaseSalary', 'StartMonth', 'FTE', 'LoadedCost'],
    rows: range(80).map((i) => {
      const dept = DEPTS[[0, 0, 1, 2, 2, 2, 3, 4][i % 8]]
      const grade = 1 + Math.floor(r() * 5)
      return [`E${String(1001 + i)}`, `${dept} ${['Associate', 'Analyst', 'Specialist', 'Manager', 'Director'][grade - 1]}`, dept, grade, round(55_000 + grade * 22_000 + r() * 15_000, -2), i < 64 ? 1 : 2 + Math.floor(r() * 10), r() < 0.9 ? 1 : 0.5, null]
    }),
    styles: ['text', 'text', 'text', 'text', 'money', 'text', 'factor', 'money'],
    calculated: { LoadedCost: '=Staff[[#This Row],[BaseSalary]]*(1+BenefitsLoad)*Staff[[#This Row],[FTE]]' },
  })

  MONTHS.forEach((m, i) => {
    const s = b.sheet(m)
    monthFrame(s, `${m} budget`)
    s.set('A2', 'Month number').set('B2', i + 1)
    b.name('MonthNum', `${m}!$B$2`, { scope: m })
    s.set('C5', '=BaseRevenue*(1+Growth)^(MonthNum-1)', 'money')
    s.fill('D5:G5', '=0', 'money')
    s.fill('C6:G6', '=SUMIFS(Staff[LoadedCost],Staff[Dept],C$4,Staff[StartMonth],"<="&MonthNum)/12*(1+SalaryInflation*(MonthNum>=4))', 'money')
    s.fill('C7:G7', '=COUNTIFS(Staff[Dept],C$4,Staff[StartMonth],"<="&MonthNum)')
    s.fill('C8:G8', '=AnnualRent/12*VLOOKUP(C$4,RentShare,2,FALSE)', 'money')
    s.fill('C9:G9', '=C7*TravelPerHead', 'money')
    s.fill('C10:G10', '=C7*SoftwarePerHead', 'money')
    s.fill('C11:G11', '=IF(C$4="Marketing",$C$5*MktgPct,0)', 'money')
    s.fill('C12:G12', '=SUM(C6,C8:C11)', 'money')
    s.fill('C13:G13', '=C5-C12', 'money')
    if (i > 0) {
      s.set('A15', 'Prior month opex').set('A16', 'Month-on-month change')
      s.fill('C15:H15', `=${MONTHS[i - 1]}!C12`, 'money')
      s.fill('C16:H16', '=IFERROR(C12/C15-1,0)', 'pct')
    }
  })

  ;['Q1', 'Q2', 'Q3', 'Q4'].forEach((q, i) => {
    const s = b.sheet(q)
    const [from, , to] = MONTHS.slice(i * 3, i * 3 + 3)
    monthFrame(s, `${q} budget`)
    s.fill('C5:G13', `=SUM(${from}:${to}!C5)`, 'money')
    s.fill('C7:G7', `=${to}!C7`)
  })

  const fy = b.sheet('Full Year')
  monthFrame(fy, 'Full-year budget')
  fy.fill('C5:G13', '=SUM(Jan:Dec!C5)', 'money')
  fy.fill('C7:G7', '=Dec!C7')
  fy.set('A15', 'Quarters tie-out')
  fy.fill('C15:H15', '=SUM(Q1:Q4!C12)-C12', 'money')

  const sum = b.sheet('Summary')
  title(sum, 'Budget summary by department')
  sum.row('A4', ['Department', 'FY Opex', 'Year-end Headcount', 'Cost per Head', 'Share of Opex'], 'bold')
  sum.column('A5', DEPTS)
  sum.fill('B5:B9', "=INDEX('Full Year'!$C$12:$G$12,MATCH(A5,'Full Year'!$C$4:$G$4,0))", 'money')
  sum.fill('C5:C9', "=_xlfn.XLOOKUP(A5,'Full Year'!$C$4:$G$4,'Full Year'!$C$7:$G$7)")
  sum.fill('D5:D9', '=IFERROR(B5/C5,0)', 'money')
  sum.fill('E5:E9', '=B5/SUM($B$5:$B$9)', 'pct')
  sum.set('A11', 'FY revenue', 'bold').set('B11', "='Full Year'!H5", 'money')
  sum.set('A12', 'FY contribution', 'bold').set('B12', "='Full Year'!H13", 'money')
  return b
}

function makeActuals(): Book {
  const b = new Book(ACTUALS)
  const r = rng(42)
  const gl = b.sheet('GL Export')
  title(gl, 'General ledger export (Jan-Nov closed)')
  const rows: Value[][] = []
  for (let p = 1; p <= 11; p++) {
    for (const dept of DEPTS) {
      for (const acct of LINES.slice(0, 7)) {
        if (acct === 'Revenue' && dept !== 'Sales') continue
        if (acct === 'Marketing programs' && dept !== 'Marketing') continue
        const amount =
          acct === 'Revenue' ? 2_400_000 * 1.016 ** p : acct === 'Headcount' ? 10 + Math.floor(r() * 8) : 20_000 + r() * 160_000
        rows.push([p, MONTHS[p - 1], dept, acct, round(amount * (0.93 + r() * 0.14), 2)])
      }
    }
  }
  gl.table({
    name: 'GL',
    topLeft: 'A4',
    columns: ['Period', 'Month', 'Dept', 'Account', 'Amount'],
    rows,
    styles: ['text', 'text', 'text', 'text', 'money'],
  })

  MONTHS.forEach((m, i) => {
    const s = b.sheet(m)
    monthFrame(s, `${m} actuals`)
    s.set('A2', 'Period').set('B2', i + 1)
    s.fill('C5:G11', '=SUMIFS(GL[Amount],GL[Period],$B$2,GL[Dept],C$4,GL[Account],$A5)', 'money')
    s.fill('C12:G12', '=SUM(C6,C8:C11)', 'money')
    s.fill('C13:G13', '=C5-C12', 'money')
  })
  const ytd = b.sheet('YTD')
  monthFrame(ytd, 'Year-to-date actuals')
  ytd.fill('C5:G13', '=SUM(Jan:Dec!C5)', 'money')
  ytd.fill('C7:G7', '=Nov!C7')
  return b
}

function makeVariance(): Book {
  const b = new Book('Variance-Report.xlsx')
  const c = b.sheet('Control')
  title(c, 'Variance report')
  c.set('A3', 'Selected month').set('B3', 'Nov')
  c.set('A4', 'Months closed').set('B4', `=MAX(${ext(ACTUALS, 'GL Export', '$A:$A')})`)
  b.name('SelMonth', 'Control!$B$3')

  const mv = b.sheet('Monthly Variance')
  title(mv, 'Selected month: budget vs actual (totals)')
  mv.row('A4', ['Line item', '', 'Budget', 'Actual', 'Variance', 'Variance %'], 'bold')
  mv.column('A5', LINES)
  mv.fill('C5:C13', `=INDIRECT("'[${BUDGET}]"&SelMonth&"'!H"&ROW())`, 'money')
  mv.fill('D5:D13', `=INDIRECT("'[${ACTUALS}]"&SelMonth&"'!H"&ROW())`, 'money')
  mv.fill('E5:E13', '=D5-C5', 'money')
  mv.fill('F5:F13', '=IFERROR(E5/C5,0)', 'pct')

  const yv = b.sheet('YTD Variance')
  title(yv, 'Year to date')
  yv.row('A4', ['Line item', '', 'FY Budget', 'YTD Actual', 'Remaining', '% Used'], 'bold')
  yv.column('A5', LINES)
  yv.fill('C5:C13', `=SUM([${BUDGET}]Jan:Dec!H5)`, 'money')
  yv.fill('D5:D13', `=${ext(ACTUALS, 'YTD', 'H5')}`, 'money')
  yv.fill('E5:E13', '=C5-D5', 'money')
  yv.fill('F5:F13', '=IFERROR(D5/C5,0)', 'pct')

  const dv = b.sheet('Dept Variance')
  title(dv, 'Opex by department')
  dv.row('C4', DEPTS, 'bold')
  dv.set('A5', 'FY budget opex').fill('C5:G5', `=${ext(BUDGET, 'Full Year', 'C12')}`, 'money')
  dv.set('A6', 'YTD actual opex').fill('C6:G6', `=${ext(ACTUALS, 'YTD', 'C12')}`, 'money')
  dv.set('A7', 'Run-rate full year').fill('C7:G7', `=C6/${ext(ACTUALS, 'GL Export', '$A$5')}*12/11`, 'money')
  dv.set('A8', 'Over / (under)').fill('C8:G8', '=C7-C5', 'money')

  const notes = b.sheet('Commentary')
  title(notes, 'Commentary')
  notes.set('A3', '="Engineering salaries: see Jan!C6 and Feb!C6 in the budget file"')
  notes.set('A4', '="Revenue tracking "&TEXT(\'YTD Variance\'!F5,"0%")&" of plan"')
  notes.set('A5', 'Rent is allocated by the RentShare table in the budget assumptions.')
  return b
}

// ═════════════════════════════════════════════════════════════════════════════
// 5. Group consolidation, 24 entities (group-consolidation/)
// ═════════════════════════════════════════════════════════════════════════════

const ENTITIES: [string, string][] = [
  ['UK Ltd', 'GBP'], ['US Inc', 'USD'], ['Canada Corp', 'CAD'], ['Deutschland GmbH', 'EUR'],
  ['France SAS', 'EUR'], ['Nederland BV', 'EUR'], ['Espana SL', 'EUR'], ['Italia Srl', 'EUR'],
  ['Ireland DAC', 'EUR'], ['Sverige AB', 'SEK'], ['Norge AS', 'NOK'], ['Danmark ApS', 'DKK'],
  ['Schweiz AG', 'CHF'], ['Polska Sp zoo', 'PLN'], ['Japan KK', 'JPY'], ['Singapore Pte', 'SGD'],
  ['Australia Pty', 'AUD'], ['NZ Ltd', 'NZD'], ['India Pvt', 'INR'], ['Brasil Ltda', 'BRL'],
  ['Mexico SA', 'MXN'], ['South Africa Pty', 'ZAR'], ['Hong Kong Ltd', 'HKD'], ['UAE FZE', 'AED'],
]
const FX_RATES: Record<string, [number, number]> = {
  GBP: [1.27, 1.26], USD: [1, 1], CAD: [0.74, 0.73], EUR: [1.09, 1.1], SEK: [0.095, 0.094], NOK: [0.093, 0.092],
  DKK: [0.146, 0.147], CHF: [1.13, 1.14], PLN: [0.25, 0.251], JPY: [0.0067, 0.0066], SGD: [0.74, 0.745],
  AUD: [0.66, 0.655], NZD: [0.6, 0.598], INR: [0.012, 0.0119], BRL: [0.19, 0.185], MXN: [0.055, 0.054],
  ZAR: [0.054, 0.053], HKD: [0.128, 0.128], AED: [0.272, 0.272],
}
const ACCOUNTS: [string, string, string][] = [
  ['1000', 'Cash', 'Cash'], ['1100', 'Trade receivables', 'Receivables'], ['1200', 'Inventory', 'Inventory'],
  ['1500', 'Property & equipment', 'Fixed assets'], ['1550', 'Accumulated depreciation', 'Fixed assets'],
  ['1800', 'Intercompany receivable', 'Intercompany'], ['2000', 'Trade payables', 'Payables'],
  ['2100', 'Accrued liabilities', 'Accruals'], ['2500', 'Bank loans', 'Borrowings'],
  ['2800', 'Intercompany payable', 'Intercompany'], ['3000', 'Share capital', 'Equity'],
  ['3100', 'Retained earnings', 'Equity'], ['4000', 'Product revenue', 'Revenue'], ['4100', 'Service revenue', 'Revenue'],
  ['4900', 'Intercompany revenue', 'Intercompany'], ['5000', 'Cost of sales', 'Cost of sales'],
  ['6000', 'Salaries', 'Opex'], ['6100', 'Rent', 'Opex'], ['6200', 'Travel', 'Opex'], ['6300', 'IT', 'Opex'],
  ['6400', 'Professional fees', 'Opex'], ['6900', 'Intercompany charges', 'Intercompany'],
  ['7000', 'Depreciation', 'D&A'], ['8000', 'Interest', 'Finance costs'], ['9000', 'Income tax', 'Tax'],
] // rows 5..29

const entityFile = (i: number) => `Entity-${String(i + 1).padStart(2, '0')} ${ENTITIES[i][0]}.xlsx`

function makeEntity(i: number): Book {
  const r = rng(100 + i)
  const b = new Book(entityFile(i))
  const tb = b.sheet('Trial Balance')
  title(tb, `${ENTITIES[i][0]}: trial balance, local currency (${ENTITIES[i][1]})`)
  tb.row('A4', ['Account', 'Description', 'Debit', 'Credit', 'Balance', 'Group Line'], 'bold')
  const scale = 1 / (FX_RATES[ENTITIES[i][1]][0] || 1)
  ACCOUNTS.forEach(([code, desc], j) => {
    const row = 5 + j
    const debitSide = /^[15-9]/.test(code)
    const amt = round((50_000 + r() * 2_000_000) * scale, 2)
    tb.row(`A${row}`, [code, desc, debitSide ? amt : 0, debitSide ? 0 : amt])
  })
  tb.fill('E5:E29', '=C5-D5', 'money')
  tb.fill('F5:F29', '=_xlfn.XLOOKUP(A5,Map[Account],Map[GroupLine],"UNMAPPED")')
  tb.set('A30', 'Total', 'bold')
  tb.fill('C30:E30', '=SUM(C5:C29)', 'money')

  const ic = b.sheet('Intercompany')
  title(ic, 'Intercompany balances')
  ic.column('A5', ['IC receivable', 'IC payable', 'IC revenue', 'IC charges', 'Net IC position'])
  ic.set('B5', "=SUMIFS('Trial Balance'!E:E,'Trial Balance'!A:A,\"18*\")", 'money')
  ic.set('B6', "=SUMIFS('Trial Balance'!E:E,'Trial Balance'!A:A,\"28*\")", 'money')
  ic.set('B7', "=SUMIFS('Trial Balance'!E:E,'Trial Balance'!A:A,\"49*\")", 'money')
  ic.set('B8', "=SUMIFS('Trial Balance'!E:E,'Trial Balance'!A:A,\"69*\")", 'money')
  ic.set('B9', '=SUM(B5:B8)', 'money')

  const map = b.sheet('Mapping')
  title(map, 'Chart of accounts mapping')
  map.table({ name: 'Map', topLeft: 'A4', columns: ['Account', 'GroupLine'], rows: ACCOUNTS.map(([c, , g]) => [c, g]) })
  return b
}

function makeFxRates(): Book {
  const b = new Book('FX-Rates.xlsx')
  const s = b.sheet('Rates')
  title(s, 'FX rates to USD, FY2025')
  s.row('A4', ['Currency', 'Average', 'Closing'], 'bold')
  Object.entries(FX_RATES).forEach(([cur, [avg, close]], i) => s.row(`A${5 + i}`, [cur, avg, close]))
  b.name('FxTable', `Rates!$A$5:$C$${4 + Object.keys(FX_RATES).length}`)
  return b
}

function makeConsolidation(): Book {
  const b = new Book('Group-Consolidation.xlsx')
  const n = ENTITIES.length
  const ents = b.sheet('Entities')
  title(ents, 'Group structure')
  ents.table({
    name: 'EntityList',
    topLeft: 'A4',
    columns: ['Code', 'Entity', 'Currency', 'Ownership', 'File'],
    rows: ENTITIES.map(([name, cur], i) => [`E${String(i + 1).padStart(2, '0')}`, name, cur, i === 13 ? 0.6 : 1, entityFile(i)]),
    styles: ['text', 'text', 'text', 'pct', 'text'],
  })

  const fx = b.sheet('FX')
  title(fx, 'Rates applied by entity')
  fx.row('A4', ['Entity', 'Currency', 'Average', 'Closing'], 'bold')
  ENTITIES.forEach(([name, cur], i) => {
    const row = 5 + i
    fx.row(`A${row}`, [name, cur])
    fx.set(`C${row}`, `=VLOOKUP(B${row},${ext('FX-Rates.xlsx', 'Rates', '$A$5:$C$23')},2,FALSE)`, 'factor')
    fx.set(`D${row}`, `=VLOOKUP(B${row},${ext('FX-Rates.xlsx', 'Rates', '$A$5:$C$23')},3,FALSE)`, 'factor')
  })

  const tb = b.sheet('Consolidated TB')
  title(tb, 'Consolidated trial balance (USD)')
  tb.row('A4', ['Account', 'Group Line'], 'bold')
  ACCOUNTS.forEach(([code, , line], j) => tb.row(`A${5 + j}`, [code, line]))
  ENTITIES.forEach((_, i) => {
    const col = colName(2 + i)
    tb.set(`${col}4`, `E${String(i + 1).padStart(2, '0')}`, 'bold')
    // balance sheet accounts at closing rate, P&L at average
    tb.fill(`${col}5:${col}16`, `=${ext(entityFile(i), 'Trial Balance', 'E5')}*FX!$D$${5 + i}`, 'money')
    tb.fill(`${col}17:${col}29`, `=${ext(entityFile(i), 'Trial Balance', 'E17')}*FX!$C$${5 + i}`, 'money')
  })
  const totalCol = colName(2 + n)
  tb.set(`${totalCol}4`, 'Group', 'bold')
  tb.fill(`${totalCol}5:${totalCol}29`, `=SUM(C5:${colName(1 + n)}5)`, 'money')

  const elim = b.sheet('Eliminations')
  title(elim, 'Intercompany eliminations (USD)')
  elim.row('A4', ['Entity', 'IC Receivable', 'IC Payable', 'IC Revenue', 'IC Charges', 'Difference'], 'bold')
  ENTITIES.forEach(([name], i) => {
    const row = 5 + i
    elim.set(`A${row}`, name)
    elim.fill(`B${row}:E${row}`, `=${ext(entityFile(i), 'Intercompany', 'B5')}*FX!$D$${row}`, 'money')
  })
  elim.fill(`F5:F${4 + n}`, '=SUM(B5:E5)', 'money')
  elim.set(`A${6 + n}`, 'Total', 'bold')
  elim.fill(`B${6 + n}:F${6 + n}`, `=SUM(B5:B${4 + n})`, 'money')
  b.name('TotalElims', `Eliminations!$F$${6 + n}`)

  const pl = b.sheet('Consolidated P&L')
  title(pl, 'Consolidated income statement (USD)')
  const groupCol = `'Consolidated TB'!$${totalCol}$5:$${totalCol}$29`
  ;['Revenue', 'Cost of sales', 'Opex', 'D&A', 'Finance costs', 'Tax'].forEach((line, i) => {
    pl.set(`A${5 + i}`, line)
    pl.set(`C${5 + i}`, `=-SUMIFS(${groupCol},'Consolidated TB'!$B$5:$B$29,A${5 + i})`, 'money')
  })
  pl.set('A12', 'Net income', 'bold').set('C12', '=C5+SUM(C6:C10)', 'money')

  const bs = b.sheet('Consolidated BS')
  title(bs, 'Consolidated balance sheet (USD)')
  ;['Cash', 'Receivables', 'Inventory', 'Fixed assets', 'Payables', 'Accruals', 'Borrowings', 'Equity', 'Intercompany'].forEach((line, i) => {
    bs.set(`A${5 + i}`, line)
    bs.set(`C${5 + i}`, `=SUMIFS(${groupCol},'Consolidated TB'!$B$5:$B$29,A${5 + i})`, 'money')
  })
  bs.set('A15', 'Intercompany after eliminations').set('C15', '=C13-TotalElims', 'money')
  bs.set('A16', 'Net income for the year').set('C16', "='Consolidated P&L'!C12", 'money')
  return b
}

// ═════════════════════════════════════════════════════════════════════════════
// 6. Large loan portfolio projection (large/) — for #31
// ═════════════════════════════════════════════════════════════════════════════

function makeLargePortfolio(loans: number, months: number, file = 'Loan-Portfolio-Large.xlsx'): Book {
  const r = rng(77)
  const b = new Book(file)
  const a = b.sheet('Assumptions')
  title(a, 'Portfolio assumptions')
  const asm: [string, number, string][] = [
    ['Annual default rate (CDR)', 0.025, 'CDR'],
    ['Annual prepayment rate (CPR)', 0.08, 'CPR'],
    ['Recovery rate', 0.45, 'Recovery'],
    ['Servicing fee (annual)', 0.0025, 'ServicingFee'],
  ]
  asm.forEach(([label, v, name], i) => {
    a.set(`A${4 + i}`, label).set(`B${4 + i}`, v, 'pct')
    b.name(name, `Assumptions!$B$${4 + i}`)
  })

  const last = loans + 1
  const tape = b.sheet('Loan Tape')
  tape.table({
    name: 'Loans',
    topLeft: 'A1',
    columns: ['LoanID', 'Balance', 'Rate', 'TermMonths', 'Grade', 'Region', 'Payment'],
    rows: range(loans).map((i) => [
      `L${String(i + 1).padStart(6, '0')}`,
      round(25_000 + r() * 475_000, 2),
      round(0.045 + r() * 0.07, 4),
      [60, 120, 180, 240, 360][Math.floor(r() * 5)],
      'ABCDE'[Math.floor(r() * 5)],
      ['North', 'South', 'East', 'West'][Math.floor(r() * 4)],
      null,
    ]),
    styles: ['text', 'money', 'pct', 'text', 'text', 'text', 'money'],
    calculated: { Payment: '=PMT(Loans[[#This Row],[Rate]]/12,Loans[[#This Row],[TermMonths]],-Loans[[#This Row],[Balance]])' },
  })

  const mname = (m: number) => `Month ${String(m).padStart(2, '0')}`
  const mref = (m: number, cells: string) => R(mname(m), cells)
  for (let m = 1; m <= months; m++) {
    const s = b.sheet(mname(m))
    s.widths[0] = 12
    s.row('A1', ['LoanID', 'Opening', 'Interest', 'Scheduled Principal', 'Default', 'Prepayment', 'Loss', 'Closing'], 'bold')
    s.fill(`A2:A${last}`, "='Loan Tape'!A2", 'text')
    s.fill(`B2:B${last}`, m === 1 ? "='Loan Tape'!B2" : `=${mref(m - 1, 'H2')}`, 'money')
    s.fill(`C2:C${last}`, "=B2*'Loan Tape'!C2/12", 'money')
    s.fill(`D2:D${last}`, "=MAX(0,MIN(B2,'Loan Tape'!G2-C2))", 'money')
    s.fill(`E2:E${last}`, '=(B2-D2)*(1-(1-CDR)^(1/12))', 'money')
    s.fill(`F2:F${last}`, '=(B2-D2-E2)*(1-(1-CPR)^(1/12))', 'money')
    s.fill(`G2:G${last}`, '=E2*(1-Recovery)', 'money')
    s.fill(`H2:H${last}`, '=B2-D2-E2-F2', 'money')
    s.set(`A${last + 1}`, 'Total', 'bold')
    s.fill(`B${last + 1}:H${last + 1}`, `=SUM(B2:B${last})`, 'money')
  }

  const sum = b.sheet('Summary')
  title(sum, 'Portfolio summary by month')
  sum.row('A4', ['Month', 'Opening', 'Interest', 'Scheduled Principal', 'Default', 'Prepayment', 'Loss', 'Closing', 'Servicing'], 'bold')
  for (let m = 1; m <= months; m++) {
    const row = 4 + m
    sum.set(`A${row}`, mname(m))
    sum.fill(`B${row}:H${row}`, `=${mref(m, `B${last + 1}`)}`, 'money')
    sum.set(`I${row}`, `=B${row}*ServicingFee/12`, 'money')
  }
  const end = 5 + months
  sum.set(`A${end}`, 'Lifetime', 'bold')
  // Excel quotes a 3D span as one unit: 'Month 01:Month 36'!C402
  sum.set(`C${end}`, `=SUM('${mname(1)}:${mname(months)}'!C${last + 1})`, 'money')
  sum.set(`G${end}`, `=SUM('${mname(1)}:${mname(months)}'!G${last + 1})`, 'money')
  sum.set(`A${end + 1}`, 'Cumulative loss rate').set(`G${end + 1}`, `=G${end}/SUM(Loans[Balance])`, 'pct')

  const st = b.sheet('Stress')
  title(st, 'Stress: 2x defaults (approximation)')
  st.set('A4', 'Base lifetime loss').set('B4', `=Summary!G${end}`, 'money')
  st.set('A5', 'Stressed lifetime loss').set('B5', '=B4*2*(1-Recovery)/(1-Recovery)', 'money')
  st.set('A6', 'Loss by grade', 'bold')
  ;['A', 'B', 'C', 'D', 'E'].forEach((g, i) => {
    st.set(`A${7 + i}`, g)
    st.set(`B${7 + i}`, `=SUMIFS(Loans[Balance],Loans[Grade],A${7 + i})*CDR*(1-Recovery)*${months}/12`, 'money')
  })
  return b
}

// ── Run ──────────────────────────────────────────────────────────────────────

const largeOnly = process.argv.includes('--large-only')
const loans = Number(process.env.TANGLE_LARGE_LOANS ?? 400)

if (largeOnly) {
  const dir = tmpdir()
  mkdirSync(dir, { recursive: true })
  const book = makeLargePortfolio(loans, 36, `Loan-Portfolio-${loans}.xlsx`)
  writeFileSync(join(dir, book.file), toXlsx(book).bytes)
  console.log(`[large-only] ${book.formulaCount()} formula cells → ${join(dir, book.file)}`)
} else {
  writeSet('actuarial-reserving', [makeClaimsData(), makeReservingAssumptions(), makeReservingModel(), makeBoardExhibits()])
  writeSet('life-pricing', [makeMortality(), makeLapseExpense(), makeTermPricing()])
  writeSet('three-statement', [makeDrivers(), makeOperatingModel(), makeDCF(), makeBoardPack()])
  writeSet('annual-budget', [makeBudget(), makeActuals(), makeVariance()])
  writeSet('group-consolidation', [makeConsolidation(), makeFxRates(), ...ENTITIES.map((_, i) => makeEntity(i))])
  writeSet('large', [makeLargePortfolio(loans, 36)])
  writeFileSync(join(OUT, 'manifest.json'), JSON.stringify(manifest, null, 2) + '\n')
  console.log('All model sets generated.')
}
