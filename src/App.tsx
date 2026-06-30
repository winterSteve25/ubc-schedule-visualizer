import { useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import './App.css'

/* ------------------------------------------------------------------ *
 * Types
 * ------------------------------------------------------------------ */

type Meeting = {
  day: string // Mon | Tue | ...
  start: number // minutes from midnight
  end: number
  building: string // short code, e.g. HENN
  room: string
}

type Section = {
  course: string // e.g. CPSC 313
  title: string // e.g. Computer Hardware and Operating Systems
  section: string // e.g. CPSC_V 313-T1H
  format: string // Lecture | Laboratory | Discussion ...
  instructor: string
  term: string // e.g. 2026-27 Winter Term 1
  meetings: Meeting[]
}

/* ------------------------------------------------------------------ *
 * Parsing helpers
 * ------------------------------------------------------------------ */

const DAY_ORDER = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']
const FORMAT_ABBR: Record<string, string> = {
  lecture: 'LEC',
  laboratory: 'LAB',
  discussion: 'DIS',
  tutorial: 'TUT',
  seminar: 'SEM',
}

function parseTime(raw: string): number | null {
  const cleaned = raw.toLowerCase().replace(/\./g, '')
  const m = cleaned.match(/(\d{1,2}):(\d{2})\s*(am|pm)/)
  if (!m) return null
  let h = Number(m[1]) % 12
  if (m[3] === 'pm') h += 12
  return h * 60 + Number(m[2])
}

function shortBuilding(building: string): string {
  const m = building.match(/\(([^)]+)\)\s*$/)
  return m ? m[1] : building
}

// One Meeting Patterns cell can hold several segments separated by blank
// lines (term 2 courses are split around reading week). Each segment looks
// like: "2026-09-10 - 2026-12-03 | Thu | 10:00 a.m. - 12:00 p.m. | UBCV |
// Hennings Building (HENN) | Floor: 2 | Room: 312"
function parseMeetings(raw: string): Meeting[] {
  if (!raw) return []
  const seen = new Set<string>()
  const meetings: Meeting[] = []

  for (const segment of raw.split(/\r?\n\s*\r?\n/)) {
    const line = segment.trim()
    if (!line) continue
    const parts = line.split('|').map((p) => p.trim())
    if (parts.length < 3) continue

    const days = parts[1].split(/\s+/).filter(Boolean)
    const [startRaw = '', endRaw = ''] = parts[2].split(/\s*-\s*/)
    const start = parseTime(startRaw)
    const end = parseTime(endRaw)
    if (start === null || end === null) continue

    const building = shortBuilding(parts[4] ?? '')
    const room = (parts.find((p) => /^room:/i.test(p)) ?? '').replace(
      /^room:\s*/i,
      '',
    )

    for (const day of days) {
      const key = `${day}-${start}-${end}-${building}-${room}`
      if (seen.has(key)) continue
      seen.add(key)
      meetings.push({ day, start, end, building, room })
    }
  }
  return meetings
}

function extractTerm(descriptor: string): string {
  const m = descriptor.match(
    /(\d{4}-\d{2}\s+(?:Winter|Summer|Fall|Spring)\s+Term\s+\d+)/i,
  )
  return m ? m[1] : 'Schedule'
}

function tidyCourse(courseListing: string): { course: string; title: string } {
  // "CPSC_V 313 - Computer Hardware and Operating Systems"
  const [codePart, ...rest] = courseListing.split(' - ')
  return {
    course: codePart.replace('_V', '').trim(),
    title: rest.join(' - ').trim(),
  }
}

function parseWorkbook(data: ArrayBuffer): Section[] {
  const wb = XLSX.read(data, { type: 'array' })
  const ws = wb.Sheets[wb.SheetNames[0]]
  if (!ws) throw new Error('The workbook has no worksheets.')

  // Workday exports a bogus `<dimension ref="A1:A1"/>`, so SheetJS would only
  // read the first cell. Recompute the real range from the populated cells.
  let maxRow = 0
  let maxCol = 0
  for (const key of Object.keys(ws)) {
    if (key[0] === '!') continue
    const addr = XLSX.utils.decode_cell(key)
    if (addr.r > maxRow) maxRow = addr.r
    if (addr.c > maxCol) maxCol = addr.c
  }
  ws['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: maxRow, c: maxCol },
  })

  const rows = XLSX.utils.sheet_to_json<string[]>(ws, {
    header: 1,
    defval: '',
    raw: false,
  })

  // Locate the header row (the one containing "Course Listing").
  const headerIdx = rows.findIndex((r) =>
    r.some((c) => String(c).trim() === 'Course Listing'),
  )
  if (headerIdx === -1) throw new Error('Could not find a "Course Listing" column.')

  const header = rows[headerIdx].map((c) => String(c).trim())
  const col = (name: string) => header.indexOf(name)
  const cCourse = col('Course Listing')
  const cSection = col('Section')
  const cFormat = col('Instructional Format')
  const cMeetings = col('Meeting Patterns')
  const cInstructor = col('Instructor')

  const sections: Section[] = []
  for (let i = headerIdx + 1; i < rows.length; i++) {
    const row = rows[i]
    const listing = String(row[cCourse] ?? '').trim()
    if (!listing) continue

    const meetings = parseMeetings(String(row[cMeetings] ?? ''))
    const { course, title } = tidyCourse(listing)
    sections.push({
      course,
      title,
      section: String(row[cSection] ?? '').trim(),
      format: String(row[cFormat] ?? '').trim(),
      instructor: String(row[cInstructor] ?? '')
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean)
        .join(', '),
      term: extractTerm(String(row[0] ?? '')),
      meetings,
    })
  }
  return sections
}

/* ------------------------------------------------------------------ *
 * Layout helpers
 * ------------------------------------------------------------------ */

type Block = {
  section: Section
  meeting: Meeting
  lane: number
  lanes: number
}

// Assign side-by-side lanes to overlapping blocks within a single day.
function layoutDay(blocks: Block[]): void {
  const sorted = blocks.sort((a, b) => a.meeting.start - b.meeting.start)
  let cluster: Block[] = []
  let clusterEnd = -1

  const flush = () => {
    if (!cluster.length) return
    const laneEnds: number[] = []
    for (const b of cluster) {
      let lane = laneEnds.findIndex((end) => end <= b.meeting.start)
      if (lane === -1) {
        lane = laneEnds.length
        laneEnds.push(b.meeting.end)
      } else {
        laneEnds[lane] = b.meeting.end
      }
      b.lane = lane
    }
    for (const b of cluster) b.lanes = laneEnds.length
    cluster = []
    clusterEnd = -1
  }

  for (const b of sorted) {
    if (b.meeting.start >= clusterEnd && cluster.length) flush()
    cluster.push(b)
    clusterEnd = Math.max(clusterEnd, b.meeting.end)
  }
  flush()
}

const PALETTE_HUES = [262, 200, 145, 24, 340, 50, 95, 305, 175, 0]

function courseHue(course: string, index: number): number {
  return PALETTE_HUES[index % PALETTE_HUES.length] ?? (course.length * 37) % 360
}

function fmtClock(min: number): string {
  const h = Math.floor(min / 60)
  const m = min % 60
  const period = h >= 12 ? 'pm' : 'am'
  const h12 = h % 12 === 0 ? 12 : h % 12
  return m === 0 ? `${h12} ${period}` : `${h12}:${String(m).padStart(2, '0')} ${period}`
}

const HOUR_HEIGHT = 58

/* ------------------------------------------------------------------ *
 * Components
 * ------------------------------------------------------------------ */

const WEEKDAY = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']

function Timetable({
  term,
  sections,
  colorFor,
  sheetNo,
  sheetTotal,
}: {
  term: string
  sections: Section[]
  colorFor: (course: string) => number
  sheetNo: number
  sheetTotal: number
}) {
  // Collect every (section, meeting) block.
  const blocks: Block[] = []
  for (const section of sections) {
    for (const meeting of section.meetings) {
      blocks.push({ section, meeting, lane: 0, lanes: 1 })
    }
  }

  if (!blocks.length) return null

  // Always show the weekday columns (Mon–Fri) even when a day has no classes,
  // so the week reads correctly; only add the weekend when it's actually used.
  const days = DAY_ORDER.filter((d) =>
    d === 'Sat' || d === 'Sun'
      ? blocks.some((b) => b.meeting.day === d)
      : true,
  )
  const minStart = Math.min(...blocks.map((b) => b.meeting.start))
  const maxEnd = Math.max(...blocks.map((b) => b.meeting.end))
  const dayStart = Math.floor(minStart / 60) * 60
  const dayEnd = Math.ceil(maxEnd / 60) * 60
  const pxPerMin = HOUR_HEIGHT / 60
  const bodyHeight = (dayEnd - dayStart) * pxPerMin
  // Extra room so the final hour label isn't clipped by the rounded corner.
  const colHeight = bodyHeight + 16

  // Measured ruler: a tick every 30 min, labelled on the hour.
  const ticks: { min: number; major: boolean }[] = []
  for (let m = dayStart; m <= dayEnd; m += 30) {
    ticks.push({ min: m, major: m % 60 === 0 })
  }

  // The live "now" redline — only on today's column, within range.
  const now = new Date()
  const todayName = WEEKDAY[now.getDay()]
  const nowMin = now.getHours() * 60 + now.getMinutes()
  const nowTop = (nowMin - dayStart) * pxPerMin
  const showNow = nowMin >= dayStart && nowMin <= dayEnd

  // Lay out lanes per day.
  for (const day of days) {
    layoutDay(blocks.filter((b) => b.meeting.day === day))
  }

  return (
    <section className="tt">
      <div className="sheet-cap">
        <span className="sheet-no">
          SHEET {String(sheetNo).padStart(2, '0')} /{' '}
          {String(sheetTotal).padStart(2, '0')}
        </span>
        <h2 className="sheet-term">{term}</h2>
      </div>
      <div
        className="cal"
        style={{ gridTemplateColumns: `64px repeat(${days.length}, 1fr)` }}
      >
        {/* header row */}
        <div className="cal-corner" />
        {days.map((d) => (
          <div key={d} className="cal-dayhead">
            {d}
          </div>
        ))}

        {/* time axis */}
        <div className="cal-axis" style={{ height: colHeight }}>
          {ticks.map((t) => (
            <div
              key={t.min}
              className={`cal-tick ${t.major ? 'major' : 'minor'}`}
              style={{ top: (t.min - dayStart) * pxPerMin }}
            >
              {t.major && <span className="tick-label">{fmtClock(t.min)}</span>}
              <span className="tick-mark" />
            </div>
          ))}
        </div>

        {/* day columns */}
        {days.map((day) => (
          <div key={day} className="cal-col" style={{ height: colHeight }}>
            {ticks
              .filter((t) => t.min > dayStart && t.min < dayEnd)
              .map((t) => (
                <div
                  key={t.min}
                  className={`cal-line ${t.major ? '' : 'minor'}`}
                  style={{ top: (t.min - dayStart) * pxPerMin }}
                />
              ))}
            {showNow && day === todayName && (
              <div className="now-line" style={{ top: nowTop }} />
            )}
            {blocks
              .filter((b) => b.meeting.day === day)
              .map((b, i) => {
                const hue = colorFor(b.section.course)
                const top = (b.meeting.start - dayStart) * pxPerMin
                const height = (b.meeting.end - b.meeting.start) * pxPerMin
                const width = `calc(${100 / b.lanes}% - 4px)`
                const left = `calc(${(100 / b.lanes) * b.lane}% + 2px)`
                return (
                  <div
                    key={i}
                    className="event"
                    title={`${b.section.course} ${b.section.title}\n${b.section.section} · ${b.section.format}\n${fmtClock(b.meeting.start)} – ${fmtClock(b.meeting.end)}\n${b.meeting.building} ${b.meeting.room}${b.section.instructor ? '\n' + b.section.instructor : ''}`}
                    style={{
                      top,
                      height,
                      width,
                      left,
                      animationDelay: `${i * 22}ms`,
                      '--hue': hue,
                    } as React.CSSProperties}
                  >
                    <div className="event-top">
                      <span className="event-course">{b.section.course}</span>
                      <span className="event-fmt">
                        {FORMAT_ABBR[b.section.format.toLowerCase()] ??
                          b.section.format.slice(0, 3).toUpperCase()}
                      </span>
                    </div>
                    {height > 34 && (
                      <div className="event-time">
                        {fmtClock(b.meeting.start)}–{fmtClock(b.meeting.end)}
                      </div>
                    )}
                    {height > 50 && (
                      <div className="event-loc">
                        {b.meeting.building} {b.meeting.room}
                      </div>
                    )}
                  </div>
                )
              })}
          </div>
        ))}
      </div>
    </section>
  )
}

/* ------------------------------------------------------------------ *
 * App
 * ------------------------------------------------------------------ */

function App() {
  const [sections, setSections] = useState<Section[] | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [fileName, setFileName] = useState<string | null>(null)
  const inputRef = useRef<HTMLInputElement>(null)

  async function ingest(data: ArrayBuffer, name: string) {
    try {
      const parsed = parseWorkbook(data)
      if (!parsed.length) throw new Error('No course rows found in this file.')
      setSections(parsed)
      setFileName(name)
      setError(null)
    } catch (e) {
      setSections(null)
      setError(e instanceof Error ? e.message : 'Failed to parse file.')
    }
  }

  async function onFile(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0]
    if (!file) return
    await ingest(await file.arrayBuffer(), file.name)
    e.target.value = '' // allow re-uploading the same file
  }

  // Stable colour assignment across both tables.
  const courseColors = new Map<string, number>()
  if (sections) {
    const unique = [...new Set(sections.map((s) => s.course))]
    unique.forEach((c, i) => courseColors.set(c, courseHue(c, i)))
  }
  const colorFor = (course: string) => courseColors.get(course) ?? 262

  const terms = sections
    ? [...new Set(sections.map((s) => s.term))].sort()
    : []

  return (
    <main className="page">
      <header className="sheet-head">
        <div className="sh-top">
          <div className="sh-id">
            <svg
              className="sh-mark"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.6"
              aria-hidden="true"
            >
              <rect x="2.5" y="2.5" width="19" height="19" rx="1.5" />
              <path d="M2.5 8h19M9 8v13.5M15 8v13.5" />
              <rect x="3.5" y="10" width="4.2" height="5" rx="0.6" fill="currentColor" stroke="none" />
              <rect x="10" y="13" width="4.2" height="7" rx="0.6" fill="currentColor" stroke="none" opacity="0.55" />
            </svg>
            <div>
              <p className="eyebrow">Workday export → weekly grid</p>
              <h1 className="wordmark">Schedule Visualizer</h1>
            </div>
          </div>

          <dl className="titleblock">
            <div className="tb-cell">
              <dt>Source</dt>
              <dd title={fileName ?? undefined}>{fileName ?? '—'}</dd>
            </div>
            <div className="tb-cell">
              <dt>Sections</dt>
              <dd>{sections ? sections.length : '—'}</dd>
            </div>
            <div className="tb-cell">
              <dt>Terms</dt>
              <dd>{terms.length || '—'}</dd>
            </div>
          </dl>
        </div>

        <div className="sh-actions">
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx"
            onChange={onFile}
            hidden
          />
          <button
            type="button"
            className="btn primary"
            onClick={() => inputRef.current?.click()}
          >
            Upload .xlsx
          </button>
          {error ? (
            <p className="error">{error}</p>
          ) : (
            fileName && (
              <p className="filehint">
                Reading <b>{fileName}</b>
              </p>
            )
          )}
        </div>
      </header>

      {terms.length > 0 && sections && (
        <div className="tables">
          {terms.map((term, i) => (
            <Timetable
              key={term}
              term={term}
              sheetNo={i + 1}
              sheetTotal={terms.length}
              sections={sections.filter((s) => s.term === term)}
              colorFor={colorFor}
            />
          ))}
        </div>
      )}

      {!sections && <Specimen />}
    </main>
  )
}

/* ------------------------------------------------------------------ *
 * Specimen — the empty state shows sample output, captioned like a plate
 * ------------------------------------------------------------------ */

function Specimen() {
  // hue, day-column (0-3), top%, height%, course, room
  const demo: [number, number, number, number, string, string][] = [
    [262, 0, 6, 22, 'CPSC 313', 'HENN 200'],
    [200, 1, 30, 18, 'MATH 200', 'MATX 1100'],
    [262, 2, 6, 22, 'CPSC 313', 'HENN 200'],
    [145, 1, 56, 28, 'PHYS 158', 'HEBB 100'],
    [24, 3, 40, 24, 'ENGL 110', 'BUCH D204'],
    [200, 3, 70, 18, 'MATH 200', 'MATX 1100'],
  ]
  const cols = ['Mon', 'Tue', 'Wed', 'Thu']
  return (
    <div className="empty">
      <div className="empty-head">
        <span className="empty-tag">SPECIMEN</span>
        <h2 className="empty-title">Your week, drawn to scale</h2>
      </div>
      <p className="empty-sub">
        Export <b>View My Courses</b> from Workday as <code>.xlsx</code>, then
        drop it above. Overlapping sections split into lanes automatically — one
        plate per term.
      </p>
      <div className="specimen" aria-hidden="true">
        <div className="spec-head corner" />
        {cols.map((c) => (
          <div key={c} className="spec-head">
            {c}
          </div>
        ))}
        <div className="spec-axis" />
        {cols.map((_, col) => (
          <div key={col} className="spec-col">
            {demo
              .filter((d) => d[1] === col)
              .map((d, i) => (
                <div
                  key={i}
                  className="spec-block"
                  style={
                    {
                      top: `${d[2]}%`,
                      height: `${d[3]}%`,
                      '--hue': d[0],
                    } as React.CSSProperties
                  }
                >
                  {d[4]}
                  <small>{d[5]}</small>
                </div>
              ))}
          </div>
        ))}
      </div>
    </div>
  )
}

export default App
