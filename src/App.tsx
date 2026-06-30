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

function Timetable({
  term,
  sections,
  colorFor,
}: {
  term: string
  sections: Section[]
  colorFor: (course: string) => number
}) {
  // Collect every (section, meeting) block.
  const blocks: Block[] = []
  for (const section of sections) {
    for (const meeting of section.meetings) {
      blocks.push({ section, meeting, lane: 0, lanes: 1 })
    }
  }

  if (!blocks.length) return null

  const days = DAY_ORDER.filter((d) => blocks.some((b) => b.meeting.day === d))
  const minStart = Math.min(...blocks.map((b) => b.meeting.start))
  const maxEnd = Math.max(...blocks.map((b) => b.meeting.end))
  const dayStart = Math.floor(minStart / 60) * 60
  const dayEnd = Math.ceil(maxEnd / 60) * 60
  const pxPerMin = HOUR_HEIGHT / 60
  const bodyHeight = (dayEnd - dayStart) * pxPerMin
  // Extra room so the final hour label isn't clipped by the rounded corner.
  const colHeight = bodyHeight + 16

  const hours: number[] = []
  for (let h = dayStart; h <= dayEnd; h += 60) hours.push(h)

  // Lay out lanes per day.
  for (const day of days) {
    layoutDay(blocks.filter((b) => b.meeting.day === day))
  }

  return (
    <section className="tt">
      <h2>{term}</h2>
      <div
        className="cal"
        style={{ gridTemplateColumns: `56px repeat(${days.length}, 1fr)` }}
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
          {hours.map((h) => (
            <div
              key={h}
              className="cal-tick"
              style={{ top: (h - dayStart) * pxPerMin }}
            >
              <span>{fmtClock(h)}</span>
            </div>
          ))}
        </div>

        {/* day columns */}
        {days.map((day) => (
          <div key={day} className="cal-col" style={{ height: colHeight }}>
            {hours.slice(0, -1).map((h) => (
              <div
                key={h}
                className="cal-line"
                style={{ top: (h - dayStart) * pxPerMin }}
              />
            ))}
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

  async function loadExample() {
    try {
      const res = await fetch('/schedule.xlsx')
      if (!res.ok) throw new Error('Example file not found.')
      await ingest(await res.arrayBuffer(), 'schedule.xlsx')
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Failed to load example.')
    }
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
      <header className="page-head">
        <h1>Schedule Visualizer</h1>
        <p className="subtitle">
          Upload your Workday <code>View My Courses</code> export to see your
          weekly timetables.
        </p>
        <div className="actions">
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
          <button type="button" className="btn ghost" onClick={loadExample}>
            Load example
          </button>
        </div>
        {fileName && !error && (
          <p className="filehint">
            Showing <strong>{fileName}</strong> · {sections?.length} sections
          </p>
        )}
        {error && <p className="error">⚠ {error}</p>}
      </header>

      {terms.length > 0 && sections && (
        <div className="tables">
          {terms.map((term) => (
            <Timetable
              key={term}
              term={term}
              sections={sections.filter((s) => s.term === term)}
              colorFor={colorFor}
            />
          ))}
        </div>
      )}

      {!sections && !error && (
        <div className="empty">
          <p>No schedule loaded yet.</p>
        </div>
      )}
    </main>
  )
}

export default App
