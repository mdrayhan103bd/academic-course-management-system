import { AcademicDB, ClassSession, Weekday } from '@/lib/types';

export interface CourseTheme {
  accentBorder: string;
  accentBg: string;
  badgeCls: string;
  dotCls: string;
  headerBg: string;
  lightCard: string;
}

const THEMES: Record<string, CourseTheme> = {
  C01: {
    accentBorder: 'border-l-indigo-600',
    accentBg: 'bg-indigo-600',
    badgeCls: 'bg-indigo-50 text-indigo-800 border-indigo-200',
    dotCls: 'bg-indigo-500',
    headerBg: 'bg-indigo-900',
    lightCard: 'bg-indigo-50/40 border-indigo-200/80'
  },
  C02: {
    accentBorder: 'border-l-sky-600',
    accentBg: 'bg-sky-600',
    badgeCls: 'bg-sky-50 text-sky-800 border-sky-200',
    dotCls: 'bg-sky-500',
    headerBg: 'bg-sky-900',
    lightCard: 'bg-sky-50/40 border-sky-200/80'
  },
  C03: {
    accentBorder: 'border-l-emerald-600',
    accentBg: 'bg-emerald-600',
    badgeCls: 'bg-emerald-50 text-emerald-800 border-emerald-200',
    dotCls: 'bg-emerald-500',
    headerBg: 'bg-emerald-900',
    lightCard: 'bg-emerald-50/40 border-emerald-200/80'
  },
  C04: {
    accentBorder: 'border-l-amber-600',
    accentBg: 'bg-amber-600',
    badgeCls: 'bg-amber-50 text-amber-900 border-amber-200',
    dotCls: 'bg-amber-500',
    headerBg: 'bg-amber-900',
    lightCard: 'bg-amber-50/40 border-amber-200/80'
  },
  C05: {
    accentBorder: 'border-l-violet-600',
    accentBg: 'bg-violet-600',
    badgeCls: 'bg-violet-50 text-violet-800 border-violet-200',
    dotCls: 'bg-violet-500',
    headerBg: 'bg-violet-900',
    lightCard: 'bg-violet-50/40 border-violet-200/80'
  },
  C06: {
    accentBorder: 'border-l-rose-600',
    accentBg: 'bg-rose-600',
    badgeCls: 'bg-rose-50 text-rose-800 border-rose-200',
    dotCls: 'bg-rose-500',
    headerBg: 'bg-rose-900',
    lightCard: 'bg-rose-50/40 border-rose-200/80'
  }
};

const FALLBACK_THEME: CourseTheme = {
  accentBorder: 'border-l-slate-600',
  accentBg: 'bg-slate-600',
  badgeCls: 'bg-slate-100 text-slate-800 border-slate-300',
  dotCls: 'bg-slate-500',
  headerBg: 'bg-slate-800',
  lightCard: 'bg-slate-50 border-slate-200'
};

export function getCourseTheme(courseId: string): CourseTheme {
  return THEMES[courseId] || FALLBACK_THEME;
}

export function getDefaultOperationalDate(startDate: string, endDate: string): string {
  const now = new Date();
  const localIso = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  if (localIso >= startDate && localIso <= endDate) return localIso;
  return startDate;
}

export function shiftIsoDate(dateStr: string, deltaDays: number, minDate: string, maxDate: string): string {
  const [y, m, d] = dateStr.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + deltaDays));
  const iso = dt.toISOString().slice(0, 10);
  if (iso < minDate) return minDate;
  if (iso > maxDate) return maxDate;
  return iso;
}

export function getSurroundingWeekDates(anchorDate: string, minDate: string, maxDate: string): {
  date: string;
  dayNum: string;
  shortDay: string;
  weekday: Weekday;
  inRange: boolean;
}[] {
  const [y, m, d] = anchorDate.split('-').map(Number);
  const anchorUtc = new Date(Date.UTC(y, m - 1, d));
  // Align ribbon Saturday -> Friday for Bangladesh academic week
  const jsDay = anchorUtc.getUTCDay(); // 0=Sun..6=Sat
  const offsetFromSat = (jsDay + 1) % 7;
  const satUtc = new Date(Date.UTC(y, m - 1, d - offsetFromSat));
  const names: Weekday[] = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  const out = [];
  for (let i = 0; i < 7; i++) {
    const cur = new Date(satUtc.getTime() + i * 86400000);
    const iso = cur.toISOString().slice(0, 10);
    const wd = names[cur.getUTCDay()];
    out.push({
      date: iso,
      dayNum: iso.slice(8, 10),
      shortDay: wd.slice(0, 3),
      weekday: wd,
      inRange: iso >= minDate && iso <= maxDate
    });
  }
  return out;
}

export function formatDailyNoticeText(
  db: AcademicDB,
  dateStr: string,
  sessions: ClassSession[],
  instituteTitle = 'দৈনিক ক্লাস রুটিন (Daily Class Routine)'
): string {
  const courseMap = new Map(db.courses.map(c => [c.courseId, c.courseName]));
  const subjectMap = new Map(db.subjects.map(s => [s.subjectId, s.subjectName]));
  const teacherMap = new Map(db.teachers.map(t => [t.teacherId, t.teacherName]));
  const roomMap = new Map(db.rooms.map(r => [r.roomId, r.roomName]));
  const [y, m, d] = dateStr.split('-').map(Number);
  const wdName = new Date(Date.UTC(y, m - 1, d)).toLocaleDateString('en-US', { weekday: 'long', timeZone: 'UTC' });

  const lines: string[] = [
    `*${instituteTitle}*`,
    `📅 Date: ${dateStr} (${wdName})`,
    `🏫 Total Main Classes: ${sessions.length}`,
    ''
  ];

  const byCourse = new Map<string, ClassSession[]>();
  for (const s of sessions) {
    if (!byCourse.has(s.courseId)) byCourse.set(s.courseId, []);
    byCourse.get(s.courseId)!.push(s);
  }

  for (const [cid, list] of byCourse.entries()) {
    list.sort((a, b) => a.periodId.localeCompare(b.periodId));
    const first = list[0];
    const track = first.batchTrack ? ` [${first.batchTrack}]` : '';
    lines.push(`📘 *${courseMap.get(cid) || cid}*${track}`);
    lines.push(
      `👨‍🏫 ${teacherMap.get(first.teacherId) || first.teacherId} • 📖 ${subjectMap.get(first.subjectId) || first.subjectId} • 🚪 ${roomMap.get(first.roomId) || first.roomId}`
    );
    lines.push(
      `🕒 Slots: ${list.map(x => `${x.periodId} (${x.startTime})`).join(', ')}`
    );
    lines.push('');
  }

  const scDay = db.shortCourseSessions.filter(sc => sc.scheduledDate === dateStr);
  if (scDay.length > 0) {
    lines.push('⭐ *Short Courses:*');
    for (const sc of scDay) {
      lines.push(
        `• ${sc.shortCourseTitle}: ${sc.subjectName} — ${teacherMap.get(sc.teacherId) || sc.teacherId} (${sc.periodId}, ${roomMap.get(sc.roomId) || sc.roomId})`
      );
    }
  }

  return lines.join('\n').trim();
}
