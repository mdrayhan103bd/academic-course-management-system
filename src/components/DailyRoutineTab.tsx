'use client';

import React, { useMemo, useState } from 'react';
import {
  Calendar, Check, CheckCircle2, ChevronLeft, ChevronRight, Copy, Edit3,
  FileSpreadsheet, Grid, List, Printer, Search, UserCheck, Users
} from 'lucide-react';
import { AcademicDB, ClassSession, Weekday } from '@/lib/types';
import { exportSingleSheetXlsx } from '@/lib/excelSync';
import { getWeekday } from '@/lib/engine';
import {
  formatDailyNoticeText, getCourseTheme, getDefaultOperationalDate,
  getSurroundingWeekDates, shiftIsoDate
} from '@/lib/courseTheme';

const PERIODS = ['P1', 'P2', 'P3', 'P4'];

function getWeekdayBn(dateStr: string): string {
  const [y, m, d] = dateStr.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  const map = [
    'Sunday (রবিবার)',
    'Monday (সোমবার)',
    'Tuesday (মঙ্গলবার)',
    'Wednesday (বুধবার)',
    'Thursday (বৃহস্পতিবার)',
    'Friday (শুক্রবার)',
    'Saturday (শনিবার)'
  ];
  return map[dt.getUTCDay()];
}

function statusPillClass(st: string) {
  if (st === 'Completed') return 'bg-emerald-100 text-emerald-800 border-emerald-200';
  if (st === 'Cancelled') return 'bg-rose-100 text-rose-800 border-rose-200';
  if (st === 'Rescheduled' || st === 'Pending') return 'bg-amber-100 text-amber-800 border-amber-200';
  return 'bg-sky-100 text-sky-800 border-sky-200';
}

export default function DailyRoutineTab({
  db,
  dailyDate,
  setDailyDate,
  viewMode,
  setViewMode,
  onToggleStatus,
  onBulkCourseComplete,
  onOpenEditModal
}: {
  db: AcademicDB;
  dailyDate: string;
  setDailyDate: (date: string) => void;
  viewMode: 'grid' | 'list' | 'printPreview';
  setViewMode: (m: 'grid' | 'list' | 'printPreview') => void;
  onToggleStatus: (classId: string, nextStatus: ClassSession['classStatus']) => void;
  onBulkCourseComplete: (courseId: string, date: string) => void;
  onOpenEditModal: (session: ClassSession) => void;
}) {
  const [courseFilter, setCourseFilter] = useState<string>('All');
  const [dailySearch, setDailySearch] = useState('');
  const [showStandbyPanel, setShowStandbyPanel] = useState(false);
  const [copiedNotice, setCopiedNotice] = useState(false);

  // Print Studio options
  const [printLayout, setPrintLayout] = useState<'landscape' | 'portrait'>('landscape');
  const [printTitle, setPrintTitle] = useState('বিদ্যাবাড়ি — দৈনিক ক্লাস রুটিন ও উপস্থিতি শিট (Daily Academic Schedule)');
  const [includeTopics, setIncludeTopics] = useState(true);
  const [includeSignOff, setIncludeSignOff] = useState(true);
  const [includeStandbyFooter, setIncludeStandbyFooter] = useState(true);

  const courseMap = useMemo(() => new Map(db.courses.map(c => [c.courseId, c])), [db.courses]);
  const subjectMap = useMemo(() => new Map(db.subjects.map(s => [s.subjectId, s])), [db.subjects]);
  const teacherMap = useMemo(() => new Map(db.teachers.map(t => [t.teacherId, t])), [db.teachers]);
  const roomMap = useMemo(() => new Map(db.rooms.map(r => [r.roomId, r])), [db.rooms]);
  const bookMap = useMemo(() => new Map(db.books.map(b => [b.bookId, b])), [db.books]);
  const chapterMap = useMemo(() => new Map(db.chapters.map(c => [c.chapterId, c])), [db.chapters]);

  const weekStrip = useMemo(() => {
    const days = getSurroundingWeekDates(dailyDate, db.setup.startDate, db.setup.endDate);
    const counts = new Map<string, number>();
    for (const s of db.classSessions) {
      if (s.classStatus !== 'Cancelled') counts.set(s.scheduledDate, (counts.get(s.scheduledDate) || 0) + 1);
    }
    return days.map(d => ({ ...d, count: counts.get(d.date) || 0 }));
  }, [dailyDate, db.setup.startDate, db.setup.endDate, db.classSessions]);

  const allTodaySessions = useMemo(
    () => db.classSessions.filter(s => s.scheduledDate === dailyDate),
    [db.classSessions, dailyDate]
  );

  const daySessions = useMemo(() => {
    const q = dailySearch.trim().toLowerCase();
    return allTodaySessions.filter(s => {
      if (courseFilter !== 'All' && s.courseId !== courseFilter) return false;
      if (!q) return true;
      const cName = (courseMap.get(s.courseId)?.courseName || '').toLowerCase();
      const sName = (subjectMap.get(s.subjectId)?.subjectName || '').toLowerCase();
      const tName = (teacherMap.get(s.teacherId)?.teacherName || '').toLowerCase();
      const rName = (roomMap.get(s.roomId)?.roomName || '').toLowerCase();
      const bt = (s.batchTrack || '').toLowerCase();
      return cName.includes(q) || sName.includes(q) || tName.includes(q) || rName.includes(q) || bt.includes(q);
    });
  }, [allTodaySessions, courseFilter, dailySearch, courseMap, subjectMap, teacherMap, roomMap]);

  const dayShortCourses = useMemo(
    () => db.shortCourseSessions.filter(sc => sc.scheduledDate === dailyDate),
    [db.shortCourseSessions, dailyDate]
  );

  const gridLookup = useMemo(() => {
    const map = new Map<string, ClassSession[]>();
    for (const s of daySessions) {
      const key = `${s.roomId}|${s.periodId}`;
      if (!map.has(key)) map.set(key, []);
      map.get(key)!.push(s);
    }
    return map;
  }, [daySessions]);

  const courseDayCards = useMemo(() => {
    return db.courses
      .filter(c => c.courseType === 'Main' && (courseFilter === 'All' || c.courseId === courseFilter))
      .map(c => {
        const list = allTodaySessions.filter(s => s.courseId === c.courseId);
        const first = list[0];
        const doneCount = list.filter(s => s.classStatus === 'Completed').length;
        return {
          course: c,
          sessions: list,
          teacherName: first ? teacherMap.get(first.teacherId)?.teacherName || first.teacherId : 'Rest / Deferred',
          subjectName: first ? subjectMap.get(first.subjectId)?.subjectName || first.subjectId : '5-Room Rotation',
          roomName: first ? (roomMap.get(first.roomId)?.roomName || first.roomId) : '—',
          batchTrack: first?.batchTrack || '',
          doneCount
        };
      });
  }, [db.courses, allTodaySessions, courseFilter, teacherMap, subjectMap, roomMap]);

  // Period-by-period free rooms & verified OK standby teachers
  const periodStandby = useMemo(() => {
    const wd: Weekday = getWeekday(dailyDate);
    const availMap = new Map(db.availability.map(a => [a.teacherId, a[wd] || '-']));
    return PERIODS.map(pid => {
      const inPeriod = allTodaySessions.filter(s => s.periodId === pid && s.classStatus !== 'Cancelled');
      const scInPeriod = dayShortCourses.filter(sc => sc.periodId === pid && sc.classStatus !== 'Cancelled');
      const busyTeachers = new Set([...inPeriod.map(s => s.teacherId), ...scInPeriod.map(s => s.teacherId)]);
      const busyRooms = new Set([...inPeriod.map(s => s.roomId), ...scInPeriod.map(s => s.roomId)]);
      const freeRooms = db.rooms.filter(r => !busyRooms.has(r.roomId));
      const freeTeachers = db.teachers.filter(t => availMap.get(t.teacherId) === 'OK' && !busyTeachers.has(t.teacherId));
      return { periodId: pid, freeRooms, freeTeachers };
    });
  }, [dailyDate, db.availability, db.rooms, db.teachers, allTodaySessions, dayShortCourses]);

  const totalCompletedToday = daySessions.filter(s => s.classStatus === 'Completed').length;
  const activeHoliday = db.holidays.find(h => h.date === dailyDate && h.status === 'Active');

  const handleExportDailyXlsx = async () => {
    const rows = daySessions.map(s => ({
      'Class ID': s.classId,
      Date: s.scheduledDate,
      Track: s.batchTrack || '',
      Period: s.periodId,
      Time: `${s.startTime}-${s.endTime} ${db.setup.timeMode}`,
      Course: courseMap.get(s.courseId)?.courseName || s.courseId,
      Subject: subjectMap.get(s.subjectId)?.subjectName || s.subjectId,
      Teacher: teacherMap.get(s.teacherId)?.teacherName || s.teacherId,
      Room: roomMap.get(s.roomId)?.roomName || s.roomId,
      Book: bookMap.get(s.bookId)?.bookName || s.bookId,
      Chapter: chapterMap.get(s.chapterId)?.chapterName || s.chapterId,
      Status: s.classStatus
    }));
    await exportSingleSheetXlsx(`Daily_Routine_${dailyDate}.xlsx`, `Routine ${dailyDate}`, rows);
  };

  const handleCopyNotice = async () => {
    const txt = formatDailyNoticeText(db, dailyDate, daySessions, printTitle);
    try {
      await navigator.clipboard.writeText(txt);
      setCopiedNotice(true);
      setTimeout(() => setCopiedNotice(false), 2500);
    } catch {
      // Ignore if browser restricts clipboard
    }
  };

  const triggerPrint = () => {
    window.print();
  };

  return (
    <div className="space-y-4">
      <style media="print">{`@page { size: A4 ${printLayout}; margin: 8mm; }`}</style>

      {/* Interactive Daily Control Bar (Hidden in Print) */}
      <div className="bg-white rounded-2xl border border-slate-200/80 p-3.5 sm:p-4 shadow-xs space-y-3 no-print">
        <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
          <div className="flex items-start sm:items-center gap-3 min-w-0">
            <div className="w-10 h-10 rounded-xl bg-gradient-to-br from-[#1B365D] to-[#0F2342] text-white flex items-center justify-center shrink-0 shadow-xs">
              <Calendar className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
                <h2 className="font-bold text-[#1B365D] text-sm sm:text-lg">Daily Schedule &amp; Print Studio</h2>
                <span className="px-2.5 py-0.5 rounded-full text-[11px] sm:text-xs font-bold bg-sky-100 text-sky-900">
                  {getWeekdayBn(dailyDate)}
                </span>
                {activeHoliday && (
                  <span className="px-2.5 py-0.5 rounded-full text-[11px] sm:text-xs font-bold bg-rose-100 text-rose-800 border border-rose-200">
                    Holiday: {activeHoliday.holidayName}
                  </span>
                )}
              </div>
              <p className="text-[11px] sm:text-xs text-slate-500 mt-0.5">
                5 Classrooms (Room 101–105) • {daySessions.length} Classes ({totalCompletedToday} Completed)
                {dayShortCourses.length > 0 ? ` • ${dayShortCourses.length} Short Course` : ''}
              </p>
            </div>
          </div>

          {/* Action Buttons */}
          <div className="flex flex-col sm:flex-row sm:flex-wrap items-stretch sm:items-center gap-2 text-xs">
            <div className="grid grid-cols-3 sm:flex items-center bg-slate-100 p-1 rounded-xl border border-slate-200 w-full sm:w-auto">
              <button
                onClick={() => setViewMode('grid')}
                className={`flex items-center justify-center gap-1 px-2 sm:px-2.5 py-1.5 rounded-lg font-semibold transition truncate ${
                  viewMode === 'grid' ? 'bg-white text-[#1B365D] shadow-xs' : 'text-slate-600'
                }`}
              >
                <Grid className="w-3.5 h-3.5 shrink-0" /> <span>5×4 Board</span>
              </button>
              <button
                onClick={() => setViewMode('list')}
                className={`flex items-center justify-center gap-1 px-2 sm:px-2.5 py-1.5 rounded-lg font-semibold transition truncate ${
                  viewMode === 'list' ? 'bg-white text-[#1B365D] shadow-xs' : 'text-slate-600'
                }`}
              >
                <List className="w-3.5 h-3.5 shrink-0" /> <span>List</span>
              </button>
              <button
                onClick={() => setViewMode('printPreview')}
                className={`flex items-center justify-center gap-1 px-2 sm:px-2.5 py-1.5 rounded-lg font-semibold transition truncate ${
                  viewMode === 'printPreview' ? 'bg-[#1B365D] text-white shadow-xs' : 'text-slate-600'
                }`}
              >
                <Printer className="w-3.5 h-3.5 shrink-0" /> <span>Print Studio</span>
              </button>
            </div>

            <div className="grid grid-cols-3 sm:flex items-center gap-1.5 sm:gap-2">
              <button
                onClick={handleCopyNotice}
                className="flex items-center justify-center gap-1 px-2.5 sm:px-3 py-2 rounded-xl bg-sky-50 hover:bg-sky-100 text-[#1B365D] border border-sky-200 font-semibold"
                title="Copy WhatsApp / Messenger Daily Routine"
              >
                {copiedNotice ? <Check className="w-3.5 h-3.5 text-emerald-600 shrink-0" /> : <Copy className="w-3.5 h-3.5 shrink-0" />}
                <span className="truncate">{copiedNotice ? 'Copied!' : 'WhatsApp'}</span>
              </button>
              <button
                onClick={handleExportDailyXlsx}
                className="flex items-center justify-center gap-1 px-2.5 sm:px-3 py-2 rounded-xl bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 font-semibold"
              >
                <FileSpreadsheet className="w-3.5 h-3.5 shrink-0" /> <span className="truncate">.xlsx</span>
              </button>
              <button
                onClick={triggerPrint}
                className="flex items-center justify-center gap-1 px-2.5 sm:px-3.5 py-2 rounded-xl bg-[#1B365D] hover:bg-[#0F2342] text-white font-bold shadow-xs"
              >
                <Printer className="w-3.5 h-3.5 shrink-0" /> <span className="truncate">Print (A4)</span>
              </button>
            </div>
          </div>
        </div>

        {/* 7-Day Weekly Ribbon Strip */}
        <div className="grid grid-cols-7 gap-1.5 pt-2 border-t border-slate-100">
          {weekStrip.map(day => {
            const active = day.date === dailyDate;
            return (
              <button
                key={day.date}
                disabled={!day.inRange}
                onClick={() => setDailyDate(day.date)}
                className={`rounded-xl py-1.5 px-1 text-center border transition disabled:opacity-35 ${
                  active
                    ? 'bg-[#1B365D] text-white border-[#1B365D] shadow-xs'
                    : 'bg-slate-50/80 hover:bg-sky-50 text-slate-700 border-slate-200'
                }`}
              >
                <div className={`text-[10px] font-bold uppercase ${active ? 'text-sky-200' : 'text-slate-400'}`}>
                  {day.shortDay}
                </div>
                <div className="text-xs sm:text-sm font-extrabold leading-tight">{day.dayNum}</div>
                <div className={`text-[9px] font-semibold ${active ? 'text-emerald-200' : 'text-emerald-700'}`}>
                  {day.count} cls
                </div>
              </button>
            );
          })}
        </div>

        {/* Date Stepper, Search, Standby Toggle & Course Filter */}
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-2.5 pt-2 border-t border-slate-100">
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              onClick={() => setDailyDate(shiftIsoDate(dailyDate, -1, db.setup.startDate, db.setup.endDate))}
              className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700"
            >
              <ChevronLeft className="w-4 h-4" /> Prev
            </button>
            <input
              type="date"
              min={db.setup.startDate}
              max={db.setup.endDate}
              value={dailyDate}
              onChange={e => setDailyDate(e.target.value)}
              className="flex-1 sm:flex-initial min-w-[135px] border border-slate-300 rounded-lg px-2.5 py-1.5 text-xs bg-amber-50/70 font-bold text-[#1B365D]"
            />
            <button
              onClick={() => setDailyDate(shiftIsoDate(dailyDate, 1, db.setup.startDate, db.setup.endDate))}
              className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700"
            >
              Next <ChevronRight className="w-4 h-4" />
            </button>
            <button
              onClick={() => setDailyDate(getDefaultOperationalDate(db.setup.startDate, db.setup.endDate))}
              className="px-2.5 py-1.5 rounded-lg bg-sky-100 hover:bg-sky-200 text-xs font-bold text-[#1B365D]"
            >
              Today
            </button>
            <button
              onClick={() => setShowStandbyPanel(v => !v)}
              className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-bold border transition ${
                showStandbyPanel
                  ? 'bg-emerald-600 text-white border-emerald-600'
                  : 'bg-emerald-50 text-emerald-800 border-emerald-200 hover:bg-emerald-100'
              }`}
            >
              <UserCheck className="w-3.5 h-3.5" /> Free Rooms &amp; Standby
            </button>
          </div>

          <div className="flex flex-col sm:flex-row sm:items-center gap-2">
            <div className="relative">
              <Search className="w-3.5 h-3.5 absolute left-2.5 top-2.5 text-slate-400" />
              <input
                value={dailySearch}
                onChange={e => setDailySearch(e.target.value)}
                placeholder="Filter teacher, subject, track..."
                className="pl-8 pr-3 py-1.5 border border-slate-300 rounded-lg text-xs w-full sm:w-52 bg-slate-50 focus:bg-white outline-none"
              />
            </div>
            <div className="flex items-center gap-1.5 text-xs overflow-x-auto no-scrollbar pb-1 sm:pb-0 sm:flex-wrap">
              {['All', ...db.courses.filter(c => c.courseType === 'Main').map(c => c.courseId)].map(cid => {
                const mainCnt = db.courses.filter(c => c.courseType === 'Main').length;
                const label = cid === 'All' ? `All ${mainCnt}` : courseMap.get(cid)?.courseName || cid;
                const theme = getCourseTheme(cid);
                return (
                  <button
                    key={cid}
                    onClick={() => setCourseFilter(cid)}
                    className={`shrink-0 inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg font-semibold border transition ${
                      courseFilter === cid
                        ? 'bg-[#1B365D] text-white border-[#1B365D]'
                        : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                    }`}
                  >
                    {cid !== 'All' && <span className={`w-2 h-2 rounded-full ${theme.dotCls}`} />}
                    {label}
                  </button>
                );
              })}
            </div>
          </div>
        </div>

        {/* Period-by-Period Free Rooms & Verified OK Standby Teachers Drawer */}
        {showStandbyPanel && (
          <div className="rounded-xl bg-emerald-50/70 border border-emerald-200 p-3 grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-2.5 text-xs">
            {periodStandby.map(ps => (
              <div key={ps.periodId} className="rounded-lg bg-white border border-emerald-200/80 p-2.5 space-y-1.5">
                <div className="flex items-center justify-between font-bold text-[#1B365D]">
                  <span>{ps.periodId} Availability</span>
                  <span className="text-[10px] px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800">
                    {ps.freeRooms.length} Free Room(s)
                  </span>
                </div>
                <div className="text-[11px] text-slate-600">
                  <b>Free Rooms:</b> {ps.freeRooms.length ? ps.freeRooms.map(r => r.roomName).join(', ') : 'All 5 Booked'}
                </div>
                <div className="text-[11px] text-emerald-900 leading-snug">
                  <b>Standby OK ({ps.freeTeachers.length}):</b>{' '}
                  {ps.freeTeachers.length ? ps.freeTeachers.map(t => t.teacherName).join(', ') : 'None free'}
                </div>
              </div>
            ))}
          </div>
        )}

        {/* Today's Course-Day Assignments Strip */}
        <div className="grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-6 gap-2 sm:gap-2.5 pt-1">
          {courseDayCards.map(({ course, sessions, teacherName, subjectName, roomName, batchTrack, doneCount }) => {
            const theme = getCourseTheme(course.courseId);
            return (
              <div key={course.courseId} className={`rounded-xl border border-l-4 ${theme.accentBorder} bg-slate-50/70 border-slate-200 p-2.5 sm:p-3 flex flex-col justify-between gap-2 min-w-0`}>
                <div>
                  <div className="flex items-center justify-between gap-1">
                    <span className="font-bold text-xs text-[#1B365D] truncate">{course.courseName}</span>
                    <span className="text-[10px] font-bold px-1.5 py-0.5 rounded bg-white border border-slate-200 text-slate-600 shrink-0">
                      {roomName}
                    </span>
                  </div>
                  <div className="mt-1 flex items-center gap-1 text-xs font-semibold text-slate-800">
                    <Users className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                    <span className="truncate">{teacherName}</span>
                  </div>
                  <div className="text-[11px] text-slate-600 truncate" title={subjectName}>{subjectName}</div>
                  {batchTrack && (
                    <span className={`inline-block mt-1 px-1.5 py-0.5 rounded text-[9px] font-bold border ${theme.badgeCls}`}>
                      {batchTrack}
                    </span>
                  )}
                </div>
                <div className="flex items-center justify-between gap-1 pt-1.5 border-t border-slate-200/70 text-[10px] sm:text-[11px]">
                  <span className="font-semibold text-slate-600">{doneCount}/{sessions.length} Done</span>
                  {sessions.length > 0 && doneCount < sessions.length && (
                    <button
                      onClick={() => onBulkCourseComplete(course.courseId, dailyDate)}
                      className="px-1.5 sm:px-2 py-0.5 rounded bg-emerald-600 hover:bg-emerald-700 text-white font-semibold shrink-0"
                    >
                      Mark Done
                    </button>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      </div>

      {/* GRID VIEW: 5 Rooms × 4 Periods Interactive Matrix */}
      {viewMode === 'grid' && (
        <>
          {/* Mobile Room-by-Room Card Stack */}
          <div className="md:hidden space-y-3 no-print">
            {db.rooms.map(room => {
              const roomBusyCount = PERIODS.reduce((acc, pid) => acc + (gridLookup.get(`${room.roomId}|${pid}`)?.length || 0), 0);
              return (
                <div key={room.roomId} className="bg-white rounded-2xl border border-slate-200/80 shadow-xs overflow-hidden">
                  <div className="bg-[#1B365D] text-white px-3.5 py-2.5 flex items-center justify-between gap-2">
                    <div className="min-w-0">
                      <div className="font-bold text-sm truncate">{room.roomName}</div>
                      <div className="text-[11px] text-sky-200 truncate">{room.purpose} • Cap {room.capacity}</div>
                    </div>
                    <span className="text-[11px] font-bold bg-white/15 px-2 py-0.5 rounded-full shrink-0">
                      {roomBusyCount}/4 Periods
                    </span>
                  </div>
                  <div className="p-2.5 space-y-2">
                    {PERIODS.map(pid => {
                      const pInfo = db.setup.periods.find(p => p.periodId === pid);
                      const cellList = gridLookup.get(`${room.roomId}|${pid}`) || [];
                      const scList = dayShortCourses.filter(sc => sc.roomId === room.roomId && sc.periodId === pid);
                      return (
                        <div key={pid} className="rounded-xl border border-slate-200 bg-slate-50/70 p-2.5 space-y-2">
                          <div className="flex items-center justify-between text-[11px]">
                            <span className="font-bold text-[#1B365D]">
                              {pid} {pInfo ? `(${pInfo.startDisplay}–${pInfo.endDisplay} ${db.setup.timeMode})` : ''}
                            </span>
                            {cellList.length === 0 && scList.length === 0 && (
                              <span className="text-slate-400 font-semibold">Free Slot</span>
                            )}
                          </div>
                          {cellList.map(s => {
                            const theme = getCourseTheme(s.courseId);
                            const cName = courseMap.get(s.courseId)?.courseName || s.courseId;
                            const subName = subjectMap.get(s.subjectId)?.subjectName || s.subjectId;
                            const tName = teacherMap.get(s.teacherId)?.teacherName || s.teacherId;
                            const chap = chapterMap.get(s.chapterId);
                            return (
                              <div key={s.classId} className={`rounded-lg bg-white border border-l-4 ${theme.accentBorder} border-slate-200 p-2.5 space-y-1.5 text-xs`}>
                                <div className="flex items-center justify-between gap-2">
                                  <span className="font-bold text-[#1B365D]">{cName} — {subName}</span>
                                  <span className={`px-1.5 py-0.5 rounded text-[10px] font-bold border shrink-0 ${statusPillClass(s.classStatus)}`}>
                                    {s.classStatus}
                                  </span>
                                </div>
                                <div className="flex items-center justify-between gap-2 text-[11px]">
                                  <span className="font-semibold text-sky-900">{tName}</span>
                                  {s.batchTrack && (
                                    <span className={`px-1.5 py-0.5 rounded text-[9px] font-bold border ${theme.badgeCls}`}>
                                      {s.batchTrack}
                                    </span>
                                  )}
                                </div>
                                <div className="text-[11px] text-slate-500">
                                  {chap ? `${chap.chapterNo}: ${chap.chapterName}` : (bookMap.get(s.bookId)?.bookName || s.bookId)}
                                </div>
                                <div className="grid grid-cols-2 gap-2 pt-1.5 border-t border-slate-100">
                                  <button
                                    onClick={() => onToggleStatus(s.classId, s.classStatus === 'Completed' ? 'Planned' : 'Completed')}
                                    className="flex items-center justify-center gap-1 py-1.5 rounded-lg bg-emerald-600 text-white text-[11px] font-bold"
                                  >
                                    <CheckCircle2 className="w-3.5 h-3.5" /> {s.classStatus === 'Completed' ? 'Undo' : 'Complete'}
                                  </button>
                                  <button
                                    onClick={() => onOpenEditModal(s)}
                                    className="flex items-center justify-center gap-1 py-1.5 rounded-lg bg-slate-100 border border-slate-300 text-slate-700 text-[11px] font-semibold"
                                  >
                                    <Edit3 className="w-3.5 h-3.5" /> Edit / Swap
                                  </button>
                                </div>
                              </div>
                            );
                          })}
                          {scList.map(sc => (
                            <div key={sc.classId} className="rounded-lg bg-amber-50 border border-amber-200 p-2 text-xs">
                              <div className="font-bold text-amber-900">{sc.shortCourseTitle} • {sc.subjectName}</div>
                              <div className="text-[11px] text-slate-700">{teacherMap.get(sc.teacherId)?.teacherName}</div>
                            </div>
                          ))}
                        </div>
                      );
                    })}
                  </div>
                </div>
              );
            })}
          </div>

          {/* Desktop/Tablet 5x4 Matrix Table */}
          <div className="hidden md:block bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs overflow-x-auto no-print">
            <table className="w-full text-xs border-separate border-spacing-2 min-w-[820px] xl:min-w-0">
              <thead>
                <tr>
                  <th className="p-2.5 text-left bg-[#1B365D] text-white rounded-xl w-44">Classroom (5 Rooms)</th>
                  {db.setup.periods.map(p => (
                    <th key={p.periodId} className="p-2.5 text-center bg-[#1B365D] text-white rounded-xl">
                      <div className="font-bold text-sm">{p.periodId} — {p.labelBn}</div>
                      <div className="text-[11px] text-sky-200 font-normal">
                        {p.startDisplay}–{p.endDisplay} {db.setup.timeMode}
                      </div>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {db.rooms.map(room => (
                  <tr key={room.roomId}>
                    <td className="p-3 rounded-xl bg-slate-50 border border-slate-200 align-top">
                      <div className="font-bold text-[#1B365D] text-sm">{room.roomName}</div>
                      <div className="text-[11px] text-slate-500 mt-0.5">{room.purpose}</div>
                      <div className="text-[10px] text-slate-400 mt-1">Cap: {room.capacity} seats</div>
                    </td>
                    {PERIODS.map(pid => {
                      const cellList = gridLookup.get(`${room.roomId}|${pid}`) || [];
                      const scList = dayShortCourses.filter(sc => sc.roomId === room.roomId && sc.periodId === pid);
                      if (cellList.length === 0 && scList.length === 0) {
                        return (
                          <td key={pid} className="p-3 rounded-xl border border-dashed border-slate-200 bg-slate-50/40 text-center text-slate-400 align-middle">
                            <div className="font-medium">Free Slot</div>
                            <div className="text-[10px]">Open for Short Course</div>
                          </td>
                        );
                      }
                      return (
                        <td key={pid} className="p-1.5 rounded-xl border border-slate-200 bg-white align-top space-y-1.5">
                          {cellList.map(s => {
                            const theme = getCourseTheme(s.courseId);
                            const cName = courseMap.get(s.courseId)?.courseName || s.courseId;
                            const subName = subjectMap.get(s.subjectId)?.subjectName || s.subjectId;
                            const tName = teacherMap.get(s.teacherId)?.teacherName || s.teacherId;
                            const chap = chapterMap.get(s.chapterId);
                            return (
                              <div key={s.classId} className={`p-2.5 rounded-lg bg-slate-50/70 border border-l-4 ${theme.accentBorder} border-slate-200/80 space-y-1.5`}>
                                <div className="flex items-center justify-between gap-1">
                                  <span className="font-bold text-[#1B365D] truncate">{cName}</span>
                                  <span className={`px-1.5 py-0.5 rounded text-[10px] font-bold border shrink-0 ${statusPillClass(s.classStatus)}`}>
                                    {s.classStatus}
                                  </span>
                                </div>
                                <div className="flex items-center justify-between gap-1">
                                  <span className="font-semibold text-slate-800 truncate">{subName}</span>
                                  {s.batchTrack && (
                                    <span className={`px-1.5 py-0.2 rounded text-[9px] font-bold border shrink-0 ${theme.badgeCls}`}>
                                      {s.batchTrack}
                                    </span>
                                  )}
                                </div>
                                <div className="text-[11px] text-sky-900 font-medium">{tName}</div>
                                <div className="text-[10px] text-slate-500 line-clamp-2" title={chap?.chapterName || ''}>
                                  {chap ? `${chap.chapterNo}: ${chap.chapterName}` : (bookMap.get(s.bookId)?.bookName || s.bookId)}
                                </div>
                                <div className="flex items-center justify-between gap-1 pt-1 border-t border-slate-200">
                                  <button
                                    onClick={() => onToggleStatus(s.classId, s.classStatus === 'Completed' ? 'Planned' : 'Completed')}
                                    className="flex items-center gap-1 px-2 py-1 rounded bg-emerald-600 hover:bg-emerald-700 text-white text-[10px] font-bold"
                                  >
                                    <CheckCircle2 className="w-3 h-3" /> {s.classStatus === 'Completed' ? 'Undo' : 'Complete'}
                                  </button>
                                  <button
                                    onClick={() => onOpenEditModal(s)}
                                    className="flex items-center gap-1 px-2 py-1 rounded bg-white hover:bg-slate-100 border border-slate-300 text-slate-700 text-[10px] font-semibold"
                                  >
                                    <Edit3 className="w-3 h-3" /> Swap / Edit
                                  </button>
                                </div>
                              </div>
                            );
                          })}
                          {scList.map(sc => (
                            <div key={sc.classId} className="p-2.5 rounded-lg bg-amber-50 border border-amber-200 space-y-1">
                              <div className="flex items-center justify-between">
                                <span className="font-bold text-amber-900">{sc.shortCourseTitle}</span>
                                <span className="text-[10px] font-bold px-1.5 py-0.5 rounded bg-amber-200 text-amber-900">{sc.classStatus}</span>
                              </div>
                              <div className="text-slate-800 font-semibold">{sc.subjectName}</div>
                              <div className="text-[11px] text-slate-700">{teacherMap.get(sc.teacherId)?.teacherName}</div>
                            </div>
                          ))}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}

      {/* LIST VIEW */}
      {viewMode === 'list' && (
        <>
          <div className="md:hidden space-y-2.5 no-print">
            {daySessions.map(s => {
              const theme = getCourseTheme(s.courseId);
              const chap = chapterMap.get(s.chapterId);
              return (
                <div key={s.classId} className={`bg-white rounded-xl border border-l-4 ${theme.accentBorder} border-slate-200 p-3 shadow-xs space-y-2 text-xs`}>
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-mono text-[11px] font-bold text-slate-500">
                      {s.classId} • {s.periodId} ({s.startTime}–{s.endTime})
                    </span>
                    <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold border ${statusPillClass(s.classStatus)}`}>
                      {s.classStatus}
                    </span>
                  </div>
                  <div>
                    <div className="font-bold text-sm text-[#1B365D]">
                      {courseMap.get(s.courseId)?.courseName} — {subjectMap.get(s.subjectId)?.subjectName}
                    </div>
                    <div className="text-slate-700 font-medium mt-0.5">
                      {teacherMap.get(s.teacherId)?.teacherName} • {roomMap.get(s.roomId)?.roomName} {s.batchTrack ? `• ${s.batchTrack}` : ''}
                    </div>
                    <div className="text-[11px] text-slate-500 mt-0.5">
                      {bookMap.get(s.bookId)?.bookName || s.bookId}
                      {chap ? ` • ${chap.chapterNo}: ${chap.chapterName}` : ''}
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-2 pt-2 border-t border-slate-100">
                    <button
                      onClick={() => onToggleStatus(s.classId, s.classStatus === 'Completed' ? 'Planned' : 'Completed')}
                      className="py-1.5 rounded-lg bg-emerald-50 text-emerald-700 font-semibold border border-emerald-200"
                    >
                      {s.classStatus === 'Completed' ? 'Undo' : 'Done'}
                    </button>
                    <button
                      onClick={() => onOpenEditModal(s)}
                      className="py-1.5 rounded-lg bg-slate-100 text-slate-700 font-semibold"
                    >
                      Edit / Swap
                    </button>
                  </div>
                </div>
              );
            })}
          </div>

          <div className="hidden md:block bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs overflow-x-auto no-print">
            <table className="w-full text-xs">
              <thead>
                <tr className="bg-[#1B365D] text-white">
                  <th className="p-2.5 text-center">Class ID</th>
                  <th className="p-2.5 text-center">Period &amp; Time</th>
                  <th className="p-2.5 text-left">Course &amp; Track</th>
                  <th className="p-2.5 text-left">Subject</th>
                  <th className="p-2.5 text-left">Teacher</th>
                  <th className="p-2.5 text-center">Room</th>
                  <th className="p-2.5 text-left">Book &amp; Chapter</th>
                  <th className="p-2.5 text-center">Status</th>
                  <th className="p-2.5 text-center">Actions</th>
                </tr>
              </thead>
              <tbody>
                {daySessions.map(s => {
                  const chap = chapterMap.get(s.chapterId);
                  const theme = getCourseTheme(s.courseId);
                  return (
                    <tr key={s.classId} className="border-b border-slate-100 hover:bg-slate-50">
                      <td className="p-2 text-center font-mono">{s.classId}</td>
                      <td className="p-2 text-center font-semibold">
                        {s.periodId} ({s.startTime}–{s.endTime} {db.setup.timeMode})
                      </td>
                      <td className="p-2">
                        <div className="font-bold text-[#1B365D]">{courseMap.get(s.courseId)?.courseName}</div>
                        {s.batchTrack && <span className={`inline-block mt-0.5 px-1.5 py-0.2 rounded text-[9px] font-bold border ${theme.badgeCls}`}>{s.batchTrack}</span>}
                      </td>
                      <td className="p-2 font-medium">{subjectMap.get(s.subjectId)?.subjectName}</td>
                      <td className="p-2">{teacherMap.get(s.teacherId)?.teacherName}</td>
                      <td className="p-2 text-center font-semibold">{roomMap.get(s.roomId)?.roomName}</td>
                      <td className="p-2 max-w-xs">
                        <div className="font-medium text-slate-800 truncate">{bookMap.get(s.bookId)?.bookName || s.bookId}</div>
                        {chap && <div className="text-[11px] text-slate-500 truncate">{chap.chapterNo}: {chap.chapterName}</div>}
                      </td>
                      <td className="p-2 text-center">
                        <span className={`px-2 py-0.5 rounded-full text-[11px] font-bold border ${statusPillClass(s.classStatus)}`}>
                          {s.classStatus}
                        </span>
                      </td>
                      <td className="p-2 text-center">
                        <div className="flex items-center justify-center gap-1.5">
                          <button
                            onClick={() => onToggleStatus(s.classId, s.classStatus === 'Completed' ? 'Planned' : 'Completed')}
                            className="px-2 py-1 rounded bg-emerald-50 text-emerald-700 hover:bg-emerald-100 font-semibold border border-emerald-200"
                          >
                            {s.classStatus === 'Completed' ? 'Undo' : 'Done'}
                          </button>
                          <button
                            onClick={() => onOpenEditModal(s)}
                            className="px-2 py-1 rounded bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold"
                          >
                            Edit
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </>
      )}

      {/* PRINT STUDIO CUSTOMIZATION BAR (Shown only in printPreview mode, hidden on print) */}
      {viewMode === 'printPreview' && (
        <div className="bg-sky-50/90 border border-sky-200 rounded-2xl p-3.5 sm:p-4 space-y-3 no-print">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <h3 className="font-bold text-[#1B365D] text-sm">Daily Print Studio Settings (A4 / PDF Ready)</h3>
              <p className="text-[11px] text-slate-600">
                কাস্টমাইজ করে &quot;Print / Save PDF&quot; চাপলে নিচের ডকুমেন্টটি নিখুঁত A4 ফরম্যাটে প্রিন্ট হবে।
              </p>
            </div>
            <button
              onClick={triggerPrint}
              className="inline-flex items-center justify-center gap-2 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold shadow-sm"
            >
              <Printer className="w-4 h-4" /> Print / Save as PDF ({printLayout.toUpperCase()})
            </button>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-12 gap-2.5 text-xs">
            <div className="sm:col-span-5">
              <label className="block text-[11px] font-bold text-slate-700 mb-1">Sheet Header Title</label>
              <input
                value={printTitle}
                onChange={e => setPrintTitle(e.target.value)}
                className="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white font-semibold"
              />
            </div>
            <div className="sm:col-span-3">
              <label className="block text-[11px] font-bold text-slate-700 mb-1">A4 Paper Template</label>
              <select
                value={printLayout}
                onChange={e => setPrintLayout(e.target.value as 'landscape' | 'portrait')}
                className="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white font-bold text-[#1B365D]"
              >
                <option value="landscape">Notice Matrix + Sign-off (Landscape)</option>
                <option value="portrait">Course &amp; Teacher Slip (Portrait)</option>
              </select>
            </div>
            <div className="sm:col-span-4 flex flex-wrap items-center gap-3 pt-1 sm:pt-5">
              <label className="inline-flex items-center gap-1.5 font-semibold text-slate-700 cursor-pointer">
                <input type="checkbox" checked={includeTopics} onChange={e => setIncludeTopics(e.target.checked)} />
                Topics
              </label>
              <label className="inline-flex items-center gap-1.5 font-semibold text-slate-700 cursor-pointer">
                <input type="checkbox" checked={includeSignOff} onChange={e => setIncludeSignOff(e.target.checked)} />
                Sign-off
              </label>
              <label className="inline-flex items-center gap-1.5 font-semibold text-slate-700 cursor-pointer">
                <input type="checkbox" checked={includeStandbyFooter} onChange={e => setIncludeStandbyFooter(e.target.checked)} />
                Standby Footer
              </label>
            </div>
          </div>
        </div>
      )}

      {/* OFFICIAL PRINTABLE A4 DAILY ROUTINE SHEET (Visible on screen in 'printPreview' mode AND always printed!) */}
      <div className={`${viewMode === 'printPreview' ? 'block' : 'hidden'} print-only bg-white rounded-2xl border border-slate-300 shadow-md p-4 sm:p-6 space-y-4`}>
        <div className="border-b-2 border-[#1B365D] pb-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <div>
            <h1 className="text-base sm:text-lg font-extrabold text-[#1B365D]">{printTitle}</h1>
            <p className="text-xs text-slate-700">
              ৬ মাসের কোর্স ম্যানেজমেন্ট • 54th BCS, BCS 53rd, Primary, NTRCA, ১১–২০তম গ্রেড, Bank Job (R101–R105)
            </p>
          </div>
          <div className="sm:text-right text-xs">
            <div className="font-extrabold text-[#1B365D] text-sm">তারিখ / Date: {dailyDate}</div>
            <div className="font-semibold text-slate-700">{getWeekdayBn(dailyDate)}</div>
            <div className="text-[11px] text-slate-500">
              5 Classrooms • {daySessions.length} Main Classes{dayShortCourses.length > 0 ? ` + ${dayShortCourses.length} Short` : ''}
            </div>
          </div>
        </div>

        {printLayout === 'landscape' ? (
          <>
            <div className="overflow-x-auto print:overflow-visible">
              <div className="text-xs font-bold text-[#1B365D] mb-1.5">
                ১. রুমভিত্তিক দৈনিক টাইমটেবিল (Notice Board Timetable — Room 101 to Room 105)
              </div>
              <table className="w-full border-collapse text-[11px] min-w-[640px] print:min-w-0">
                <thead>
                  <tr className="bg-[#1B365D] text-white">
                    <th className="border border-slate-400 p-1.5 text-left w-32">Classroom</th>
                    {db.setup.periods.map(p => (
                      <th key={p.periodId} className="border border-slate-400 p-1.5 text-center">
                        {p.periodId} ({p.startDisplay}–{p.endDisplay} {db.setup.timeMode})
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {db.rooms.map(room => (
                    <tr key={room.roomId}>
                      <td className="border border-slate-300 p-1.5 font-bold bg-slate-50">
                        <div>{room.roomName}</div>
                        <div className="text-[9.5px] font-normal text-slate-600">{room.purpose}</div>
                      </td>
                      {PERIODS.map(pid => {
                        const list = gridLookup.get(`${room.roomId}|${pid}`) || [];
                        const scList = dayShortCourses.filter(sc => sc.roomId === room.roomId && sc.periodId === pid);
                        if (list.length === 0 && scList.length === 0) {
                          return <td key={pid} className="border border-slate-300 p-1.5 text-center text-slate-400">— Free —</td>;
                        }
                        return (
                          <td key={pid} className="border border-slate-300 p-1.5 align-top">
                            {list.map(s => (
                              <div key={s.classId} className="leading-tight">
                                <div className="font-bold text-[#1B365D]">
                                  {courseMap.get(s.courseId)?.courseName}{' '}
                                  {s.batchTrack ? <span className="text-[9px] font-normal text-slate-600">({s.batchTrack})</span> : null}
                                </div>
                                <div className="font-semibold">{subjectMap.get(s.subjectId)?.subjectName}</div>
                                <div className="text-[10px] text-slate-700">{teacherMap.get(s.teacherId)?.teacherName}</div>
                              </div>
                            ))}
                            {scList.map(sc => (
                              <div key={sc.classId} className="leading-tight text-amber-900">
                                <div className="font-bold">{sc.shortCourseTitle}</div>
                                <div>{sc.subjectName}</div>
                                <div className="text-[10px]">{teacherMap.get(sc.teacherId)?.teacherName}</div>
                              </div>
                            ))}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="overflow-x-auto print:overflow-visible">
              <div className="text-xs font-bold text-[#1B365D] mb-1.5">
                ২. ক্লাস ও শিক্ষক স্বাক্ষর লগ (Class Topic &amp; Teacher Sign-off Log)
              </div>
              <table className="w-full border-collapse text-[10.5px] min-w-[660px] print:min-w-0">
                <thead>
                  <tr className="bg-slate-200 text-slate-900">
                    <th className="border border-slate-300 p-1.5">ID</th>
                    <th className="border border-slate-300 p-1.5">Time</th>
                    <th className="border border-slate-300 p-1.5 text-left">Course / Track</th>
                    <th className="border border-slate-300 p-1.5 text-left">Subject</th>
                    <th className="border border-slate-300 p-1.5 text-left">Teacher</th>
                    <th className="border border-slate-300 p-1.5">Room</th>
                    {includeTopics && <th className="border border-slate-300 p-1.5 text-left">Chapter / Topic</th>}
                    {includeSignOff && <th className="border border-slate-300 p-1.5 w-24">Teacher Sign</th>}
                  </tr>
                </thead>
                <tbody>
                  {daySessions.map(s => {
                    const chap = chapterMap.get(s.chapterId);
                    return (
                      <tr key={s.classId}>
                        <td className="border border-slate-300 p-1.5 text-center font-mono">{s.classId}</td>
                        <td className="border border-slate-300 p-1.5 text-center">{s.periodId} ({s.startTime})</td>
                        <td className="border border-slate-300 p-1.5 font-semibold">
                          {courseMap.get(s.courseId)?.courseName}
                          {s.batchTrack ? <span className="text-[9px] text-slate-500 ml-1">[{s.batchTrack}]</span> : null}
                        </td>
                        <td className="border border-slate-300 p-1.5">{subjectMap.get(s.subjectId)?.subjectName}</td>
                        <td className="border border-slate-300 p-1.5 font-semibold">{teacherMap.get(s.teacherId)?.teacherName}</td>
                        <td className="border border-slate-300 p-1.5 text-center">{roomMap.get(s.roomId)?.roomName}</td>
                        {includeTopics && (
                          <td className="border border-slate-300 p-1.5">
                            {chap ? `${chap.chapterNo} — ${chap.chapterName}` : (bookMap.get(s.bookId)?.bookName || s.bookId)}
                          </td>
                        )}
                        {includeSignOff && (
                          <td className="border border-slate-300 p-1.5 text-center text-slate-400">
                            {s.classStatus === 'Completed' ? 'Done ✓' : ''}
                          </td>
                        )}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </>
        ) : (
          /* A4 Portrait Compact Course-by-Course Notice Sheet */
          <div className="space-y-3">
            {courseDayCards
              .filter(c => c.sessions.length > 0)
              .map(({ course, sessions, teacherName, subjectName, roomName, batchTrack }) => (
                <div key={course.courseId} className="border border-slate-300 rounded-lg overflow-hidden break-inside-avoid">
                  <div className="bg-[#1B365D] text-white px-3 py-1.5 flex items-center justify-between text-xs font-bold">
                    <span>{course.courseName} {batchTrack ? `(${batchTrack})` : ''}</span>
                    <span>{roomName} • {teacherName} ({subjectName})</span>
                  </div>
                  <table className="w-full border-collapse text-[11px]">
                    <thead>
                      <tr className="bg-slate-100 text-slate-800">
                        <th className="border-b border-r border-slate-300 p-1.5 text-center w-24">Period &amp; Time</th>
                        <th className="border-b border-r border-slate-300 p-1.5 text-center w-20">Class ID</th>
                        {includeTopics && <th className="border-b border-r border-slate-300 p-1.5 text-left">Syllabus Module / Chapter</th>}
                        {includeSignOff && <th className="border-b border-slate-300 p-1.5 text-center w-24">Sign / Status</th>}
                      </tr>
                    </thead>
                    <tbody>
                      {sessions.map(s => {
                        const chap = chapterMap.get(s.chapterId);
                        return (
                          <tr key={s.classId}>
                            <td className="border-b border-r border-slate-200 p-1.5 text-center font-semibold">
                              {s.periodId} ({s.startTime}–{s.endTime})
                            </td>
                            <td className="border-b border-r border-slate-200 p-1.5 text-center font-mono">{s.classId}</td>
                            {includeTopics && (
                              <td className="border-b border-r border-slate-200 p-1.5">
                                {chap ? `${chap.chapterNo}: ${chap.chapterName}` : (bookMap.get(s.bookId)?.bookName || s.bookId)}
                              </td>
                            )}
                            {includeSignOff && (
                              <td className="border-b border-slate-200 p-1.5 text-center text-slate-500">
                                {s.classStatus === 'Completed' ? 'Completed ✓' : ''}
                              </td>
                            )}
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              ))}
          </div>
        )}

        {includeStandbyFooter && (
          <div className="rounded-lg border border-slate-300 bg-slate-50 p-2 text-[10px] text-slate-700">
            <b>Standby Faculty (OK Today &amp; Free in All 4 Periods):</b>{' '}
            {periodStandby[0]?.freeTeachers
              .filter(t => periodStandby.every(ps => ps.freeTeachers.some(ft => ft.teacherId === t.teacherId)))
              .map(t => `${t.teacherName} (${t.subjectGroup})`)
              .join(', ') || 'All active OK teachers assigned across rotations'}
          </div>
        )}

        <div className="pt-4 flex flex-col sm:flex-row sm:justify-between gap-2 text-[11px] text-slate-600 border-t border-slate-200">
          <div>Prepared By: _____________________ (Academic Coordinator)</div>
          <div>Verified By: _____________________ (Academic Director)</div>
          <div>Daily Schedule • {dailyDate}</div>
        </div>
      </div>
    </div>
  );
}
