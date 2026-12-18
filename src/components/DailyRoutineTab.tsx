'use client';

import React, { useMemo, useState } from 'react';
import {
  Calendar, CheckCircle2, ChevronLeft, ChevronRight, Edit3,
  FileSpreadsheet, Grid, List, Printer, Users
} from 'lucide-react';
import { AcademicDB, ClassSession } from '@/lib/types';
import { exportSingleSheetXlsx } from '@/lib/excelSync';

const PERIODS = ['P1', 'P2', 'P3', 'P4'];

function shiftDate(dateStr: string, deltaDays: number, minDate: string, maxDate: string): string {
  const [y, m, d] = dateStr.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + deltaDays));
  const iso = dt.toISOString().slice(0, 10);
  if (iso < minDate) return minDate;
  if (iso > maxDate) return maxDate;
  return iso;
}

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
  onToggleStatus,
  onBulkCourseComplete,
  onOpenEditModal
}: {
  db: AcademicDB;
  dailyDate: string;
  setDailyDate: (date: string) => void;
  onToggleStatus: (classId: string, nextStatus: ClassSession['classStatus']) => void;
  onBulkCourseComplete: (courseId: string, date: string) => void;
  onOpenEditModal: (session: ClassSession) => void;
}) {
  const [viewMode, setViewMode] = useState<'grid' | 'list' | 'printPreview'>('grid');
  const [courseFilter, setCourseFilter] = useState<string>('All');

  const courseMap = useMemo(() => new Map(db.courses.map(c => [c.courseId, c])), [db.courses]);
  const subjectMap = useMemo(() => new Map(db.subjects.map(s => [s.subjectId, s])), [db.subjects]);
  const teacherMap = useMemo(() => new Map(db.teachers.map(t => [t.teacherId, t])), [db.teachers]);
  const roomMap = useMemo(() => new Map(db.rooms.map(r => [r.roomId, r])), [db.rooms]);
  const bookMap = useMemo(() => new Map(db.books.map(b => [b.bookId, b])), [db.books]);
  const chapterMap = useMemo(() => new Map(db.chapters.map(c => [c.chapterId, c])), [db.chapters]);

  const daySessions = useMemo(() => {
    return db.classSessions.filter(
      s => s.scheduledDate === dailyDate && (courseFilter === 'All' || s.courseId === courseFilter)
    );
  }, [db.classSessions, dailyDate, courseFilter]);

  const dayShortCourses = useMemo(
    () => db.shortCourseSessions.filter(sc => sc.scheduledDate === dailyDate),
    [db.shortCourseSessions, dailyDate]
  );

  // Build 5-Room x 4-Period lookup map
  const gridLookup = useMemo(() => {
    const map = new Map<string, ClassSession[]>();
    for (const s of daySessions) {
      const key = `${s.roomId}|${s.periodId}`;
      if (!map.has(key)) map.set(key, []);
      map.get(key)!.push(s);
    }
    return map;
  }, [daySessions]);

  // Summary per Course for today (1 teacher per course-day rule spotlight)
  const courseDayCards = useMemo(() => {
    return db.courses
      .filter(c => c.courseType === 'Main' && (courseFilter === 'All' || c.courseId === courseFilter))
      .map(c => {
        const list = daySessions.filter(s => s.courseId === c.courseId);
        const first = list[0];
        const doneCount = list.filter(s => s.classStatus === 'Completed').length;
        return {
          course: c,
          sessions: list,
          teacherName: first ? teacherMap.get(first.teacherId)?.teacherName || first.teacherId : '—',
          subjectName: first ? subjectMap.get(first.subjectId)?.subjectName || first.subjectId : '—',
          roomName: roomMap.get(first?.roomId || c.defaultRoomId)?.roomName || c.defaultRoomId,
          doneCount
        };
      });
  }, [db.courses, daySessions, courseFilter, teacherMap, subjectMap, roomMap]);

  const totalCompletedToday = daySessions.filter(s => s.classStatus === 'Completed').length;
  const activeHoliday = db.holidays.find(h => h.date === dailyDate && h.status === 'Active');

  const handleExportDailyXlsx = async () => {
    const rows = daySessions.map(s => ({
      'Class ID': s.classId,
      Date: s.scheduledDate,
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

  return (
    <div className="space-y-4">
      {/* Interactive Daily Control Bar (Hidden in Print) */}
      <div className="bg-white rounded-2xl border border-slate-200/80 p-3.5 sm:p-4 shadow-xs space-y-3 no-print">
        <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
          <div className="flex items-start sm:items-center gap-3 min-w-0">
            <div className="w-9 h-9 sm:w-10 sm:h-10 rounded-xl bg-[#1B365D] text-white flex items-center justify-center shrink-0">
              <Calendar className="w-4 h-4 sm:w-5 sm:h-5" />
            </div>
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
                <h2 className="font-bold text-[#1B365D] text-sm sm:text-lg">Daily Schedule &amp; Classroom Board</h2>
                <span className="px-2 sm:px-2.5 py-0.5 rounded-full text-[11px] sm:text-xs font-bold bg-sky-100 text-sky-900">
                  {getWeekdayBn(dailyDate)}
                </span>
                {activeHoliday && (
                  <span className="px-2.5 py-0.5 rounded-full text-[11px] sm:text-xs font-bold bg-rose-100 text-rose-800 border border-rose-200">
                    Holiday: {activeHoliday.holidayName}
                  </span>
                )}
              </div>
              <p className="text-[11px] sm:text-xs text-slate-500 mt-0.5">
                5 Classrooms (Room 101–105) • {daySessions.length} Main Classes ({totalCompletedToday} Completed)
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
                <Grid className="w-3.5 h-3.5 shrink-0" /> <span>5×4 <span className="hidden min-[420px]:inline">Grid</span></span>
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
                  viewMode === 'printPreview' ? 'bg-white text-[#1B365D] shadow-xs' : 'text-slate-600'
                }`}
              >
                <Printer className="w-3.5 h-3.5 shrink-0" /> <span>A4 <span className="hidden min-[420px]:inline">Preview</span></span>
              </button>
            </div>

            <div className="grid grid-cols-2 sm:flex items-center gap-2">
              <button
                onClick={handleExportDailyXlsx}
                className="flex items-center justify-center gap-1.5 px-3 py-2 rounded-xl bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 font-semibold"
              >
                <FileSpreadsheet className="w-3.5 h-3.5 shrink-0" /> Daily .xlsx
              </button>

              <button
                onClick={() => window.print()}
                className="flex items-center justify-center gap-1.5 px-3 py-2 rounded-xl bg-[#1B365D] hover:bg-[#0F2342] text-white font-bold shadow-xs"
              >
                <Printer className="w-4 h-4 shrink-0" /> <span className="truncate">Print (A4)</span>
              </button>
            </div>
          </div>
        </div>

        {/* Date Stepper & Course Filter */}
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-2.5 pt-2 border-t border-slate-100">
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              onClick={() => setDailyDate(shiftDate(dailyDate, -1, db.setup.startDate, db.setup.endDate))}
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
              className="flex-1 sm:flex-initial min-w-[140px] border border-slate-300 rounded-lg px-2.5 sm:px-3 py-1.5 text-xs bg-amber-50/70 font-bold text-[#1B365D]"
            />
            <button
              onClick={() => setDailyDate(shiftDate(dailyDate, 1, db.setup.startDate, db.setup.endDate))}
              className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700"
            >
              Next <ChevronRight className="w-4 h-4" />
            </button>
            <button
              onClick={() => setDailyDate(db.setup.startDate)}
              className="px-2.5 py-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-xs font-semibold text-slate-700"
            >
              Day 1 ({db.setup.startDate})
            </button>
          </div>

          <div className="flex items-center gap-1.5 text-xs overflow-x-auto no-scrollbar pb-1 sm:pb-0 sm:flex-wrap">
            <span className="font-semibold text-slate-500 shrink-0">Course:</span>
            {['All', ...db.courses.filter(c => c.courseType === 'Main').map(c => c.courseId)].map(cid => {
              const mainCnt = db.courses.filter(c => c.courseType === 'Main').length;
              const label = cid === 'All' ? `All ${mainCnt} Courses` : courseMap.get(cid)?.courseName || cid;
              return (
                <button
                  key={cid}
                  onClick={() => setCourseFilter(cid)}
                  className={`shrink-0 px-2.5 py-1 rounded-lg font-semibold border transition ${
                    courseFilter === cid
                      ? 'bg-[#1B365D] text-white border-[#1B365D]'
                      : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                  }`}
                >
                  {label}
                </button>
              );
            })}
          </div>
        </div>

        {/* Today's Course-Day Assignments Strip (1 Teacher / Subject per Course Today) */}
        <div className="grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-6 gap-2 sm:gap-2.5 pt-1">
          {courseDayCards.map(({ course, sessions, teacherName, subjectName, roomName, doneCount }) => (
            <div key={course.courseId} className="rounded-xl border border-slate-200 bg-slate-50/70 p-2.5 sm:p-3 flex flex-col justify-between gap-2 min-w-0">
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
          ))}
        </div>
      </div>

      {/* GRID VIEW: 5 Rooms × 4 Periods Interactive Matrix (Cards on Mobile, Matrix Table on Desktop/Tablet) */}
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
                            const cName = courseMap.get(s.courseId)?.courseName || s.courseId;
                            const subName = subjectMap.get(s.subjectId)?.subjectName || s.subjectId;
                            const tName = teacherMap.get(s.teacherId)?.teacherName || s.teacherId;
                            const chap = chapterMap.get(s.chapterId);
                            return (
                              <div key={s.classId} className="rounded-lg bg-white border border-slate-200 p-2.5 space-y-1.5 text-xs">
                                <div className="flex items-center justify-between gap-2">
                                  <span className="font-bold text-[#1B365D]">{cName} — {subName}</span>
                                  <span className={`px-1.5 py-0.5 rounded text-[10px] font-bold border shrink-0 ${statusPillClass(s.classStatus)}`}>
                                    {s.classStatus}
                                  </span>
                                </div>
                                <div className="text-[11px] font-semibold text-sky-900">{tName}</div>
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
                                    <Edit3 className="w-3.5 h-3.5" /> Edit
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
                          <div className="text-[10px]">Available for Short Course / Make-up</div>
                        </td>
                      );
                    }
                    return (
                      <td key={pid} className="p-1.5 rounded-xl border border-slate-200 bg-white align-top space-y-1.5">
                        {cellList.map(s => {
                          const cName = courseMap.get(s.courseId)?.courseName || s.courseId;
                          const subName = subjectMap.get(s.subjectId)?.subjectName || s.subjectId;
                          const tName = teacherMap.get(s.teacherId)?.teacherName || s.teacherId;
                          const chap = chapterMap.get(s.chapterId);
                          return (
                            <div key={s.classId} className="p-2.5 rounded-lg bg-slate-50/80 border border-slate-200/80 space-y-1.5">
                              <div className="flex items-center justify-between gap-1">
                                <span className="font-bold text-[#1B365D]">{cName}</span>
                                <span className={`px-1.5 py-0.5 rounded text-[10px] font-bold border ${statusPillClass(s.classStatus)}`}>
                                  {s.classStatus}
                                </span>
                              </div>
                              <div className="font-semibold text-slate-800">{subName}</div>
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
                                  <Edit3 className="w-3 h-3" /> Edit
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
          {/* Mobile List Cards */}
          <div className="md:hidden space-y-2.5 no-print">
            {daySessions.map(s => {
              const chap = chapterMap.get(s.chapterId);
              return (
                <div key={s.classId} className="bg-white rounded-xl border border-slate-200 p-3 shadow-xs space-y-2 text-xs">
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
                      {teacherMap.get(s.teacherId)?.teacherName} • {roomMap.get(s.roomId)?.roomName}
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
                      Edit
                    </button>
                  </div>
                </div>
              );
            })}
          </div>

          {/* Desktop List Table */}
          <div className="hidden md:block bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs overflow-x-auto no-print">
            <table className="w-full text-xs">
            <thead>
              <tr className="bg-[#1B365D] text-white">
                <th className="p-2.5 text-center">Class ID</th>
                <th className="p-2.5 text-center">Period & Time</th>
                <th className="p-2.5 text-left">Course</th>
                <th className="p-2.5 text-left">Subject</th>
                <th className="p-2.5 text-left">Teacher</th>
                <th className="p-2.5 text-center">Room</th>
                <th className="p-2.5 text-left">Book & Chapter</th>
                <th className="p-2.5 text-center">Status</th>
                <th className="p-2.5 text-center">Actions</th>
              </tr>
            </thead>
            <tbody>
              {daySessions.map(s => {
                const chap = chapterMap.get(s.chapterId);
                return (
                  <tr key={s.classId} className="border-b border-slate-100 hover:bg-slate-50">
                    <td className="p-2 text-center font-mono">{s.classId}</td>
                    <td className="p-2 text-center font-semibold">
                      {s.periodId} ({s.startTime}–{s.endTime} {db.setup.timeMode})
                    </td>
                    <td className="p-2 font-bold text-[#1B365D]">{courseMap.get(s.courseId)?.courseName}</td>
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

      {/* OFFICIAL PRINTABLE A4 DAILY ROUTINE SHEET (Visible on screen in 'printPreview' mode AND always used for @media print!) */}
      <div className={`${viewMode === 'printPreview' ? 'block' : 'hidden'} print-only bg-white rounded-2xl border border-slate-300 p-3.5 sm:p-5 space-y-4`}>
        <div className="border-b-2 border-[#1B365D] pb-3 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h1 className="text-lg font-extrabold text-[#1B365D]">
              দৈনিক ক্লাস রুটিন ও উপস্থিতি শিট — DAILY ACADEMIC SCHEDULE
            </h1>
            <p className="text-xs text-slate-700">
              ৬ মাসের কোর্স ম্যানেজমেন্ট সিস্টেম (54th BCS, BCS 53rd, Primary, NTRCA, ১১–২০তম গ্রেড, Bank Job ও Short Courses)
            </p>
          </div>
          <div className="text-right text-xs">
            <div className="font-bold text-[#1B365D] text-sm">তারিখ / Date: {dailyDate}</div>
            <div className="font-semibold text-slate-700">{getWeekdayBn(dailyDate)}</div>
            <div className="text-[11px] text-slate-500">5 Classrooms • {daySessions.length} Classes Scheduled</div>
          </div>
        </div>

        {/* Printable 5-Room x 4-Period Notice Timetable */}
        <div className="overflow-x-auto print:overflow-visible">
          <div className="text-xs font-bold text-[#1B365D] mb-1.5">১. রুমভিত্তিক দৈনিক টাইমটেবিল (Notice Board Timetable — Room 101 to Room 105)</div>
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
                            <div className="font-bold text-[#1B365D]">{courseMap.get(s.courseId)?.courseName}</div>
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

        {/* Printable Class Execution & Teacher Signature Log */}
        <div className="overflow-x-auto print:overflow-visible">
          <div className="text-xs font-bold text-[#1B365D] mb-1.5">২. ক্লাস ও শিক্ষক স্বাক্ষর লগ (Class Topic & Teacher Sign-off Log)</div>
          <table className="w-full border-collapse text-[10.5px] min-w-[700px] print:min-w-0">
            <thead>
              <tr className="bg-slate-200 text-slate-900">
                <th className="border border-slate-300 p-1.5">ID</th>
                <th className="border border-slate-300 p-1.5">Time</th>
                <th className="border border-slate-300 p-1.5 text-left">Course</th>
                <th className="border border-slate-300 p-1.5 text-left">Subject</th>
                <th className="border border-slate-300 p-1.5 text-left">Teacher</th>
                <th className="border border-slate-300 p-1.5">Room</th>
                <th className="border border-slate-300 p-1.5 text-left">Chapter / Topic</th>
                <th className="border border-slate-300 p-1.5 w-24">Teacher Sign</th>
              </tr>
            </thead>
            <tbody>
              {daySessions.map(s => {
                const chap = chapterMap.get(s.chapterId);
                return (
                  <tr key={s.classId}>
                    <td className="border border-slate-300 p-1.5 text-center font-mono">{s.classId}</td>
                    <td className="border border-slate-300 p-1.5 text-center">{s.periodId} ({s.startTime})</td>
                    <td className="border border-slate-300 p-1.5 font-semibold">{courseMap.get(s.courseId)?.courseName}</td>
                    <td className="border border-slate-300 p-1.5">{subjectMap.get(s.subjectId)?.subjectName}</td>
                    <td className="border border-slate-300 p-1.5">{teacherMap.get(s.teacherId)?.teacherName}</td>
                    <td className="border border-slate-300 p-1.5 text-center">{roomMap.get(s.roomId)?.roomName}</td>
                    <td className="border border-slate-300 p-1.5">
                      {chap ? `${chap.chapterNo} — ${chap.chapterName}` : (bookMap.get(s.bookId)?.bookName || s.bookId)}
                    </td>
                    <td className="border border-slate-300 p-1.5 text-center text-slate-400">
                      {s.classStatus === 'Completed' ? 'Completed ✓' : ''}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        <div className="pt-4 flex flex-col sm:flex-row sm:justify-between gap-1 text-[11px] text-slate-600">
          <div>Prepared By: Academic Coordinator</div>
          <div>Verified By: Chief Academic Officer</div>
          <div>Printed from Academic Management System</div>
        </div>
      </div>
    </div>
  );
}
