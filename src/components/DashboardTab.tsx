'use client';

import React, { useMemo, useState } from 'react';
import {
  AlertTriangle, BookOpen, Building2, CalendarCheck, CheckCircle2,
  GraduationCap, Layers, Printer, RotateCcw, Users
} from 'lucide-react';
import { AcademicDB, ClassSession } from '@/lib/types';
import { getMonthLabel, validateDatabase } from '@/lib/engine';

const MONTHS = ['Nov 2026', 'Dec 2026', 'Jan 2027', 'Feb 2027', 'Mar 2027', 'Apr 2027'];

export default function DashboardTab({
  db,
  filteredSessions,
  validation,
  dailyDate,
  fCourse,
  setFCourse,
  fSubject,
  setFSubject,
  fTeacher,
  setFTeacher,
  fMonth,
  setFMonth,
  fRoom,
  setFRoom,
  fStatus,
  setFStatus,
  onNavigate
}: {
  db: AcademicDB;
  filteredSessions: ClassSession[];
  validation: ReturnType<typeof validateDatabase>;
  dailyDate: string;
  fCourse: string;
  setFCourse: (v: string) => void;
  fSubject: string;
  setFSubject: (v: string) => void;
  fTeacher: string;
  setFTeacher: (v: string) => void;
  fMonth: string;
  setFMonth: (v: string) => void;
  fRoom: string;
  setFRoom: (v: string) => void;
  fStatus: string;
  setFStatus: (v: string) => void;
  onNavigate: (tab: 'daily' | 'weekly' | 'sessions' | 'distribution' | 'teachers' | 'content' | 'toc' | 'short' | 'setup' | 'conflicts') => void;
}) {
  const [reportCourseId, setReportCourseId] = useState('C01');

  const courseMap = useMemo(() => new Map(db.courses.map(c => [c.courseId, c])), [db.courses]);
  const subjectMap = useMemo(() => new Map(db.subjects.map(s => [s.subjectId, s])), [db.subjects]);
  const teacherMap = useMemo(() => new Map(db.teachers.map(t => [t.teacherId, t])), [db.teachers]);

  const metrics = useMemo(() => {
    const active = db.classSessions;
    const completed = active.filter(s => s.classStatus === 'Completed').length;
    const cancelled = active.filter(s => s.classStatus === 'Cancelled').length;
    const remaining = active.filter(s => ['Planned', 'Pending', 'Rescheduled'].includes(s.classStatus)).length;
    return {
      total: active.length,
      completed,
      cancelled,
      remaining,
      pct: active.length ? ((completed / active.length) * 100).toFixed(1) : '0.0'
    };
  }, [db.classSessions]);

  const todaySummary = useMemo(() => {
    const todayList = db.classSessions.filter(s => s.scheduledDate === dailyDate);
    const done = todayList.filter(s => s.classStatus === 'Completed').length;
    const byCourse = db.courses
      .filter(c => c.courseType === 'Main')
      .map(c => {
        const list = todayList.filter(s => s.courseId === c.courseId);
        const first = list[0];
        return {
          courseName: c.courseName,
          teacherName: first ? teacherMap.get(first.teacherId)?.teacherName || first.teacherId : '—',
          subjectName: first ? subjectMap.get(first.subjectId)?.subjectName || first.subjectId : '—',
          count: list.length
        };
      });
    return { total: todayList.length, done, byCourse };
  }, [db.classSessions, db.courses, dailyDate, teacherMap, subjectMap]);

  const subjectReportRows = useMemo(() => {
    return db.subjects
      .filter(s => s.courseId === reportCourseId)
      .map(sub => {
        const list = filteredSessions.filter(x => x.subjectId === sub.subjectId && x.classStatus !== 'Cancelled');
        const done = list.filter(x => x.classStatus === 'Completed').length;
        return {
          ...sub,
          scheduled: list.length,
          completed: done,
          remaining: list.length - done
        };
      });
  }, [db.subjects, filteredSessions, reportCourseId]);

  const hasFilters = fCourse !== 'All' || fSubject !== 'All' || fTeacher !== 'All' || fMonth !== 'All' || fRoom !== 'All' || fStatus !== 'All';

  const resetFilters = () => {
    setFCourse('All');
    setFSubject('All');
    setFTeacher('All');
    setFMonth('All');
    setFRoom('All');
    setFStatus('All');
  };

  return (
    <div className="space-y-5">
      {/* 1. Hero Daily Operations Spotlight */}
      <div className="rounded-2xl bg-gradient-to-br from-[#1B365D] via-[#173258] to-[#0F2342] text-white p-5 shadow-md">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div>
            <div className="inline-flex items-center gap-1.5 text-[11px] uppercase tracking-wider font-bold text-sky-200 bg-white/10 px-2.5 py-1 rounded-full">
              <CalendarCheck className="w-3.5 h-3.5" /> Daily Spotlight • {dailyDate}
            </div>
            <h2 className="text-lg sm:text-xl font-extrabold mt-2">
              আজকের কোর্স-ভিত্তিক শিক্ষক তালিকা ও দৈনিক সারসংক্ষেপ ({todaySummary.total} Classes • {todaySummary.done} Completed)
            </h2>
            <p className="text-xs text-slate-300 mt-1">
              ১-শিক্ষক কোর্স-ডে ব্লক নিয়ম: প্রতিটি কোর্সে ওই দিনের সব পিরিয়ড ১ জন শিক্ষকের নিজ বিষয়ে বরাদ্দ • ৫টি ক্লাসরুম (Room 101–105)
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <button
              onClick={() => onNavigate('daily')}
              className="flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-white text-[#1B365D] hover:bg-sky-50 text-xs font-bold shadow-xs"
            >
              <Printer className="w-4 h-4" /> Daily Schedule & A4 Print
            </button>
            <button
              onClick={() => onNavigate('content')}
              className="flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-sky-400/20 border border-sky-200/30 text-white hover:bg-sky-400/30 text-xs font-bold"
            >
              <BookOpen className="w-4 h-4" /> Course Content Manager
            </button>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5 mt-4">
          {todaySummary.byCourse.map(item => (
            <div key={item.courseName} className="rounded-xl bg-white/10 backdrop-blur border border-white/15 p-3">
              <div className="flex items-center justify-between text-xs font-bold text-sky-200">
                <span>{item.courseName}</span>
                <span className="bg-white/15 px-1.5 py-0.5 rounded text-[10px]">{item.count} cls</span>
              </div>
              <div className="font-bold text-sm text-white mt-1 truncate">{item.teacherName}</div>
              <div className="text-[11px] text-slate-300 truncate">{item.subjectName}</div>
            </div>
          ))}
        </div>
      </div>

      {/* 2. Interactive Filter Strip */}
      <div className="bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs">
        <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
          <div className="flex items-center gap-2">
            <h3 className="font-bold text-[#1B365D] text-sm">Interactive Global Filters (সব চার্ট ও রিপোর্ট ফিল্টার করুন)</h3>
            {hasFilters && (
              <button
                onClick={resetFilters}
                className="inline-flex items-center gap-1 text-[11px] font-semibold text-rose-700 bg-rose-50 hover:bg-rose-100 px-2 py-0.5 rounded-lg border border-rose-200"
              >
                <RotateCcw className="w-3 h-3" /> Reset Filters
              </button>
            )}
          </div>
          <span className="text-xs font-bold text-[#1B365D] bg-sky-50 border border-sky-200 px-3 py-1 rounded-full">
            Matched: {filteredSessions.length.toLocaleString()} / {db.classSessions.length.toLocaleString()} Sessions
          </span>
        </div>
        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5 text-xs">
          <select value={fCourse} onChange={e => setFCourse(e.target.value)} className="border border-slate-200 rounded-xl px-2.5 py-2 bg-slate-50 font-medium">
            <option value="All">Course: All (7)</option>
            {db.courses.map(c => <option key={c.courseId} value={c.courseName}>{c.courseName}</option>)}
          </select>
          <select value={fSubject} onChange={e => setFSubject(e.target.value)} className="border border-slate-200 rounded-xl px-2.5 py-2 bg-slate-50 font-medium">
            <option value="All">Subject: All</option>
            {[...new Set(db.subjects.map(s => s.subjectName))].map(sn => <option key={sn} value={sn}>{sn}</option>)}
          </select>
          <select value={fTeacher} onChange={e => setFTeacher(e.target.value)} className="border border-slate-200 rounded-xl px-2.5 py-2 bg-slate-50 font-medium">
            <option value="All">Teacher: All ({db.teachers.length})</option>
            {db.teachers.map(t => <option key={t.teacherId} value={t.teacherName}>{t.teacherName}</option>)}
          </select>
          <select value={fMonth} onChange={e => setFMonth(e.target.value)} className="border border-slate-200 rounded-xl px-2.5 py-2 bg-slate-50 font-medium">
            <option value="All">Month: All (6M)</option>
            {MONTHS.map(m => <option key={m} value={m}>{m}</option>)}
          </select>
          <select value={fRoom} onChange={e => setFRoom(e.target.value)} className="border border-slate-200 rounded-xl px-2.5 py-2 bg-slate-50 font-medium">
            <option value="All">Room: All (5)</option>
            {db.rooms.map(r => <option key={r.roomId} value={r.roomName}>{r.roomName}</option>)}
          </select>
          <select value={fStatus} onChange={e => setFStatus(e.target.value)} className="border border-slate-200 rounded-xl px-2.5 py-2 bg-slate-50 font-medium">
            <option value="All">Status: All</option>
            {['Planned', 'Completed', 'Cancelled', 'Rescheduled', 'Pending'].map(st => <option key={st} value={st}>{st}</option>)}
          </select>
        </div>
      </div>

      {/* 3. Clickable KPI Cards */}
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
        {[
          {
            label: 'Total Scheduled (6M)',
            val: metrics.total.toLocaleString(),
            sub: `${db.setup.totalCalendarDays} Days • 5 Main Courses`,
            icon: <GraduationCap className="w-5 h-5 text-sky-700" />,
            bg: 'bg-sky-50',
            target: 'sessions' as const
          },
          {
            label: 'Completed Classes',
            val: metrics.completed.toLocaleString(),
            sub: `${metrics.pct}% Progress Completed`,
            icon: <CheckCircle2 className="w-5 h-5 text-emerald-700" />,
            bg: 'bg-emerald-50',
            target: 'daily' as const
          },
          {
            label: 'Remaining Active',
            val: metrics.remaining.toLocaleString(),
            sub: `${metrics.cancelled} Cancelled Classes`,
            icon: <Layers className="w-5 h-5 text-indigo-700" />,
            bg: 'bg-indigo-50',
            target: 'distribution' as const
          },
          {
            label: 'Critical Conflicts',
            val: String(validation.criticalCount),
            sub: `${validation.warningCount} Source Warnings`,
            icon: <AlertTriangle className={`w-5 h-5 ${validation.criticalCount === 0 ? 'text-emerald-700' : 'text-rose-700'}`} />,
            bg: validation.criticalCount === 0 ? 'bg-emerald-50' : 'bg-rose-50',
            target: 'conflicts' as const
          },
          {
            label: 'Courses & Short Slots',
            val: `${db.courses.length}`,
            sub: '5 Main + Configurable Short',
            icon: <GraduationCap className="w-5 h-5 text-[#1B365D]" />,
            bg: 'bg-slate-100',
            target: 'setup' as const
          },
          {
            label: 'Unique Faculty',
            val: `${db.teachers.length}`,
            sub: '4 Periods/Day Course Block',
            icon: <Users className="w-5 h-5 text-[#1B365D]" />,
            bg: 'bg-slate-100',
            target: 'teachers' as const
          },
          {
            label: 'Classrooms',
            val: `${db.rooms.length}`,
            sub: 'Room 101 – Room 105',
            icon: <Building2 className="w-5 h-5 text-[#1B365D]" />,
            bg: 'bg-slate-100',
            target: 'short' as const
          },
          {
            label: 'Course Content & Books',
            val: `${db.books.length} / ${db.topics.length}`,
            sub: `${db.chapters.length} Chapters • Topics & Sub-Topics`,
            icon: <BookOpen className="w-5 h-5 text-sky-700" />,
            bg: 'bg-sky-50',
            target: 'content' as const
          }
        ].map((card, i) => (
          <button
            key={i}
            onClick={() => onNavigate(card.target)}
            className="text-left bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs hover:shadow-md hover:border-[#1B365D]/40 transition group"
          >
            <div className="flex items-center justify-between">
              <span className="text-xs font-semibold text-slate-500">{card.label}</span>
              <span className={`p-2 rounded-xl ${card.bg} group-hover:scale-105 transition`}>{card.icon}</span>
            </div>
            <div className="text-2xl font-extrabold text-[#1B365D] mt-2">{card.val}</div>
            <div className="text-[11px] text-slate-400 mt-0.5">{card.sub}</div>
          </button>
        ))}
      </div>

      {/* 4. Course Overview + Subject Progress Report */}
      <div className="grid grid-cols-1 xl:grid-cols-2 gap-5">
        <div className="bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs">
          <h3 className="font-bold text-[#1B365D] text-sm mb-3">Course-wise 6-Month Progress (কোর্সভিত্তিক সারসংক্ষেপ)</h3>
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead>
                <tr className="bg-[#1B365D] text-white">
                  <th className="p-2.5 text-left rounded-tl-lg">Course</th>
                  <th className="p-2.5 text-center">Daily</th>
                  <th className="p-2.5 text-center">Weekly</th>
                  <th className="p-2.5 text-center">6M Target</th>
                  <th className="p-2.5 text-center">Done</th>
                  <th className="p-2.5 text-center rounded-tr-lg">Progress</th>
                </tr>
              </thead>
              <tbody>
                {db.courses.filter(c => c.courseType === 'Main').map(c => {
                  const list = filteredSessions.filter(s => s.courseId === c.courseId && s.classStatus !== 'Cancelled');
                  const done = list.filter(s => s.classStatus === 'Completed').length;
                  const pct = list.length ? (done / list.length) * 100 : 0;
                  return (
                    <tr key={c.courseId} className="border-b border-slate-100 hover:bg-slate-50">
                      <td className="p-2.5 font-bold text-[#1B365D]">{c.courseName}</td>
                      <td className="p-2.5 text-center">{c.dailyTarget}</td>
                      <td className="p-2.5 text-center">{c.weeklyTarget}</td>
                      <td className="p-2.5 text-center font-semibold">{list.length}</td>
                      <td className="p-2.5 text-center text-emerald-700 font-bold">{done}</td>
                      <td className="p-2.5 text-center w-28">
                        <div className="w-full bg-slate-100 rounded-full h-2 overflow-hidden">
                          <div className="bg-emerald-500 h-2 transition-all" style={{ width: `${pct}%` }} />
                        </div>
                        <span className="text-[10px] font-semibold text-slate-600">{pct.toFixed(1)}%</span>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>

        {/* Subject-wise Progress Inspector */}
        <div className="bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h3 className="font-bold text-[#1B365D] text-sm">Subject-wise Class Report (বিষয়ভিত্তিক রিপোর্ট)</h3>
            <select
              value={reportCourseId}
              onChange={e => setReportCourseId(e.target.value)}
              className="border border-slate-300 rounded-lg px-2.5 py-1 text-xs font-bold text-[#1B365D] bg-slate-50"
            >
              {db.courses.filter(c => c.courseType === 'Main').map(c => (
                <option key={c.courseId} value={c.courseId}>{c.courseName}</option>
              ))}
            </select>
          </div>
          <div className="space-y-2 max-h-60 overflow-y-auto pr-1">
            {subjectReportRows.map(sub => {
              const pct = sub.scheduled ? (sub.completed / sub.scheduled) * 100 : 0;
              return (
                <div key={sub.subjectId} className="text-xs">
                  <div className="flex justify-between font-medium mb-1">
                    <span className="text-slate-800 font-semibold">
                      {sub.slotNo}. {sub.subjectName}
                      {sub.verificationStatus === 'Unverified' && (
                        <span className="ml-1.5 text-[10px] text-amber-700 bg-amber-100 px-1.5 py-0.5 rounded">Unverified</span>
                      )}
                    </span>
                    <span className="text-slate-600">{sub.completed} / {sub.scheduled} Done</span>
                  </div>
                  <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden">
                    <div className="bg-sky-600 h-2 transition-all" style={{ width: `${pct}%` }} />
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* 5. Monthly Trajectory, Teacher Load & 5-Classroom Utilization */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
        <div className="bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs">
          <h3 className="font-bold text-[#1B365D] text-sm mb-3">Monthly Class Schedule (মাসভিত্তিক ক্লাস)</h3>
          <div className="space-y-2.5">
            {MONTHS.map(m => {
              const list = filteredSessions.filter(s => getMonthLabel(s.scheduledDate) === m && s.classStatus !== 'Cancelled');
              const done = list.filter(s => s.classStatus === 'Completed').length;
              const maxBar = 560;
              return (
                <div key={m} className="text-xs">
                  <div className="flex justify-between font-medium mb-1">
                    <span className="font-semibold text-slate-700">{m}</span>
                    <span>{list.length} ({done} Done)</span>
                  </div>
                  <div className="w-full bg-slate-100 h-2.5 rounded-full overflow-hidden flex">
                    <div className="bg-emerald-500 h-2.5" style={{ width: `${(done / maxBar) * 100}%` }} />
                    <div className="bg-[#1B365D] h-2.5" style={{ width: `${((list.length - done) / maxBar) * 100}%` }} />
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        <div className="bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs">
          <h3 className="font-bold text-[#1B365D] text-sm mb-3">Teacher 6M Workload (শিক্ষকভিত্তিক লোড)</h3>
          <div className="space-y-1.5 max-h-60 overflow-y-auto pr-1">
            {db.teachers.map(t => {
              const cnt = filteredSessions.filter(s => s.teacherId === t.teacherId && s.classStatus !== 'Cancelled').length;
              return (
                <button
                  key={t.teacherId}
                  onClick={() => {
                    setFTeacher(t.teacherName);
                    onNavigate('sessions');
                  }}
                  className="w-full flex items-center gap-2 text-xs hover:bg-slate-50 px-1 py-0.5 rounded text-left"
                  title="Click to inspect teacher sessions"
                >
                  <div className="w-32 truncate font-medium text-slate-700">{t.teacherName}</div>
                  <div className="flex-1 bg-slate-100 h-2 rounded-full overflow-hidden">
                    <div className="bg-sky-600 h-2" style={{ width: `${Math.min(100, (cnt / 320) * 100)}%` }} />
                  </div>
                  <div className="w-9 text-right font-bold text-[#1B365D]">{cnt}</div>
                </button>
              );
            })}
          </div>
        </div>

        <div className="bg-white rounded-2xl border border-slate-200/80 p-4 shadow-xs">
          <h3 className="font-bold text-[#1B365D] text-sm mb-3">5-Classroom Utilization (Room 101–105)</h3>
          <div className="space-y-3">
            {db.rooms.map(rm => {
              const cnt = filteredSessions.filter(s => s.roomId === rm.roomId && s.classStatus !== 'Cancelled').length;
              const maxSlots = db.setup.totalCalendarDays * 4;
              const pct = (cnt / maxSlots) * 100;
              return (
                <div key={rm.roomId} className="text-xs">
                  <div className="flex justify-between font-medium mb-1">
                    <span className="font-semibold text-slate-800">{rm.roomName}</span>
                    <span className="text-slate-600">{cnt} / {maxSlots} ({pct.toFixed(1)}%)</span>
                  </div>
                  <div className="text-[11px] text-slate-400 mb-1 truncate">{rm.purpose}</div>
                  <div className="w-full bg-slate-100 h-2.5 rounded-full overflow-hidden">
                    <div className="bg-indigo-600 h-2.5" style={{ width: `${pct}%` }} />
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {void courseMap}
    </div>
  );
}
