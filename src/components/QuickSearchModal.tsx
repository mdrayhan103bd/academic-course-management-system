'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { BookOpen, Calendar, GraduationCap, Search, Users, X } from 'lucide-react';
import { AcademicDB } from '@/lib/types';

export default function QuickSearchModal({
  db,
  onClose,
  onSelectDate,
  onSelectTeacher,
  onSelectCourse,
  onSelectBook
}: {
  db: AcademicDB;
  onClose: () => void;
  onSelectDate: (date: string) => void;
  onSelectTeacher: (teacherName: string) => void;
  onSelectCourse: (courseId: string) => void;
  onSelectBook: (courseId: string, bookId: string) => void;
}) {
  const [query, setQuery] = useState('');
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    inputRef.current?.focus();
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  const teacherCounts = useMemo(() => {
    const m = new Map<string, number>();
    for (const s of db.classSessions) {
      if (s.classStatus !== 'Cancelled') m.set(s.teacherId, (m.get(s.teacherId) || 0) + 1);
    }
    return m;
  }, [db.classSessions]);

  const q = query.trim().toLowerCase();
  const isDateLike = /^\d{4}-\d{2}-\d{2}$/.test(q) && q >= db.setup.startDate && q <= db.setup.endDate;

  const matchedTeachers = useMemo(() => {
    return db.teachers
      .filter(t => !q || t.teacherName.toLowerCase().includes(q) || t.subjectGroup.toLowerCase().includes(q) || t.teachingSubjects.toLowerCase().includes(q))
      .slice(0, 6);
  }, [db.teachers, q]);

  const matchedCourses = useMemo(() => {
    return db.courses
      .filter(c => !q || c.courseName.toLowerCase().includes(q) || c.courseId.toLowerCase().includes(q))
      .slice(0, 6);
  }, [db.courses, q]);

  const matchedBooks = useMemo(() => {
    return db.books
      .filter(b => !q || b.bookName.toLowerCase().includes(q) || b.subjectName.toLowerCase().includes(q) || b.courseName.toLowerCase().includes(q))
      .slice(0, 6);
  }, [db.books, q]);

  return (
    <div
      onClick={onClose}
      className="fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-xs flex items-start justify-center p-3 sm:p-6 pt-12 sm:pt-20 no-print"
    >
      <div
        onClick={e => e.stopPropagation()}
        className="w-full max-w-2xl bg-white rounded-2xl border border-slate-200 shadow-2xl overflow-hidden flex flex-col max-h-[80dvh]"
      >
        <div className="flex items-center gap-2.5 px-4 py-3 border-b border-slate-200 bg-slate-50/70">
          <Search className="w-4 h-4 text-[#1B365D] shrink-0" />
          <input
            ref={inputRef}
            value={query}
            onChange={e => setQuery(e.target.value)}
            placeholder="শিক্ষক, কোর্স, বই বা তারিখ (যেমন: 2026-12-20, Shohag, Math) খুঁজুন..."
            className="flex-1 bg-transparent outline-none text-sm text-slate-900 placeholder:text-slate-400"
          />
          <button
            onClick={onClose}
            className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-200/70"
            aria-label="Close Quick Search"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-3 sm:p-4 space-y-4 overflow-y-auto text-xs">
          {isDateLike && (
            <button
              onClick={() => {
                onSelectDate(q);
                onClose();
              }}
              className="w-full flex items-center justify-between gap-2 p-3 rounded-xl bg-sky-50 border border-sky-200 hover:bg-sky-100 text-left"
            >
              <div className="flex items-center gap-2.5">
                <Calendar className="w-4 h-4 text-[#1B365D]" />
                <div>
                  <div className="font-bold text-[#1B365D]">Open Daily Routine for {q}</div>
                  <div className="text-[11px] text-slate-600">Jump straight to 5×4 room board &amp; daily A4 print</div>
                </div>
              </div>
              <span className="px-2 py-0.5 rounded bg-[#1B365D] text-white font-bold text-[10px]">Jump →</span>
            </button>
          )}

          {matchedCourses.length > 0 && (
            <div>
              <div className="text-[10px] font-bold uppercase tracking-wider text-slate-400 mb-1.5 px-1 flex items-center gap-1">
                <GraduationCap className="w-3.5 h-3.5" /> Courses ({matchedCourses.length})
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                {matchedCourses.map(c => (
                  <button
                    key={c.courseId}
                    onClick={() => {
                      onSelectCourse(c.courseId);
                      onClose();
                    }}
                    className="flex items-center justify-between p-2.5 rounded-xl border border-slate-200 hover:border-[#1B365D] hover:bg-sky-50/50 text-left transition"
                  >
                    <div className="min-w-0">
                      <div className="font-bold text-[#1B365D] truncate">{c.courseName}</div>
                      <div className="text-[11px] text-slate-500">{c.courseType} • Target {c.sixMonthTarget}</div>
                    </div>
                    <span className="text-[10px] font-mono bg-slate-100 px-1.5 py-0.5 rounded text-slate-600">{c.courseId}</span>
                  </button>
                ))}
              </div>
            </div>
          )}

          {matchedTeachers.length > 0 && (
            <div>
              <div className="text-[10px] font-bold uppercase tracking-wider text-slate-400 mb-1.5 px-1 flex items-center gap-1">
                <Users className="w-3.5 h-3.5" /> Teachers ({matchedTeachers.length})
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                {matchedTeachers.map(t => (
                  <button
                    key={t.teacherId}
                    onClick={() => {
                      onSelectTeacher(t.teacherName);
                      onClose();
                    }}
                    className="flex items-center justify-between p-2.5 rounded-xl border border-slate-200 hover:border-[#1B365D] hover:bg-sky-50/50 text-left transition"
                  >
                    <div className="min-w-0">
                      <div className="font-bold text-slate-900 truncate">{t.teacherName}</div>
                      <div className="text-[11px] text-slate-500 truncate">{t.teachingSubjects}</div>
                    </div>
                    <span className="text-[10px] font-bold bg-emerald-50 text-emerald-800 border border-emerald-200 px-2 py-0.5 rounded-full shrink-0">
                      {teacherCounts.get(t.teacherId) || 0} cls
                    </span>
                  </button>
                ))}
              </div>
            </div>
          )}

          {matchedBooks.length > 0 && (
            <div>
              <div className="text-[10px] font-bold uppercase tracking-wider text-slate-400 mb-1.5 px-1 flex items-center gap-1">
                <BookOpen className="w-3.5 h-3.5" /> Books &amp; Course Content ({matchedBooks.length})
              </div>
              <div className="space-y-1.5">
                {matchedBooks.map(b => (
                  <button
                    key={b.bookId}
                    onClick={() => {
                      onSelectBook(b.courseId, b.bookId);
                      onClose();
                    }}
                    className="w-full flex items-center justify-between gap-2 p-2.5 rounded-xl border border-slate-200 hover:border-[#1B365D] hover:bg-sky-50/50 text-left transition"
                  >
                    <div className="min-w-0">
                      <div className="font-bold text-slate-900 truncate">{b.bookName}</div>
                      <div className="text-[11px] text-slate-500 truncate">
                        {b.courseName} • {b.subjectName} • {b.totalTopics} Topics
                      </div>
                    </div>
                    <span className="text-[10px] font-mono bg-slate-100 px-1.5 py-0.5 rounded text-slate-600 shrink-0">{b.bookId}</span>
                  </button>
                ))}
              </div>
            </div>
          )}

          {!isDateLike && matchedCourses.length === 0 && matchedTeachers.length === 0 && matchedBooks.length === 0 && (
            <div className="text-center py-8 text-slate-400">
              No matching course, teacher, book, or date (`{db.setup.startDate}` – `{db.setup.endDate}`).
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
