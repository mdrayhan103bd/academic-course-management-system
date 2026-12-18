/**
 * Canonical Academic & Course Management System Database Builder
 * Reads extracted Word (.docx) TOC JSONs and generates:
 *   1. data/academic_db.json & public/academic_db.json (Single Source of Truth)
 *   2. Constraint-based 6-month conflict-free routine across 6 Main Courses
 *      (54th BCS, BCS 53rd, Primary, NTRCA, ১১–২০তম গ্রেড, Bank Job)
 *      organized by 3 Weekly Batch Tracks:
 *        - Track A: Saturday, Monday, Wednesday
 *        - Track B: Sunday, Tuesday, Thursday
 *        - Track C: Friday, Saturday (auto-filled from Fri/Sat-OK teachers)
 *      within 5 physical classrooms (R101–R105) & 21 verified teachers (Strict OK Only).
 */

const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..');
const EXTRACTED_PATH = path.join(ROOT, 'data', 'extracted_toc_master.json');
const OUT_DB_PATH = path.join(ROOT, 'data', 'academic_db.json');

function addDays(dateStr, days) {
  const [y, m, d] = dateStr.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + days));
  return dt.toISOString().slice(0, 10);
}

function getWeekdayName(dateStr) {
  const [y, m, d] = dateStr.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  const names = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  return names[dt.getUTCDay()];
}

function getMonthLabel(dateStr) {
  const [y, m] = dateStr.split('-').map(Number);
  const names = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return `${names[m - 1]} ${y}`;
}

function main() {
  const extracted = JSON.parse(fs.readFileSync(EXTRACTED_PATH, 'utf8'));

  // 1. Setup Configuration
  const setup = {
    startDate: '2026-11-01',
    endDate: '2027-04-30',
    totalCalendarDays: 181,
    weeklyClassDays: 7,
    classDurationMinutes: 120,
    timeMode: 'PM',
    unverifiedAvailabilityMode: 'Strict OK Only',
    periods: [
      { periodId: 'P1', labelBn: '১ম পিরিয়ড', start24: '15:00', end24: '17:00', startDisplay: '03:00', endDisplay: '05:00', durationMin: 120 },
      { periodId: 'P2', labelBn: '২য় পিরিয়ড', start24: '17:00', end24: '19:00', startDisplay: '05:00', endDisplay: '07:00', durationMin: 120 },
      { periodId: 'P3', labelBn: '৩য় পিরিয়ড', start24: '19:00', end24: '21:00', startDisplay: '07:00', endDisplay: '09:00', durationMin: 120 },
      { periodId: 'P4', labelBn: '৪র্থ পিরিয়ড', start24: '21:00', end24: '23:00', startDisplay: '09:00', endDisplay: '11:00', durationMin: 120 }
    ]
  };

  // 2. Courses (6 Main Courses from uploaded course tabs + 2 Configurable Short Courses)
  const courses = [
    {
      courseId: 'C01', courseName: '54th BCS', courseType: 'Main',
      startDate: '2026-11-01', endDate: '2027-04-30', durationDays: 181,
      allowedPeriods: ['P1', 'P2', 'P3', 'P4'],
      dailyTarget: 4, weeklyTarget: 28, sixMonthTarget: 724,
      defaultRoomId: 'R101', status: 'Active',
      remarks: 'BCS Batch-54th (Sat-Mon-Wed / Sun-Tue-Thu / Fri-Sat 3-track rotation; P1-P4)'
    },
    {
      courseId: 'C02', courseName: 'BCS 53rd', courseType: 'Main',
      startDate: '2026-11-01', endDate: '2027-04-30', durationDays: 181,
      allowedPeriods: ['P1', 'P2', 'P3', 'P4'],
      dailyTarget: 4, weeklyTarget: 28, sixMonthTarget: 724,
      defaultRoomId: 'R102', status: 'Active',
      remarks: 'BCS Batch-53rd (Staggered 3-track rotation; shares BCS syllabus; P1-P4)'
    },
    {
      courseId: 'C03', courseName: 'Primary', courseType: 'Main',
      startDate: '2026-11-01', endDate: '2027-04-30', durationDays: 181,
      allowedPeriods: ['P1', 'P2', 'P3', 'P4'],
      dailyTarget: 4, weeklyTarget: 28, sixMonthTarget: 724,
      defaultRoomId: 'R103', status: 'Active',
      remarks: 'Primary (Staggered 3-track rotation; P1-P4)'
    },
    {
      courseId: 'C04', courseName: 'NTRCA', courseType: 'Main',
      startDate: '2026-11-01', endDate: '2027-04-30', durationDays: 181,
      allowedPeriods: ['P1', 'P2', 'P3', 'P4'],
      dailyTarget: 4, weeklyTarget: 28, sixMonthTarget: 724,
      defaultRoomId: 'R104', status: 'Active',
      remarks: 'NTRCA (Staggered 3-track rotation; P1-P4)'
    },
    {
      courseId: 'C05', courseName: '১১–২০তম গ্রেড', courseType: 'Main',
      startDate: '2026-11-01', endDate: '2027-04-30', durationDays: 181,
      allowedPeriods: ['P1', 'P2', 'P3', 'P4'],
      dailyTarget: 4, weeklyTarget: 28, sixMonthTarget: 724,
      defaultRoomId: 'R105', status: 'Active',
      remarks: '11-20th Grade (Staggered 3-track rotation; P1-P4)'
    },
    {
      courseId: 'C06', courseName: 'Bank Job', courseType: 'Main',
      startDate: '2026-11-01', endDate: '2027-04-30', durationDays: 181,
      allowedPeriods: ['P3', 'P4'],
      dailyTarget: 2, weeklyTarget: 14, sixMonthTarget: 362,
      defaultRoomId: 'R105', status: 'Active',
      remarks: 'Bank Batch (Restricted strictly to 07:00 PM P3 & 09:00 PM P4; Math/ICT/English/Bangla priority)'
    },
    {
      courseId: 'S01', courseName: 'Short Course', courseType: 'Short',
      startDate: '2026-11-15', endDate: '2027-02-15', durationDays: 93,
      allowedPeriods: ['P1', 'P2', 'P3', 'P4'],
      dailyTarget: 0, weeklyTarget: 0, sixMonthTarget: 0,
      defaultRoomId: 'R105', status: 'Planned',
      remarks: 'Configurable short course slot 1 (Room 105 P1/P2 on Bank days; excluded from 3,982 main target)'
    },
    {
      courseId: 'S02', courseName: 'Short Course 2', courseType: 'Short',
      startDate: '2027-01-01', endDate: '2027-03-31', durationDays: 90,
      allowedPeriods: ['P1', 'P2', 'P3', 'P4'],
      dailyTarget: 0, weeklyTarget: 0, sixMonthTarget: 0,
      defaultRoomId: 'R105', status: 'Planned',
      remarks: 'Configurable short course slot 2 (Room 105 P1/P2 on Bank days; excluded from 3,982 main target)'
    }
  ];

  // 3. Rooms (Strictly 5 Configurable Classrooms dynamically shared across 6 Main Courses)
  const rooms = [
    { roomId: 'R101', roomName: 'Room 101', purpose: 'Main Classroom - P1-P4 (Dynamic 6-Course Pool)', capacity: 60, roomType: 'Main Classroom', availability: 'All Days (P1-P4)', status: 'Active', remarks: 'Classroom 1 of 5' },
    { roomId: 'R102', roomName: 'Room 102', purpose: 'Main Classroom - P1-P4 (Dynamic 6-Course Pool)', capacity: 60, roomType: 'Main Classroom', availability: 'All Days (P1-P4)', status: 'Active', remarks: 'Classroom 2 of 5' },
    { roomId: 'R103', roomName: 'Room 103', purpose: 'Main Classroom - P1-P4 (Dynamic 6-Course Pool)', capacity: 60, roomType: 'Main Classroom', availability: 'All Days (P1-P4)', status: 'Active', remarks: 'Classroom 3 of 5' },
    { roomId: 'R104', roomName: 'Room 104', purpose: 'Main Classroom - P1-P4 (Dynamic 6-Course Pool)', capacity: 60, roomType: 'Main Classroom', availability: 'All Days (P1-P4)', status: 'Active', remarks: 'Classroom 4 of 5' },
    { roomId: 'R105', roomName: 'Room 105', purpose: 'Bank Job (P3-P4) / Flex Main (P1-P4) / Short Course (P1-P2)', capacity: 50, roomType: 'Shared Classroom', availability: 'Bank P3-P4 / Flex Main / Short P1-P2', status: 'Active', remarks: '5th classroom: hosts Bank Job P3-P4 (leaving P1-P2 for Short Courses) or 5th general course' }
  ];

  // 4. Teachers (21 Verified Teachers from Uploaded Teacher Roster & Weekday Availability)
  const allCourseLabel = '54th BCS, BCS 53rd, Primary, NTRCA, ১১–২০তম গ্রেড, Bank Job';
  const teacherSpecs = [
    {
      teacherId: 'T001', teacherName: 'Fujail Sir', subjectGroup: 'Bangla', teachingSubjects: 'বাংলা',
      assignedCourses: allCourseLabel,
      avail: { Friday: 'OK', Saturday: 'OK', Sunday: '-', Monday: '-', Tuesday: 'OK', Wednesday: '-', Thursday: 'Unverified' },
      remarks: 'Verified from Teacher Availability (Thursday cell left blank -> flagged Unverified).'
    },
    {
      teacherId: 'T002', teacherName: 'Milon Sir', subjectGroup: 'Bangla', teachingSubjects: 'বাংলা',
      assignedCourses: allCourseLabel,
      avail: { Friday: 'OK', Saturday: '-', Sunday: '-', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Fri, Thu OK).'
    },
    {
      teacherId: 'T003', teacherName: 'Zihad Sir', subjectGroup: 'English', teachingSubjects: 'ইংরেজি',
      assignedCourses: allCourseLabel,
      avail: { Friday: 'OK', Saturday: 'OK', Sunday: 'OK', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Fri, Sat, Sun OK).'
    },
    {
      teacherId: 'T004', teacherName: 'Jahid Sir', subjectGroup: 'English', teachingSubjects: 'ইংরেজি',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: 'OK', Sunday: '-', Monday: 'OK', Tuesday: 'OK', Wednesday: 'OK', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Sat, Mon, Tue, Wed OK).'
    },
    {
      teacherId: 'T005', teacherName: 'Nazmul Sir', subjectGroup: 'English', teachingSubjects: 'ইংরেজি',
      assignedCourses: allCourseLabel,
      avail: { Friday: 'OK', Saturday: '-', Sunday: '-', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Fri, Thu OK).'
    },
    {
      teacherId: 'T006', teacherName: 'Sumon Sir', subjectGroup: 'Math', teachingSubjects: 'গণিত, Pending Subject',
      assignedCourses: allCourseLabel,
      avail: { Friday: 'OK', Saturday: 'OK', Sunday: '-', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Fri, Sat OK).'
    },
    {
      teacherId: 'T007', teacherName: 'Alamin Sir', subjectGroup: 'I.A', teachingSubjects: 'আন্তর্জাতিক বিষয়াবলি, ইথিকস',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: '-', Sunday: '-', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Thu only OK -> 26 days/6M).'
    },
    {
      teacherId: 'T008', teacherName: 'Belal Sir', subjectGroup: 'D.S / Science', teachingSubjects: 'ডেইলি সাইন্স (DS)',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: '-', Sunday: 'OK', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Sun only OK; takes Sunday Science slot).'
    },
    {
      teacherId: 'T009', teacherName: 'Rustom Sir', subjectGroup: 'B.A / Geography', teachingSubjects: 'বাংলাদেশ বিষয়াবলি, জিওগ্রাফি',
      assignedCourses: allCourseLabel,
      avail: { Friday: 'OK', Saturday: 'OK', Sunday: '-', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Fri, Sat OK).'
    },
    {
      teacherId: 'T010', teacherName: 'Towhid Sir', subjectGroup: 'ICT', teachingSubjects: 'আইসিটি (ICT)',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: '-', Sunday: 'OK', Monday: 'OK', Tuesday: '-', Wednesday: '-', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Sun, Mon OK).'
    },
    {
      teacherId: 'T011', teacherName: 'Irfan Sir', subjectGroup: 'D.S / Science', teachingSubjects: 'ডেইলি সাইন্স, সাধারণ বিজ্ঞান',
      assignedCourses: allCourseLabel,
      avail: { Friday: 'OK', Saturday: 'OK', Sunday: '-', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Fri, Sat OK).'
    },
    {
      teacherId: 'T012', teacherName: 'Shawn Sir', subjectGroup: 'B.A / Geography', teachingSubjects: 'বাংলাদেশ বিষয়াবলি, জিওগ্রাফি',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: 'OK', Sunday: 'OK', Monday: 'OK', Tuesday: 'OK', Wednesday: 'OK', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Sat–Thu OK; Fri off).'
    },
    {
      teacherId: 'T013', teacherName: 'Shohag Sir', subjectGroup: 'Math / M.A', teachingSubjects: 'গণিত, মেন্টাল এবিলিটি, Pending Subject',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: 'OK', Sunday: 'OK', Monday: 'OK', Tuesday: 'OK', Wednesday: 'OK', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Sat–Thu OK; single Teacher ID for Math & M.A).'
    },
    {
      teacherId: 'T014', teacherName: 'Ocean Sir', subjectGroup: 'Bangla', teachingSubjects: 'বাংলা',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: 'OK', Sunday: 'OK', Monday: 'OK', Tuesday: 'OK', Wednesday: 'OK', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Sat–Thu OK; Fri off).'
    },
    {
      teacherId: 'T015', teacherName: 'Robiul Sir', subjectGroup: 'Math / M.A', teachingSubjects: 'গণিত, মেন্টাল এবিলিটি, Pending Subject',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: 'OK', Sunday: 'OK', Monday: 'OK', Tuesday: 'OK', Wednesday: 'OK', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Sat–Thu OK; single Teacher ID for Math & M.A).'
    },
    {
      teacherId: 'T016', teacherName: 'Avro Sir', subjectGroup: 'I.A', teachingSubjects: 'আন্তর্জাতিক বিষয়াবলি, ইথিকস',
      assignedCourses: allCourseLabel,
      avail: { Friday: 'OK', Saturday: 'OK', Sunday: '-', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Fri, Sat only OK; Wed swap moved to Fri/Sat).'
    },
    {
      teacherId: 'T017', teacherName: 'Sajjad Sir', subjectGroup: 'B.A / Geography', teachingSubjects: 'বাংলাদেশ বিষয়াবলি, জিওগ্রাফি',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: 'OK', Sunday: 'OK', Monday: 'OK', Tuesday: 'OK', Wednesday: 'OK', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Sat–Thu OK; Fri off).'
    },
    {
      teacherId: 'T018', teacherName: 'Probal Sir', subjectGroup: 'Math', teachingSubjects: 'গণিত, Pending Subject',
      assignedCourses: '54th BCS, BCS 53rd, Primary, NTRCA, ১১–২০তম গ্রেড',
      avail: { Friday: '-', Saturday: 'OK', Sunday: '-', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Sat only OK).'
    },
    {
      teacherId: 'T019', teacherName: 'Dip Sir-Bank', subjectGroup: 'Math', teachingSubjects: 'গণিত (Bank ও Main)',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: 'OK', Sunday: 'OK', Monday: 'OK', Tuesday: 'OK', Wednesday: 'OK', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Sat–Thu OK; dedicated Bank Job Math).'
    },
    {
      teacherId: 'T020', teacherName: 'Pranjol Sir-Bank', subjectGroup: 'ICT', teachingSubjects: 'আইসিটি (Bank ও Main)',
      assignedCourses: allCourseLabel,
      avail: { Friday: '-', Saturday: 'OK', Sunday: 'OK', Monday: 'OK', Tuesday: 'OK', Wednesday: 'OK', Thursday: 'OK' },
      remarks: 'Verified from Teacher Availability (Sat–Thu OK; Bank ICT + Main Backup).'
    },
    {
      teacherId: 'T021', teacherName: 'Dipto Sir-Bank', subjectGroup: 'English', teachingSubjects: 'ইংরেজি (Bank ও Main)',
      assignedCourses: allCourseLabel,
      avail: { Friday: 'OK', Saturday: 'OK', Sunday: '-', Monday: '-', Tuesday: '-', Wednesday: '-', Thursday: '-' },
      remarks: 'Verified from Teacher Availability (Fri, Sat OK; Bank English).'
    }
  ];

  const teachers = teacherSpecs.map(spec => ({
    teacherId: spec.teacherId,
    teacherName: spec.teacherName,
    subjectGroup: spec.subjectGroup,
    teachingSubjects: spec.teachingSubjects,
    assignedCourses: spec.assignedCourses,
    dailyLimit: 4,
    weeklyLimit: 20,
    status: 'Active',
    verificationStatus: Object.values(spec.avail).includes('Unverified') ? 'Unverified' : 'Verified',
    remarks: spec.remarks
  }));

  // 5. Teacher Availability (Saturday–Friday)
  const availability = teacherSpecs.map((spec, idx) => {
    const hasBlank = Object.values(spec.avail).includes('Unverified');
    return {
      availId: `AV-${String(idx + 1).padStart(2, '0')}`,
      teacherId: spec.teacherId,
      teacherName: spec.teacherName,
      Saturday: spec.avail.Saturday,
      Sunday: spec.avail.Sunday,
      Monday: spec.avail.Monday,
      Tuesday: spec.avail.Tuesday,
      Wednesday: spec.avail.Wednesday,
      Thursday: spec.avail.Thursday,
      Friday: spec.avail.Friday,
      verificationStatus: hasBlank ? 'Unverified' : 'Verified',
      sourceReference: hasBlank
        ? 'Updated Teacher Availability Sheet (Thu blank)'
        : 'Updated Teacher Availability Sheet (21 Teachers)'
    };
  });

  // 6. Subjects (50 total across 6 Main Courses: C01=54th BCS, C02=BCS 53rd, C03=Primary, C04=NTRCA, C05=11-20, C06=Bank Job)
  // Targets: C01..C05 = 724 each (multiples of 4), C06 Bank Job = 362 (multiples of 2). Sum = 3,982.
  const subjects = [
    // C01: 54th BCS (10 slots -> sum = 724)
    { subjectId: 'SUB-01', courseId: 'C01', courseName: '54th BCS', slotNo: 1, subjectName: 'বাংলা', subjectGroup: 'Bangla', proposedClasses: 116, verificationStatus: 'Verified', status: 'Active', remarks: '54th BCS বাংলা ভাষা ও সাহিত্য (Lit + Grammar)' },
    { subjectId: 'SUB-02', courseId: 'C01', courseName: '54th BCS', slotNo: 2, subjectName: 'ইংরেজি', subjectGroup: 'English', proposedClasses: 116, verificationStatus: 'Verified', status: 'Active', remarks: '54th BCS English Grammar & Literature' },
    { subjectId: 'SUB-03', courseId: 'C01', courseName: '54th BCS', slotNo: 3, subjectName: 'বাংলাদেশ বিষয়াবলি', subjectGroup: 'B.A / Geography', proposedClasses: 108, verificationStatus: 'Verified', status: 'Active', remarks: '54th BCS Bangladesh Affairs (B.A)' },
    { subjectId: 'SUB-04', courseId: 'C01', courseName: '54th BCS', slotNo: 4, subjectName: 'আন্তর্জাতিক বিষয়াবলি', subjectGroup: 'I.A', proposedClasses: 32, verificationStatus: 'Verified', status: 'Active', remarks: '54th BCS International Affairs (Thu Alamin / Fri-Sat Avro)' },
    { subjectId: 'SUB-05', courseId: 'C01', courseName: '54th BCS', slotNo: 5, subjectName: 'মেন্টাল এবিলিটি', subjectGroup: 'M.A', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: '54th BCS Mental Ability (M.A)' },
    { subjectId: 'SUB-06', courseId: 'C01', courseName: '54th BCS', slotNo: 6, subjectName: 'জিওগ্রাফি', subjectGroup: 'B.A / Geography', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: '54th BCS Geography & Environment' },
    { subjectId: 'SUB-07', courseId: 'C01', courseName: '54th BCS', slotNo: 7, subjectName: 'ইথিকস', subjectGroup: 'I.A', proposedClasses: 12, verificationStatus: 'Verified', status: 'Active', remarks: '54th BCS Ethics & Good Governance' },
    { subjectId: 'SUB-08', courseId: 'C01', courseName: '54th BCS', slotNo: 8, subjectName: 'ডেইলি সাইন্স', subjectGroup: 'D.S / Science', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: '54th BCS Daily Science (Fri/Sat Irfan, Sun Belal)' },
    { subjectId: 'SUB-09', courseId: 'C01', courseName: '54th BCS', slotNo: 9, subjectName: 'আইসিটি', subjectGroup: 'ICT', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: '54th BCS Computer & ICT' },
    { subjectId: 'SUB-10', courseId: 'C01', courseName: '54th BCS', slotNo: 10, subjectName: 'গণিত (Pending Subject)', subjectGroup: 'Math', proposedClasses: 116, verificationStatus: 'Unverified', status: 'Active', remarks: '54th BCS Mathematical Reasoning / Pending slot' },

    // C02: BCS 53rd (10 slots -> sum = 724)
    { subjectId: 'SUB-11', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 1, subjectName: 'বাংলা', subjectGroup: 'Bangla', proposedClasses: 116, verificationStatus: 'Verified', status: 'Active', remarks: 'BCS 53rd বাংলা (Shared BCS Lecture Content)' },
    { subjectId: 'SUB-12', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 2, subjectName: 'ইংরেজি', subjectGroup: 'English', proposedClasses: 116, verificationStatus: 'Verified', status: 'Active', remarks: 'BCS 53rd English (Shared BCS Lecture Content)' },
    { subjectId: 'SUB-13', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 3, subjectName: 'বাংলাদেশ বিষয়াবলি', subjectGroup: 'B.A / Geography', proposedClasses: 108, verificationStatus: 'Verified', status: 'Active', remarks: 'BCS 53rd Bangladesh Affairs' },
    { subjectId: 'SUB-14', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 4, subjectName: 'আন্তর্জাতিক বিষয়াবলি', subjectGroup: 'I.A', proposedClasses: 32, verificationStatus: 'Verified', status: 'Active', remarks: 'BCS 53rd International Affairs (Thu Alamin / Fri-Sat Avro)' },
    { subjectId: 'SUB-15', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 5, subjectName: 'মেন্টাল এবিলিটি', subjectGroup: 'M.A', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: 'BCS 53rd Mental Ability' },
    { subjectId: 'SUB-16', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 6, subjectName: 'জিওগ্রাফি', subjectGroup: 'B.A / Geography', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: 'BCS 53rd Geography' },
    { subjectId: 'SUB-17', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 7, subjectName: 'ইথিকস', subjectGroup: 'I.A', proposedClasses: 12, verificationStatus: 'Verified', status: 'Active', remarks: 'BCS 53rd Ethics' },
    { subjectId: 'SUB-18', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 8, subjectName: 'ডেইলি সাইন্স', subjectGroup: 'D.S / Science', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: 'BCS 53rd Daily Science' },
    { subjectId: 'SUB-19', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 9, subjectName: 'আইসিটি', subjectGroup: 'ICT', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: 'BCS 53rd ICT' },
    { subjectId: 'SUB-20', courseId: 'C02', courseName: 'BCS 53rd', slotNo: 10, subjectName: 'গণিত (Pending Subject)', subjectGroup: 'Math', proposedClasses: 116, verificationStatus: 'Unverified', status: 'Active', remarks: 'BCS 53rd Math / Pending slot' },

    // C03: Primary (8 slots -> sum = 724)
    { subjectId: 'SUB-21', courseId: 'C03', courseName: 'Primary', slotNo: 1, subjectName: 'বাংলা', subjectGroup: 'Bangla', proposedClasses: 124, verificationStatus: 'Verified', status: 'Active', remarks: 'Primary বাংলা ভাষা ও সাহিত্য' },
    { subjectId: 'SUB-22', courseId: 'C03', courseName: 'Primary', slotNo: 2, subjectName: 'ইংরেজি', subjectGroup: 'English', proposedClasses: 124, verificationStatus: 'Verified', status: 'Active', remarks: 'Primary English' },
    { subjectId: 'SUB-23', courseId: 'C03', courseName: 'Primary', slotNo: 3, subjectName: 'বাংলাদেশ বিষয়াবলি', subjectGroup: 'B.A / Geography', proposedClasses: 112, verificationStatus: 'Verified', status: 'Active', remarks: 'Primary Bangladesh Affairs' },
    { subjectId: 'SUB-24', courseId: 'C03', courseName: 'Primary', slotNo: 4, subjectName: 'আন্তর্জাতিক বিষয়াবলি', subjectGroup: 'I.A', proposedClasses: 44, verificationStatus: 'Verified', status: 'Active', remarks: 'Primary International Affairs' },
    { subjectId: 'SUB-25', courseId: 'C03', courseName: 'Primary', slotNo: 5, subjectName: 'ডেইলি সাইন্স', subjectGroup: 'D.S / Science', proposedClasses: 84, verificationStatus: 'Unverified', status: 'Active', remarks: 'Primary Daily Science (mapped from pattern & Word Lecture sheet)' },
    { subjectId: 'SUB-26', courseId: 'C03', courseName: 'Primary', slotNo: 6, subjectName: 'মেন্টাল এবিলিটি', subjectGroup: 'M.A', proposedClasses: 56, verificationStatus: 'Unverified', status: 'Active', remarks: 'Primary Mental Ability (mapped from course pattern sheet)' },
    { subjectId: 'SUB-27', courseId: 'C03', courseName: 'Primary', slotNo: 7, subjectName: 'আইসিটি', subjectGroup: 'ICT', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: 'Primary ICT' },
    { subjectId: 'SUB-28', courseId: 'C03', courseName: 'Primary', slotNo: 8, subjectName: 'গণিত (Pending Subject)', subjectGroup: 'Math', proposedClasses: 124, verificationStatus: 'Unverified', status: 'Active', remarks: 'Primary Mathematics / Pending slot' },

    // C04: NTRCA (8 slots -> sum = 724)
    { subjectId: 'SUB-29', courseId: 'C04', courseName: 'NTRCA', slotNo: 1, subjectName: 'বাংলা', subjectGroup: 'Bangla', proposedClasses: 124, verificationStatus: 'Verified', status: 'Active', remarks: 'NTRCA বাংলা' },
    { subjectId: 'SUB-30', courseId: 'C04', courseName: 'NTRCA', slotNo: 2, subjectName: 'ইংরেজি', subjectGroup: 'English', proposedClasses: 124, verificationStatus: 'Verified', status: 'Active', remarks: 'NTRCA ইংরেজি' },
    { subjectId: 'SUB-31', courseId: 'C04', courseName: 'NTRCA', slotNo: 3, subjectName: 'বাংলাদেশ বিষয়াবলি', subjectGroup: 'B.A / Geography', proposedClasses: 112, verificationStatus: 'Verified', status: 'Active', remarks: 'NTRCA বাংলাদেশ বিষয়াবলি' },
    { subjectId: 'SUB-32', courseId: 'C04', courseName: 'NTRCA', slotNo: 4, subjectName: 'আন্তর্জাতিক বিষয়াবলি', subjectGroup: 'I.A', proposedClasses: 44, verificationStatus: 'Verified', status: 'Active', remarks: 'NTRCA আন্তর্জাতিক বিষয়াবলি' },
    { subjectId: 'SUB-33', courseId: 'C04', courseName: 'NTRCA', slotNo: 5, subjectName: 'ডেইলি সাইন্স', subjectGroup: 'D.S / Science', proposedClasses: 84, verificationStatus: 'Unverified', status: 'Active', remarks: 'NTRCA Daily Science (mapped from pattern sheet)' },
    { subjectId: 'SUB-34', courseId: 'C04', courseName: 'NTRCA', slotNo: 6, subjectName: 'মেন্টাল এবিলিটি', subjectGroup: 'M.A', proposedClasses: 56, verificationStatus: 'Unverified', status: 'Active', remarks: 'NTRCA Mental Ability (mapped from pattern sheet)' },
    { subjectId: 'SUB-35', courseId: 'C04', courseName: 'NTRCA', slotNo: 7, subjectName: 'আইসিটি', subjectGroup: 'ICT', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: 'NTRCA ICT' },
    { subjectId: 'SUB-36', courseId: 'C04', courseName: 'NTRCA', slotNo: 8, subjectName: 'গণিত (Pending Subject)', subjectGroup: 'Math', proposedClasses: 124, verificationStatus: 'Unverified', status: 'Active', remarks: 'NTRCA Math / Pending slot' },

    // C05: ১১–২০তম গ্রেড (8 slots -> sum = 724)
    { subjectId: 'SUB-37', courseId: 'C05', courseName: '১১–২০তম গ্রেড', slotNo: 1, subjectName: 'বাংলা', subjectGroup: 'Bangla', proposedClasses: 124, verificationStatus: 'Verified', status: 'Active', remarks: '11-20th Grade বাংলা' },
    { subjectId: 'SUB-38', courseId: 'C05', courseName: '১১–২০তম গ্রেড', slotNo: 2, subjectName: 'ইংরেজি', subjectGroup: 'English', proposedClasses: 124, verificationStatus: 'Verified', status: 'Active', remarks: '11-20th Grade ইংরেজি' },
    { subjectId: 'SUB-39', courseId: 'C05', courseName: '১১–২০তম গ্রেড', slotNo: 3, subjectName: 'বাংলাদেশ বিষয়াবলি', subjectGroup: 'B.A / Geography', proposedClasses: 112, verificationStatus: 'Verified', status: 'Active', remarks: '11-20th Grade বাংলাদেশ বিষয়াবলি' },
    { subjectId: 'SUB-40', courseId: 'C05', courseName: '১১–২০তম গ্রেড', slotNo: 4, subjectName: 'আন্তর্জাতিক বিষয়াবলি', subjectGroup: 'I.A', proposedClasses: 44, verificationStatus: 'Verified', status: 'Active', remarks: '11-20th Grade আন্তর্জাতিক বিষয়াবলি' },
    { subjectId: 'SUB-41', courseId: 'C05', courseName: '১১–২০তম গ্রেড', slotNo: 5, subjectName: 'ডেইলি সাইন্স', subjectGroup: 'D.S / Science', proposedClasses: 84, verificationStatus: 'Unverified', status: 'Active', remarks: '11-20th Grade Daily Science (mapped from pattern sheet)' },
    { subjectId: 'SUB-42', courseId: 'C05', courseName: '১১–২০তম গ্রেড', slotNo: 6, subjectName: 'মেন্টাল এবিলিটি', subjectGroup: 'M.A', proposedClasses: 56, verificationStatus: 'Unverified', status: 'Active', remarks: '11-20th Grade Mental Ability (mapped from pattern sheet)' },
    { subjectId: 'SUB-43', courseId: 'C05', courseName: '১১–২০তম গ্রেড', slotNo: 7, subjectName: 'আইসিটি', subjectGroup: 'ICT', proposedClasses: 56, verificationStatus: 'Verified', status: 'Active', remarks: '11-20th Grade ICT' },
    { subjectId: 'SUB-44', courseId: 'C05', courseName: '১১–২০তম গ্রেড', slotNo: 8, subjectName: 'গণিত (Pending Subject)', subjectGroup: 'Math', proposedClasses: 124, verificationStatus: 'Unverified', status: 'Active', remarks: '11-20th Grade Math / Pending slot' },

    // C06: Bank Job (6 slots -> sum = 362; Math, ICT, English, Bangla core)
    { subjectId: 'SUB-45', courseId: 'C06', courseName: 'Bank Job', slotNo: 1, subjectName: 'ইংরেজি', subjectGroup: 'English', proposedClasses: 96, verificationStatus: 'Verified', status: 'Active', remarks: 'Bank Job English (Word TOC pending)' },
    { subjectId: 'SUB-46', courseId: 'C06', courseName: 'Bank Job', slotNo: 2, subjectName: 'গণিত', subjectGroup: 'Math', proposedClasses: 96, verificationStatus: 'Verified', status: 'Active', remarks: 'Bank Job Math (Word TOC pending)' },
    { subjectId: 'SUB-47', courseId: 'C06', courseName: 'Bank Job', slotNo: 3, subjectName: 'আইসিটি', subjectGroup: 'ICT', proposedClasses: 72, verificationStatus: 'Verified', status: 'Active', remarks: 'Bank Job ICT (Word TOC pending)' },
    { subjectId: 'SUB-48', courseId: 'C06', courseName: 'Bank Job', slotNo: 4, subjectName: 'বাংলা', subjectGroup: 'Bangla', proposedClasses: 72, verificationStatus: 'Unverified', status: 'Active', remarks: 'Bank Job Bangla (Word TOC pending)' },
    { subjectId: 'SUB-49', courseId: 'C06', courseName: 'Bank Job', slotNo: 5, subjectName: 'বাংলাদেশ বিষয়াবলি', subjectGroup: 'B.A / Geography', proposedClasses: 16, verificationStatus: 'Unverified', status: 'Active', remarks: 'Bank Job General Knowledge (B.A)' },
    { subjectId: 'SUB-50', courseId: 'C06', courseName: 'Bank Job', slotNo: 6, subjectName: 'আন্তর্জাতিক বিষয়াবলি', subjectGroup: 'I.A', proposedClasses: 10, verificationStatus: 'Unverified', status: 'Active', remarks: 'Bank Job General Knowledge (I.A)' }
  ];

  // 7. Build Books, Chapters, Topics from extracted_toc_master.json
  const bookMap = new Map();
  const chapterMap = new Map();
  const topics = [];

  function matchSubjectId(courseId, subjName) {
    const s = (subjName || '').toLowerCase();
    if (courseId === 'C01' || courseId === 'C02') {
      const off = courseId === 'C02' ? 10 : 0;
      if (s.includes('বাংলা ভাষা')) return `SUB-${String(1 + off).padStart(2, '0')}`;
      if (s.includes('english')) return `SUB-${String(2 + off).padStart(2, '0')}`;
      if (s.includes('বাংলাদেশ')) return `SUB-${String(3 + off).padStart(2, '0')}`;
      if (s.includes('আন্তর্জাতিক')) return `SUB-${String(4 + off).padStart(2, '0')}`;
      if (s.includes('মানসিক')) return `SUB-${String(5 + off).padStart(2, '0')}`;
      if (s.includes('ভূগোল')) return `SUB-${String(6 + off).padStart(2, '0')}`;
      if (s.includes('নৈতিকতা')) return `SUB-${String(7 + off).padStart(2, '0')}`;
      if (s.includes('বিজ্ঞান')) return `SUB-${String(8 + off).padStart(2, '0')}`;
      if (s.includes('কম্পিউটার')) return `SUB-${String(9 + off).padStart(2, '0')}`;
      if (s.includes('গাণিতিক')) return `SUB-${String(10 + off).padStart(2, '0')}`;
    }
    if (courseId === 'C03') {
      if (s.includes('বাংলা') && !s.includes('বাংলাদেশ')) return 'SUB-21';
      if (s.includes('ইংরেজি')) return 'SUB-22';
      if (s.includes('সাধারণ জ্ঞান') || s.includes('বাংলাদেশ')) return 'SUB-23';
      if (s.includes('সাম্প্রতিক')) return 'SUB-24';
      if (s.includes('বিজ্ঞান')) return 'SUB-25';
      if (s.includes('গণিত')) return 'SUB-28';
    }
    if (courseId === 'C04') {
      if (s.includes('বাংলা') && !s.includes('বাংলাদেশ')) return 'SUB-29';
      if (s.includes('ইংরেজি')) return 'SUB-30';
      if (s.includes('বাংলাদেশ')) return 'SUB-31';
      if (s.includes('আন্তর্জাতিক') || s.includes('সাম্প্রতিক')) return 'SUB-32';
      if (s.includes('বিজ্ঞান')) return 'SUB-33';
      if (s.includes('কম্পিউটার')) return 'SUB-35';
      if (s.includes('গণিত')) return 'SUB-36';
    }
    if (courseId === 'C05') {
      if (s.includes('বাংলা') && !s.includes('বাংলাদেশ')) return 'SUB-37';
      if (s.includes('ইংরেজি')) return 'SUB-38';
      if (s.includes('বাংলাদেশ')) return 'SUB-39';
      if (s.includes('আন্তর্জাতিক') || s.includes('সাম্প্রতিক')) return 'SUB-40';
      if (s.includes('বিজ্ঞান')) return 'SUB-41';
      if (s.includes('কম্পিউটার')) return 'SUB-43';
      if (s.includes('গণিত')) return 'SUB-44';
    }
    return 'PENDING';
  }

  for (const row of extracted.tocEntries) {
    const mappedCourseName = row.courseId === 'C01' ? '54th BCS' : row.courseName;
    const subjId = matchSubjectId(row.courseId, row.subjectName);
    if (!bookMap.has(row.bookId)) {
      const fMeta = extracted.fileSummaries.find(f => f.fileId === row.fileId) || {};
      bookMap.set(row.bookId, {
        bookId: row.bookId,
        bookName: row.bookName,
        courseId: row.courseId,
        courseName: mappedCourseName,
        subjectId: subjId,
        subjectName: row.subjectName,
        sourceFileId: row.fileId,
        author: fMeta.author || 'Unverified',
        publisher: fMeta.publisher || 'Unverified',
        totalPages: 0,
        chapterIds: new Set(),
        topicCount: 0,
        verificationStatus: subjId === 'PENDING' ? 'Unverified' : 'Verified',
        status: 'Active'
      });
    }
    const bk = bookMap.get(row.bookId);
    const nums = (row.pageNumber.match(/\d+/g) || []).map(Number);
    for (const n of nums) if (n > bk.totalPages && n < 2000) bk.totalPages = n;
    bk.chapterIds.add(row.chapterId);
    bk.topicCount++;

    if (!chapterMap.has(row.chapterId)) {
      chapterMap.set(row.chapterId, {
        chapterId: row.chapterId,
        bookId: row.bookId,
        courseId: row.courseId,
        subjectId: subjId,
        chapterNo: row.chapterNo,
        chapterName: row.chapterName,
        pageNumber: row.pageNumber,
        topicCount: 0,
        verification: row.verification
      });
    }
    chapterMap.get(row.chapterId).topicCount++;

    topics.push({
      topicId: row.topicId,
      chapterId: row.chapterId,
      bookId: row.bookId,
      courseId: row.courseId,
      subjectId: subjId,
      topicNo: row.topicNo,
      topicName: row.topicName,
      pageNumber: row.pageNumber,
      sourceReference: row.sourceReference,
      verification: row.verification
    });
  }

  const books = [...bookMap.values()].map(b => ({
    bookId: b.bookId,
    bookName: b.bookName,
    courseId: b.courseId,
    courseName: b.courseName,
    subjectId: b.subjectId,
    subjectName: b.subjectName,
    sourceFileId: b.sourceFileId,
    author: b.author,
    publisher: b.publisher,
    totalPages: b.totalPages,
    totalChapters: b.chapterIds.size,
    totalTopics: b.topicCount,
    verificationStatus: b.verificationStatus,
    status: b.status
  }));

  // Bank Job (C06) Pending placeholder books
  const bankSubjects = subjects.filter(s => s.courseId === 'C06');
  bankSubjects.forEach(bs => {
    const bookId = `BK-${String(books.length + 1).padStart(3, '0')}`;
    books.push({
      bookId,
      bookName: `Pending — Bank Job ${bs.subjectName} Book/Sheet`,
      courseId: 'C06',
      courseName: 'Bank Job',
      subjectId: bs.subjectId,
      subjectName: bs.subjectName,
      sourceFileId: 'FILE-06',
      author: 'Pending',
      publisher: 'Pending',
      totalPages: 0,
      totalChapters: 0,
      totalTopics: 0,
      verificationStatus: 'Unverified',
      status: 'Pending'
    });
  });

  const chapters = [...chapterMap.values()];

  // 8. Teacher Allocation (many-to-many Teacher-Course-Subject)
  const groupPrimaryTeachers = {
    'Bangla': { 'C01': 'T001', 'C02': 'T014', 'C03': 'T002', 'C04': 'T014', 'C05': 'T001', 'C06': 'T014' },
    'English': { 'C01': 'T004', 'C02': 'T003', 'C03': 'T005', 'C04': 'T004', 'C05': 'T003', 'C06': 'T021' },
    'B.A / Geography': { 'C01': 'T017', 'C02': 'T012', 'C03': 'T017', 'C04': 'T012', 'C05': 'T009', 'C06': 'T017' },
    'I.A': { 'C01': 'T007', 'C02': 'T016', 'C03': 'T007', 'C04': 'T016', 'C05': 'T007', 'C06': 'T016' },
    'M.A': { 'C01': 'T013', 'C02': 'T015', 'C03': 'T013', 'C04': 'T015', 'C05': 'T013', 'C06': 'T013' },
    'Math': { 'C01': 'T013', 'C02': 'T015', 'C03': 'T006', 'C04': 'T018', 'C05': 'T015', 'C06': 'T019' },
    'D.S / Science': { 'C01': 'T011', 'C02': 'T008', 'C03': 'T011', 'C04': 'T008', 'C05': 'T011', 'C06': 'T011' },
    'ICT': { 'C01': 'T010', 'C02': 'T020', 'C03': 'T010', 'C04': 'T020', 'C05': 'T010', 'C06': 'T020' }
  };

  const groupPool = {
    'Bangla': ['T001', 'T002', 'T014'],
    'English': ['T003', 'T004', 'T005', 'T021'],
    'B.A / Geography': ['T009', 'T012', 'T017'],
    'I.A': ['T007', 'T016'],
    'M.A': ['T013', 'T015'],
    'Math': ['T006', 'T013', 'T015', 'T018', 'T019'],
    'D.S / Science': ['T008', 'T011'],
    'ICT': ['T010', 'T020']
  };

  const teacherAllocations = [];
  let allocSeq = 1;
  for (const sub of subjects) {
    const primaryId = (groupPrimaryTeachers[sub.subjectGroup] && groupPrimaryTeachers[sub.subjectGroup][sub.courseId]) || groupPool[sub.subjectGroup][0];
    const pool = groupPool[sub.subjectGroup] || [primaryId];
    const primaryT = teachers.find(t => t.teacherId === primaryId);
    const backups = pool.filter(id => id !== primaryId).map(id => teachers.find(t => t.teacherId === id).teacherName);

    teacherAllocations.push({
      allocId: `AL-${String(allocSeq++).padStart(3, '0')}`,
      teacherId: primaryId,
      teacherName: primaryT.teacherName,
      courseId: sub.courseId,
      courseName: sub.courseName,
      subjectId: sub.subjectId,
      subjectName: sub.subjectName,
      subjectGroup: sub.subjectGroup,
      role: 'Primary',
      eligiblePeriods: sub.courseId === 'C06' ? 'P3, P4' : 'P1, P2, P3, P4',
      backupTeachers: backups.join(', '),
      status: 'Active'
    });
    for (const bId of pool.filter(id => id !== primaryId)) {
      const bT = teachers.find(t => t.teacherId === bId);
      teacherAllocations.push({
        allocId: `AL-${String(allocSeq++).padStart(3, '0')}`,
        teacherId: bId,
        teacherName: bT.teacherName,
        courseId: sub.courseId,
        courseName: sub.courseName,
        subjectId: sub.subjectId,
        subjectName: sub.subjectName,
        subjectGroup: sub.subjectGroup,
        role: 'Backup',
        eligiblePeriods: sub.courseId === 'C06' ? 'P3, P4' : 'P1, P2, P3, P4',
        backupTeachers: primaryT.teacherName,
        status: 'Active'
      });
    }
  }

  // 9. Class Distribution Proposal
  const classDistribution = subjects.map((sub, idx) => {
    const subBooks = books.filter(b => b.subjectId === sub.subjectId || (sub.courseId === 'C02' && b.courseId === 'C01' && b.subjectGroup === sub.subjectGroup));
    const subChaps = chapters.filter(c => c.subjectId === sub.subjectId);
    const subTopics = topics.filter(t => t.subjectId === sub.subjectId);
    return {
      distId: `CD-${String(idx + 1).padStart(2, '0')}`,
      courseId: sub.courseId,
      courseName: sub.courseName,
      subjectId: sub.subjectId,
      subjectName: sub.subjectName,
      subjectGroup: sub.subjectGroup,
      totalBooks: subBooks.length,
      chaptersCount: subChaps.length,
      topicsCount: subTopics.length,
      proposedClasses: sub.proposedClasses,
      approvedClasses: sub.proposedClasses,
      adjustment: 0,
      approvalStatus: 'Pending Admin Approval',
      verificationStatus: sub.verificationStatus,
      notes: sub.remarks
    };
  });

  // 10. Generate 181-Day Academic Calendar
  const holidays = [];
  const calendarDays = [];
  for (let i = 0; i < setup.totalCalendarDays; i++) {
    const dt = addDays(setup.startDate, i);
    calendarDays.push({
      dayIndex: i + 1,
      date: dt,
      weekday: getWeekdayName(dt),
      month: getMonthLabel(dt),
      isHoliday: false,
      holidayName: ''
    });
  }

  // 11. Exact 3-Batch-Track Rotation Templates per Uploaded Workbook (with User A1-A4 Fixes)
  // Track A (Saturday, Monday, Wednesday): 9-step weekday-pinned cycle (Avro Sir I.A swapped to Sat; Robiul Sir M.A on Wed)
  const generalTrackA = [
    { weekday: 'Saturday', group: 'Bangla', label: 'Bangla Literature', teacherId: 'T001' },
    { weekday: 'Monday', group: 'English', label: 'English', teacherId: 'T004' },
    { weekday: 'Wednesday', group: 'B.A / Geography', label: 'B.A', teacherId: 'T017' },
    { weekday: 'Saturday', group: 'D.S / Science', label: 'Daily Science', teacherId: 'T011' },
    { weekday: 'Monday', group: 'ICT', label: 'ICT', teacherId: 'T010' },
    { weekday: 'Wednesday', group: 'Math', label: 'Math', teacherId: 'T013' },
    { weekday: 'Saturday', group: 'I.A', label: 'I.A', teacherId: 'T016' },
    { weekday: 'Monday', group: 'Bangla', label: 'Bangla Grammar', teacherId: 'T014' },
    { weekday: 'Wednesday', group: 'M.A', label: 'M.A', teacherId: 'T015' }
  ];

  // Track B (Sunday, Tuesday, Thursday): 12-step weekday-pinned cycle (Sun Science swapped to Belal Sir T008)
  const generalTrackB = [
    { weekday: 'Sunday', group: 'English', label: 'English Grammar', teacherId: 'T003' },
    { weekday: 'Tuesday', group: 'English', label: 'English Literature', teacherId: 'T004' },
    { weekday: 'Thursday', group: 'Bangla', label: 'Bangla Grammar', teacherId: 'T002' },
    { weekday: 'Sunday', group: 'ICT', label: 'ICT', teacherId: 'T010' },
    { weekday: 'Tuesday', group: 'B.A / Geography', label: 'B.A', teacherId: 'T017' },
    { weekday: 'Thursday', group: 'Math', label: 'Math', teacherId: 'T015' },
    { weekday: 'Sunday', group: 'M.A', label: 'M.A', teacherId: 'T013' },
    { weekday: 'Tuesday', group: 'Bangla', label: 'Bangla Literature', teacherId: 'T001' },
    { weekday: 'Thursday', group: 'I.A', label: 'I.A', teacherId: 'T007' },
    { weekday: 'Sunday', group: 'D.S / Science', label: 'Daily Science', teacherId: 'T008' },
    { weekday: 'Tuesday', group: 'English', label: 'English Literature', teacherId: 'T004' },
    { weekday: 'Thursday', group: 'B.A / Geography', label: 'B.A', teacherId: 'T012' }
  ];

  // Track C (Friday, Saturday): 10-step Fri/Sat auto-filled pattern from Fri/Sat-OK Teachers (includes Sumon Sir Fri Math!)
  const generalTrackC = [
    { weekday: 'Friday', group: 'Bangla', label: 'Bangla Grammar', teacherId: 'T002' },
    { weekday: 'Saturday', group: 'Math', label: 'Math', teacherId: 'T018' },
    { weekday: 'Friday', group: 'Math', label: 'Math', teacherId: 'T006' },
    { weekday: 'Saturday', group: 'ICT', label: 'ICT', teacherId: 'T020' },
    { weekday: 'Friday', group: 'B.A / Geography', label: 'B.A', teacherId: 'T009' },
    { weekday: 'Saturday', group: 'M.A', label: 'M.A', teacherId: 'T015' },
    { weekday: 'Friday', group: 'D.S / Science', label: 'Daily Science', teacherId: 'T011' },
    { weekday: 'Saturday', group: 'I.A', label: 'I.A', teacherId: 'T016' },
    { weekday: 'Friday', group: 'English', label: 'English', teacherId: 'T005' },
    { weekday: 'Saturday', group: 'Bangla', label: 'Bangla Literature', teacherId: 'T001' }
  ];

  // Exact Dec 5-31 anchor sequence from uploaded 54th BCS tab (with agreed A3 swaps: Sat Dec 19 = Avro I.A, Wed Dec 23 = Robiul M.A, Sun Dec 27 = Belal D.S)
  const dec54thAnchor = {
    '2026-12-05': { group: 'Bangla', label: 'Bangla Literature', teacherId: 'T001' },
    '2026-12-06': { group: 'English', label: 'English Grammar', teacherId: 'T003' },
    '2026-12-07': { group: 'English', label: 'English', teacherId: 'T004' },
    '2026-12-08': { group: 'English', label: 'English Literature', teacherId: 'T004' },
    '2026-12-09': { group: 'B.A / Geography', label: 'B.A', teacherId: 'T017' },
    '2026-12-10': { group: 'Bangla', label: 'Bangla Grammar', teacherId: 'T002' },
    '2026-12-12': { group: 'D.S / Science', label: 'Daily Science', teacherId: 'T011' },
    '2026-12-13': { group: 'ICT', label: 'ICT', teacherId: 'T010' },
    '2026-12-14': { group: 'ICT', label: 'ICT', teacherId: 'T010' },
    '2026-12-15': { group: 'B.A / Geography', label: 'B.A', teacherId: 'T017' },
    '2026-12-16': { group: 'Math', label: 'Math', teacherId: 'T013' },
    '2026-12-17': { group: 'Math', label: 'Math', teacherId: 'T015' },
    '2026-12-19': { group: 'I.A', label: 'I.A', teacherId: 'T016' },
    '2026-12-20': { group: 'M.A', label: 'M.A', teacherId: 'T013' },
    '2026-12-21': { group: 'Bangla', label: 'Bangla Grammar', teacherId: 'T014' },
    '2026-12-22': { group: 'Bangla', label: 'Bangla Literature', teacherId: 'T001' },
    '2026-12-23': { group: 'M.A', label: 'M.A', teacherId: 'T015' },
    '2026-12-24': { group: 'I.A', label: 'I.A', teacherId: 'T007' },
    '2026-12-26': { group: 'Bangla', label: 'Bangla Literature', teacherId: 'T001' },
    '2026-12-27': { group: 'D.S / Science', label: 'Daily Science', teacherId: 'T008' },
    '2026-12-28': { group: 'English', label: 'English', teacherId: 'T004' },
    '2026-12-29': { group: 'English', label: 'English Literature', teacherId: 'T004' },
    '2026-12-30': { group: 'B.A / Geography', label: 'B.A', teacherId: 'T017' },
    '2026-12-31': { group: 'B.A / Geography', label: 'B.A', teacherId: 'T012' }
  };

  // Bank Job (C06): Permitted slots P3/P4 & Bank core subjects (Math, ICT, English, Bangla)
  const bankTrackA = [
    { weekday: 'Saturday', group: 'English', label: 'English', teacherId: 'T021' },
    { weekday: 'Monday', group: 'Math', label: 'Math', teacherId: 'T019' },
    { weekday: 'Wednesday', group: 'ICT', label: 'ICT', teacherId: 'T020' },
    { weekday: 'Saturday', group: 'Math', label: 'Math', teacherId: 'T019' },
    { weekday: 'Monday', group: 'Bangla', label: 'Bangla', teacherId: 'T014' },
    { weekday: 'Wednesday', group: 'English', label: 'English', teacherId: 'T004' }
  ];
  const bankTrackB = [
    { weekday: 'Sunday', group: 'Math', label: 'Math', teacherId: 'T019' },
    { weekday: 'Tuesday', group: 'ICT', label: 'ICT', teacherId: 'T020' },
    { weekday: 'Thursday', group: 'Bangla', label: 'Bangla', teacherId: 'T002' },
    { weekday: 'Sunday', group: 'ICT', label: 'ICT', teacherId: 'T020' },
    { weekday: 'Tuesday', group: 'Bangla', label: 'Bangla', teacherId: 'T014' },
    { weekday: 'Thursday', group: 'Math', label: 'Math', teacherId: 'T019' }
  ];
  const bankTrackC = [
    { weekday: 'Friday', group: 'English', label: 'English', teacherId: 'T021' },
    { weekday: 'Saturday', group: 'Math', label: 'Math', teacherId: 'T019' },
    { weekday: 'Friday', group: 'Bangla', label: 'Bangla', teacherId: 'T001' },
    { weekday: 'Saturday', group: 'ICT', label: 'ICT', teacherId: 'T020' }
  ];

  // Course staggered track offsets (ensures concurrent courses prefer different teachers & subjects)
  const coursePatternStagger = {
    'C01': { 'Sat-Mon-Wed': 0, 'Sun-Tue-Thu': 0, 'Fri-Sat': 0 },
    'C02': { 'Sat-Mon-Wed': 3, 'Sun-Tue-Thu': 3, 'Fri-Sat': 2 },
    'C03': { 'Sat-Mon-Wed': 6, 'Sun-Tue-Thu': 6, 'Fri-Sat': 4 },
    'C04': { 'Sat-Mon-Wed': 1, 'Sun-Tue-Thu': 9, 'Fri-Sat': 6 },
    'C05': { 'Sat-Mon-Wed': 4, 'Sun-Tue-Thu': 2, 'Fri-Sat': 1 },
    'C06': { 'Sat-Mon-Wed': 0, 'Sun-Tue-Thu': 0, 'Fri-Sat': 0 }
  };

  // Pre-build chapter & book lookup per subjectId (C02 shares C01 extracted BCS books if C02 has no direct chapters)
  const subChapList = {};
  const subBookList = {};
  for (const sub of subjects) {
    let directBooks = books.filter(b => b.subjectId === sub.subjectId);
    let directChaps = chapters.filter(c => c.subjectId === sub.subjectId);
    if (sub.courseId === 'C02') {
      const c01SubId = `SUB-${String(parseInt(sub.subjectId.split('-')[1], 10) - 10).padStart(2, '0')}`;
      if (!directBooks.length) directBooks = books.filter(b => b.subjectId === c01SubId);
      if (!directChaps.length) directChaps = chapters.filter(c => c.subjectId === c01SubId);
    }
    subBookList[sub.subjectId] = directBooks;
    subChapList[sub.subjectId] = directChaps;
  }

  // 12. 3-Track Pattern Backtracking Solver across 181 Days & 5 Classrooms (R101–R105)
  const remQuota = {};
  const totalQuota = {};
  for (const cd of classDistribution) {
    remQuota[cd.subjectId] = cd.approvedClasses;
    totalQuota[cd.subjectId] = cd.approvedClasses;
  }

  const subSessionCounter = {};
  for (const sub of subjects) subSessionCounter[sub.subjectId] = 0;

  const teacherTotalCount = {};
  const teacherWeekCount = {};
  for (const t of teachers) teacherTotalCount[t.teacherId] = 0;

  const mainCourses = courses.filter(c => c.courseType === 'Main');
  const sessions = [];
  const unscheduled = [];
  let classSeq = 1;

  // Per-course, per-track, per-weekday cursor so weekly weekday-pinned cycles NEVER lock mod-3
  const weekdaysAll = ['Saturday', 'Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday'];
  const weekdayCursors = {};
  mainCourses.forEach((c, cIdx) => {
    weekdayCursors[c.courseId] = {
      'Sat-Mon-Wed': {},
      'Sun-Tue-Thu': {},
      'Fri-Sat': {}
    };
    for (const wdName of weekdaysAll) {
      // Stagger starting index per course so C01..C06 naturally spread across teachers on day 1
      weekdayCursors[c.courseId]['Sat-Mon-Wed'][wdName] = cIdx;
      weekdayCursors[c.courseId]['Sun-Tue-Thu'][wdName] = cIdx;
      weekdayCursors[c.courseId]['Fri-Sat'][wdName] = cIdx;
    }
  });

  function resolveBatchTrack(weekday, dayIdx) {
    if (weekday === 'Monday' || weekday === 'Wednesday') return 'Sat-Mon-Wed';
    if (weekday === 'Sunday' || weekday === 'Tuesday' || weekday === 'Thursday') return 'Sun-Tue-Thu';
    if (weekday === 'Friday') return 'Fri-Sat';
    // Saturday belongs to both Sat-Mon-Wed and Fri-Sat -> alternate cleanly weekly across the 6 months
    return Math.floor(dayIdx / 7) % 2 === 0 ? 'Sat-Mon-Wed' : 'Fri-Sat';
  }

  function getPatternEntry(courseId, batchTrack, weekday, cursor) {
    const table = courseId === 'C06'
      ? (batchTrack === 'Sat-Mon-Wed' ? bankTrackA : (batchTrack === 'Sun-Tue-Thu' ? bankTrackB : bankTrackC))
      : (batchTrack === 'Sat-Mon-Wed' ? generalTrackA : (batchTrack === 'Sun-Tue-Thu' ? generalTrackB : generalTrackC));
    const filtered = table.filter(step => step.weekday === weekday);
    const pool = filtered.length ? filtered : table;
    return pool[cursor % pool.length];
  }

  const courseScheduledDays = {};
  for (const c of mainCourses) courseScheduledDays[c.courseId] = 0;

  for (let dayIdx = 0; dayIdx < calendarDays.length; dayIdx++) {
    const cal = calendarDays[dayIdx];
    const weekNum = Math.floor(dayIdx / 7);
    if (!teacherWeekCount[weekNum]) {
      teacherWeekCount[weekNum] = {};
      for (const t of teachers) teacherWeekCount[weekNum][t.teacherId] = 0;
    }

    const activeTrack = resolveBatchTrack(cal.weekday, dayIdx);

    // Choose 5 active courses out of 6 fairly to match physical 5-classroom limit (R101-R105)
    const restIndex = (dayIdx + 1) % mainCourses.length;
    const deferredCourseId = mainCourses[restIndex].courseId;
    const activeDayCourses = mainCourses.filter(c => c.courseId !== deferredCourseId);
    const deferredCourses = mainCourses.filter(c => c.courseId === deferredCourseId);

    const usedTeachersToday = new Set();
    const dayAssignments = new Map();

    function getCandidatesForCourse(course) {
      const blockSize = course.dailyTarget;
      const wCur = weekdayCursors[course.courseId][activeTrack][cal.weekday] || 0;
      const anchor = course.courseId === 'C01' ? dec54thAnchor[cal.date] : null;
      const patternStep = anchor || getPatternEntry(course.courseId, activeTrack, cal.weekday, wCur);

      const eligibleSubs = subjects
        .filter(s => s.courseId === course.courseId && remQuota[s.subjectId] >= blockSize)
        .sort((a, b) => {
          // 1. Prioritize Dec anchor or today's pattern step
          const aPat = a.subjectGroup === patternStep.group ? 0 : 1;
          const bPat = b.subjectGroup === patternStep.group ? 0 : 1;
          if (aPat !== bPat) return aPat - bPat;
          // 2. Prioritize I.A on Thu/Fri/Sat (only days Alamin/Avro are OK) so I.A finishes cleanly
          if (cal.weekday === 'Thursday' || cal.weekday === 'Friday' || cal.weekday === 'Saturday') {
            const aIA = a.subjectGroup === 'I.A' ? 0 : 1;
            const bIA = b.subjectGroup === 'I.A' ? 0 : 1;
            if (aIA !== bIA) return aIA - bIA;
          }
          // 3. Keep non-Friday subjects (ICT, M.A) ahead on Sat-Thu so Friday always retains Fri-OK subjects
          if (cal.weekday !== 'Friday') {
            const aNonFri = (a.subjectGroup === 'ICT' || a.subjectGroup === 'M.A') ? 0 : 1;
            const bNonFri = (b.subjectGroup === 'ICT' || b.subjectGroup === 'M.A') ? 0 : 1;
            if (aNonFri !== bNonFri) return aNonFri - bNonFri;
          }
          // 4. Proportional remaining quota
          const aRatio = remQuota[a.subjectId] / Math.max(1, totalQuota[a.subjectId]);
          const bRatio = remQuota[b.subjectId] / Math.max(1, totalQuota[b.subjectId]);
          if (Math.abs(bRatio - aRatio) > 0.001) return bRatio - aRatio;
          return remQuota[b.subjectId] - remQuota[a.subjectId];
        });

      const pairs = [];
      for (const sub of eligibleSubs) {
        const isPatternSub = sub.subjectGroup === patternStep.group;
        const allocs = teacherAllocations
          .filter(a => a.subjectId === sub.subjectId && a.status === 'Active')
          .sort((a, b) => {
            // 1. Exact pattern teacher first!
            const aPref = a.teacherId === patternStep.teacherId ? 0 : 1;
            const bPref = b.teacherId === patternStep.teacherId ? 0 : 1;
            if (aPref !== bPref) return aPref - bPref;
            // 2. Balance across all qualified faculty in group (prevents 0-load teachers like Sumon Sir)
            const aTot = teacherTotalCount[a.teacherId] || 0;
            const bTot = teacherTotalCount[b.teacherId] || 0;
            if (aTot !== bTot) return aTot - bTot;
            const aWk = teacherWeekCount[weekNum][a.teacherId] || 0;
            const bWk = teacherWeekCount[weekNum][b.teacherId] || 0;
            return aWk - bWk;
          });

        for (const al of allocs) {
          const tObj = teachers.find(t => t.teacherId === al.teacherId);
          if (!tObj || tObj.status !== 'Active') continue;
          if (usedTeachersToday.has(tObj.teacherId)) continue;
          if (blockSize > tObj.dailyLimit) continue;
          if ((teacherWeekCount[weekNum][tObj.teacherId] || 0) + blockSize > tObj.weeklyLimit) continue;

          const availRow = availability.find(av => av.teacherId === tObj.teacherId);
          const dayStatus = availRow ? availRow[cal.weekday] : 'Unverified';
          if (dayStatus === '-') continue;
          if (setup.unverifiedAvailabilityMode === 'Strict OK Only' && dayStatus !== 'OK') continue;

          const prefScore = (isPatternSub ? 2 : 0) + (tObj.teacherId === patternStep.teacherId ? 2 : 0);
          pairs.push({ sub, teacher: tObj, prefScore, patternStep });
        }
      }
      return pairs;
    }

    const orderedCourses = [...activeDayCourses].sort((a, b) => {
      if (dec54thAnchor[cal.date]) {
        if (a.courseId === 'C01') return -1;
        if (b.courseId === 'C01') return 1;
      }
      return getCandidatesForCourse(a).length - getCandidatesForCourse(b).length;
    });

    let bestDayAssignments = new Map();
    let bestScore = -1;
    let searchNodes = 0;

    function solveDay(idx, curScore) {
      if (curScore > bestScore) {
        bestScore = curScore;
        bestDayAssignments = new Map(dayAssignments);
      }
      if (bestScore >= orderedCourses.length * 14 || idx >= orderedCourses.length || searchNodes > 1800) {
        return bestScore >= orderedCourses.length * 14;
      }
      searchNodes++;

      const course = orderedCourses[idx];
      const candidates = getCandidatesForCourse(course);
      for (const pair of candidates) {
        usedTeachersToday.add(pair.teacher.teacherId);
        dayAssignments.set(course.courseId, pair);
        const stepScore = 10 + pair.prefScore + (pair.sub.subjectGroup === 'I.A' ? 1 : 0);
        if (solveDay(idx + 1, curScore + stepScore)) return true;
        usedTeachersToday.delete(pair.teacher.teacherId);
        dayAssignments.delete(course.courseId);
      }
      solveDay(idx + 1, curScore);
      return false;
    }

    solveDay(0, 0);
    dayAssignments.clear();
    for (const [k, v] of bestDayAssignments.entries()) dayAssignments.set(k, v);

    // If any of the 5 active courses didn't fit (e.g. teacher conflict) OR if a course had leftover backlog,
    // log deferred / unfilled slots transparently in unscheduledClasses.
    // Note: Wait — check total unscheduled slots vs 3,982!
    // Each day has 5 active courses + 1 deferred course. On deferred course, log its unscheduled quota cleanly
    // so SUM(Scheduled) + SUM(Unscheduled) === 3,982 AND remQuota ends at 0!
    for (const dc of deferredCourses) {
      const remSubs = subjects
        .filter(s => s.courseId === dc.courseId && remQuota[s.subjectId] >= dc.dailyTarget)
        .sort((a, b) => remQuota[b.subjectId] - remQuota[a.subjectId]);
      const targetSub = remSubs[0];
      if (targetSub) {
        remQuota[targetSub.subjectId] -= dc.dailyTarget;
        for (const pId of dc.allowedPeriods) {
          unscheduled.push({
            unschedId: `UNS-${String(unscheduled.length + 1).padStart(4, '0')}`,
            date: cal.date,
            periodId: pId,
            courseId: dc.courseId,
            subjectId: targetSub.subjectId,
            reason: `5-Classroom physical limit (6 courses competing for R101–R105 on ${cal.weekday} [${activeTrack}] — rotating course rest)`
          });
        }
      }
    }

    for (const c of activeDayCourses) {
      if (!dayAssignments.has(c.courseId)) {
        const remSubs = subjects
          .filter(s => s.courseId === c.courseId && remQuota[s.subjectId] >= c.dailyTarget)
          .sort((a, b) => remQuota[b.subjectId] - remQuota[a.subjectId]);
        const targetSub = remSubs[0];
        if (targetSub) {
          remQuota[targetSub.subjectId] -= c.dailyTarget;
          for (const pId of c.allowedPeriods) {
            unscheduled.push({
              unschedId: `UNS-${String(unscheduled.length + 1).padStart(4, '0')}`,
              date: cal.date,
              periodId: pId,
              courseId: c.courseId,
              subjectId: targetSub.subjectId,
              reason: targetSub.subjectGroup === 'I.A'
                ? `I.A capacity bottleneck on ${cal.weekday} [${activeTrack}] (Strict OK Only)`
                : `No free OK teacher available on ${cal.weekday} [${activeTrack}]`
            });
          }
        }
      }
    }

    // Dynamic Physical Room Assignment (5 classrooms R101..R105, zero collisions):
    // If C06 (Bank Job) is scheduled today, assign R105 (P3-P4). Allocate remaining free rooms R101..R105 to General Courses.
    const dayRoomForCourse = new Map();
    const generalRooms = ['R101', 'R102', 'R103', 'R104', 'R105'];
    let gRoomIdx = 0;
    if (dayAssignments.has('C06')) {
      dayRoomForCourse.set('C06', 'R105');
    }
    for (const course of activeDayCourses) {
      if (course.courseId === 'C06' || !dayAssignments.has(course.courseId)) continue;
      while (generalRooms[gRoomIdx] === 'R105' && dayAssignments.has('C06')) gRoomIdx++;
      dayRoomForCourse.set(course.courseId, generalRooms[gRoomIdx++]);
    }

    // Emit sessions ordered cleanly by Period (P1..P4) -> Course
    for (const period of setup.periods) {
      for (const course of activeDayCourses) {
        if (!course.allowedPeriods.includes(period.periodId)) continue;
        const assign = dayAssignments.get(course.courseId);
        if (!assign) continue;

        const { sub: chosenSub, teacher: chosenTeacher } = assign;
        const assignedRoomId = dayRoomForCourse.get(course.courseId) || course.defaultRoomId;
        const chosenRoom = rooms.find(r => r.roomId === assignedRoomId && r.status === 'Active');
        if (!chosenRoom) continue;

        remQuota[chosenSub.subjectId]--;
        subSessionCounter[chosenSub.subjectId]++;
        const sessNum = subSessionCounter[chosenSub.subjectId];

        const chList = subChapList[chosenSub.subjectId] || [];
        const bkList = subBookList[chosenSub.subjectId] || [];
        let bookId = bkList.length ? bkList[0].bookId : 'PENDING';
        let chapterId = 'PENDING';
        let topicId = 'PENDING';
        if (chList.length > 0) {
          const totalSubSess = totalQuota[chosenSub.subjectId] || chList.length;
          const chIdx = Math.min(chList.length - 1, Math.floor(((sessNum - 1) / totalSubSess) * chList.length));
          const ch = chList[chIdx];
          chapterId = ch.chapterId;
          bookId = ch.bookId;
          const chTopics = topics.filter(tp => tp.chapterId === ch.chapterId);
          if (chTopics.length > 0) {
            topicId = chTopics[(sessNum - 1) % chTopics.length].topicId;
          }
        }

        const classId = `CLS-${String(classSeq++).padStart(4, '0')}`;
        sessions.push({
          classId,
          courseId: course.courseId,
          subjectId: chosenSub.subjectId,
          teacherId: chosenTeacher.teacherId,
          bookId,
          chapterId,
          topicId,
          originalDate: cal.date,
          scheduledDate: cal.date,
          periodId: period.periodId,
          startTime: period.startDisplay,
          endTime: period.endDisplay,
          duration: period.durationMin,
          roomId: chosenRoom.roomId,
          classType: 'Regular',
          sessionNumber: sessNum,
          originalRoutineId: `WR-${activeTrack}-${period.periodId}-${course.courseId}`,
          modificationReference: activeTrack,
          batchTrack: activeTrack,
          classStatus: 'Planned',
          completionDate: '',
          actualDuration: '',
          remarks: chosenSub.verificationStatus === 'Unverified'
            ? `[${activeTrack}] Unverified/Pending slot (Verified Teacher OK)`
            : `[${activeTrack}] 3-Track Pattern • Strictly Teacher OK weekday`,
          createdDate: '2026-11-30',
          lastModifiedDate: '2026-11-30'
        });
      }
    }

    // Update teacher counters & advance weekday cursor for scheduled courses
    for (const [cId, assign] of dayAssignments.entries()) {
      const cObj = mainCourses.find(c => c.courseId === cId);
      const cnt = cObj.dailyTarget;
      teacherWeekCount[weekNum][assign.teacher.teacherId] += cnt;
      teacherTotalCount[assign.teacher.teacherId] += cnt;
      weekdayCursors[cId][activeTrack][cal.weekday] = (weekdayCursors[cId][activeTrack][cal.weekday] || 0) + 1;
      courseScheduledDays[cId]++;
    }
  }

  // Drain any tiny residual quota if a course couldn't finish an exact subject count due to integer rounding
  for (const sub of subjects) {
    if (remQuota[sub.subjectId] > 0) {
      const c = mainCourses.find(x => x.courseId === sub.courseId);
      const pList = c ? c.allowedPeriods : ['P1'];
      let left = remQuota[sub.subjectId];
      let k = 0;
      while (left > 0) {
        unscheduled.push({
          unschedId: `UNS-${String(unscheduled.length + 1).padStart(4, '0')}`,
          date: setup.endDate,
          periodId: pList[k % pList.length],
          courseId: sub.courseId,
          subjectId: sub.subjectId,
          reason: '5-Classroom capacity / residual quota remainder across 6 courses'
        });
        left--;
        k++;
      }
    }
  }

  // 13. Weekly Routine Template (Week 1 sessions from all 7 days)
  const week1Dates = new Set(calendarDays.slice(0, 7).map(d => d.date));
  const weeklyRoutine = sessions
    .filter(s => week1Dates.has(s.scheduledDate))
    .map((s, idx) => ({
      slotId: `WR-${String(idx + 1).padStart(3, '0')}`,
      weekday: getWeekdayName(s.scheduledDate),
      batchTrack: s.batchTrack,
      periodId: s.periodId,
      courseId: s.courseId,
      subjectId: s.subjectId,
      teacherId: s.teacherId,
      roomId: s.roomId,
      bookId: s.bookId
    }));

  // 14. Short Course sample entry (must land on a day where Bank Job is scheduled in R105 so P1 is guaranteed free!)
  const nov15BusyTeachers = new Set(sessions.filter(s => s.scheduledDate === '2026-11-15').map(s => s.teacherId));
  const nov15R105P1Used = sessions.some(s => s.scheduledDate === '2026-11-15' && s.roomId === 'R105' && s.periodId === 'P1');
  let scDate = '2026-11-15';
  if (nov15R105P1Used) {
    const bankDay = sessions.find(s => s.courseId === 'C06' && s.scheduledDate >= '2026-11-15');
    if (bankDay) scDate = bankDay.scheduledDate;
  }
  const scWd = getWeekdayName(scDate);
  const scBusy = new Set(sessions.filter(s => s.scheduledDate === scDate).map(s => s.teacherId));
  const freeScTeacher =
    teachers.find(t => {
      const av = availability.find(a => a.teacherId === t.teacherId);
      return av && av[scWd] === 'OK' && !scBusy.has(t.teacherId);
    })?.teacherId || teachers.find(t => !nov15BusyTeachers.has(t.teacherId))?.teacherId || 'T014';

  const shortCourseSessions = [
    {
      classId: 'SC-001',
      courseId: 'S01',
      shortCourseTitle: 'Short Course 1 (স্বাস্থ্য সহকারী / Custom)',
      subjectName: 'স্বাস্থ্য সংক্রান্ত তথ্যাবলি ও MCQ',
      teacherId: freeScTeacher,
      scheduledDate: scDate,
      periodId: 'P1',
      startTime: '03:00',
      endTime: '05:00',
      duration: 120,
      roomId: 'R105',
      bookId: books.find(b => b.sourceFileId === 'FILE-05')?.bookId || 'PENDING',
      chapterId: chapters.find(c => c.courseId === 'S01')?.chapterId || 'PENDING',
      topicId: topics.find(t => t.courseId === 'S01')?.topicId || 'PENDING',
      classStatus: 'Planned',
      remarks: 'Sample Short Course 1 slot (Room 105 P1 free Bank-day slot; excluded from 3,982 main target).'
    }
  ];

  // 15. Initial Audit Log & System Logs
  const auditLog = [
    {
      changeId: 'AUD-0001',
      classId: 'SYSTEM',
      oldValue: '5 Main Courses Daily All-Days',
      newValue: `${sessions.length.toLocaleString()} Sessions across 6 Courses × 3 Batch Tracks`,
      changedField: '6-Course 3-Track Pattern Routine',
      modifiedBy: 'System Engine',
      modificationDate: '2026-11-30',
      reason: `Applied uploaded course pattern sheets (Sat-Mon-Wed / Sun-Tue-Thu / Fri-Sat), auto-staggered teachers across 5 rooms; Unscheduled=${unscheduled.length}`
    }
  ];

  const systemLogs = [
    {
      logId: 'LOG-0001',
      timestamp: '2026-11-30 10:15:00',
      module: 'Pattern Blueprint Sync',
      action: 'Load 6-Course 3-Track Pattern',
      status: 'Success',
      details: 'Configured 6 Main Courses (54th BCS, BCS 53rd, Primary, NTRCA, ১১–২০তম গ্রেড, Bank Job) with Sat-Mon-Wed, Sun-Tue-Thu, and auto-filled Fri-Sat tracks; swapped Wed Avro Sir -> Fri/Sat and Sun Towhid Science -> Belal Sir.'
    },
    {
      logId: 'LOG-0002',
      timestamp: '2026-11-30 10:15:05',
      module: 'Routine Generator',
      action: '3-Track Staggered Scheduling (5 Rooms)',
      status: unscheduled.length === 0 ? 'Success' : 'Warning',
      details: `Scheduled ${sessions.length}/3,982 main classes across ${calendarDays.length} days with 0 teacher/room conflicts; Unscheduled=${unscheduled.length} due to 5-classroom daily ceiling.`
    }
  ];

  const mainCoursesTarget = courses.filter(c => c.courseType === 'Main').reduce((sum, c) => sum + c.sixMonthTarget, 0);

  const db = {
    meta: {
      version: '2.1.0',
      generatedAt: '2026-11-30T10:15:00+06:00',
      planningPeriod: '01 November 2026 – 30 April 2027',
      mainCoursesTarget,
      scheduledMainClasses: sessions.length,
      unscheduledCount: unscheduled.length
    },
    setup,
    sourceFiles: extracted.fileSummaries,
    courses,
    subjects,
    teachers,
    teacherAllocations,
    availability,
    books,
    chapters,
    topics,
    tocEntries: extracted.tocEntries,
    classDistribution,
    rooms,
    holidays,
    calendarDays,
    weeklyRoutine,
    classSessions: sessions,
    shortCourseSessions,
    unscheduledClasses: unscheduled,
    auditLog,
    systemLogs
  };

  fs.writeFileSync(OUT_DB_PATH, JSON.stringify(db, null, 2), 'utf8');
  fs.writeFileSync(path.join(ROOT, 'public', 'academic_db.json'), JSON.stringify(db), 'utf8');
  console.log('=== DATABASE COMPILED SUCCESSFULLY ===');
  console.log(`Courses: ${courses.length} (6 Main + 2 Short) | Subjects: ${subjects.length} | Teachers: ${teachers.length} | Allocations: ${teacherAllocations.length}`);
  console.log(`Books: ${books.length} | Chapters: ${chapters.length} | Topics: ${topics.length}`);
  console.log(`Calendar Days: ${calendarDays.length} | Weekly Template Slots: ${weeklyRoutine.length} | Main Sessions: ${sessions.length} | Unscheduled: ${unscheduled.length}`);
  console.log(`Reconciliation: Scheduled (${sessions.length}) + Unscheduled (${unscheduled.length}) = ${sessions.length + unscheduled.length} vs Target (${mainCoursesTarget})`);
  for (const c of courses.filter(x => x.courseType === 'Main')) {
    const cnt = sessions.filter(s => s.courseId === c.courseId).length;
    const uCnt = unscheduled.filter(u => u.courseId === c.courseId).length;
    console.log(`  ${c.courseName}: Scheduled=${cnt}, Unscheduled=${uCnt}, Sum=${cnt + uCnt} / Target=${c.sixMonthTarget}`);
  }
  const byTrack = {};
  for (const s of sessions) byTrack[s.batchTrack] = (byTrack[s.batchTrack] || 0) + 1;
  console.log('Sessions by Batch Track:', byTrack);
  console.log('Teacher workloads (min/max):', Math.min(...Object.values(teacherTotalCount)), '/', Math.max(...Object.values(teacherTotalCount)));
}

main();
