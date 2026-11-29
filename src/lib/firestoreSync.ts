import {
  collection,
  doc,
  onSnapshot,
  setDoc,
  writeBatch
} from 'firebase/firestore';
import type { User } from 'firebase/auth';
import { firestoreDb } from './firebase';
import {
  AcademicDB,
  AuditEntry,
  ClassDistribution,
  ClassSession,
  Course,
  Holiday,
  SetupConfig,
  ShortCourseSession,
  TeacherAvailability
} from './types';

export interface SessionEditPayload {
  classId: string;
  classStatus: ClassSession['classStatus'];
  teacherId: string;
  roomId: string;
  periodId: string;
  scheduledDate: string;
  startTime: string;
  endTime: string;
  completionDate: string;
  actualDuration: number;
  remarks: string;
  lastModifiedDate: string;
  updatedByUid: string;
  updatedByEmail: string;
  updatedAt: string;
}

export interface CloudSyncMeta {
  version: string;
  lastSyncedAt: string;
  lastSyncedByUid: string;
  lastSyncedByEmail: string;
  totalSessions: number;
  note: string;
}

export interface CloudSnapshotState {
  sessionEdits: Record<string, SessionEditPayload>;
  availabilityByTeacherId: Record<string, TeacherAvailability>;
  distributionById: Record<string, Pick<ClassDistribution, 'approvedClasses' | 'approvalStatus'>>;
  shortCourseSessions: ShortCourseSession[] | null;
  courses: Course[] | null;
  holidays: Holiday[] | null;
  setup: SetupConfig | null;
  auditLogs: AuditEntry[];
  syncMeta: CloudSyncMeta | null;
}

export function applyCloudStateToDb(baseDb: AcademicDB, cloud: CloudSnapshotState): AcademicDB {
  const existingIds = new Set(baseDb.classSessions.map(s => s.classId));
  const mergedSessions = baseDb.classSessions.map(s => {
    const edit = cloud.sessionEdits[s.classId];
    if (!edit) return s;
    return {
      ...s,
      classStatus: edit.classStatus,
      teacherId: edit.teacherId,
      roomId: edit.roomId,
      periodId: edit.periodId,
      scheduledDate: edit.scheduledDate,
      startTime: edit.startTime,
      endTime: edit.endTime,
      completionDate: edit.completionDate,
      actualDuration: edit.actualDuration,
      remarks: edit.remarks,
      lastModifiedDate: edit.lastModifiedDate
    };
  });

  // Also include newly imported/added sessions from Firestore if not in baseline
  for (const [id, ed] of Object.entries(cloud.sessionEdits)) {
    if (!existingIds.has(id)) {
      mergedSessions.push({
        classId: ed.classId,
        courseId: 'C01',
        subjectId: 'SUB-01',
        teacherId: ed.teacherId,
        bookId: 'BK-009',
        chapterId: 'CHP-0076',
        topicId: 'TPC-0105',
        originalDate: ed.scheduledDate,
        scheduledDate: ed.scheduledDate,
        periodId: ed.periodId,
        startTime: ed.startTime,
        endTime: ed.endTime,
        duration: baseDb.setup.classDurationMinutes || 120,
        roomId: ed.roomId,
        classType: 'Make-up',
        sessionNumber: mergedSessions.length + 1,
        originalRoutineId: '',
        modificationReference: 'Cloud Added',
        classStatus: ed.classStatus,
        completionDate: ed.completionDate,
        actualDuration: ed.actualDuration,
        remarks: ed.remarks,
        createdDate: ed.lastModifiedDate,
        lastModifiedDate: ed.lastModifiedDate
      });
    }
  }

  const availability = baseDb.availability.map(av => {
    const ov = cloud.availabilityByTeacherId[av.teacherId];
    return ov ? { ...av, ...ov } : av;
  });

  const classDistribution = baseDb.classDistribution.map(d => {
    const ov = cloud.distributionById[d.distId];
    if (!ov) return d;
    return {
      ...d,
      approvedClasses: ov.approvedClasses,
      adjustment: ov.approvedClasses - d.proposedClasses,
      approvalStatus: ov.approvalStatus
    };
  });

  const mergedAuditMap = new Map<string, AuditEntry>();
  for (const log of cloud.auditLogs) {
    mergedAuditMap.set(log.changeId, log);
  }
  for (const log of baseDb.auditLog) {
    if (!mergedAuditMap.has(log.changeId)) mergedAuditMap.set(log.changeId, log);
  }
  const auditLog = Array.from(mergedAuditMap.values()).sort(
    (a, b) => b.modificationDate.localeCompare(a.modificationDate) || b.changeId.localeCompare(a.changeId)
  );

  return {
    ...baseDb,
    setup: cloud.setup ?? baseDb.setup,
    courses: cloud.courses ?? baseDb.courses,
    holidays: cloud.holidays ?? baseDb.holidays,
    classSessions: mergedSessions,
    availability,
    classDistribution,
    shortCourseSessions: cloud.shortCourseSessions ?? baseDb.shortCourseSessions,
    auditLog
  };
}

export function subscribeToCloudAcademicState(
  onUpdate: (state: CloudSnapshotState) => void,
  onError: (message: string) => void
): () => void {
  const current: CloudSnapshotState = {
    sessionEdits: {},
    availabilityByTeacherId: {},
    distributionById: {},
    shortCourseSessions: null,
    courses: null,
    holidays: null,
    setup: null,
    auditLogs: [],
    syncMeta: null
  };

  const emit = () => onUpdate({ ...current });

  const unsubSessions = onSnapshot(
    collection(firestoreDb, 'session_edits'),
    snap => {
      const next: Record<string, SessionEditPayload> = {};
      snap.forEach(d => {
        next[d.id] = d.data() as SessionEditPayload;
      });
      current.sessionEdits = next;
      emit();
    },
    err => onError(err.message)
  );

  const unsubOverrides = onSnapshot(
    collection(firestoreDb, 'academic_overrides'),
    snap => {
      snap.forEach(d => {
        const data = d.data();
        if (d.id === 'availability' && data.byTeacherId) {
          current.availabilityByTeacherId = data.byTeacherId;
        } else if (d.id === 'distribution' && data.byDistId) {
          current.distributionById = data.byDistId;
        } else if (d.id === 'short_courses' && Array.isArray(data.sessions)) {
          current.shortCourseSessions = data.sessions;
        } else if (d.id === 'courses' && Array.isArray(data.courses)) {
          current.courses = data.courses;
        } else if (d.id === 'holidays' && Array.isArray(data.holidays)) {
          current.holidays = data.holidays;
        } else if (d.id === 'setup' && data.setup) {
          current.setup = data.setup as SetupConfig;
        }
      });
      emit();
    },
    err => onError(err.message)
  );

  const unsubAudit = onSnapshot(
    collection(firestoreDb, 'audit_logs'),
    snap => {
      const logs: AuditEntry[] = [];
      snap.forEach(d => {
        const x = d.data();
        logs.push({
          changeId: String(x.changeId || d.id),
          classId: String(x.classId || ''),
          oldValue: String(x.oldValue || ''),
          newValue: String(x.newValue || ''),
          changedField: String(x.changedField || ''),
          modifiedBy: String(x.modifiedBy || ''),
          modificationDate: String(x.modificationDate || ''),
          reason: String(x.reason || '')
        });
      });
      current.auditLogs = logs;
      emit();
    },
    err => onError(err.message)
  );

  const unsubMeta = onSnapshot(
    doc(firestoreDb, 'sync_meta', 'workbook_sync'),
    snap => {
      if (snap.exists()) {
        current.syncMeta = snap.data() as CloudSyncMeta;
        emit();
      }
    },
    err => onError(err.message)
  );

  return () => {
    unsubSessions();
    unsubOverrides();
    unsubAudit();
    unsubMeta();
  };
}

function buildSessionPayload(session: ClassSession, user: User): SessionEditPayload {
  return {
    classId: session.classId,
    classStatus: session.classStatus,
    teacherId: session.teacherId,
    roomId: session.roomId,
    periodId: session.periodId,
    scheduledDate: session.scheduledDate,
    startTime: session.startTime,
    endTime: session.endTime,
    completionDate: session.completionDate || '',
    actualDuration: Number(session.actualDuration || 0),
    remarks: session.remarks || '',
    lastModifiedDate: session.lastModifiedDate || new Date().toISOString().slice(0, 10),
    updatedByUid: user.uid,
    updatedByEmail: user.email || '',
    updatedAt: new Date().toISOString()
  };
}

export async function saveSessionEditToCloud(session: ClassSession, user: User) {
  await setDoc(doc(firestoreDb, 'session_edits', session.classId), buildSessionPayload(session, user));
}

export async function applyBatchSessionEditsToCloud(sessions: ClassSession[], user: User) {
  const CHUNK = 400;
  for (let i = 0; i < sessions.length; i += CHUNK) {
    const batch = writeBatch(firestoreDb);
    for (const s of sessions.slice(i, i + CHUNK)) {
      batch.set(doc(firestoreDb, 'session_edits', s.classId), buildSessionPayload(s, user));
    }
    await batch.commit();
  }
}

export async function saveAvailabilityToCloud(availability: TeacherAvailability[], user: User) {
  const byTeacherId: Record<string, TeacherAvailability> = {};
  for (const a of availability) byTeacherId[a.teacherId] = a;
  await setDoc(doc(firestoreDb, 'academic_overrides', 'availability'), {
    byTeacherId,
    updatedByUid: user.uid,
    updatedByEmail: user.email || '',
    updatedAt: new Date().toISOString()
  });
}

export async function saveDistributionToCloud(distList: ClassDistribution[], user: User) {
  const byDistId: Record<string, { approvedClasses: number; approvalStatus: string }> = {};
  for (const d of distList) {
    byDistId[d.distId] = {
      approvedClasses: Number(d.approvedClasses),
      approvalStatus: String(d.approvalStatus || '')
    };
  }
  await setDoc(doc(firestoreDb, 'academic_overrides', 'distribution'), {
    byDistId,
    updatedByUid: user.uid,
    updatedByEmail: user.email || '',
    updatedAt: new Date().toISOString()
  });
}

export async function saveShortCoursesToCloud(sessions: ShortCourseSession[], user: User) {
  await setDoc(doc(firestoreDb, 'academic_overrides', 'short_courses'), {
    sessions,
    updatedByUid: user.uid,
    updatedByEmail: user.email || '',
    updatedAt: new Date().toISOString()
  });
}

export async function saveCoursesToCloud(courses: Course[], user: User) {
  await setDoc(doc(firestoreDb, 'academic_overrides', 'courses'), {
    courses,
    updatedByUid: user.uid,
    updatedByEmail: user.email || '',
    updatedAt: new Date().toISOString()
  });
}

export async function saveHolidaysToCloud(holidays: Holiday[], user: User) {
  await setDoc(doc(firestoreDb, 'academic_overrides', 'holidays'), {
    holidays,
    updatedByUid: user.uid,
    updatedByEmail: user.email || '',
    updatedAt: new Date().toISOString()
  });
}

export async function saveSetupToCloud(setup: SetupConfig, user: User) {
  await setDoc(doc(firestoreDb, 'academic_overrides', 'setup'), {
    setup,
    updatedByUid: user.uid,
    updatedByEmail: user.email || '',
    updatedAt: new Date().toISOString()
  });
}

export async function appendAuditLogToCloud(entry: AuditEntry, user: User) {
  await setDoc(doc(firestoreDb, 'audit_logs', entry.changeId), {
    changeId: entry.changeId,
    classId: entry.classId,
    oldValue: entry.oldValue,
    newValue: entry.newValue,
    changedField: entry.changedField,
    modifiedBy: entry.modifiedBy,
    modifiedByUid: user.uid,
    modificationDate: entry.modificationDate,
    reason: entry.reason,
    createdAt: new Date().toISOString()
  });
}

export async function publishWorkbookSyncMeta(totalSessions: number, user: User, note = 'Synced via Web Console') {
  await setDoc(doc(firestoreDb, 'sync_meta', 'workbook_sync'), {
    version: '2.1.0',
    lastSyncedAt: new Date().toISOString(),
    lastSyncedByUid: user.uid,
    lastSyncedByEmail: user.email || '',
    totalSessions,
    note
  });
}
