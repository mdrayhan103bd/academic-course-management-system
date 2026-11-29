import {
  collection,
  doc,
  onSnapshot,
  setDoc
} from 'firebase/firestore';
import type { User } from 'firebase/auth';
import { firestoreDb } from './firebase';
import {
  AcademicDB,
  AuditEntry,
  ClassDistribution,
  ClassSession,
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
  auditLogs: AuditEntry[];
  syncMeta: CloudSyncMeta | null;
}

export function applyCloudStateToDb(baseDb: AcademicDB, cloud: CloudSnapshotState): AcademicDB {
  const classSessions = baseDb.classSessions.map(s => {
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
  const auditLog = Array.from(mergedAuditMap.values()).sort((a, b) =>
    b.modificationDate.localeCompare(a.modificationDate) || b.changeId.localeCompare(a.changeId)
  );

  return {
    ...baseDb,
    classSessions,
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

export async function saveSessionEditToCloud(session: ClassSession, user: User) {
  const payload: SessionEditPayload = {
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
  await setDoc(doc(firestoreDb, 'session_edits', session.classId), payload);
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

export async function publishWorkbookSyncMeta(totalSessions: number, user: User) {
  await setDoc(doc(firestoreDb, 'sync_meta', 'workbook_sync'), {
    version: '2.0.0',
    lastSyncedAt: new Date().toISOString(),
    lastSyncedByUid: user.uid,
    lastSyncedByEmail: user.email || '',
    totalSessions,
    note: 'Synced between Excel 2021 workbook and Web Console'
  });
}
