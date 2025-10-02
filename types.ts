export enum AttendanceStatus {
    PRESENT = 'Present',
    ABSENT = 'Absent',
}

export interface Student {
    id: string;
    name: string;
    photoUrl: string;
    status: AttendanceStatus;
    contact: string;
}

export interface Class {
    id: string;
    name: string;
    students: Student[];
}

export interface AttendanceRecord {
    date: string;
    classId: string;
    presentCount: number;
    absentCount: number;
}
