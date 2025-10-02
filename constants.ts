import { Student, AttendanceStatus, Class, AttendanceRecord } from './types';

export const STUDENTS_DATABASE: Student[] = [
  { id: 'S001', name: 'Alice Johnson', photoUrl: 'https://picsum.photos/seed/S001/200', status: AttendanceStatus.PRESENT, contact: '555-0101' },
  { id: 'S002', name: 'Bob Williams', photoUrl: 'https://picsum.photos/seed/S002/200', status: AttendanceStatus.PRESENT, contact: '555-0102' },
  { id: 'S003', name: 'Charlie Brown', photoUrl: 'https://picsum.photos/seed/S003/200', status: AttendanceStatus.PRESENT, contact: '555-0103' },
  { id: 'S004', name: 'Diana Miller', photoUrl: 'https://picsum.photos/seed/S004/200', status: AttendanceStatus.ABSENT, contact: '555-0104' },
  { id: 'S005', name: 'Ethan Garcia', photoUrl: 'https://picsum.photos/seed/S005/200', status: AttendanceStatus.PRESENT, contact: '555-0105' },
  { id: 'S006', name: 'Fiona Davis', photoUrl: 'https://picsum.photos/seed/S006/200', status: AttendanceStatus.PRESENT, contact: '555-0106' },
  { id: 'S007', name: 'George Smith', photoUrl: 'https://picsum.photos/seed/S007/200', status: AttendanceStatus.ABSENT, contact: '555-0107' },
  { id: 'S008', name: 'Hannah Wilson', photoUrl: 'https://picsum.photos/seed/S008/200', status: AttendanceStatus.PRESENT, contact: '555-0108' },
  { id: 'S009', name: 'Ian Martinez', photoUrl: 'https://picsum.photos/seed/S009/200', status: AttendanceStatus.PRESENT, contact: '555-0109' },
  { id: 'S010', name: 'Jane Doe', photoUrl: 'https://picsum.photos/seed/S010/200', status: AttendanceStatus.ABSENT, contact: '555-0110' },
  { id: 'S011', name: 'Kevin Anderson', photoUrl: 'https://picsum.photos/seed/S011/200', status: AttendanceStatus.PRESENT, contact: '555-0111' },
  { id: 'S012', name: 'Laura Taylor', photoUrl: 'https://picsum.photos/seed/S012/200', status: AttendanceStatus.ABSENT, contact: '555-0112' },
];

export const CLASSES_DATABASE: Class[] = [
    {
        id: 'C101',
        name: 'Physics 101',
        students: STUDENTS_DATABASE,
    },
    {
        id: 'C102',
        name: 'Math 203',
        students: STUDENTS_DATABASE.slice(0, 8),
    },
     {
        id: 'C103',
        name: 'History 301',
        students: STUDENTS_DATABASE.slice(4, 12),
    }
];

export const ATTENDANCE_HISTORY: AttendanceRecord[] = [
    { date: '2024-05-20', classId: 'C101', presentCount: 10, absentCount: 2},
    { date: '2024-05-21', classId: 'C101', presentCount: 11, absentCount: 1},
    { date: '2024-05-22', classId: 'C102', presentCount: 7, absentCount: 1},
    { date: '2024-05-23', classId: 'C103', presentCount: 8, absentCount: 0},
    { date: '2024-05-24', classId: 'C101', presentCount: 9, absentCount: 3},
    { date: '2024-05-25', classId: 'C102', presentCount: 8, absentCount: 0},
];