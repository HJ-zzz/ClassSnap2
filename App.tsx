import React, { useState, useRef, useEffect, useCallback } from 'react';
import { STUDENTS_DATABASE, CLASSES_DATABASE, ATTENDANCE_HISTORY } from './constants';
import { Student, AttendanceStatus, Class, AttendanceRecord } from './types';
import { StudentCard } from './components/StudentCard';
import { Spinner } from './components/Spinner';
import { CameraIcon, UsersIcon, CheckCircleIcon, XCircleIcon, DatabaseIcon, ChartBarIcon, ArrowLeftIcon, FolderIcon, PlusIcon, PhoneIcon, XIcon, UserCircleIcon, TrashIcon, ExclamationTriangleIcon, SwitchCameraIcon, UploadIcon, DownloadIcon, ClockIcon, ClassSnapLogoIcon, AcademicCapIcon, BeakerIcon, BookOpenIcon, CalculatorIcon, GlobeAltIcon, MusicalNoteIcon, PaintBrushIcon, PencilIcon, CodeBracketIcon, SparklesIcon, HeartIcon, WrenchScrewdriverIcon } from './components/icons';
import { PieChart } from './components/PieChart';
import { detectFacesInImage } from './services/geminiService';

type Page = 'capture' | 'database' | 'statistics' | 'history';

// Inform TypeScript about the global XLSX object from the script tag
declare var XLSX: any;

// Modal Component for creating a new class
interface CreateClassModalProps {
  isOpen: boolean;
  onClose: () => void;
  onSave: () => void;
  value: string;
  onChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
}

const CreateClassModal: React.FC<CreateClassModalProps> = ({ isOpen, onClose, onSave, value, onChange }) => {
  if (!isOpen) return null;

  return (
    <div 
      className="fixed inset-0 bg-black bg-opacity-50 z-50 flex items-center justify-center"
      onClick={onClose}
      aria-modal="true"
      role="dialog"
    >
      <div 
        className="bg-white rounded-lg shadow-xl p-6 w-full max-w-md m-4 relative"
        onClick={e => e.stopPropagation()}
      >
        <button 
          onClick={onClose}
          className="absolute top-3 right-3 text-gray-400 hover:text-gray-600"
          aria-label="Close modal"
        >
          <XIcon className="w-6 h-6" />
        </button>
        <h2 className="text-2xl font-bold text-gray-800 mb-4" id="modal-title">Create a New Class</h2>
        <form onSubmit={(e) => { e.preventDefault(); onSave(); }}>
          <div>
            <label htmlFor="className" className="block text-sm font-medium text-gray-700 mb-1">
              Class Name
            </label>
            <input
              type="text"
              id="className"
              name="className"
              value={value}
              onChange={onChange}
              placeholder="e.g., Biology 201"
              className="w-full px-3 py-2 border border-gray-300 rounded-md shadow-sm focus:outline-none focus:ring-blue-500 focus:border-blue-500"
              autoFocus
            />
          </div>
          <div className="mt-6 flex justify-end space-x-3">
            <button
              onClick={onClose}
              type="button"
              className="px-4 py-2 bg-gray-200 text-gray-800 rounded-md hover:bg-gray-300 font-semibold"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={value.trim() === ''}
              className="px-4 py-2 bg-blue-600 text-white rounded-md hover:bg-blue-700 font-semibold disabled:bg-gray-400 disabled:cursor-not-allowed"
            >
              Save Class
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};

// Modal Component for editing a class name
interface EditClassModalProps {
  isOpen: boolean;
  onClose: () => void;
  onSave: () => void;
  value: string;
  onChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
  originalClassName?: string;
}

const EditClassModal: React.FC<EditClassModalProps> = ({ isOpen, onClose, onSave, value, onChange, originalClassName }) => {
  if (!isOpen) return null;

  return (
    <div 
      className="fixed inset-0 bg-black bg-opacity-50 z-50 flex items-center justify-center"
      onClick={onClose}
      aria-modal="true"
      role="dialog"
    >
      <div 
        className="bg-white rounded-lg shadow-xl p-6 w-full max-w-md m-4 relative"
        onClick={e => e.stopPropagation()}
      >
        <button 
          onClick={onClose}
          className="absolute top-3 right-3 text-gray-400 hover:text-gray-600"
          aria-label="Close modal"
        >
          <XIcon className="w-6 h-6" />
        </button>
        <h2 className="text-2xl font-bold text-gray-800 mb-4" id="modal-title">Edit Class Name</h2>
        <p className="text-sm text-gray-500 mb-4">
          Current name: <span className="font-semibold">{originalClassName}</span>
        </p>
        <form onSubmit={(e) => { e.preventDefault(); onSave(); }}>
          <div>
            <label htmlFor="editedClassName" className="block text-sm font-medium text-gray-700 mb-1">
              New Class Name
            </label>
            <input
              type="text"
              id="editedClassName"
              name="editedClassName"
              value={value}
              onChange={onChange}
              className="w-full px-3 py-2 border border-gray-300 rounded-md shadow-sm focus:outline-none focus:ring-blue-500 focus:border-blue-500"
              autoFocus
            />
          </div>
          <div className="mt-6 flex justify-end space-x-3">
            <button
              onClick={onClose}
              type="button"
              className="px-4 py-2 bg-gray-200 text-gray-800 rounded-md hover:bg-gray-300 font-semibold"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={value.trim() === '' || value.trim() === originalClassName}
              className="px-4 py-2 bg-blue-600 text-white rounded-md hover:bg-blue-700 font-semibold disabled:bg-gray-400 disabled:cursor-not-allowed"
            >
              Save Changes
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};

// Modal Component for creating/editing a student
interface StudentProfileModalProps {
  isOpen: boolean;
  mode: 'create' | 'edit';
  onClose: () => void;
  onSave: () => void;
  onDelete: () => void;
  studentData: { name: string; id: string; contact: string; photoUrl: string };
  onFormChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
  onPhotoChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
}

const StudentProfileModal: React.FC<StudentProfileModalProps> = ({ isOpen, mode, onClose, onSave, onDelete, studentData, onFormChange, onPhotoChange }) => {
  if (!isOpen) return null;
  
  const fileInputRef = useRef<HTMLInputElement>(null);
  const title = mode === 'create' ? 'Add New Student' : 'Edit Student Profile';
  const isSaveDisabled = !studentData.name.trim() || !studentData.id.trim();

  return (
    <div className="fixed inset-0 bg-black bg-opacity-50 z-50 flex items-center justify-center" onClick={onClose} aria-modal="true" role="dialog">
      <div className="bg-white rounded-lg shadow-xl p-6 w-full max-w-lg m-4 relative" onClick={e => e.stopPropagation()}>
        <button onClick={onClose} className="absolute top-3 right-3 text-gray-400 hover:text-gray-600" aria-label="Close modal">
          <XIcon className="w-6 h-6" />
        </button>
        <h2 className="text-2xl font-bold text-gray-800 mb-6 flex items-center">
          <UserCircleIcon className="w-8 h-8 mr-3 text-blue-600" />
          {title}
        </h2>
        <form onSubmit={(e) => { e.preventDefault(); onSave(); }}>
          <div className="space-y-4">
            <div>
              <label htmlFor="studentName" className="block text-sm font-medium text-gray-700">Full Name</label>
              <input type="text" name="name" id="studentName" value={studentData.name} onChange={onFormChange} className="mt-1 w-full px-3 py-2 border border-gray-300 rounded-md shadow-sm focus:outline-none focus:ring-blue-500 focus:border-blue-500" required autoFocus />
            </div>
            <div>
              <label htmlFor="studentId" className="block text-sm font-medium text-gray-700">Student ID</label>
              <input type="text" name="id" id="studentId" value={studentData.id} onChange={onFormChange} disabled={mode === 'edit'} className="mt-1 w-full px-3 py-2 border border-gray-300 rounded-md shadow-sm focus:outline-none focus:ring-blue-500 focus:border-blue-500 disabled:bg-gray-100 disabled:cursor-not-allowed" required />
            </div>
            <div>
              <label htmlFor="studentContact" className="block text-sm font-medium text-gray-700">Contact Info</label>
              <input type="text" name="contact" id="studentContact" value={studentData.contact} onChange={onFormChange} placeholder="e.g., 555-1234" className="mt-1 w-full px-3 py-2 border border-gray-300 rounded-md shadow-sm focus:outline-none focus:ring-blue-500 focus:border-blue-500" />
            </div>
            <div>
                <label className="block text-sm font-medium text-gray-700">Student Photo</label>
                <div className="mt-2 flex items-center space-x-6">
                    {studentData.photoUrl ? (
                        <img src={studentData.photoUrl} alt="Student" className="w-20 h-20 rounded-full object-cover border-2 border-gray-200" />
                    ) : (
                        <UserCircleIcon className="w-20 h-20 text-gray-300" />
                    )}
                    <input
                        type="file"
                        name="photo"
                        id="studentPhotoUpload"
                        ref={fileInputRef}
                        onChange={onPhotoChange}
                        className="hidden"
                        accept="image/png, image/jpeg"
                    />
                    <button
                        type="button"
                        onClick={() => fileInputRef.current?.click()}
                        className="px-4 py-2 bg-white text-gray-700 border border-gray-300 rounded-md hover:bg-gray-50 font-semibold shadow-sm text-sm"
                    >
                        {studentData.photoUrl ? 'Change Photo' : 'Upload Photo'}
                    </button>
                </div>
            </div>
          </div>
          <div className="mt-8 flex justify-between items-center">
            {mode === 'edit' && (
                <button 
                    type="button" 
                    onClick={onDelete} 
                    className="px-4 py-2 bg-red-600 text-white rounded-md hover:bg-red-700 font-semibold flex items-center"
                >
                    <TrashIcon className="w-5 h-5 mr-2" />
                    Delete
                </button>
            )}
            <div className="flex space-x-3 ml-auto">
              <button type="button" onClick={onClose} className="px-4 py-2 bg-gray-200 text-gray-800 rounded-md hover:bg-gray-300 font-semibold">Cancel</button>
              <button type="submit" disabled={isSaveDisabled} className="px-4 py-2 bg-blue-600 text-white rounded-md hover:bg-blue-700 font-semibold disabled:bg-gray-400 disabled:cursor-not-allowed">Save Student</button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};

// Modal Component for deleting a class
interface DeleteClassModalProps {
  isOpen: boolean;
  onClose: () => void;
  onConfirm: () => void;
  classNameToDelete?: string;
}

const DeleteClassModal: React.FC<DeleteClassModalProps> = ({ isOpen, onClose, onConfirm, classNameToDelete }) => {
  if (!isOpen) return null;

  return (
    <div 
      className="fixed inset-0 bg-black bg-opacity-50 z-50 flex items-center justify-center"
      onClick={onClose}
      aria-modal="true"
      role="dialog"
    >
      <div 
        className="bg-white rounded-lg shadow-xl p-6 w-full max-w-md m-4 relative"
        onClick={e => e.stopPropagation()}
      >
        <h2 className="text-2xl font-bold text-red-600 mb-4 flex items-center">
          <ExclamationTriangleIcon className="w-8 h-8 mr-3" />
          Confirm Deletion
        </h2>
        <p className="text-gray-600 mb-6">
          Are you sure you want to delete the class "<strong>{classNameToDelete || ''}</strong>"? This action is permanent and cannot be undone. All student data associated with this class will also be removed.
        </p>
        <div className="mt-6 flex justify-end space-x-3">
          <button
            onClick={onClose}
            type="button"
            className="px-4 py-2 bg-gray-200 text-gray-800 rounded-md hover:bg-gray-300 font-semibold"
          >
            Cancel
          </button>
          <button
            onClick={onConfirm}
            type="button"
            className="px-4 py-2 bg-red-600 text-white rounded-md hover:bg-red-700 font-semibold"
          >
            Delete Class
          </button>
        </div>
      </div>
    </div>
  );
};

// Modal Component for deleting a student
interface DeleteStudentModalProps {
  isOpen: boolean;
  onClose: () => void;
  onConfirm: () => void;
  studentNameToDelete?: string;
}

const DeleteStudentModal: React.FC<DeleteStudentModalProps> = ({ isOpen, onClose, onConfirm, studentNameToDelete }) => {
  if (!isOpen) return null;

  return (
    <div 
      className="fixed inset-0 bg-black bg-opacity-50 z-50 flex items-center justify-center"
      onClick={onClose}
      aria-modal="true"
      role="dialog"
    >
      <div 
        className="bg-white rounded-lg shadow-xl p-6 w-full max-w-md m-4 relative"
        onClick={e => e.stopPropagation()}
      >
        <h2 className="text-2xl font-bold text-red-600 mb-4 flex items-center">
          <ExclamationTriangleIcon className="w-8 h-8 mr-3" />
          Confirm Student Deletion
        </h2>
        <p className="text-gray-600 mb-6">
          Are you sure you want to delete the student "<strong>{studentNameToDelete || ''}</strong>"? This action is permanent and cannot be undone.
        </p>
        <div className="mt-6 flex justify-end space-x-3">
          <button
            onClick={onClose}
            type="button"
            className="px-4 py-2 bg-gray-200 text-gray-800 rounded-md hover:bg-gray-300 font-semibold"
          >
            Cancel
          </button>
          <button
            onClick={onConfirm}
            type="button"
            className="px-4 py-2 bg-red-600 text-white rounded-md hover:bg-red-700 font-semibold"
          >
            Delete Student
          </button>
        </div>
      </div>
    </div>
  );
};

// Modal Component for overwriting attendance
interface OverwriteAttendanceModalProps {
  isOpen: boolean;
  onClose: () => void;
  onConfirm: () => void;
}

const OverwriteAttendanceModal: React.FC<OverwriteAttendanceModalProps> = ({ isOpen, onClose, onConfirm }) => {
  if (!isOpen) return null;

  return (
    <div className="fixed inset-0 bg-black bg-opacity-50 z-50 flex items-center justify-center" onClick={onClose} aria-modal="true" role="dialog">
      <div className="bg-white rounded-lg shadow-xl p-6 w-full max-w-md m-4 relative" onClick={e => e.stopPropagation()}>
        <h2 className="text-2xl font-bold text-yellow-600 mb-4 flex items-center">
          <ExclamationTriangleIcon className="w-8 h-8 mr-3" />
          Confirm Overwrite
        </h2>
        <p className="text-gray-600 mb-6">
          An attendance record for today already exists. Do you want to overwrite it with the current data?
        </p>
        <div className="mt-6 flex justify-end space-x-3">
          <button onClick={onClose} type="button" className="px-4 py-2 bg-gray-200 text-gray-800 rounded-md hover:bg-gray-300 font-semibold">
            Cancel
          </button>
          <button onClick={onConfirm} type="button" className="px-4 py-2 bg-yellow-500 text-white rounded-md hover:bg-yellow-600 font-semibold">
            Overwrite
          </button>
        </div>
      </div>
    </div>
  );
};


const App: React.FC = () => {
  // --- STATE MANAGEMENT ---
  const [currentPage, setCurrentPage] = useState<Page>('capture');
  const [classes, setClasses] = useState<Class[]>(() => {
    const savedClassesJSON = localStorage.getItem('classSnap_classes');
    // First time visit, load default data
    if (savedClassesJSON === null) {
      return CLASSES_DATABASE;
    }
    // Subsequent visits, load saved data
    try {
      return JSON.parse(savedClassesJSON);
    } catch (error) {
      console.error("Failed to parse classes from localStorage. Data might be corrupted. Starting with an empty list.", error);
      // Fallback to an empty array on parsing error to prevent data loss
      return [];
    }
  });

  const [attendanceHistory, setAttendanceHistory] = useState<AttendanceRecord[]>(() => {
    const savedHistoryJSON = localStorage.getItem('classSnap_attendanceHistory');
    // First time visit, load default data
    if (savedHistoryJSON === null) {
        return ATTENDANCE_HISTORY;
    }
    // Subsequent visits, load saved data
    try {
        return JSON.parse(savedHistoryJSON);
    } catch (error) {
        console.error("Failed to parse attendance history from localStorage. Data might be corrupted. Starting with an empty list.", error);
        // Fallback to an empty array on parsing error
        return [];
    }
  });
  
  // Centralized class selection for Capture and Database pages
  const [selectedClassId, setSelectedClassId] = useState<string | null>(null);
  const [selectedClassForStatsId, setSelectedClassForStatsId] = useState<string | null>(null);
  const [selectedClassForHistoryId, setSelectedClassForHistoryId] = useState<string | null>(null);

  // Capture Page State
  const [isScanning, setIsScanning] = useState<boolean>(false);
  const [scanError, setScanError] = useState<string | null>(null);
  const [cameraReady, setCameraReady] = useState<boolean>(false);
  const [lastScanResult, setLastScanResult] = useState<string | null>(null);
  const [showAbsenteeList, setShowAbsenteeList] = useState<boolean>(false);
  const [facingMode, setFacingMode] = useState<'user' | 'environment'>('user');
  const [uploadedImage, setUploadedImage] = useState<string | null>(null);
  const videoRef = useRef<HTMLVideoElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const attendancePhotoInputRef = useRef<HTMLInputElement>(null);
  
  // Create Class Modal State
  const [isCreateClassModalOpen, setIsCreateClassModalOpen] = useState(false);
  const [newClassName, setNewClassName] = useState('');

  // Edit Class Modal State
  const [isEditClassModalOpen, setIsEditClassModalOpen] = useState(false);
  const [classToEdit, setClassToEdit] = useState<Class | null>(null);
  const [editedClassName, setEditedClassName] = useState('');

  // Student Profile Modal State
  const [isStudentModalOpen, setIsStudentModalOpen] = useState(false);
  const [studentModalMode, setStudentModalMode] = useState<'create' | 'edit'>('create');
  const [editingStudent, setEditingStudent] = useState<Student | null>(null);
  const [studentFormData, setStudentFormData] = useState({ name: '', id: '', contact: '', photoUrl: '' });

  // Delete Class Modal State
  const [isDeleteClassModalOpen, setIsDeleteClassModalOpen] = useState(false);
  const [classToDeleteId, setClassToDeleteId] = useState<string | null>(null);

  // Delete Student Modal State
  const [isDeleteStudentModalOpen, setIsDeleteStudentModalOpen] = useState(false);
  const [studentToDelete, setStudentToDelete] = useState<Student | null>(null);
  
  // Overwrite Attendance Modal State
  const [isOverwriteModalOpen, setIsOverwriteModalOpen] = useState(false);
  const [overwriteCallback, setOverwriteCallback] = useState<(() => void) | null>(null);

  // Database Page State
  const [dbFeedback, setDbFeedback] = useState<{message: string, type: 'success' | 'error'} | null>(null);
  const importStudentInputRef = useRef<HTMLInputElement>(null);
  
  // History Page State
  const [startDate, setStartDate] = useState<string>('');
  const [endDate, setEndDate] = useState<string>('');


  // Derived state for the active class and its students
  const activeClass = classes.find(c => c.id === selectedClassId);
  const activeStudents = activeClass?.students || [];

  // --- PERSISTENCE & STATE SYNC ---
  useEffect(() => {
    try {
      localStorage.setItem('classSnap_classes', JSON.stringify(classes));
    } catch (error) { console.error("Could not save classes to localStorage", error); }
  }, [classes]);

  useEffect(() => {
    try {
      localStorage.setItem('classSnap_attendanceHistory', JSON.stringify(attendanceHistory));
    } catch (error) { console.error("Could not save attendance history to localStorage", error); }
  }, [attendanceHistory]);


  useEffect(() => {
    // This effect ensures a valid class is always selected if possible,
    // without interfering with the user's ability to navigate back to the class list.
    if (classes.length > 0) {
      const selectionIsValid = classes.some(c => c.id === selectedClassId);
      // Only auto-select a class if the current selection is invalid AND not null.
      // This prevents the "Back to Classes" button (which sets ID to null) from being overridden.
      if (selectedClassId !== null && !selectionIsValid) {
        setSelectedClassId(classes[0].id);
      }
    } else if (selectedClassId !== null) {
      // If there are no classes, ensure nothing is selected.
      setSelectedClassId(null);
    }
    setDbFeedback(null);
  }, [classes, selectedClassId]);


  // --- CAMERA & CORE LOGIC ---
  const stopCamera = useCallback(() => {
    if (videoRef.current && videoRef.current.srcObject) {
      const stream = videoRef.current.srcObject as MediaStream;
      stream.getTracks().forEach(track => track.stop());
      videoRef.current.srcObject = null;
      setCameraReady(false);
    }
  }, []);

  const startCamera = useCallback(async () => {
    if (currentPage !== 'capture' || uploadedImage) return;
    setCameraReady(false);
    setScanError(null);
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ video: { width: 1280, height: 720, facingMode } });
      if (videoRef.current) {
        videoRef.current.srcObject = stream;
        videoRef.current.onloadedmetadata = () => setCameraReady(true);
      }
    } catch (err) {
      console.error("Error accessing camera:", err);
      let errorMessage = "Could not access the camera. An unexpected error occurred.";
       if (err instanceof Error) {
            switch (err.name) {
                case 'NotAllowedError':
                case 'PermissionDeniedError': // Some browsers use this name
                    errorMessage = "Camera access was denied. To take attendance, please allow camera permission in your browser's site settings and refresh the page.";
                    break;
                case 'NotFoundError':
                case 'DevicesNotFoundError': // Some browsers use this name
                    errorMessage = "No camera found. Please make sure a camera is connected and enabled.";
                    break;
                default:
                    errorMessage = "An error occurred while accessing the camera. Please check permissions and ensure your camera is not in use by another application.";
            }
       }
      setScanError(errorMessage);
    }
  }, [currentPage, uploadedImage, facingMode]);

  useEffect(() => {
    if (currentPage === 'capture') {
      if (uploadedImage) {
        stopCamera();
      } else {
        startCamera();
      }
    } else {
      stopCamera();
    }
    
    return () => {
      stopCamera();
    };
  }, [currentPage, startCamera, uploadedImage, stopCamera]);

  const handleToggleStatus = (studentId: string) => {
    if (!selectedClassId) return;
    setClasses(prevClasses =>
      prevClasses.map(cls =>
        cls.id === selectedClassId
          ? {
              ...cls,
              students: cls.students.map(s =>
                s.id === studentId
                  ? { ...s, status: s.status === AttendanceStatus.PRESENT ? AttendanceStatus.ABSENT : AttendanceStatus.PRESENT }
                  : s
              ),
            }
          : cls
      )
    );
  };

  const handleTakeAttendance = async () => {
    setIsScanning(true);
    setScanError(null);
    setLastScanResult(null);
    setShowAbsenteeList(false);
    
    let base64Data: string;
    
    if (uploadedImage) {
        base64Data = uploadedImage.split(',')[1];
    } else {
        if (!videoRef.current || !canvasRef.current) {
            setScanError("Camera or canvas not ready.");
            setIsScanning(false);
            return;
        }
        const video = videoRef.current;
        const canvas = canvasRef.current;
        canvas.width = video.videoWidth;
        canvas.height = video.videoHeight;
        const context = canvas.getContext('2d');
        if (!context) {
            setScanError("Could not get canvas context.");
            setIsScanning(false);
            return;
        }
        context.drawImage(video, 0, 0, canvas.width, canvas.height);
        base64Data = canvas.toDataURL('image/jpeg').split(',')[1];
    }
    
    if (!base64Data) {
        setScanError("No image data to process.");
        setIsScanning(false);
        return;
    }

    try {
      const faceCount = await detectFacesInImage(base64Data);
      if (selectedClassId) {
          setClasses(prevClasses =>
            prevClasses.map(cls => {
              if (cls.id === selectedClassId) {
                const absentStudents = cls.students.filter(s => s.status === AttendanceStatus.ABSENT);
                const shuffledAbsent = [...absentStudents].sort(() => 0.5 - Math.random());
                const studentsToMarkPresentIds = new Set(shuffledAbsent.slice(0, faceCount).map(s => s.id));
                
                const updatedStudents = cls.students.map(s =>
                  studentsToMarkPresentIds.has(s.id) ? { ...s, status: AttendanceStatus.PRESENT } : s
                );

                setLastScanResult(`Scan complete. Detected ${faceCount} faces and marked ${studentsToMarkPresentIds.size} new students as present.`);
                setShowAbsenteeList(true);

                return { ...cls, students: updatedStudents };
              }
              return cls;
            })
          );
      } else {
          setScanError("No class selected.");
      }
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : "An unknown error occurred.";
      setScanError(`AI Error: ${errorMessage}`);
      setLastScanResult("Scan failed. Please try again.");
    } finally {
      setIsScanning(false);
    }
  };

  const handleSwitchCamera = () => {
    setFacingMode(prev => (prev === 'user' ? 'environment' : 'user'));
  };

  const handleImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
        const file = e.target.files[0];
        const reader = new FileReader();
        reader.onloadend = () => {
            setUploadedImage(reader.result as string);
            setScanError(null);
            setLastScanResult(null);
            setShowAbsenteeList(false);
        };
        reader.readAsDataURL(file);
    }
  };

  const handleClearUploadedImage = () => {
    setUploadedImage(null);
    if (attendancePhotoInputRef.current) {
        attendancePhotoInputRef.current.value = "";
    }
  };

  const handleSaveNewClass = () => {
    if (newClassName.trim() === '') return;

    const newClass: Class = {
        id: `C${Date.now()}`,
        name: newClassName.trim(),
        students: [],
    };

    setClasses(prev => [...prev, newClass]);
    handleCloseCreateClassModal();
  };

  const handleCloseCreateClassModal = () => {
      setIsCreateClassModalOpen(false);
      setNewClassName('');
  };

  const handleOpenEditClassModal = (classToEdit: Class, e: React.MouseEvent) => {
    e.stopPropagation();
    setClassToEdit(classToEdit);
    setEditedClassName(classToEdit.name);
    setIsEditClassModalOpen(true);
  };

  const handleCloseEditClassModal = () => {
    setIsEditClassModalOpen(false);
    setClassToEdit(null);
    setEditedClassName('');
  };

  const handleSaveEditedClass = () => {
    if (!classToEdit || editedClassName.trim() === '') return;

    setClasses(prevClasses =>
      prevClasses.map(cls =>
        cls.id === classToEdit.id ? { ...cls, name: editedClassName.trim() } : cls
      )
    );
    handleCloseEditClassModal();
  };

  // --- Student Profile Management ---
    const handleStudentFormChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const { name, value } = e.target;
        setStudentFormData(prev => ({ ...prev, [name]: value }));
    };

    const handleStudentPhotoChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        if (e.target.files && e.target.files[0]) {
            const file = e.target.files[0];
            const reader = new FileReader();
            reader.onloadend = () => {
                setStudentFormData(prev => ({...prev, photoUrl: reader.result as string}));
            };
            reader.readAsDataURL(file);
        }
    };

    const handleOpenStudentModal = (mode: 'create' | 'edit', student?: Student) => {
        if (mode === 'edit' && student) {
            setStudentFormData({ name: student.name, id: student.id, contact: student.contact, photoUrl: student.photoUrl });
            setStudentModalMode('edit');
            setEditingStudent(student);
        } else {
            const uniqueIdPart = Date.now().toString().slice(-5);
            setStudentFormData({ name: '', id: `S${uniqueIdPart}`, contact: '', photoUrl: '' });
            setStudentModalMode('create');
            setEditingStudent(null);
        }
        setIsStudentModalOpen(true);
    };

    const handleCloseStudentModal = () => {
        setIsStudentModalOpen(false);
    };

    const handleSaveStudent = () => {
        if (studentModalMode === 'create') {
            const newStudent: Student = { ...studentFormData, status: AttendanceStatus.ABSENT };
            if (classes.some(c => c.students.some(s => s.id === newStudent.id))) {
                alert(`Error: Student with ID ${newStudent.id} already exists.`);
                return;
            }
            setClasses(prevClasses => prevClasses.map(cls => 
                cls.id === selectedClassId ? { ...cls, students: [...cls.students, newStudent].sort((a, b) => a.name.localeCompare(b.name)) } : cls
            ));
        } else if (studentModalMode === 'edit' && editingStudent) {
            setClasses(prevClasses => prevClasses.map(cls => {
                if (cls.id === selectedClassId) {
                    const updatedStudents = cls.students.map(s => s.id === editingStudent.id ? { ...s, ...studentFormData } : s);
                    return { ...cls, students: updatedStudents.sort((a, b) => a.name.localeCompare(b.name)) };
                }
                return cls;
            }));
        }
        handleCloseStudentModal();
    };

    const handleDeleteStudentRequest = () => {
        if (editingStudent) {
            setStudentToDelete(editingStudent);
            setIsDeleteStudentModalOpen(true);
            setIsStudentModalOpen(false);
        }
    };

  // --- Class Deletion ---
    const handleOpenDeleteClassModal = (classId: string, e: React.MouseEvent) => {
        e.stopPropagation();
        setClassToDeleteId(classId);
        setIsDeleteClassModalOpen(true);
    };

    const handleCloseDeleteClassModal = () => {
        setIsDeleteClassModalOpen(false);
        setClassToDeleteId(null);
    };

    const handleConfirmDeleteClass = () => {
        if (!classToDeleteId) return;
        setClasses(prev => prev.filter(cls => cls.id !== classToDeleteId));
        // If the deleted class was selected, selection will be auto-updated by useEffect
        if (selectedClassForStatsId === classToDeleteId) setSelectedClassForStatsId(null);
        if (selectedClassForHistoryId === classToDeleteId) setSelectedClassForHistoryId(null);
        handleCloseDeleteClassModal();
    };

    // --- Student Deletion ---
    const handleCloseDeleteStudentModal = () => {
        setIsDeleteStudentModalOpen(false);
        setStudentToDelete(null);
    };

    const handleConfirmDeleteStudent = () => {
        if (!studentToDelete || !selectedClassId) return;
        setClasses(prev => 
            prev.map(cls => 
                cls.id === selectedClassId
                    ? { ...cls, students: cls.students.filter(s => s.id !== studentToDelete.id) }
                    : cls
            )
        );
        handleCloseDeleteStudentModal();
    };

  // --- Attendance History ---
    const handleSaveAttendance = () => {
      if (!activeClass) return;

      const today = new Date().toISOString().split('T')[0];
      const presentCount = activeStudents.filter(s => s.status === AttendanceStatus.PRESENT).length;
      const absentCount = activeStudents.length - presentCount;

      const newRecord: AttendanceRecord = {
        date: today,
        classId: activeClass.id,
        presentCount,
        absentCount
      };

      const existingRecordIndex = attendanceHistory.findIndex(
        rec => rec.date === today && rec.classId === activeClass.id
      );

      const performSave = (isOverwrite: boolean) => {
        if (isOverwrite && existingRecordIndex > -1) {
          setAttendanceHistory(prev => {
            const updatedHistory = [...prev];
            updatedHistory[existingRecordIndex] = newRecord;
            return updatedHistory;
          });
        } else {
          setAttendanceHistory(prev => [...prev.filter(rec => !(rec.date === today && rec.classId === activeClass.id)), newRecord]);
        }
        setLastScanResult(`Attendance for ${today} saved successfully!`);
        setShowAbsenteeList(false); // Go back to roster view
      };

      if (existingRecordIndex > -1) {
        setOverwriteCallback(() => () => {
          performSave(true);
          handleCloseOverwriteModal();
        });
        setIsOverwriteModalOpen(true);
      } else {
        performSave(false);
      }
    };
    
    const handleCloseOverwriteModal = () => {
      setIsOverwriteModalOpen(false);
      setOverwriteCallback(null);
    };
    
  // --- Student Data Import/Export ---
    const handleExportStudents = () => {
        if (!selectedClassId) return;
        const classToExport = classes.find(c => c.id === selectedClassId);
        if (!classToExport || classToExport.students.length === 0) {
            setDbFeedback({ message: "No students to export.", type: 'error' });
            return;
        }

        const headers = ['id', 'name', 'contact', 'photoUrl'];
        const escapeCsvCell = (cellData: string) => {
            const str = String(cellData || '');
            if (str.includes(',') || str.includes('"') || str.includes('\n')) {
                return `"${str.replace(/"/g, '""')}"`;
            }
            return str;
        };

        const csvContent = [
            headers.join(','),
            ...classToExport.students.map(student => 
                [
                    escapeCsvCell(student.id),
                    escapeCsvCell(student.name),
                    escapeCsvCell(student.contact),
                    escapeCsvCell(student.photoUrl),
                ].join(',')
            )
        ].join('\n');

        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
        const link = document.createElement("a");
        const url = URL.createObjectURL(blob);
        link.setAttribute("href", url);
        link.setAttribute("download", `${classToExport.name.replace(/\s+/g, '_')}_students.csv`);
        link.style.visibility = 'hidden';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
    };

    const handleImportStudents = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file || !selectedClassId) return;
    
        const reader = new FileReader();
        
        reader.onload = (event) => {
            try {
                let parsedData: (string|number)[][];
                
                if (file.name.endsWith('.csv')) {
                    const text = event.target?.result as string;
                    parsedData = text.split(/\r?\n/)
                                      .filter(line => line.trim() !== '')
                                      .map(line => line.split(',')); // Note: This simple split won't handle commas within fields.
                } else if (file.name.endsWith('.xls') || file.name.endsWith('.xlsx')) {
                    const workbook = XLSX.read(event.target?.result, { type: 'array' });
                    const sheetName = workbook.SheetNames[0];
                    const worksheet = workbook.Sheets[sheetName];
                    parsedData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
                } else {
                    throw new Error("Unsupported file type.");
                }
    
                if (parsedData.length < 2) throw new Error("File is empty or contains only a header.");
    
                const header = parsedData[0].map(h => String(h).trim().toLowerCase());
                const requiredHeaders = ['id', 'name'];
                if (!requiredHeaders.every(h => header.includes(h))) {
                    throw new Error(`File must contain the following headers: ${requiredHeaders.join(', ')}.`);
                }
    
                const idIndex = header.indexOf('id');
                const nameIndex = header.indexOf('name');
                const contactIndex = header.indexOf('contact');
                const photoUrlIndex = header.indexOf('photourl');
    
                const allExistingStudentIds = new Set(classes.flatMap(c => c.students.map(s => s.id)));
                let addedCount = 0;
                let skippedCount = 0;
                const newStudents: Student[] = [];
    
                for (let i = 1; i < parsedData.length; i++) {
                    const data = parsedData[i];
                    if (!data || data.length === 0 || data.every(cell => cell === null || String(cell).trim() === '')) {
                        continue;
                    }
                    const id = data[idIndex] ? String(data[idIndex]).trim() : '';
                    const name = data[nameIndex] ? String(data[nameIndex]).trim() : '';
                    if (!id || !name) {
                        skippedCount++;
                        continue;
                    }
                    if (allExistingStudentIds.has(id)) {
                        skippedCount++;
                        continue;
                    }
                    const newStudent: Student = {
                        id,
                        name,
                        contact: contactIndex > -1 && data[contactIndex] ? String(data[contactIndex]).trim() : '',
                        photoUrl: photoUrlIndex > -1 && data[photoUrlIndex] ? String(data[photoUrlIndex]).trim() : `https://picsum.photos/seed/${id}/200`,
                        status: AttendanceStatus.ABSENT,
                    };
                    newStudents.push(newStudent);
                    allExistingStudentIds.add(id);
                    addedCount++;
                }
                
                if (addedCount > 0) {
                     setClasses(prevClasses => prevClasses.map(cls => 
                        cls.id === selectedClassId 
                        ? { ...cls, students: [...cls.students, ...newStudents].sort((a, b) => a.name.localeCompare(b.name)) } 
                        : cls
                    ));
                }
               
                setDbFeedback({ message: `Import complete. Added ${addedCount} new students. Skipped ${skippedCount} students (due to existing or invalid ID).`, type: 'success' });
    
            } catch (error) {
                const errorMessage = error instanceof Error ? error.message : "An unknown error occurred during import.";
                setDbFeedback({ message: `Import Failed: ${errorMessage}`, type: 'error' });
            } finally {
                if (e.target) e.target.value = ''; // Clear file input
            }
        };
    
        reader.onerror = () => {
             setDbFeedback({ message: `Failed to read file.`, type: 'error' });
             if (e.target) e.target.value = '';
        }
    
        if (file.name.endsWith('.csv')) {
            reader.readAsText(file);
        } else if (file.name.endsWith('.xls') || file.name.endsWith('.xlsx')) {
            reader.readAsArrayBuffer(file);
        } else {
            setDbFeedback({ message: 'Unsupported file type. Please select a .csv, .xls, or .xlsx file.', type: 'error' });
            if (e.target) e.target.value = '';
        }
    };
    
    const handleExportHistory = () => {
        if (!selectedClassForHistoryId) return;
        const classToExport = classes.find(c => c.id === selectedClassForHistoryId);
        if (!classToExport) return;

        const historyToExport = attendanceHistory
            .filter(r => {
                if (r.classId !== selectedClassForHistoryId) return false;
                if (startDate && r.date < startDate) return false;
                if (endDate && r.date > endDate) return false;
                return true;
            })
            .sort((a, b) => a.date.localeCompare(b.date)); // Sort chronologically

        if (historyToExport.length === 0) {
            return; // Button is disabled, so no feedback needed
        }

        const headers = ['date', 'className', 'presentCount', 'absentCount'];
        const escapeCsvCell = (cellData: string | number) => {
            const str = String(cellData || '');
            if (str.includes(',') || str.includes('"') || str.includes('\n')) {
                return `"${str.replace(/"/g, '""')}"`;
            }
            return str;
        };

        const csvContent = [
            headers.join(','),
            ...historyToExport.map(record =>
                [
                    escapeCsvCell(record.date),
                    escapeCsvCell(classToExport.name),
                    escapeCsvCell(record.presentCount),
                    escapeCsvCell(record.absentCount),
                ].join(',')
            )
        ].join('\n');

        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
        const link = document.createElement("a");
        const url = URL.createObjectURL(blob);
        link.setAttribute("href", url);
        link.setAttribute("download", `${classToExport.name.replace(/\s+/g, '_')}_attendance_history.csv`);
        link.style.visibility = 'hidden';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
    };

  // --- UI Helpers ---
    const classIconStyles = [
        { Icon: BeakerIcon, color: 'text-purple-500', bg: 'bg-purple-100' },
        { Icon: CalculatorIcon, color: 'text-green-500', bg: 'bg-green-100' },
        { Icon: BookOpenIcon, color: 'text-yellow-500', bg: 'bg-yellow-100' },
        { Icon: GlobeAltIcon, color: 'text-sky-500', bg: 'bg-sky-100' },
        { Icon: CodeBracketIcon, color: 'text-teal-500', bg: 'bg-teal-100' },
        { Icon: MusicalNoteIcon, color: 'text-pink-500', bg: 'bg-pink-100' },
        { Icon: PaintBrushIcon, color: 'text-orange-500', bg: 'bg-orange-100' },
        { Icon: SparklesIcon, color: 'text-rose-500', bg: 'bg-rose-100' },
        { Icon: WrenchScrewdriverIcon, color: 'text-gray-600', bg: 'bg-gray-200' },
        { Icon: HeartIcon, color: 'text-red-500', bg: 'bg-red-100' },
        { Icon: AcademicCapIcon, color: 'text-indigo-500', bg: 'bg-indigo-100' },
        { Icon: FolderIcon, color: 'text-slate-500', bg: 'bg-slate-100' },
    ];

  const getClassIconAndStyle = (index: number) => {
      return classIconStyles[index % classIconStyles.length];
  };

  // --- RENDER FUNCTIONS FOR EACH PAGE ---

  const renderCapturePage = () => {
    const presentStudents = activeStudents.filter(s => s.status === AttendanceStatus.PRESENT).sort((a, b) => a.name.localeCompare(b.name));
    const absentStudents = activeStudents.filter(s => s.status === AttendanceStatus.ABSENT).sort((a, b) => a.name.localeCompare(b.name));

    return (
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-8 h-full">
        {/* Left Column: Camera */}
        <div className="flex flex-col bg-white rounded-lg shadow-lg p-6">
          <div className='mb-4'>
             <label htmlFor="class-selector" className="block text-sm font-medium text-gray-700 mb-1">
                Select Class for Attendance
            </label>
            <select
                id="class-selector"
                value={selectedClassId || ''}
                onChange={(e) => {
                    setSelectedClassId(e.target.value)
                    setShowAbsenteeList(false);
                    setLastScanResult(null);
                }}
                className="w-full px-3 py-2 border border-gray-300 rounded-md shadow-sm focus:outline-none focus:ring-blue-500 focus:border-blue-500"
                disabled={classes.length === 0}
            >
                {classes.map(cls => <option key={cls.id} value={cls.id}>{cls.name}</option>)}
            </select>
          </div>

          <h2 className="text-2xl font-semibold text-gray-700 mb-4 flex items-center">
            <CameraIcon className="w-7 h-7 mr-2" /> 
            {uploadedImage ? 'Image Preview' : 'Live Camera Feed'}
          </h2>
          <div className="relative w-full aspect-video bg-gray-900 rounded-md overflow-hidden flex items-center justify-center mb-4">
            {uploadedImage ? (
                <>
                    <img src={uploadedImage} alt="Uploaded for attendance" className="w-full h-full object-contain" />
                    <button onClick={handleClearUploadedImage} className="absolute top-2 right-2 p-2 bg-black bg-opacity-50 text-white rounded-full hover:bg-opacity-75 transition-opacity" title="Use live camera" aria-label="Clear uploaded image and use live camera">
                        <XIcon className="w-6 h-6" />
                    </button>
                </>
            ) : (
                <>
                    <video ref={videoRef} autoPlay playsInline className="w-full h-full object-cover"></video>
                    <button onClick={handleSwitchCamera} className="absolute top-2 right-2 p-2 bg-black bg-opacity-50 text-white rounded-full hover:bg-opacity-75 transition-opacity" title="Switch camera" aria-label="Switch camera">
                        <SwitchCameraIcon className="w-6 h-6" />
                    </button>
                    {!cameraReady && !scanError && (<div className="absolute inset-0 flex flex-col items-center justify-center text-white"><Spinner /><p className="mt-2 text-lg">Initializing Camera...</p></div>)}
                    {scanError && (<div className="absolute inset-0 flex flex-col items-center justify-center text-red-400 p-4 text-center"><XCircleIcon className="w-12 h-12 mb-2" /><p className="font-semibold">{scanError}</p></div>)}
                </>
            )}
          </div>
          <canvas ref={canvasRef} className="hidden"></canvas>
          <input type="file" ref={attendancePhotoInputRef} onChange={handleImageUpload} accept="image/png, image/jpeg" className="hidden" />
          
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
              <button onClick={() => attendancePhotoInputRef.current?.click()} disabled={isScanning} className="w-full bg-white text-blue-600 border border-blue-600 font-bold py-3 px-6 rounded-lg shadow-sm hover:bg-blue-50 disabled:bg-gray-200 disabled:text-gray-400 disabled:border-gray-300 disabled:cursor-not-allowed transition-all duration-300 ease-in-out flex items-center justify-center text-lg">
                  <UploadIcon className="w-6 h-6 mr-2" />
                  Upload
              </button>
              <button onClick={handleTakeAttendance} disabled={isScanning || (!cameraReady && !uploadedImage) || (!!scanError && !uploadedImage) || !activeClass} className="w-full bg-blue-600 text-white font-bold py-3 px-6 rounded-lg shadow-md hover:bg-blue-700 disabled:bg-gray-400 disabled:cursor-not-allowed transition-all duration-300 ease-in-out flex items-center justify-center text-lg">
                {isScanning ? <><Spinner /> <span className="ml-2">Scanning...</span></> : uploadedImage ? 'Process Photo' : 'Capture & Attend'}
              </button>
          </div>
          {lastScanResult && (<div className={`mt-4 p-3 rounded-lg text-center font-medium ${scanError ? 'bg-red-100 text-red-800' : 'bg-green-100 text-green-800'}`}>{lastScanResult}</div>)}
        </div>

        {/* Right Column: Attendance / Absentee List */}
        <div className="flex flex-col bg-white rounded-lg shadow-lg p-6 overflow-hidden min-h-0">
            <div className="flex-grow overflow-hidden flex flex-col">
              {showAbsenteeList ? (
                <div>
                    <h2 className="text-2xl font-semibold text-gray-700 mb-4 flex items-center"><PhoneIcon className="w-7 h-7 mr-2" /> Absentee Follow-up List for {activeClass?.name}</h2>
                    <div className="flex-grow overflow-y-auto pr-2 max-h-[calc(100vh-380px)]">
                        {absentStudents.length > 0 ? (
                            <div className="space-y-3">
                                {absentStudents.map(student => (
                                    <div key={student.id} className="flex items-center justify-between bg-red-50 p-3 rounded-lg border border-red-200">
                                        <div className="flex items-center">
                                            <img src={student.photoUrl} alt={student.name} className="w-12 h-12 rounded-full object-cover mr-4"/>
                                            <div>
                                                <p className="font-bold text-gray-800">{student.name}</p>
                                                <p className="text-sm text-gray-500">{student.id}</p>
                                            </div>
                                        </div>
                                        <div className="text-right">
                                            <p className="font-semibold text-red-700">Contact</p>
                                            <p className="text-sm text-gray-600">{student.contact}</p>
                                        </div>
                                    </div>
                                ))}
                            </div>
                        ) : (
                            <p className="text-gray-500 italic text-center mt-8">All students are present!</p>
                        )}
                    </div>
                </div>
              ) : (
                <>
                  <h2 className="text-2xl font-semibold text-gray-700 mb-4 flex items-center"><UsersIcon className="w-7 h-7 mr-2" /> Attendance Roster for {activeClass?.name}</h2>
                  <div className="flex-grow overflow-y-auto pr-2">
                    {activeStudents.length === 0 ? (
                        <div className="flex-grow flex flex-col items-center justify-center text-center bg-gray-50 rounded-lg h-full">
                            <UsersIcon className="w-16 h-16 text-gray-400 mb-4" />
                            <h3 className="text-xl font-semibold text-gray-700">No students in this class.</h3>
                            <p className="text-gray-500 mt-1">Visit the Database tab to add students.</p>
                        </div>
                    ) : (
                        <>
                            <div>
                            <h3 className="text-xl font-semibold text-green-600 mb-3 flex items-center"><CheckCircleIcon className="w-6 h-6 mr-2"/> Present ({presentStudents.length})</h3>
                            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">{presentStudents.map(s => <StudentCard key={s.id} student={s} onClick={(student) => handleToggleStatus(student.id)} cardAction="toggleStatus" />)}</div>
                            </div>
                            <hr className="my-6" />
                            <div>
                            <h3 className="text-xl font-semibold text-red-600 mb-3 flex items-center"><XCircleIcon className="w-6 h-6 mr-2" /> Absent ({absentStudents.length})</h3>
                            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">{absentStudents.map(s => <StudentCard key={s.id} student={s} onClick={(student) => handleToggleStatus(student.id)} cardAction="toggleStatus" />)}</div>
                            </div>
                        </>
                    )}
                  </div>
                </>
              )}
            </div>
            <div className="mt-4 pt-4 border-t border-gray-200">
                <button 
                    onClick={handleSaveAttendance} 
                    disabled={!activeClass || activeStudents.length === 0}
                    className="w-full bg-indigo-600 text-white font-bold py-3 px-6 rounded-lg shadow-md hover:bg-indigo-700 disabled:bg-gray-400 disabled:cursor-not-allowed transition-all duration-300 ease-in-out flex items-center justify-center text-lg"
                >
                    <DownloadIcon className="w-6 h-6 mr-2" />
                    Save Today's Record
                </button>
            </div>
        </div>
      </div>
    );
  };
  
  const renderDatabasePage = () => {
    const selectedClass = classes.find(c => c.id === selectedClassId);
    
    return (
        <div className="bg-white rounded-lg shadow-lg p-6 h-full flex flex-col">
            <input type="file" ref={importStudentInputRef} onChange={handleImportStudents} className="hidden" accept=".csv,.xls,.xlsx" />
            {selectedClass ? (
                 <div className="flex flex-col h-full">
                    <button onClick={() => setSelectedClassId(null)} className="flex items-center text-blue-600 hover:underline mb-4 font-semibold">
                        <ArrowLeftIcon className="w-5 h-5 mr-1"/> Back to Classes
                    </button>
                    <div className="flex justify-between items-center mb-4 gap-4 flex-wrap">
                        <h2 className="text-3xl font-bold text-gray-800">{selectedClass.name}</h2>
                         <div className="flex items-center gap-2">
                            <button onClick={() => importStudentInputRef.current?.click()} className="flex items-center bg-gray-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-gray-700 transition-colors">
                                <UploadIcon className="w-5 h-5 mr-2"/> Import
                            </button>
                            <button onClick={handleExportStudents} className="flex items-center bg-gray-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-gray-700 transition-colors">
                                <DownloadIcon className="w-5 h-5 mr-2"/> Export
                            </button>
                            <button onClick={() => handleOpenStudentModal('create')} className="flex items-center bg-green-500 text-white font-bold py-2 px-4 rounded-lg hover:bg-green-600 transition-colors">
                                <PlusIcon className="w-5 h-5 mr-2"/> Add Student
                            </button>
                        </div>
                    </div>
                    {dbFeedback && (
                        <div className={`p-3 rounded-md mb-4 text-sm flex justify-between items-center ${dbFeedback.type === 'success' ? 'bg-green-100 text-green-800' : 'bg-red-100 text-red-800'}`}>
                            <span>{dbFeedback.message}</span>
                            <button onClick={() => setDbFeedback(null)} className="font-bold text-lg leading-none p-1 -mr-1">&times;</button>
                        </div>
                    )}
                    {selectedClass.students.length > 0 ? (
                        <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5 gap-4 overflow-y-auto pr-2 flex-grow">
                            {[...selectedClass.students].sort((a, b) => a.name.localeCompare(b.name)).map(student => (
                                <StudentCard key={student.id} student={student} onClick={(student) => handleOpenStudentModal('edit', student)} cardAction="edit" showContact={true} />
                            ))}
                        </div>
                    ) : (
                        <div className="flex-grow flex flex-col items-center justify-center text-center bg-gray-50 rounded-lg">
                            <UsersIcon className="w-16 h-16 text-gray-400 mb-4" />
                            <h3 className="text-xl font-semibold text-gray-700">This class has no students yet.</h3>
                            <p className="text-gray-500 mt-1">Click "Add Student" or "Import" to get started.</p>
                        </div>
                    )}
                </div>
            ) : (
                <div>
                    <div className="flex justify-between items-center mb-4">
                        <h2 className="text-3xl font-bold text-gray-800">Class Database</h2>
                        <button onClick={() => setIsCreateClassModalOpen(true)} className="flex items-center bg-blue-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-blue-700">
                            <PlusIcon className="w-5 h-5 mr-2"/> Create New Class
                        </button>
                    </div>
                    <p className="text-gray-600 mb-6">Select a class to view and manage student profiles.</p>
                    <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5 gap-6">
                        {classes.map((cls, index) => {
                            const { Icon, color, bg } = getClassIconAndStyle(index);
                            return (
                                <div 
                                    key={cls.id} 
                                    onClick={() => setSelectedClassId(cls.id)} 
                                    className="group relative p-6 bg-white rounded-xl shadow-sm border border-gray-200 text-center cursor-pointer transition-all duration-300 hover:shadow-xl hover:border-blue-400 hover:-translate-y-1 flex flex-col items-center justify-center aspect-square"
                                >
                                     <div className="absolute top-2 right-2 flex items-center gap-2 z-10">
                                        <button
                                            onClick={(e) => handleOpenEditClassModal(cls, e)}
                                            className="p-1.5 bg-blue-100 text-blue-600 rounded-full opacity-0 group-hover:opacity-100 transition-opacity hover:bg-blue-200"
                                            aria-label={`Edit class ${cls.name}`}
                                            title={`Edit ${cls.name}`}
                                        >
                                            <PencilIcon className="w-5 h-5" />
                                        </button>
                                        <button
                                            onClick={(e) => handleOpenDeleteClassModal(cls.id, e)}
                                            className="p-1.5 bg-red-100 text-red-600 rounded-full opacity-0 group-hover:opacity-100 transition-opacity hover:bg-red-200"
                                            aria-label={`Delete class ${cls.name}`}
                                            title={`Delete ${cls.name}`}
                                        >
                                            <TrashIcon className="w-5 h-5" />
                                        </button>
                                    </div>
                                    <div className={`w-20 h-20 rounded-full flex items-center justify-center mb-4 transition-colors duration-300 ${bg} group-hover:bg-blue-100`}>
                                        <Icon className={`w-12 h-12 transition-colors duration-300 ${color} group-hover:text-blue-600`} />
                                    </div>
                                    <h3 className="font-bold text-gray-800 text-lg">{cls.name}</h3>
                                    <p className="text-sm text-gray-500">{cls.students.length} students</p>
                                </div>
                            );
                        })}
                    </div>
                </div>
            )}
        </div>
    )
  };

  const renderStatisticsPage = () => {
    if (!selectedClassForStatsId) {
      // Show Class Selection View
      return (
        <div className="bg-white rounded-lg shadow-lg p-6 h-full">
            <h2 className="text-3xl font-bold text-gray-800 mb-2">Statistics</h2>
            <p className="text-gray-600 mb-6">Select a class to view its attendance statistics and student roster.</p>
            <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5 gap-6">
                {classes.map((cls, index) => {
                    const { Icon, color, bg } = getClassIconAndStyle(index);
                    return (
                        <div 
                            key={cls.id} 
                            onClick={() => setSelectedClassForStatsId(cls.id)} 
                            className="group relative p-6 bg-white rounded-xl shadow-sm border border-gray-200 text-center cursor-pointer transition-all duration-300 hover:shadow-xl hover:border-blue-400 hover:-translate-y-1 flex flex-col items-center justify-center aspect-square"
                        >
                            <div className="absolute top-2 right-2 flex items-center gap-2 z-10">
                                <button
                                    onClick={(e) => handleOpenEditClassModal(cls, e)}
                                    className="p-1.5 bg-blue-100 text-blue-600 rounded-full opacity-0 group-hover:opacity-100 transition-opacity hover:bg-blue-200"
                                    aria-label={`Edit class ${cls.name}`}
                                    title={`Edit ${cls.name}`}
                                >
                                    <PencilIcon className="w-5 h-5" />
                                </button>
                                <button
                                    onClick={(e) => handleOpenDeleteClassModal(cls.id, e)}
                                    className="p-1.5 bg-red-100 text-red-600 rounded-full opacity-0 group-hover:opacity-100 transition-opacity hover:bg-red-200"
                                    aria-label={`Delete class ${cls.name}`}
                                    title={`Delete ${cls.name}`}
                                >
                                    <TrashIcon className="w-5 h-5" />
                                </button>
                            </div>
                            <div className={`w-20 h-20 rounded-full flex items-center justify-center mb-4 transition-colors duration-300 ${bg} group-hover:bg-blue-100`}>
                                <Icon className={`w-12 h-12 transition-colors duration-300 ${color} group-hover:text-blue-600`} />
                            </div>
                            <h3 className="font-bold text-gray-800 text-lg">{cls.name}</h3>
                            <p className="text-sm text-gray-500">{cls.students.length} students</p>
                        </div>
                    );
                })}
            </div>
        </div>
      );
    }
    
    const statsClass = classes.find(c => c.id === selectedClassForStatsId);
    if (!statsClass) return null;

    const presentStudents = statsClass.students.filter(s => s.status === AttendanceStatus.PRESENT).sort((a, b) => a.name.localeCompare(b.name));
    const absentStudents = statsClass.students.filter(s => s.status === AttendanceStatus.ABSENT).sort((a, b) => a.name.localeCompare(b.name));

    const pieChartData = [
        { label: 'Present', value: presentStudents.length, color: '#10B981' },
        { label: 'Absent', value: absentStudents.length, color: '#EF4444' },
    ];

    const StudentInfoRow: React.FC<{ student: Student }> = ({ student }) => (
        <div className="flex items-center p-3 border-b border-gray-200 bg-white rounded-md">
            <img src={student.photoUrl} alt={student.name} className="w-12 h-12 rounded-full object-cover mr-4"/>
            <div className="flex-grow">
                <p className="font-bold text-gray-800">{student.name}</p>
                <p className="text-sm text-gray-500">{student.id}</p>
            </div>
            <div className="text-right flex-shrink-0 ml-2">
                <p className="font-semibold text-blue-600">Contact</p>
                <p className="text-sm text-gray-600">{student.contact}</p>
            </div>
        </div>
    );

    return (
        <div className="flex flex-col h-full">
            <button onClick={() => setSelectedClassForStatsId(null)} className="flex items-center text-blue-600 hover:underline mb-4 font-semibold self-start">
                <ArrowLeftIcon className="w-5 h-5 mr-1"/> Back to All Classes
            </button>
            <div className="bg-white rounded-lg shadow-lg p-6 flex-grow flex flex-col md:flex-row gap-8 overflow-y-auto">
                <div className="md:w-1/3 flex flex-col items-center md:border-r md:border-gray-200 md:pr-8">
                    <h2 className="text-2xl font-bold text-gray-800 mb-4 text-center">{statsClass.name} - Current Attendance</h2>
                    <PieChart data={pieChartData} />
                    <div className="mt-6 w-full max-w-xs space-y-2">
                        <div className="flex justify-between items-baseline text-lg">
                            <span className="font-semibold text-gray-700">Total Students:</span>
                            <span className="font-bold text-gray-800">{statsClass.students.length}</span>
                        </div>
                        <div className="flex justify-between items-baseline text-lg">
                            <span className="font-semibold text-green-600">Present:</span>
                            <span className="font-bold text-green-700">{presentStudents.length}</span>
                        </div>
                        <div className="flex justify-between items-baseline text-lg">
                            <span className="font-semibold text-red-600">Absent:</span>
                            <span className="font-bold text-red-700">{absentStudents.length}</span>
                        </div>
                    </div>
                </div>
                <div className="md:w-2/3 flex flex-col overflow-hidden">
                    <h2 className="text-2xl font-bold text-gray-800 mb-4">Current Roster Status</h2>
                    <div className="flex-grow grid grid-cols-1 lg:grid-cols-2 gap-6 overflow-y-auto">
                        <div className='bg-gray-50 p-3 rounded-lg'>
                            <h3 className="text-xl font-semibold text-green-600 mb-3 flex items-center sticky top-0 bg-gray-50 pb-2">
                                <CheckCircleIcon className="w-6 h-6 mr-2"/> Present ({presentStudents.length})
                            </h3>
                            <div className="space-y-2 pr-2">
                                {presentStudents.length > 0 ? presentStudents.map(student => <StudentInfoRow key={student.id} student={student} />) : <p className="text-gray-500 italic p-3">No students marked as present.</p>}
                            </div>
                        </div>
                         <div className='bg-gray-50 p-3 rounded-lg'>
                            <h3 className="text-xl font-semibold text-red-600 mb-3 flex items-center sticky top-0 bg-gray-50 pb-2">
                                <XCircleIcon className="w-6 h-6 mr-2"/> Absent ({absentStudents.length})
                            </h3>
                             <div className="space-y-2 pr-2">
                                {absentStudents.length > 0 ? absentStudents.map(student => <StudentInfoRow key={student.id} student={student} />) : <p className="text-gray-500 italic p-3">All students are present.</p>}
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    );
  };
  
  const renderHistoryPage = () => {
    if (!selectedClassForHistoryId) {
      return (
        <div className="bg-white rounded-lg shadow-lg p-6 h-full">
            <h2 className="text-3xl font-bold text-gray-800 mb-2">Attendance History</h2>
            <p className="text-gray-600 mb-6">Select a class to view its past attendance records.</p>
            <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5 gap-6">
                {classes.map((cls, index) => {
                    const { Icon, color, bg } = getClassIconAndStyle(index);
                    return (
                        <div 
                            key={cls.id} 
                            onClick={() => {
                                setSelectedClassForHistoryId(cls.id);
                                setStartDate('');
                                setEndDate('');
                            }} 
                            className="group relative p-6 bg-white rounded-xl shadow-sm border border-gray-200 text-center cursor-pointer transition-all duration-300 hover:shadow-xl hover:border-blue-400 hover:-translate-y-1 flex flex-col items-center justify-center aspect-square"
                        >
                            <div className="absolute top-2 right-2 flex items-center gap-2 z-10">
                                <button
                                    onClick={(e) => handleOpenEditClassModal(cls, e)}
                                    className="p-1.5 bg-blue-100 text-blue-600 rounded-full opacity-0 group-hover:opacity-100 transition-opacity hover:bg-blue-200"
                                    aria-label={`Edit class ${cls.name}`}
                                    title={`Edit ${cls.name}`}
                                >
                                    <PencilIcon className="w-5 h-5" />
                                </button>
                                <button
                                    onClick={(e) => handleOpenDeleteClassModal(cls.id, e)}
                                    className="p-1.5 bg-red-100 text-red-600 rounded-full opacity-0 group-hover:opacity-100 transition-opacity hover:bg-red-200"
                                    aria-label={`Delete class ${cls.name}`}
                                    title={`Delete ${cls.name}`}
                                >
                                    <TrashIcon className="w-5 h-5" />
                                </button>
                            </div>
                            <div className={`w-20 h-20 rounded-full flex items-center justify-center mb-4 transition-colors duration-300 ${bg} group-hover:bg-blue-100`}>
                                <Icon className={`w-12 h-12 transition-colors duration-300 ${color} group-hover:text-blue-600`} />
                            </div>
                            <h3 className="font-bold text-gray-800 text-lg">{cls.name}</h3>
                            <p className="text-sm text-gray-500">{cls.students.length} students</p>
                        </div>
                    );
                })}
            </div>
        </div>
      );
    }

    const historyClass = classes.find(c => c.id === selectedClassForHistoryId);
    if (!historyClass) return null;

    const filteredClassHistory = attendanceHistory
      .filter(r => {
        if (r.classId !== selectedClassForHistoryId) return false;
        if (startDate && r.date < startDate) return false;
        if (endDate && r.date > endDate) return false;
        return true;
      })
      .sort((a, b) => b.date.localeCompare(a.date));

    return (
        <div className="flex flex-col h-full bg-white rounded-lg shadow-lg p-6">
            <button onClick={() => setSelectedClassForHistoryId(null)} className="flex items-center text-blue-600 hover:underline mb-4 font-semibold self-start">
                <ArrowLeftIcon className="w-5 h-5 mr-1"/> Back to All Classes
            </button>
            <div className="flex justify-between items-center mb-2 gap-4 flex-wrap">
                <h2 className="text-3xl font-bold text-gray-800">History for {historyClass.name}</h2>
            </div>
            
            {/* Date Filters and Export */}
            <div className="bg-gray-50 border border-gray-200 rounded-lg p-4 mb-4 flex flex-wrap items-end gap-4">
                <div className="flex-grow sm:flex-grow-0">
                    <label htmlFor="startDate" className="block text-sm font-medium text-gray-700 mb-1">Start Date</label>
                    <input 
                        type="date" 
                        id="startDate"
                        value={startDate}
                        onChange={e => setStartDate(e.target.value)}
                        max={endDate || undefined}
                        className="w-full px-3 py-2 border border-gray-300 rounded-md shadow-sm focus:outline-none focus:ring-blue-500 focus:border-blue-500"
                    />
                </div>
                <div className="flex-grow sm:flex-grow-0">
                    <label htmlFor="endDate" className="block text-sm font-medium text-gray-700 mb-1">End Date</label>
                    <input 
                        type="date" 
                        id="endDate"
                        value={endDate}
                        onChange={e => setEndDate(e.target.value)}
                        min={startDate || undefined}
                        className="w-full px-3 py-2 border border-gray-300 rounded-md shadow-sm focus:outline-none focus:ring-blue-500 focus:border-blue-500"
                    />
                </div>
                 <button 
                    onClick={() => {setStartDate(''); setEndDate('');}}
                    className="px-4 py-2 bg-white text-gray-700 border border-gray-300 rounded-md hover:bg-gray-100 font-semibold shadow-sm"
                >
                    Clear
                </button>
                <div className="flex-grow sm:flex-grow-0 sm:ml-auto">
                    <button 
                        onClick={handleExportHistory} 
                        disabled={filteredClassHistory.length === 0}
                        className="w-full flex items-center justify-center bg-gray-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-gray-700 transition-colors disabled:bg-gray-400 disabled:cursor-not-allowed"
                        title={filteredClassHistory.length === 0 ? "No records to export" : "Export visible records"}
                    >
                        <DownloadIcon className="w-5 h-5 mr-2"/> Export
                    </button>
                </div>
            </div>

            {filteredClassHistory.length > 0 ? (
                <div className="flex-grow overflow-y-auto pr-2 space-y-4">
                    {filteredClassHistory.map(record => (
                        <div key={record.date} className="bg-gray-50 p-4 rounded-lg border border-gray-200 flex flex-col sm:flex-row justify-between items-center gap-4">
                            <div>
                                <p className="font-bold text-lg text-gray-800">{new Date(record.date + 'T00:00:00').toLocaleDateString(undefined, { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' })}</p>
                                <p className="text-sm text-gray-500">{record.date}</p>
                            </div>
                            <div className="flex items-center space-x-6">
                                <div className="text-center">
                                    <p className="font-semibold text-green-600">Present</p>
                                    <p className="text-3xl font-bold text-green-700">{record.presentCount}</p>
                                </div>
                                <div className="text-center">
                                    <p className="font-semibold text-red-600">Absent</p>
                                    <p className="text-3xl font-bold text-red-700">{record.absentCount}</p>
                                </div>
                            </div>
                        </div>
                    ))}
                </div>
            ) : (
                <div className="flex-grow flex flex-col items-center justify-center text-center bg-gray-50 rounded-lg">
                    <ClockIcon className="w-16 h-16 text-gray-400 mb-4" />
                    <h3 className="text-xl font-semibold text-gray-700">No History Found</h3>
                    <p className="text-gray-500 mt-1">Adjust your date filters or save a record on the 'Capture' page to start building a history.</p>
                </div>
            )}
        </div>
    );
  };


  const NavButton: React.FC<{ page: Page; label: string; icon: React.ReactNode }> = ({ page, label, icon }) => {
    const isActive = currentPage === page;
    return (
      <button
        onClick={() => setCurrentPage(page)}
        className={`flex flex-col items-center justify-center w-full pt-2 pb-1 transition-colors duration-200 ${isActive ? 'text-blue-600' : 'text-gray-500 hover:text-blue-500'}`}
      >
        {icon}
        <span className={`text-xs font-bold ${isActive ? 'text-blue-600' : 'text-gray-600'}`}>{label}</span>
      </button>
    );
  };

  return (
    <div className="h-full flex flex-col bg-gray-50">
      <header className="bg-white shadow-md p-4 z-10">
        <div className="container mx-auto flex items-center">
          <ClassSnapLogoIcon className="w-9 h-9 text-blue-600 mr-3" />
          <h1 className="text-3xl font-bold text-gray-800 tracking-tight">ClassSnap</h1>
        </div>
      </header>

      <main className="flex-grow container mx-auto p-4 lg:p-8 overflow-y-auto">
        {currentPage === 'capture' && renderCapturePage()}
        {currentPage === 'database' && renderDatabasePage()}
        {currentPage === 'statistics' && renderStatisticsPage()}
        {currentPage === 'history' && renderHistoryPage()}
      </main>

      <footer className="bg-white shadow-[0_-4px_6px_-1px_rgba(0,0,0,0.1)] sticky bottom-0 z-10">
        <div className="container mx-auto flex justify-around">
          <NavButton page="capture" label="Capture" icon={<CameraIcon className="w-7 h-7 mb-1" />} />
          <NavButton page="database" label="Database" icon={<DatabaseIcon className="w-7 h-7 mb-1" />} />
          <NavButton page="statistics" label="Statistics" icon={<ChartBarIcon className="w-7 h-7 mb-1" />} />
          <NavButton page="history" label="History" icon={<ClockIcon className="w-7 h-7 mb-1" />} />
        </div>
      </footer>

      {/* Modals */}
      <CreateClassModal isOpen={isCreateClassModalOpen} onClose={handleCloseCreateClassModal} onSave={handleSaveNewClass} value={newClassName} onChange={(e) => setNewClassName(e.target.value)} />
      <EditClassModal isOpen={isEditClassModalOpen} onClose={handleCloseEditClassModal} onSave={handleSaveEditedClass} value={editedClassName} onChange={(e) => setEditedClassName(e.target.value)} originalClassName={classToEdit?.name} />
      <StudentProfileModal isOpen={isStudentModalOpen} mode={studentModalMode} onClose={handleCloseStudentModal} onSave={handleSaveStudent} onDelete={handleDeleteStudentRequest} studentData={studentFormData} onFormChange={handleStudentFormChange} onPhotoChange={handleStudentPhotoChange} />
      <DeleteClassModal isOpen={isDeleteClassModalOpen} onClose={handleCloseDeleteClassModal} onConfirm={handleConfirmDeleteClass} classNameToDelete={classes.find(c => c.id === classToDeleteId)?.name} />
      <DeleteStudentModal isOpen={isDeleteStudentModalOpen} onClose={handleCloseDeleteStudentModal} onConfirm={handleConfirmDeleteStudent} studentNameToDelete={studentToDelete?.name} />
      <OverwriteAttendanceModal isOpen={isOverwriteModalOpen} onClose={handleCloseOverwriteModal} onConfirm={() => overwriteCallback && overwriteCallback()} />
    </div>
  );
};

export default App;