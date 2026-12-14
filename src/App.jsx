
import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import QRCode from "qrcode";
import { Html5Qrcode } from "html5-qrcode";
import { supabase } from "./supabaseClient";
import "./App.css";

const initialStudents = [
  {
    id: 1,
    lrn: "123456789001",
    firstName: "Juan",
    middleName: "Santos",
    lastName: "Dela Cruz",
    grade: "Grade 7",
    section: "Einstein",
    schoolYear: "2026-2027",
    status: "Enrolled",
    photo: "",
    qrToken: "11111111-1111-4111-8111-111111111111",
  },
  {
    id: 2,
    lrn: "123456789002",
    firstName: "Maria",
    middleName: "Reyes",
    lastName: "Santos",
    grade: "Grade 8",
    section: "Newton",
    schoolYear: "2026-2027",
    status: "Enrolled",
    photo: "",
    qrToken: "22222222-2222-4222-8222-222222222222",
  },
];

const menuItems = [
  { name: "Dashboard", icon: "▦" },
  { name: "Students", icon: "♙" },
  { name: "Advisers & Classes", icon: "♧" },
  { name: "Attendance", icon: "▣" },
  { name: "QR Management", icon: "▦" },
  { name: "Reports", icon: "▤" },
  { name: "Notifications", icon: "♧" },
  { name: "Settings", icon: "⚙" },
];

function getLocalDateString() {
  const now = new Date();
  const localTime = new Date(
    now.getTime() - now.getTimezoneOffset() * 60000
  );
  return localTime.toISOString().slice(0, 10);
}

function getWeekStartDate(dateString) {
  const date = new Date(`${dateString}T00:00:00`);
  const day = (date.getDay() + 6) % 7;
  date.setDate(date.getDate() - day);
  return date.toISOString().slice(0, 10);
}

function getDateRange(startDate, numberOfDays) {
  const start = new Date(`${startDate}T00:00:00`);

  return Array.from({ length: numberOfDays }, (_, index) => {
    const date = new Date(start);
    date.setDate(date.getDate() + index);
    return date.toISOString().slice(0, 10);
  });
}

function getMonthDateRange(monthValue) {
  const [year, month] = monthValue.split("-").map(Number);
  const numberOfDays = new Date(year, month, 0).getDate();
  return getDateRange(`${monthValue}-01`, numberOfDays);
}

function createParentUsername(firstName, lastName, lrn) {
  const name = `${firstName}-${lastName}`
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
  const suffix = lrn.slice(-4);
  return `${name}-${suffix}`;
}

function createTemporaryPassword() {
  const characters =
    "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789";
  const values = new Uint32Array(10);
  crypto.getRandomValues(values);
  return Array.from(
    values,
    (value) => characters[value % characters.length]
  ).join("");
}

function parentUsernameToEmail(username) {
  return username.includes("@")
    ? username.trim()
    : `${username.trim().toLowerCase()}@parent.project-e-attend.local`;
}

function createStudentQrPayload(student, userId) {
  return JSON.stringify({
    type: "PROJECT_E_ATTEND",
    userId,
    lrn: student.lrn,
    qrToken: student.qrToken,
  });
}

function parseStudentQrPayload(payload) {
  try {
    const parsed = JSON.parse(payload);

    if (
      parsed?.type === "PROJECT_E_ATTEND" &&
      typeof parsed.lrn === "string" &&
      typeof parsed.qrToken === "string"
    ) {
      return {
        lrn: parsed.lrn,
        userId: parsed.userId || "",
        qrToken: parsed.qrToken,
      };
    }
  } catch {
    // Raw LRN payloads remain supported for older QR codes.
  }

  throw new Error("This QR code is not a valid PROJECT E-ATTEND code.");
}

const emptyForm = {
  lrn: "",
  firstName: "",
  middleName: "",
  lastName: "",
  grade: "",
  section: "",
  schoolYear: "2026-2027",
  status: "Enrolled",
  photo: "",
  parentUserId: "",
  parentUsername: "",
  qrToken: "",
};

const emptyTeacherForm = {
  employeeId: "",
  firstName: "",
  middleName: "",
  lastName: "",
  email: "",
  status: "Active",
};

const emptyClassForm = {
  grade: "",
  section: "",
  schoolYear: "2026-2027",
  adviserId: "",
  substituteTeacherId: "",
};

const ADVISER_IMPORT_HEADERS = [
  "Employee ID",
  "First Name",
  "Middle Name",
  "Last Name",
  "Email",
  "Status",
];

const CLASS_IMPORT_HEADERS = [
  "Grade",
  "Section",
  "School Year",
  "Adviser Employee ID",
  "Substitute Employee ID",
];

function createProfessionalWorksheet(
  workbook,
  sheetName,
  title,
  headers,
  rows,
  metadata = ""
) {
  const worksheet = workbook.addWorksheet(sheetName, {
    views: [{ state: "frozen", ySplit: 4 }],
  });

  worksheet.mergeCells(1, 1, 1, headers.length);
  worksheet.getCell("A1").value = title;
  worksheet.getCell("A1").font = {
    bold: true,
    size: 18,
    color: { argb: "FFFFFFFF" },
  };
  worksheet.getCell("A1").fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF7B1E34" },
  };
  worksheet.getCell("A1").alignment = {
    vertical: "middle",
    horizontal: "left",
  };
  worksheet.getRow(1).height = 32;

  worksheet.mergeCells(2, 1, 2, headers.length);
  worksheet.getCell("A2").value =
    `San Pascual Integrated School | Generated ${new Date().toLocaleDateString()}`;
  worksheet.getCell("A2").font = {
    italic: true,
    size: 10,
    color: { argb: "FF68758A" },
  };

  if (metadata) {
    worksheet.mergeCells(3, 1, 3, headers.length);
    worksheet.getCell("A3").value = metadata;
    worksheet.getCell("A3").font = {
      bold: true,
      size: 10,
      color: { argb: "FF475569" },
    };
    worksheet.getCell("A3").alignment = {
      vertical: "middle",
      horizontal: "left",
      wrapText: true,
    };
    worksheet.getRow(3).height = 24;
  } else {
    worksheet.addRow([]);
  }
  worksheet.addRow(headers);

  const headerRow = worksheet.getRow(4);
  headerRow.height = 24;
  headerRow.eachCell((cell) => {
    cell.font = {
      bold: true,
      color: { argb: "FFFFFFFF" },
    };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF267A57" },
    };
    cell.alignment = {
      vertical: "middle",
      horizontal: "center",
    };
    cell.border = {
      bottom: { style: "thin", color: { argb: "FF1F5E46" } },
    };
  });

  rows.forEach((row, rowIndex) => {
    const excelRow = worksheet.addRow(row);
    excelRow.height = 22;
    excelRow.eachCell((cell) => {
      cell.alignment = {
        vertical: "middle",
        wrapText: true,
      };
      cell.border = {
        bottom: {
          style: "thin",
          color: { argb: "FFE4E8EF" },
        },
      };

      if (rowIndex % 2 === 1) {
        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FFF7F9FB" },
        };
      }
    });
  });

  worksheet.autoFilter = {
    from: { row: 4, column: 1 },
    to: { row: 4 + rows.length, column: headers.length },
  };

  headers.forEach((header, index) => {
    const longestValue = rows.reduce(
      (longest, row) =>
        Math.max(longest, String(row[index] || "").length),
      String(header).length
    );
    worksheet.getColumn(index + 1).width =
      Math.min(Math.max(longestValue + 4, 12), 34);
  });

  worksheet.pageSetup = {
    orientation: "landscape",
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
  };

  return worksheet;
}

async function downloadProfessionalWorkbook(workbook, fileName) {
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type:
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

const uppercaseStudentFields = new Set([
  "firstName",
  "middleName",
  "lastName",
  "section",
]);

const uppercaseTeacherFields = new Set([
  "employeeId",
  "firstName",
  "middleName",
  "lastName",
]);

const uppercaseClassFields = new Set(["section"]);

const gradeOptions = [
  "Kindergarten",
  ...Array.from({ length: 12 }, (_, index) => `Grade ${index + 1}`),
];

const DB_NAME = "ProjectEAttendDB";
const DB_VERSION = 2;
const STORE_NAME = "students";
const TEACHERS_CLASSES_STORE = "teachersClasses";

function openStudentDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);

    request.onupgradeneeded = (event) => {
      const database = event.target.result;

      if (!database.objectStoreNames.contains(STORE_NAME)) {
        database.createObjectStore(STORE_NAME, {
          keyPath: "id",
        });
      }

      if (
        !database.objectStoreNames.contains(TEACHERS_CLASSES_STORE)
      ) {
        database.createObjectStore(TEACHERS_CLASSES_STORE, {
          keyPath: "type",
        });
      }
    };

    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function loadTeachersClassesFromDatabase() {
  const database = await openStudentDatabase();

  return new Promise((resolve, reject) => {
    const transaction = database.transaction(
      TEACHERS_CLASSES_STORE,
      "readonly"
    );
    const request = transaction
      .objectStore(TEACHERS_CLASSES_STORE)
      .getAll();

    request.onsuccess = () => {
      const records = request.result || [];
      resolve({
        teachers:
          records.find((item) => item.type === "teachers")
            ?.records || [],
        classes:
          records.find((item) => item.type === "classes")
            ?.records || [],
      });
      database.close();
    };

    request.onerror = () => {
      reject(request.error);
      database.close();
    };
  });
}

async function saveTeachersClassesToDatabase(teachers, classes) {
  const database = await openStudentDatabase();

  return new Promise((resolve, reject) => {
    const transaction = database.transaction(
      TEACHERS_CLASSES_STORE,
      "readwrite"
    );
    const store = transaction.objectStore(
      TEACHERS_CLASSES_STORE
    );

    store.put({ type: "teachers", records: teachers });
    store.put({ type: "classes", records: classes });

    transaction.oncomplete = () => {
      database.close();
      resolve();
    };

    transaction.onerror = () => {
      database.close();
      reject(transaction.error);
    };

    transaction.onabort = () => {
      database.close();
      reject(transaction.error);
    };
  });
}

async function loadStudentsFromDatabase() {
  const database = await openStudentDatabase();

  return new Promise((resolve, reject) => {
    const transaction = database.transaction(STORE_NAME, "readonly");
    const request = transaction.objectStore(STORE_NAME).getAll();

    request.onsuccess = () => {
      resolve(request.result);
      database.close();
    };

    request.onerror = () => {
      reject(request.error);
      database.close();
    };
  });
}

async function saveStudentsToDatabase(students) {
  const database = await openStudentDatabase();

  return new Promise((resolve, reject) => {
    const transaction = database.transaction(STORE_NAME, "readwrite");
    const store = transaction.objectStore(STORE_NAME);

    store.clear();

    students.forEach((student) => store.put(student));

    transaction.oncomplete = () => {
      database.close();
      resolve();
    };

    transaction.onerror = () => {
      database.close();
      reject(transaction.error);
    };

    transaction.onabort = () => {
      database.close();
      reject(transaction.error);
    };
  });
}

function toSupabaseStudent(student, userId) {
  return {
    user_id: userId,
    lrn: student.lrn,
    first_name: student.firstName,
    middle_name: student.middleName,
    last_name: student.lastName,
    grade: student.grade,
    section: student.section,
    school_year: student.schoolYear,
    status: student.status,
    photo: student.photo,
    parent_user_id: student.parentUserId || null,
    parent_username: student.parentUsername || null,
    qr_token: student.qrToken || crypto.randomUUID(),
  };
}

function fromSupabaseStudent(student) {
  return {
    id: student.id,
    lrn: student.lrn,
    firstName: student.first_name,
    middleName: student.middle_name,
    lastName: student.last_name,
    grade: student.grade,
    section: student.section,
    schoolYear: student.school_year,
    status: student.status,
    photo: student.photo || "",
    parentUserId: student.parent_user_id || "",
    parentUsername: student.parent_username || "",
    qrToken: student.qr_token || "",
  };
}

function mergeStudentRecords(localStudents, cloudStudents) {
  const merged = new Map(
    localStudents.map((student) => [student.lrn, student])
  );

  cloudStudents.forEach((student) => {
    merged.set(student.lrn, student);
  });

  return Array.from(merged.values());
}

function mergeById(localRecords, cloudRecords) {
  const merged = new Map(
    localRecords.map((record) => [record.id, record])
  );

  cloudRecords.forEach((record) => {
    merged.set(record.id, record);
  });

  return Array.from(merged.values());
}

async function loadStudentsFromSupabase() {
  const { data, error } = await supabase
    .from("students")
    .select("*")
    .order("created_at", { ascending: true });

  if (error) throw error;

  return (data || []).map(fromSupabaseStudent);
}

async function saveStudentsToSupabase(students, userId) {
  const records = students.map((student) =>
    toSupabaseStudent(student, userId)
  );

  const batchSize = 1;
  const maxAttempts = 3;

  for (let index = 0; index < records.length; index += batchSize) {
    const batch = records.slice(index, index + batchSize);

    for (let attempt = 1; attempt <= maxAttempts; attempt += 1) {
      try {
        const { error } = await supabase
          .from("students")
          .upsert(batch, { onConflict: "user_id,lrn" });

        if (error) throw error;
        break;
      } catch (error) {
        const errorMessage =
          error instanceof Error ? error.message : "";
        const isRetryableFailure =
          (error instanceof TypeError &&
            errorMessage === "Failed to fetch") ||
          errorMessage.includes("statement timeout");

        if (!isRetryableFailure || attempt === maxAttempts) {
          throw error;
        }

        await new Promise((resolve) =>
          setTimeout(resolve, attempt * 500)
        );
      }
    }
  }
}

function toSupabaseTeacher(teacher, userId) {
  const fullName = [
    teacher.firstName,
    teacher.middleName,
    teacher.lastName,
  ]
    .filter(Boolean)
    .join(" ");

  return {
    id: teacher.id,
    user_id: userId,
    employee_id: teacher.employeeId,
    first_name: teacher.firstName,
    middle_name: teacher.middleName,
    last_name: teacher.lastName,
    full_name: fullName,
    email: teacher.email,
    status: teacher.status,
  };
}

function fromSupabaseTeacher(teacher) {
  return {
    id: teacher.id,
    employeeId: teacher.employee_id,
    firstName: teacher.first_name,
    middleName: teacher.middle_name || "",
    lastName: teacher.last_name,
    email: teacher.email || "",
    status: teacher.status,
  };
}

function toSupabaseClass(classRecord, userId) {
  const grade =
    classRecord.grade ||
    classRecord.gradeLevel ||
    classRecord.grade_level ||
    "";
  const section =
    classRecord.section ||
    classRecord.sectionName ||
    classRecord.section_name ||
    "";

  return {
    id: classRecord.id,
    user_id: userId,
    grade,
    grade_level: grade,
    section,
    section_name: section,
    school_year: classRecord.schoolYear,
    adviser_id: classRecord.adviserId || null,
    substitute_teacher_id:
      classRecord.substituteTeacherId || null,
  };
}

function fromSupabaseClass(classRecord) {
  return {
    id: classRecord.id,
    grade: classRecord.grade ?? classRecord.grade_level,
    section:
      classRecord.section ?? classRecord.section_name,
    schoolYear: classRecord.school_year,
    adviserId: classRecord.adviser_id || "",
    substituteTeacherId:
      classRecord.substitute_teacher_id || "",
  };
}

async function loadTeachersFromSupabase() {
  const { data, error } = await supabase
    .from("teachers")
    .select("*")
    .order("last_name", { ascending: true });

  if (error) throw error;

  return (data || []).map(fromSupabaseTeacher);
}

async function loadClassesFromSupabase() {
  const { data, error } = await supabase
    .from("classes")
    .select("*")
    .order("grade", { ascending: true });

  if (error) throw error;

  return (data || []).map(fromSupabaseClass);
}

async function saveTeachersToSupabase(teachers, userId) {
  if (teachers.length === 0) return;

  const { error } = await supabase
    .from("teachers")
    .upsert(
      teachers.map((teacher) => toSupabaseTeacher(teacher, userId)),
      { onConflict: "user_id,employee_id" }
    );

  if (error) throw error;
}

async function saveClassesToSupabase(classes, userId) {
  if (classes.length === 0) return;

  const { error } = await supabase
    .from("classes")
    .upsert(
      classes.map((classRecord) =>
        toSupabaseClass(classRecord, userId)
      ),
      {
        onConflict: "user_id,grade,section,school_year",
      }
    );

  if (error) throw error;
}

function fromSupabaseAttendance(record) {
  return {
    id: record.id,
    classId: record.class_id,
    studentLrn: record.student_lrn,
    attendanceDate: record.attendance_date,
    schoolYear: record.school_year,
    status: record.status,
    remarks: record.remarks || "",
  };
}

async function loadAttendanceFromSupabase() {
  const { data, error } = await supabase
    .from("attendance")
    .select("*")
    .order("attendance_date", { ascending: false });

  if (error) throw error;

  return (data || []).map(fromSupabaseAttendance);
}

function fromSupabaseNotification(record) {
  return {
    id: record.id,
    studentLrn: record.student_lrn,
    attendanceDate: record.attendance_date,
    title: record.title,
    message: record.message,
    status: record.status,
    readAt: record.read_at,
    createdAt: record.created_at,
  };
}

async function loadNotificationsFromSupabase() {
  const { data, error } = await supabase
    .from("notifications")
    .select("*")
    .order("created_at", { ascending: false });

  if (error) throw error;

  return (data || []).map(fromSupabaseNotification);
}

async function markNotificationRead(notificationId) {
  const { error } = await supabase
    .from("notifications")
    .update({ read_at: new Date().toISOString() })
    .eq("id", notificationId);

  if (error) throw error;
}

async function createParentAccountForStudent(
  student,
  username,
  temporaryPassword
) {
  const { data, error } = await supabase.functions.invoke(
    "create-parent-account",
    {
      body: {
        student_lrn: student.lrn,
        parent_username: username,
        temporary_password: temporaryPassword,
      },
    }
  );

  if (error) throw error;

  return data;
}

async function recordQrAttendance(
  studentLrn,
  qrToken,
  userId,
  students,
  classes
) {
  const student = students.find(
    (item) => item.lrn === studentLrn
  );

  if (!student) {
    throw new Error(
      "This QR code does not match a registered student."
    );
  }

  if (!student.qrToken || student.qrToken !== qrToken) {
    throw new Error(
      "This QR code is invalid or has been replaced."
    );
  }

  const classRecord = classes.find(
    (item) =>
      item.grade === student.grade &&
      item.section === student.section &&
      item.schoolYear === student.schoolYear
  );

  if (!classRecord) {
    throw new Error(
      "No class record matches this student's grade, section, and school year."
    );
  }

  const attendanceDate = getLocalDateString();
  const { error } = await supabase.rpc(
    "record_qr_attendance",
    {
      p_class_id: classRecord.id,
      p_student_lrn: student.lrn,
      p_attendance_date: attendanceDate,
      p_school_year: student.schoolYear,
      p_status: "Present",
      p_remarks: "QR scan",
      p_qr_token: qrToken,
    }
  );

  if (error) throw error;

  return {
    classId: classRecord.id,
    studentLrn: student.lrn,
    attendanceDate,
    schoolYear: student.schoolYear,
    status: "Present",
    remarks: "QR scan",
  };
}

function App() {
  const [collapsed, setCollapsed] = useState(false);

  const [session, setSession] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);

  const [email, setEmail] = useState("");
const [password, setPassword] = useState("");
const [authError, setAuthError] = useState("");
const [loginLoading, setLoginLoading] = useState(false);

  const [activePage, setActivePage] = useState("Dashboard");

  const [students, setStudents] = useState(initialStudents);
  const [studentsLoaded, setStudentsLoaded] = useState(false);
  const [studentsLoading, setStudentsLoading] = useState(false);
  const [studentsError, setStudentsError] = useState("");
  const [teachers, setTeachers] = useState([]);
  const [classes, setClasses] = useState([]);
  const [teachersClassesLoadedFor, setTeachersClassesLoadedFor] =
    useState(null);
  const [teachersClassesError, setTeachersClassesError] =
    useState("");
  const [teachersClassesTab, setTeachersClassesTab] =
    useState("Teachers");
  const [attendanceRecords, setAttendanceRecords] = useState([]);
  const [attendanceLoaded, setAttendanceLoaded] = useState(false);
  const [attendanceError, setAttendanceError] = useState("");
  const [attendanceDate, setAttendanceDate] =
    useState(getLocalDateString);
  const [attendanceReportType, setAttendanceReportType] =
    useState("Daily");
  const [attendanceWeekStart, setAttendanceWeekStart] =
    useState(() =>
      getWeekStartDate(getLocalDateString())
    );
  const [attendanceMonth, setAttendanceMonth] =
    useState(() => getLocalDateString().slice(0, 7));
  const [attendanceSchoolYear, setAttendanceSchoolYear] =
    useState("2026-2027");
  const [attendanceClassId, setAttendanceClassId] =
    useState("");
  const [isParentAccount, setIsParentAccount] =
    useState(false);
  const [parentNotifications, setParentNotifications] =
    useState([]);
  const [parentNotificationsLoaded, setParentNotificationsLoaded] =
    useState(false);
  const [newParentPassword, setNewParentPassword] =
    useState("");
  const [confirmParentPassword, setConfirmParentPassword] =
    useState("");
  const [parentPasswordMessage, setParentPasswordMessage] =
    useState("");
  const [qrCodeData, setQrCodeData] = useState({});
  const [qrSearchTerm, setQrSearchTerm] = useState("");
  const [qrScannerActive, setQrScannerActive] =
    useState(false);
  const [qrScanMessage, setQrScanMessage] = useState("");
  const [qrScanError, setQrScanError] = useState("");
  const qrScannerRef = useRef(null);
  const qrProcessingRef = useRef(false);
  const qrFeedbackTimerRef = useRef(null);
  const [showTeacherModal, setShowTeacherModal] = useState(false);
  const [editingTeacherId, setEditingTeacherId] = useState(null);
  const [teacherForm, setTeacherForm] = useState(emptyTeacherForm);
  const [showClassModal, setShowClassModal] = useState(false);
  const [editingClassId, setEditingClassId] = useState(null);
  const [classForm, setClassForm] = useState(emptyClassForm);
  const [searchTerm, setSearchTerm] = useState("");
  const [gradeFilter, setGradeFilter] = useState("All Grades");
  const [statusFilter, setStatusFilter] = useState("All Status");

  const [showModal, setShowModal] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [formData, setFormData] = useState(emptyForm);
  const [formError, setFormError] = useState("");
  const [successMessage, setSuccessMessage] = useState("");

  const [selectedStudent, setSelectedStudent] = useState(null);
  // BULK STUDENT IMPORT
const [showImportModal, setShowImportModal] = useState(false);
const [importRows, setImportRows] = useState([]);
const [importErrors, setImportErrors] = useState([]);
const [photoFiles, setPhotoFiles] = useState([]);
const [importMessage, setImportMessage] = useState("");
const [excelFileName, setExcelFileName] = useState("");

  
  useEffect(() => {
    let mounted = true;

    supabase.auth.getSession().then(({ data: { session } }) => {
      if (mounted) {
        setSession(session);
        setAuthLoading(false);
      }
    });

    const {
      data: { subscription },
    } = supabase.auth.onAuthStateChange((_event, session) => {
      setSession(session);
      setAuthLoading(false);
    });

    return () => {
      mounted = false;
      subscription.unsubscribe();
    };
  }, []);
  // LOAD STUDENTS FROM SUPABASE, WITH LOCAL MIGRATION FALLBACK
  useEffect(() => {
    if (!session) {
      setStudentsLoaded(false);
      setStudentsLoading(false);
      return;
    }

    let mounted = true;

    async function loadSavedStudents() {
      setStudentsLoading(true);

      let localStudents = [];

      try {
        localStudents = await loadStudentsFromDatabase();

        if (mounted) {
          setStudents(
            localStudents.length > 0
              ? localStudents
              : initialStudents
          );
        }
      } catch (error) {
        console.error("Unable to load local student backup:", error);

        if (mounted) {
          setStudents(initialStudents);
        }
      }

      try {
        setStudentsError("");
        const savedStudents = await loadStudentsFromSupabase();

        if (mounted) {
          setStudents(
            savedStudents.length > 0
              ? mergeStudentRecords(localStudents, savedStudents)
              : localStudents.length > 0
                ? localStudents
                : initialStudents
          );
        }
      } catch (error) {
        console.error("Unable to load cloud student records:", error);

        if (mounted) {
          setStudentsError(
            "Unable to load cloud student records. Check the Supabase table and permissions."
          );
        }
      }

      if (mounted) {
        setStudentsLoaded(true);
        setStudentsLoading(false);
      }
    }

    loadSavedStudents();

    return () => {
      mounted = false;
    };
  }, [session]);

  useEffect(() => {
    if (!session || students.length === 0) return;

    let mounted = true;

    async function preparePermanentQrCodes() {
      try {
        const entries = await Promise.all(
          students.map(async (student) => [
            student.lrn,
            await QRCode.toDataURL(
              createStudentQrPayload(
                student,
                session.user.id
              ),
              {
                width: 220,
                margin: 2,
              }
            ),
          ])
        );

        if (mounted) {
          setQrCodeData(Object.fromEntries(entries));
        }
      } catch (error) {
        console.error(
          "Unable to prepare permanent student QR codes:",
          error
        );
      }
    }

    preparePermanentQrCodes();

    return () => {
      mounted = false;
    };
  }, [session, students]);

  // AUTOMATICALLY SAVE STUDENTS TO SUPABASE
  useEffect(() => {
    if (!studentsLoaded || !session) return;

    async function saveStudentRecords() {
      try {
        await saveStudentsToDatabase(students);
      } catch (error) {
        console.error("Unable to save local student backup:", error);
      }

      try {
        await saveStudentsToSupabase(students, session.user.id);
        setStudentsError("");
      } catch (error) {
        console.error("Unable to save cloud student records:", error);
        setStudentsError(
          `Unable to save student records to Supabase: ${error.message || "Unknown database error"}`
        );
      }
    }

    saveStudentRecords();
  }, [students, studentsLoaded, session]);

  useEffect(() => {
    if (!session) {
      return;
    }

    let mounted = true;

    async function loadTeachersAndClasses() {
      try {
        setTeachersClassesError("");
        const [
          savedTeachers,
          savedClasses,
          localTeachersClasses,
        ] = await Promise.all([
          loadTeachersFromSupabase(),
          loadClassesFromSupabase(),
          loadTeachersClassesFromDatabase(),
        ]);

        if (mounted) {
          setTeachers(
            mergeById(
              localTeachersClasses.teachers,
              savedTeachers
            )
          );
          setClasses(
            mergeById(
              localTeachersClasses.classes,
              savedClasses
            )
          );
          setTeachersClassesLoadedFor(session.user.id);
        }
      } catch (error) {
        console.error(
          "Unable to load teachers and classes:",
          error
        );
        if (mounted) {
          try {
            const localTeachersClasses =
              await loadTeachersClassesFromDatabase();
            setTeachers(localTeachersClasses.teachers);
            setClasses(localTeachersClasses.classes);
          } catch (localError) {
            console.error(
              "Unable to load local adviser backup:",
              localError
            );
          }

          setTeachersClassesError(
            "Unable to load Advisers & Classes. Run the Supabase migration and check table permissions."
          );
          setTeachersClassesLoadedFor(session.user.id);
        }
      }
    }

    loadTeachersAndClasses();

    return () => {
      mounted = false;
    };
  }, [session]);

  useEffect(() => {
    if (!session) {
      setAttendanceLoaded(false);
      return;
    }

    let mounted = true;

    async function loadAttendance() {
      try {
        const records = await loadAttendanceFromSupabase();
        if (mounted) {
          setAttendanceRecords(records);
          setAttendanceError("");
        }
      } catch (error) {
        console.error(
          "Unable to load attendance records:",
          error
        );
        if (mounted) {
          setAttendanceError(
            "Unable to load attendance records. Run the Supabase migration and check table permissions."
          );
        }
      } finally {
        if (mounted) setAttendanceLoaded(true);
      }
    }

    loadAttendance();

    return () => {
      mounted = false;
    };
  }, [session]);

  useEffect(() => {
    if (activePage !== "QR Management") return;

    return () => {
      const scanner = qrScannerRef.current;
      if (scanner) {
        scanner
          .stop()
          .then(() => scanner.clear())
          .catch((error) =>
            console.error("Unable to stop QR scanner:", error)
          )
          .finally(() => {
            qrScannerRef.current = null;
          });
      }
      qrProcessingRef.current = false;
      if (qrFeedbackTimerRef.current) {
        clearTimeout(qrFeedbackTimerRef.current);
        qrFeedbackTimerRef.current = null;
      }
    };
  }, [activePage]);

  useEffect(() => {
    if (!session) {
      setIsParentAccount(false);
      setParentNotifications([]);
      setParentNotificationsLoaded(false);
      return;
    }

    let mounted = true;

    async function loadParentView() {
      try {
        const { data, error } = await supabase
          .from("students")
          .select("id")
          .eq("parent_user_id", session.user.id)
          .limit(1);

        if (error) throw error;

        const parentMode = (data || []).length > 0;

        if (mounted) {
          setIsParentAccount(parentMode);
          setParentNotificationsLoaded(false);
        }

        if (parentMode) {
          const notifications =
            await loadNotificationsFromSupabase();
          if (mounted) {
            setParentNotifications(notifications);
          }
        }
      } catch (error) {
        console.error(
          "Unable to load parent notification view:",
          error
        );
      } finally {
        if (mounted) {
          setParentNotificationsLoaded(true);
        }
      }
    }

    loadParentView();

    return () => {
      mounted = false;
    };
  }, [session]);

  const teachersClassesLoaded =
    session?.user?.id === teachersClassesLoadedFor;

  useEffect(() => {
    if (!teachersClassesLoaded || !session) return;

    async function saveTeachersAndClasses() {
      try {
        await saveTeachersClassesToDatabase(
          teachers,
          classes
        );
      } catch (error) {
        console.error(
          "Unable to save local adviser backup:",
          error
        );
      }

      try {
        await Promise.all([
          saveTeachersToSupabase(teachers, session.user.id),
          saveClassesToSupabase(classes, session.user.id),
        ]);
        setTeachersClassesError("");
      } catch (error) {
        console.error(
          "Unable to save teachers and classes:",
          error
        );
        setTeachersClassesError(
          `Unable to save Advisers & Classes: ${error.message || "Unknown database error"}`
        );
      }
    }

    saveTeachersAndClasses();
  }, [teachers, classes, teachersClassesLoaded, session]);

    function handlePhotoFilesChange(event) {
    setPhotoFiles(Array.from(event.target.files || []));
  }

function readPhotoAsDataURL(file) {
  return new Promise((resolve) => {
    const reader = new FileReader();

    reader.onload = () => resolve(reader.result);
    reader.onerror = () => resolve("");

    reader.readAsDataURL(file);
  });
}

async function handleExcelUpload(event) {
  const file = event.target.files[0];

  if (!file) return;

  try {
    setExcelFileName(file.name);
    setImportMessage("");

    const photoMap = new Map();

    for (const photoFile of photoFiles) {
      photoMap.set(
        photoFile.name.toLowerCase(),
        photoFile
      );
    }

    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });

    const worksheet = workbook.Sheets[workbook.SheetNames[0]];

    const rows = XLSX.utils.sheet_to_json(worksheet, {
      defval: "",
      raw: false,
    });

    if (rows.length === 0) {
      setImportMessage("The Excel file has no student records.");
      setImportRows([]);
      return;
    }

    const seenLRNs = new Set();

    
const preparedRows = await Promise.all(
  rows.map(async (row, index) => {
    const normalizeHeading = (heading) =>
      heading.toLowerCase().replace(/[^a-z0-9]/g, "");

    const getValue = (...headings) => {
      const key = Object.keys(row).find((item) =>
        headings.some(
          (heading) =>
            normalizeHeading(item.trim()) ===
            normalizeHeading(heading)
        )
      );

      return key ? String(row[key] ?? "").trim() : "";
    };

    let firstName = getValue("First Name", "Given Name", "Forename");
    let middleName = getValue("Middle Name", "Middle Initial", "MI");
    let lastName = getValue("Last Name", "Surname", "Family Name");

    const fullName = getValue("Full Name", "Complete Name", "Name");

    if (fullName && !firstName && !lastName) {
      const nameParts = fullName.trim().split(/\s+/);

      if (nameParts.length === 1) {
        firstName = nameParts[0];
      } else if (nameParts.length === 2) {
        firstName = nameParts[0];
        lastName = nameParts[1];
      } else {
        firstName = nameParts[0];
        middleName = nameParts[1];
        lastName = nameParts.slice(2).join(" ");
      }
    }

    const photoName =
  getValue("Photo", "Photo Filename", "Image") ||
  getValue("LRN");
    const lrn = getValue("LRN").replace(/\.0$/, "");

    const rawStatus = (
      getValue("Enrollment Status", "Status") || "Enrolled"
    ).toLowerCase();

    const student = {
      lrn,
      firstName,
      middleName,
      lastName,
      grade: getValue("Grade Level", "Grade"),
      section: getValue("Section", "Class"),
      schoolYear: getValue("School Year", "SY"),
      status:
        rawStatus === "enrolled"
          ? "Enrolled"
          : rawStatus === "archived"
          ? "Archived"
          : rawStatus,
      photo: "",
    };

    const errors = [];

    if (!student.lrn) errors.push("Missing LRN");
    else if (!/^\d{12}$/.test(student.lrn)) {
      errors.push("LRN must have 12 digits");
    }

    if (!student.firstName) errors.push("Missing first name");
    if (!student.lastName) errors.push("Missing last name");
    if (!student.grade) errors.push("Missing grade level");
    if (!student.section) errors.push("Missing section");
    if (!student.schoolYear) errors.push("Missing school year");

    if (!["Enrolled", "Archived"].includes(student.status)) {
      errors.push("Invalid enrollment status");
    }

    if (student.lrn) {
      if (seenLRNs.has(student.lrn)) {
        errors.push("Duplicate LRN in Excel file");
      }

      if (students.some((item) => item.lrn === student.lrn)) {
        errors.push("LRN already exists in the system");
      }

      seenLRNs.add(student.lrn);
    }

    
const photoKey = photoName
  .replace(/\.(jpg|jpeg|png)$/i, "")
  .toLowerCase();

if (photoKey) {
  const matchingPhoto = photoFiles.find((file) => {
    const fileNameWithoutExtension = file.name
      .replace(/\.(jpg|jpeg|png)$/i, "")
      .toLowerCase();

    return fileNameWithoutExtension === photoKey;
  });

  if (matchingPhoto) {
    student.photo = await readPhotoAsDataURL(matchingPhoto);
  } else {
    errors.push(`Photo not found for: ${photoName}`);
  }
}


    return {
      ...student,
      rowNumber: index + 2,
      errors,
    };
  })
);

setImportRows(preparedRows);
setImportErrors(
  preparedRows.filter((row) => row.errors.length > 0)
);
setShowImportModal(true);

    setImportErrors(
      preparedRows.filter((row) => row.errors.length > 0)
    );
    setShowImportModal(true);

  } catch (error) {
    console.error(error);
    setImportMessage("Unable to read the Excel file. Please check its format.");
  }

  event.target.value = "";
}

function importValidStudents() {
  const validRows = importRows.filter(
    (row) => row.errors.length === 0
  );

  const invalidRows = importRows.filter(
    (row) => row.errors.length > 0
  );

  if (importRows.length === 0) {
    setImportMessage(
      "No student records found. Please upload an Excel masterlist first."
    );
    return;
  }

  if (validRows.length === 0) {
    const allErrors = invalidRows.flatMap((row) => row.errors);

    const duplicateCount = allErrors.filter(
      (error) =>
        error.includes("Duplicate LRN") ||
        error.includes("already exists")
    ).length;

    const invalidLRNCount = allErrors.filter(
      (error) => error.includes("LRN must have 12 digits")
    ).length;

    const missingCount = allErrors.filter(
      (error) => error.includes("Missing")
    ).length;

    const photoCount = allErrors.filter(
      (error) => error.includes("Photo not found")
    ).length;

    const messages = [];

    if (duplicateCount > 0) {
      messages.push(`${duplicateCount} duplicate LRN error(s)`);
    }

    if (invalidLRNCount > 0) {
      messages.push(`${invalidLRNCount} invalid LRN(s)`);
    }

    if (missingCount > 0) {
      messages.push(`${missingCount} missing required field(s)`);
    }

    if (photoCount > 0) {
      messages.push(`${photoCount} unmatched photo(s)`);
    }

    setImportMessage(
      messages.length > 0
        ? `Import stopped. ${messages.join(", ")}. Please correct the records and upload again.`
        : "Import stopped. Please review the errors in the Import Preview."
    );

    return;
  }

  const newStudents = validRows.map((row, index) => {
    const { rowNumber, errors, ...student } = row;

    return {
      ...student,
      id: Date.now() + index,
      qrToken: crypto.randomUUID(),
    };
  });

  setStudents((previous) => [...previous, ...newStudents]);

  setImportMessage(
    `Success! ${newStudents.length} student record(s) imported. ${
      invalidRows.length > 0
        ? `${invalidRows.length} record(s) were skipped because of errors.`
        : "All records were imported successfully."
    }`
  );

  setImportRows([]);
  setImportErrors([]);
  setPhotoFiles([]);
  setExcelFileName("");
}

  // DOWNLOAD EXCEL TEMPLATE
  
function downloadExcelTemplate() {
  const headers = [
    [
      "Photo",
      "LRN",
      "First Name",
      "Middle Name",
      "Last Name",
      "Grade Level",
      "Section",
      "School Year",
      "Enrollment Status",
    ],
  ];

  const worksheet = XLSX.utils.aoa_to_sheet(headers);

  worksheet["!cols"] = [
    { wch: 25 },
    { wch: 16 },
    { wch: 18 },
    { wch: 18 },
    { wch: 18 },
    { wch: 15 },
    { wch: 18 },
    { wch: 16 },
    { wch: 20 },
  ];

  XLSX.utils.book_append_sheet(
    XLSX.utils.book_new(),
    worksheet,
    "Student Records"
  );

  const workbook = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(
    workbook,
    worksheet,
    "Student Records"
  );

  XLSX.writeFile(
    workbook,
    "PROJECT_E-ATTEND_Template.xlsx"
  );
}

async function exportStudentsToExcel() {
  const headers = [
    "LRN",
    "First Name",
    "Middle Name",
    "Last Name",
    "Grade Level",
    "Section",
    "School Year",
    "Enrollment Status",
  ];

  const rows = students.map((student) => [
    student.lrn || "",
    student.firstName || "",
    student.middleName || "",
    student.lastName || "",
    student.grade || "",
    student.section || "",
    student.schoolYear || "",
    student.status || "",
  ]);

  const workbook = new ExcelJS.Workbook();
  createProfessionalWorksheet(
    workbook,
    "Students",
    "PROJECT E-ATTEND - STUDENT RECORDS",
    headers,
    rows
  );

  await downloadProfessionalWorkbook(
    workbook,
    "PROJECT_E-ATTEND_Students.xlsx"
  );
}


  const enrolledCount = students.filter(
    (student) => student.status === "Enrolled"
  ).length;

  const archivedCount = students.filter(
    (student) => student.status === "Archived"
  ).length;

  const filteredStudents = students.filter((student) => {
    const fullName =
      `${student.firstName} ${student.middleName} ${student.lastName}`.toLowerCase();

    const matchesSearch =
      fullName.includes(searchTerm.toLowerCase()) ||
      student.lrn.includes(searchTerm.trim());

    const matchesGrade =
      gradeFilter === "All Grades" || student.grade === gradeFilter;

    const matchesStatus =
      statusFilter === "All Status" || student.status === statusFilter;

    return matchesSearch && matchesGrade && matchesStatus;
  });

  const attendanceSchoolYears = Array.from(
    new Set(classes.map((classRecord) => classRecord.schoolYear))
  ).sort();
  const selectedAttendanceSchoolYear =
    attendanceSchoolYears.includes(attendanceSchoolYear)
      ? attendanceSchoolYear
      : attendanceSchoolYears[0] || "";
  const attendanceClassesForYear = classes.filter(
    (classRecord) =>
      classRecord.schoolYear === selectedAttendanceSchoolYear
  );
  const selectedAttendanceClass =
    attendanceClassesForYear.find(
      (classRecord) =>
        classRecord.id === attendanceClassId
    ) || attendanceClassesForYear[0];
  const attendanceStudents = selectedAttendanceClass
    ? students.filter(
        (student) =>
          student.status === "Enrolled" &&
          student.grade === selectedAttendanceClass.grade &&
          student.section === selectedAttendanceClass.section &&
          student.schoolYear ===
            selectedAttendanceClass.schoolYear
      )
    : [];
  const attendanceRows = attendanceStudents.map((student) => {
    const record = attendanceRecords.find(
      (item) =>
        item.classId === selectedAttendanceClass?.id &&
        item.studentLrn === student.lrn &&
        item.attendanceDate === attendanceDate
    );

    return {
      student,
      status: record?.status || "Not scanned",
      remarks: record?.remarks || "",
    };
  });
  const attendanceReportDates =
    attendanceReportType === "Weekly"
      ? getDateRange(attendanceWeekStart, 7)
      : attendanceReportType === "Monthly"
        ? getMonthDateRange(attendanceMonth)
        : [attendanceDate];
  const attendanceReportRows = attendanceStudents.map(
    (student) => {
      const statuses = attendanceReportDates.map((date) => {
        const record = attendanceRecords.find(
          (item) =>
            item.classId === selectedAttendanceClass?.id &&
            item.studentLrn === student.lrn &&
            item.attendanceDate === date
        );
        return record?.status || "Not scanned";
      });
      const summary = statuses.reduce(
        (counts, status) => {
          counts[status] = (counts[status] || 0) + 1;
          return counts;
        },
        {
          Present: 0,
          Absent: 0,
          Late: 0,
          "Not scanned": 0,
        }
      );

      return {
        student,
        statuses,
        summary,
      };
    }
  );
  const attendancePeriodSummary =
    attendanceReportRows.reduce(
      (summary, row) => {
        Object.entries(row.summary).forEach(
          ([status, count]) => {
            summary[status] = (summary[status] || 0) + count;
          }
        );
        return summary;
      },
      {
        Present: 0,
        Absent: 0,
        Late: 0,
        "Not scanned": 0,
      }
    );
  const attendanceSummary = attendanceRows.reduce(
    (summary, row) => {
      summary[row.status] = (summary[row.status] || 0) + 1;
      return summary;
    },
    { Present: 0, Absent: 0, Late: 0, "Not scanned": 0 }
  );

  async function generateStudentQr(student) {
  if (!session) return "";

  const dataUrl = await QRCode.toDataURL(
    createStudentQrPayload(student, session.user.id),
    {
      width: 220,
      margin: 2,
      color: {
        dark: "#1f2937",
        light: "#ffffff",
      },
    }
  );

  setQrCodeData((previous) => ({
    ...previous,
    [student.lrn]: dataUrl,
  }));

  return dataUrl;
  }

  async function downloadStudentQr(student) {
  try {
    setQrScanError("");
    const dataUrl =
      qrCodeData[student.lrn] ||
      (await generateStudentQr(student));
    const link = document.createElement("a");
    link.href = dataUrl;
    link.download = `PROJECT_E-ATTEND_${student.lrn}.png`;
    document.body.appendChild(link);
    link.click();
    link.remove();
  } catch (error) {
    console.error("Unable to generate student QR:", error);
    setQrScanError(
      `Unable to generate QR code: ${error.message || "Unknown error"}`
    );
  }
  }

  async function handleQrScan(decodedText) {
  if (!session || qrProcessingRef.current) return;

  qrProcessingRef.current = true;
  setQrScanError("");
  setQrScanMessage("");

  try {
    const payload = parseStudentQrPayload(decodedText);

    if (
      payload.userId &&
      payload.userId !== session.user.id
    ) {
      throw new Error(
        "This QR code belongs to another account."
      );
    }

    const record = await recordQrAttendance(
      payload.lrn,
      payload.qrToken,
      session.user.id,
      students,
      classes
    );

    setAttendanceRecords((previous) => {
      const merged = new Map(
        previous.map((item) => [
          `${item.classId}:${item.studentLrn}:${item.attendanceDate}`,
          item,
        ])
      );
      merged.set(
        `${record.classId}:${record.studentLrn}:${record.attendanceDate}`,
        record
      );
      return Array.from(merged.values());
    });

    const student = students.find(
      (item) => item.lrn === payload.lrn
    );
    const feedback = `Attendance recorded for ${student?.firstName || "student"} ${student?.lastName || payload.lrn} | ${student?.grade || ""} - ${student?.section || ""} | LRN ${payload.lrn} | Present`;
    setQrScanMessage(feedback);
    if (qrFeedbackTimerRef.current) {
      clearTimeout(qrFeedbackTimerRef.current);
    }
    qrFeedbackTimerRef.current = setTimeout(() => {
      setQrScanMessage("");
      qrFeedbackTimerRef.current = null;
    }, 10000);
  } catch (error) {
    console.error("Unable to record QR attendance:", error);
    const feedback =
      error.message || "Unable to record QR attendance.";
    setQrScanError(feedback);
    if (qrFeedbackTimerRef.current) {
      clearTimeout(qrFeedbackTimerRef.current);
    }
    qrFeedbackTimerRef.current = setTimeout(() => {
      setQrScanError("");
      qrFeedbackTimerRef.current = null;
    }, 10000);
  } finally {
    setTimeout(() => {
      qrProcessingRef.current = false;
    }, 1000);
  }
  }

  async function startQrScanner() {
  if (qrScannerRef.current) return;

  setQrScanError("");
  setQrScanMessage("");

  try {
    const scanner = new Html5Qrcode("qr-reader");
    qrScannerRef.current = scanner;
    await scanner.start(
      { facingMode: "environment" },
      {
        fps: 10,
        qrbox: { width: 250, height: 250 },
      },
      handleQrScan,
      () => {}
    );
    setQrScannerActive(true);
  } catch (error) {
    qrScannerRef.current = null;
    console.error("Unable to start QR scanner:", error);
    setQrScanError(
      "Camera access failed. Allow camera permission and try again."
    );
  }
  }

  async function stopQrScanner() {
  const scanner = qrScannerRef.current;
  if (!scanner) return;

  try {
    await scanner.stop();
    scanner.clear();
  } catch (error) {
    console.error("Unable to stop QR scanner:", error);
  } finally {
    qrScannerRef.current = null;
    setQrScannerActive(false);
  }
  }

  async function exportAttendanceReport() {
  if (!selectedAttendanceClass) return;

  const periodLabel =
    attendanceReportType === "Weekly"
      ? attendanceWeekStart
      : attendanceReportType === "Monthly"
        ? attendanceMonth
        : attendanceDate;
  const dateHeaders = attendanceReportDates.map(
    (date) => date
  );
  const headers = [
    "Student",
    "LRN",
    ...dateHeaders,
    "Present",
    "Absent",
    "Late",
    "Not Scanned",
  ];
  const rows = attendanceReportRows.map((row) => [
    `${row.student.lastName}, ${row.student.firstName}${row.student.middleName ? ` ${row.student.middleName}` : ""}`,
    row.student.lrn,
    ...row.statuses,
    row.summary.Present,
    row.summary.Absent,
    row.summary.Late,
    row.summary["Not scanned"],
  ]);
  const workbook = new ExcelJS.Workbook();
  const adviserName = getTeacherName(
    selectedAttendanceClass.adviserId
  );
  const substituteName =
    selectedAttendanceClass.substituteTeacherId
      ? getTeacherName(
          selectedAttendanceClass.substituteTeacherId
        )
      : "No substitute assigned";
  createProfessionalWorksheet(
    workbook,
    "Attendance",
    `PROJECT E-ATTEND - ${attendanceReportType.toUpperCase()} ATTENDANCE`,
    headers,
    rows,
    `Grade: ${selectedAttendanceClass.grade} | Section: ${selectedAttendanceClass.section} | Adviser: ${adviserName} | Substitute Teacher: ${substituteName}`
  );

  const safeGrade = selectedAttendanceClass.grade.replace(
    /[^a-z0-9]+/gi,
    "-"
  );
  const safeSection = selectedAttendanceClass.section.replace(
    /[^a-z0-9]+/gi,
    "-"
  );

  await downloadProfessionalWorkbook(
    workbook,
    `PROJECT_E-ATTEND_${attendanceReportType}_${safeGrade}_${safeSection}_${periodLabel}.xlsx`
  );
  }

  function openAddModal() {
    setEditingId(null);
    setFormData(emptyForm);
    setFormError("");
    setShowModal(true);
  }

  function openEditModal(student) {
    setEditingId(student.id);
    setFormData({ ...student });
    setFormError("");
    setShowModal(true);
  }

  function closeModal() {
    setShowModal(false);
    setEditingId(null);
    setFormData(emptyForm);
    setFormError("");
  }

  function handleInputChange(event) {
    const { name, value } = event.target;

    setFormData((previous) => ({
      ...previous,
      [name]: uppercaseStudentFields.has(name)
        ? value.toUpperCase()
        : value,
    }));
  }

  function handleTeacherFieldChange(field, value) {
    setTeacherForm((previous) => ({
      ...previous,
      [field]: uppercaseTeacherFields.has(field)
        ? value.toUpperCase()
        : value,
    }));
  }

  function handleClassFieldChange(field, value) {
    setClassForm((previous) => ({
      ...previous,
      [field]: uppercaseClassFields.has(field)
        ? value.toUpperCase()
        : value,
    }));
  }

  function handlePhotoChange(event) {
    const file = event.target.files[0];

    if (!file) return;

    if (!file.type.startsWith("image/")) {
      setFormError("Please select a valid image file.");
      return;
    }

    if (file.size > 2 * 1024 * 1024) {
      setFormError("Image must not exceed 2 MB.");
      return;
    }

    const reader = new FileReader();

    reader.onloadend = () => {
      setFormData((previous) => ({
        ...previous,
        photo: reader.result,
      }));
    };

    reader.readAsDataURL(file);
  }

  async function handleSubmit(event) {
    event.preventDefault();
    setFormError("");

    const requiredFields = [
      "lrn",
      "firstName",
      "lastName",
      "grade",
      "section",
    ];

    const missingField = requiredFields.some(
      (field) => !formData[field].trim()
    );

    if (missingField) {
      setFormError("Please complete all required fields.");
      return;
    }

    if (!/^\d{12}$/.test(formData.lrn)) {
      setFormError("LRN must contain exactly 12 digits.");
      return;
    }

    const duplicateLRN = students.some(
      (student) =>
        student.lrn === formData.lrn &&
        student.id !== editingId
    );

    if (duplicateLRN) {
      setFormError("This LRN is already registered.");
      return;
    }

    const parentUsername =
      formData.parentUsername ||
      createParentUsername(
        formData.firstName,
        formData.lastName,
        formData.lrn
      );
    const studentRecord = {
      ...formData,
      parentUsername,
      qrToken:
        formData.qrToken || crypto.randomUUID(),
    };

    if (editingId !== null) {
      setStudents((previous) =>
        previous.map((student) =>
          student.id === editingId
            ? {
                ...studentRecord,
                id: editingId,
              }
            : student
        )
      );
    } else {
      setStudents((previous) => [
        ...previous,
        {
          ...studentRecord,
          id: Date.now(),
        },
      ]);
    }

    if (
      session &&
      !formData.parentUserId &&
      studentRecord.parentUsername
    ) {
      const temporaryPassword = createTemporaryPassword();

      try {
        await saveStudentsToSupabase(
          [
            {
              ...studentRecord,
              id: editingId || Date.now(),
            },
          ],
          session.user.id
        );

        const result = await createParentAccountForStudent(
          {
            ...studentRecord,
            id: editingId || Date.now(),
          },
          parentUsername,
          temporaryPassword
        );

        setStudents((previous) =>
          previous.map((student) =>
            student.lrn === studentRecord.lrn
              ? {
                  ...student,
                  parentUserId:
                    result.parent_user_id,
                  parentUsername,
                }
              : student
          )
        );
        setSuccessMessage(
          `Parent login created: ${parentUsername} / ${temporaryPassword}`
        );
      } catch (error) {
        console.error(
          "Unable to create parent account:",
          error
        );
        setFormError(
          error.message ||
            "Unable to create the parent login."
        );
        return;
      }
    } else {
      setSuccessMessage(
        editingId !== null
          ? "Student record successfully updated!"
          : "Student successfully added!"
      );
    }
    closeModal();
  }

  function archiveStudent(student) {
    const confirmed = window.confirm(
      `Archive the record of ${student.firstName} ${student.lastName}?`
    );

    if (!confirmed) return;

    setStudents((previous) =>
      previous.map((item) =>
        item.id === student.id
          ? {
              ...item,
              status:
                item.status === "Archived" ? "Enrolled" : "Archived",
            }
          : item
      )
    );
  }

  async function handleLogin(event) {
  event.preventDefault();

  setAuthError("");
  setLoginLoading(true);

  try {
    const { error } = await supabase.auth.signInWithPassword({
      email: parentUsernameToEmail(email),
      password: password,
    });

    if (error) {
      setAuthError(error.message);
    }
  } catch (error) {
    setAuthError("Unable to connect. Please try again.");
  } finally {
    setLoginLoading(false);
  }
}

async function handleLogout() {
  const { error } = await supabase.auth.signOut();

  if (error) {
    console.error("Logout failed:", error.message);
  }
}
  function renderStudentsPage() {
    return (
      <div className="students-page">
        <div className="students-header">
          <div>
            <h2>Student Management</h2>
            <p>
              Manage and monitor learner records of San Pascual Integrated
              School.
            </p>
            {studentsLoading && (
              <p className="student-sync-status">
                Loading the latest student records...
              </p>
            )}
          </div>

          <div className="header-actions">
  <button
    className="secondary-button"
    onClick={() => setShowImportModal(true)}
  >
    ↑ Import Students
  </button>

  <button
    className="secondary-button"
    onClick={exportStudentsToExcel}
  >
     ↓ Export Students to Excel
</button>

<button
  className="primary-button"
  onClick={openAddModal}
>
    + Add Student
  </button>
</div>
        </div>

        <div className="student-summary">
          <div>
            <span>Total Students</span>
            <strong>{students.length}</strong>
          </div>

          <div>
            <span>Enrolled</span>
            <strong>{enrolledCount}</strong>
          </div>

          <div>
            <span>Archived</span>
            <strong>{archivedCount}</strong>
          </div>
        </div>

        <div className="table-panel">
          <div className="students-toolbar">
            <div className="search-box">
              <span>⌕</span>
              <input
                type="text"
                placeholder="Search by student name or LRN..."
                value={searchTerm}
                onChange={(event) =>
                  setSearchTerm(event.target.value)
                }
              />
            </div>

            <select
              value={gradeFilter}
              onChange={(event) =>
                setGradeFilter(event.target.value)
              }
            >
              <option>All Grades</option>
              {Array.from({ length: 10 }, (_, index) => (
                <option key={index}>Grade {index + 1}</option>
              ))}
            </select>

            <select
              value={statusFilter}
              onChange={(event) =>
                setStatusFilter(event.target.value)
              }
            >
              <option>All Status</option>
              <option>Enrolled</option>
              <option>Archived</option>
            </select>
          </div>

          <div className="table-responsive">
            <table className="students-table">
              <thead>
                <tr>
                  <th>LEARNER</th>
                  <th>LRN</th>
                  <th>GRADE & SECTION</th>
                  <th>SCHOOL YEAR</th>
                  <th>STATUS</th>
                  <th>ACTIONS</th>
                </tr>
              </thead>

              <tbody>
                {filteredStudents.length > 0 ? (
                  filteredStudents.map((student) => (
                    <tr key={student.id}>
                      <td>
                        <div className="student-profile">
                          {student.photo ? (
                            <img
                              src={student.photo}
                              alt="Student"
                              className="student-photo-placeholder"
                            />
                          ) : (
                            <div className="student-photo-placeholder">
                              {student.firstName.charAt(0).toUpperCase()}
                            </div>
                          )}

                          <div>
                            <strong>
                              {student.lastName}, {student.firstName}{" "}
                              {student.middleName
                                ? student.middleName.charAt(0) + "."
                                : ""}
                            </strong>
                            <small>Student</small>
                          </div>
                        </div>
                      </td>

                      <td className="lrn-cell">{student.lrn}</td>

                      <td>
                        <strong>{student.grade}</strong>
                        <small className="table-subtext">
                          {student.section}
                        </small>
                      </td>

                      <td>{student.schoolYear}</td>

                      <td>
                        <span
                          className={`status-badge ${
                            student.status.toLowerCase()
                          }`}
                        >
                          {student.status}
                        </span>
                      </td>

                      <td>
                        <div className="action-buttons">
                          <button
                            className="edit-button"
                            onClick={() => setSelectedStudent(student)}
                          >
                            View
                          </button>

                          <button
                            className="edit-button"
                            onClick={() => openEditModal(student)}
                          >
                            Edit
                          </button>

                          <button
                            className="archive-button"
                            onClick={() => archiveStudent(student)}
                          >
                            {student.status === "Archived"
                              ? "Restore"
                              : "Archive"}
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))
                ) : (
                  <tr>
                    <td colSpan="6" className="empty-state">
                      No student records found.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>

          <div className="table-footer">
            Showing {filteredStudents.length} of {students.length} student
            records
          </div>
        </div>
      </div>
    );
  }

  function openTeacherModal(teacher = null) {
    if (teacher) {
      setEditingTeacherId(teacher.id);
      setTeacherForm({
        employeeId: teacher.employeeId,
        firstName: teacher.firstName,
        middleName: teacher.middleName,
        lastName: teacher.lastName,
        email: teacher.email,
        status: teacher.status,
      });
    } else {
      setEditingTeacherId(null);
      setTeacherForm(emptyTeacherForm);
    }
    setShowTeacherModal(true);
  }

  function closeTeacherModal() {
    setShowTeacherModal(false);
    setEditingTeacherId(null);
    setTeacherForm(emptyTeacherForm);
  }

  function handleTeacherSubmit(event) {
    event.preventDefault();

    const duplicateEmployee = teachers.some(
      (teacher) =>
        teacher.employeeId.trim().toLowerCase() ===
          teacherForm.employeeId.trim().toLowerCase() &&
        teacher.id !== editingTeacherId
    );

    if (duplicateEmployee) {
      setTeachersClassesError(
        "This employee ID is already registered."
      );
      return;
    }

    const record = {
      ...teacherForm,
      id: editingTeacherId || crypto.randomUUID(),
    };

    setTeachers((previous) =>
      editingTeacherId
        ? previous.map((teacher) =>
            teacher.id === editingTeacherId ? record : teacher
          )
        : [...previous, record]
    );
    setSuccessMessage(
      editingTeacherId
        ? "Adviser record updated."
        : "Adviser record added."
    );
    setTeachersClassesError("");
    closeTeacherModal();
  }

  function openClassModal(classRecord = null) {
    if (classRecord) {
      setEditingClassId(classRecord.id);
      setClassForm({
        grade: classRecord.grade,
        section: classRecord.section,
        schoolYear: classRecord.schoolYear,
        adviserId: classRecord.adviserId,
        substituteTeacherId:
          classRecord.substituteTeacherId,
      });
    } else {
      setEditingClassId(null);
      setClassForm(emptyClassForm);
    }
    setShowClassModal(true);
  }

  function closeClassModal() {
    setShowClassModal(false);
    setEditingClassId(null);
    setClassForm(emptyClassForm);
  }

  function handleClassSubmit(event) {
    event.preventDefault();

    const duplicateClass = classes.some(
      (classRecord) =>
        classRecord.grade === classForm.grade &&
        classRecord.section.trim().toLowerCase() ===
          classForm.section.trim().toLowerCase() &&
        classRecord.schoolYear === classForm.schoolYear &&
        classRecord.id !== editingClassId
    );

    if (duplicateClass) {
      setTeachersClassesError(
        "This grade, section, and school year already exists."
      );
      return;
    }

    const record = {
      ...classForm,
      id: editingClassId || crypto.randomUUID(),
    };

    setClasses((previous) =>
      editingClassId
        ? previous.map((classRecord) =>
            classRecord.id === editingClassId
              ? record
              : classRecord
          )
        : [...previous, record]
    );
    setSuccessMessage(
      editingClassId
        ? "Class record updated."
        : "Class record added."
    );
    setTeachersClassesError("");
    closeClassModal();
  }

  async function exportAdvisers() {
    const adviserRows = teachers.map((teacher) => [
      teacher.employeeId || "",
      teacher.firstName || "",
      teacher.middleName || "",
      teacher.lastName || "",
      teacher.email || "",
      teacher.status || "Active",
    ]);

    const workbook = new ExcelJS.Workbook();
    createProfessionalWorksheet(
      workbook,
      "Advisers",
      "PROJECT E-ATTEND - ADVISER RECORDS",
      ADVISER_IMPORT_HEADERS,
      adviserRows
    );

    await downloadProfessionalWorkbook(
      workbook,
      "PROJECT_E-ATTEND_Advisers.xlsx"
    );
  }

  async function exportClasses() {
    const classRows = classes.map((classRecord) => {
      const adviser = teachers.find(
        (teacher) => teacher.id === classRecord.adviserId
      );
      const substitute = teachers.find(
        (teacher) =>
          teacher.id === classRecord.substituteTeacherId
      );

      return [
        classRecord.grade || "",
        classRecord.section || "",
        classRecord.schoolYear || "",
        adviser?.employeeId || "",
        substitute?.employeeId || "",
      ];
    });

    const workbook = new ExcelJS.Workbook();
    createProfessionalWorksheet(
      workbook,
      "Classes",
      "PROJECT E-ATTEND - CLASS RECORDS",
      CLASS_IMPORT_HEADERS,
      classRows
    );

    await downloadProfessionalWorkbook(
      workbook,
      "PROJECT_E-ATTEND_Classes.xlsx"
    );
  }

  function importAdvisersAndClasses(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();

    reader.onload = () => {
      try {
        const workbook = XLSX.read(reader.result, {
          type: "array",
        });

        const adviserSheet =
          workbook.Sheets[workbook.SheetNames[0]];
        const classSheet =
          workbook.Sheets[workbook.SheetNames[1]];

        const adviserRows = adviserSheet
          ? XLSX.utils.sheet_to_json(adviserSheet, {
              defval: "",
              raw: false,
            })
          : [];
        const classRows = classSheet
          ? XLSX.utils.sheet_to_json(classSheet, {
              defval: "",
              raw: false,
            })
          : [];

        const importedTeachers = adviserRows
          .map((row) => {
            const employeeId = String(
              row["Employee ID"] || ""
            ).trim();
            const firstName = String(
              row["First Name"] || ""
            ).trim();
            const lastName = String(
              row["Last Name"] || ""
            ).trim();

            if (!employeeId || !firstName || !lastName) {
              return null;
            }

            return {
              id: crypto.randomUUID(),
              employeeId,
              firstName,
              middleName: String(
                row["Middle Name"] || ""
              ).trim(),
              lastName,
              email: String(row["Email"] || "").trim(),
              status:
                String(row["Status"] || "Active")
                  .trim()
                  .toLowerCase() === "inactive"
                  ? "Inactive"
                  : "Active",
            };
          })
          .filter(Boolean);

        const importedClasses = classRows
          .map((row) => {
            const grade = String(row["Grade"] || "").trim();
            const section = String(
              row["Section"] || ""
            ).trim();
            const schoolYear = String(
              row["School Year"] || ""
            ).trim();

            if (!grade || !section || !schoolYear) {
              return null;
            }

            const adviserEmployeeId = String(
              row["Adviser Employee ID"] || ""
            ).trim();
            const substituteEmployeeId = String(
              row["Substitute Employee ID"] || ""
            ).trim();
            const adviser = importedTeachers.find(
              (teacher) =>
                teacher.employeeId === adviserEmployeeId
            );
            const substitute = importedTeachers.find(
              (teacher) =>
                teacher.employeeId === substituteEmployeeId
            );

            return {
              id: crypto.randomUUID(),
              grade,
              section,
              schoolYear,
              adviserId: adviser?.id || "",
              substituteTeacherId: substitute?.id || "",
            };
          })
          .filter(Boolean);

        setTeachers((previous) => [
          ...previous,
          ...importedTeachers,
        ]);
        setClasses((previous) => [
          ...previous,
          ...importedClasses,
        ]);
        setSuccessMessage(
          `Imported ${importedTeachers.length} adviser(s) and ${importedClasses.length} class(es).`
        );
        setTeachersClassesError("");
      } catch (error) {
        console.error(
          "Unable to import advisers and classes:",
          error
        );
        setTeachersClassesError(
          "Unable to read the Excel file. Please check its format."
        );
      }

      event.target.value = "";
    };

    reader.readAsArrayBuffer(file);
  }

  function getTeacherName(
    teacherId,
    emptyMessage = "No adviser assigned"
  ) {
    const teacher = teachers.find(
      (item) => item.id === teacherId
    );

    if (!teacher) return emptyMessage;

    return `${teacher.firstName} ${teacher.middleName ? `${teacher.middleName} ` : ""}${teacher.lastName}`;
  }

  function renderTeachersClassesPage() {
    const activeTeachers = teachers.filter(
      (teacher) => teacher.status === "Active"
    );

    return (
      <div className="teachers-classes-page">
        <div className="module-header">
          <div>
            <h2>Advisers & Classes</h2>
            <p>
              Manage faculty records and organize school classes.
            </p>
          </div>

          <div className="header-actions">
            <label className="secondary-button file-button">
              ↑ Import Excel
              <input
                type="file"
                accept=".xlsx,.xls"
                onChange={importAdvisersAndClasses}
              />
            </label>
            <select
              className="export-choice"
              defaultValue=""
              onChange={(event) => {
                if (event.target.value === "advisers") {
                  exportAdvisers();
                } else if (event.target.value === "classes") {
                  exportClasses();
                }

                event.target.value = "";
              }}
              aria-label="Choose what to export"
            >
              <option value="" disabled>
                ↓ Export
              </option>
              <option value="advisers">Export Advisers</option>
              <option value="classes">Export Classes</option>
            </select>
            <button
              className="primary-button"
              onClick={() =>
                teachersClassesTab === "Teachers"
                  ? openTeacherModal()
                  : openClassModal()
              }
            >
              + Add{" "}
              {teachersClassesTab === "Teachers"
                ? "Adviser"
                : "Class"}
            </button>
          </div>
        </div>

        <div className="module-summary">
          <div>
            <span>Total Advisers</span>
            <strong>{teachers.length}</strong>
          </div>
          <div>
            <span>Active Advisers</span>
            <strong>{activeTeachers.length}</strong>
          </div>
          <div>
            <span>Total Classes</span>
            <strong>{classes.length}</strong>
          </div>
        </div>

        <div className="module-tabs">
          <button
            className={
              teachersClassesTab === "Teachers" ? "active" : ""
            }
            onClick={() => setTeachersClassesTab("Teachers")}
          >
            Advisers
          </button>
          <button
            className={
              teachersClassesTab === "Classes" ? "active" : ""
            }
            onClick={() => setTeachersClassesTab("Classes")}
          >
            Classes
          </button>
        </div>

        {teachersClassesTab === "Teachers" ? (
          <div className="table-panel">
            <div className="module-table-title">
              <h3>Adviser Records</h3>
              <p>Adviser profiles and contact information.</p>
            </div>
            <div className="table-responsive">
              <table className="students-table">
                <thead>
                  <tr>
                    <th>Adviser</th>
                    <th>Employee ID</th>
                    <th>Email</th>
                    <th>Status</th>
                    <th>Action</th>
                  </tr>
                </thead>
                <tbody>
                  {teachers.map((teacher) => (
                    <tr key={teacher.id}>
                      <td>
                        <strong>
                          {teacher.lastName}, {teacher.firstName}
                          {teacher.middleName
                            ? ` ${teacher.middleName}`
                            : ""}
                        </strong>
                      </td>
                      <td>{teacher.employeeId}</td>
                      <td>{teacher.email || "—"}</td>
                      <td>
                        <span
                          className={`status-badge ${
                            teacher.status === "Active"
                              ? "enrolled"
                              : "archived"
                          }`}
                        >
                          {teacher.status}
                        </span>
                      </td>
                      <td>
                        <div className="action-buttons">
                          <button
                            className="edit-button"
                            onClick={() =>
                              openTeacherModal(teacher)
                            }
                          >
                            Edit
                          </button>
                          <button
                            className="archive-button"
                            onClick={() =>
                              setTeachers((previous) =>
                                previous.map((item) =>
                                  item.id === teacher.id
                                    ? {
                                        ...item,
                                        status:
                                          item.status === "Active"
                                            ? "Inactive"
                                            : "Active",
                                      }
                                    : item
                                )
                              )
                            }
                          >
                            {teacher.status === "Active"
                              ? "Deactivate"
                              : "Activate"}
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                  {teachers.length === 0 && (
                    <tr>
                      <td colSpan="5" className="empty-state">
                        No adviser records yet.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        ) : (
          <div className="table-panel">
            <div className="module-table-title">
              <h3>Class Records</h3>
              <p>Sections, advisers, and school year.</p>
            </div>
            <div className="table-responsive">
              <table className="students-table">
                <thead>
                  <tr>
                    <th>Grade</th>
                    <th>Section</th>
                    <th>Adviser</th>
                    <th>Substitute Teacher</th>
                    <th>School Year</th>
                    <th>Action</th>
                  </tr>
                </thead>
                <tbody>
                  {classes.map((classRecord) => (
                    <tr key={classRecord.id}>
                      <td>{classRecord.grade}</td>
                      <td>{classRecord.section}</td>
                      <td>
                        {getTeacherName(classRecord.adviserId)}
                      </td>
                      <td>
                        {getTeacherName(
                          classRecord.substituteTeacherId,
                          "No substitute assigned"
                        )}
                      </td>
                      <td>{classRecord.schoolYear}</td>
                      <td>
                        <button
                          className="edit-button"
                          onClick={() =>
                            openClassModal(classRecord)
                          }
                        >
                          Edit
                        </button>
                      </td>
                    </tr>
                  ))}
                  {classes.length === 0 && (
                    <tr>
                      <td colSpan="6" className="empty-state">
                        No class records yet.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {showTeacherModal && (
          <div
            className="modal-overlay"
            onClick={closeTeacherModal}
          >
            <div
              className="student-modal"
              onClick={(event) => event.stopPropagation()}
            >
              <div className="modal-header">
                <div>
                  <h2>
                    {editingTeacherId
                      ? "Edit Adviser"
                      : "Add Adviser"}
                  </h2>
                  <p>Enter the adviser's information.</p>
                </div>
                <button
                  className="close-button"
                  onClick={closeTeacherModal}
                >
                  ×
                </button>
              </div>

              <form onSubmit={handleTeacherSubmit}>
                <div className="form-grid">
                  <div className="form-group">
                    <label>Employee ID *</label>
                    <input
                      value={teacherForm.employeeId}
                      onChange={(event) =>
                        handleTeacherFieldChange(
                          "employeeId",
                          event.target.value
                        )
                      }
                      required
                    />
                  </div>
                  <div className="form-group">
                    <label>Status *</label>
                    <select
                      value={teacherForm.status}
                      onChange={(event) =>
                        setTeacherForm({
                          ...teacherForm,
                          status: event.target.value,
                        })
                      }
                    >
                      <option>Active</option>
                      <option>Inactive</option>
                    </select>
                  </div>
                  <div className="form-group">
                    <label>First Name *</label>
                    <input
                      value={teacherForm.firstName}
                      onChange={(event) =>
                        handleTeacherFieldChange(
                          "firstName",
                          event.target.value
                        )
                      }
                      required
                    />
                  </div>
                  <div className="form-group">
                    <label>Middle Name</label>
                    <input
                      value={teacherForm.middleName}
                      onChange={(event) =>
                        handleTeacherFieldChange(
                          "middleName",
                          event.target.value
                        )
                      }
                    />
                  </div>
                  <div className="form-group">
                    <label>Last Name *</label>
                    <input
                      value={teacherForm.lastName}
                      onChange={(event) =>
                        handleTeacherFieldChange(
                          "lastName",
                          event.target.value
                        )
                      }
                      required
                    />
                  </div>
                  <div className="form-group">
                    <label>Email</label>
                    <input
                      type="email"
                      value={teacherForm.email}
                      onChange={(event) =>
                        setTeacherForm({
                          ...teacherForm,
                          email: event.target.value,
                        })
                      }
                    />
                  </div>
                </div>

                <div className="modal-actions">
                  <button
                    type="button"
                    className="secondary-button"
                    onClick={closeTeacherModal}
                  >
                    Cancel
                  </button>
                  <button type="submit" className="primary-button">
                    Save Adviser
                  </button>
                </div>
              </form>
            </div>
          </div>
        )}

        {showClassModal && (
          <div
            className="modal-overlay"
            onClick={closeClassModal}
          >
            <div
              className="student-modal"
              onClick={(event) => event.stopPropagation()}
            >
              <div className="modal-header">
                <div>
                  <h2>
                    {editingClassId ? "Edit Class" : "Add Class"}
                  </h2>
                  <p>Set the grade, section, and adviser.</p>
                </div>
                <button
                  className="close-button"
                  onClick={closeClassModal}
                >
                  ×
                </button>
              </div>

              <form onSubmit={handleClassSubmit}>
                <div className="form-grid">
                  <div className="form-group">
                    <label>Grade *</label>
                    <select
                      value={classForm.grade}
                      onChange={(event) =>
                        setClassForm({
                          ...classForm,
                          grade: event.target.value,
                        })
                      }
                      required
                    >
                      <option value="">Select a grade</option>
                      {!gradeOptions.includes(classForm.grade) &&
                        classForm.grade && (
                          <option value={classForm.grade}>
                            {classForm.grade}
                          </option>
                        )}
                      {gradeOptions.map((grade) => (
                        <option key={grade} value={grade}>
                          {grade}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div className="form-group">
                    <label>Section *</label>
                    <input
                      value={classForm.section}
                      onChange={(event) =>
                        handleClassFieldChange(
                          "section",
                          event.target.value
                        )
                      }
                      required
                    />
                  </div>
                  <div className="form-group">
                    <label>School Year *</label>
                    <input
                      value={classForm.schoolYear}
                      onChange={(event) =>
                        setClassForm({
                          ...classForm,
                          schoolYear: event.target.value,
                        })
                      }
                      required
                    />
                  </div>
                  <div className="form-group">
                    <label>Adviser</label>
                    <select
                      value={classForm.adviserId}
                      onChange={(event) =>
                        setClassForm({
                          ...classForm,
                          adviserId: event.target.value,
                        })
                      }
                    >
                      <option value="">No adviser assigned</option>
                      {teachers
                        .filter(
                          (teacher) =>
                            teacher.status === "Active"
                        )
                        .map((teacher) => (
                          <option
                            key={teacher.id}
                            value={teacher.id}
                          >
                            {teacher.firstName}{" "}
                            {teacher.middleName
                              ? `${teacher.middleName} `
                              : ""}
                            {teacher.lastName}
                          </option>
                        ))}
                    </select>
                  </div>
                  <div className="form-group">
                    <label>Substitute Teacher</label>
                    <select
                      value={classForm.substituteTeacherId}
                      onChange={(event) =>
                        setClassForm({
                          ...classForm,
                          substituteTeacherId:
                            event.target.value,
                        })
                      }
                    >
                      <option value="">No substitute assigned</option>
                      {teachers
                        .filter(
                          (teacher) =>
                            teacher.status === "Active"
                        )
                        .map((teacher) => (
                          <option
                            key={teacher.id}
                            value={teacher.id}
                          >
                            {teacher.firstName}{" "}
                            {teacher.middleName
                              ? `${teacher.middleName} `
                              : ""}
                            {teacher.lastName}
                          </option>
                        ))}
                    </select>
                  </div>
                </div>

                <div className="modal-actions">
                  <button
                    type="button"
                    className="secondary-button"
                    onClick={closeClassModal}
                  >
                    Cancel
                  </button>
                  <button type="submit" className="primary-button">
                    Save Class
                  </button>
                </div>
              </form>
            </div>
          </div>
        )}
      </div>
    );
  }



function renderImportModal() {
  if (!showImportModal) return null;

  return (
    <div className="modal-overlay">
      <div className="modal-content">
        <div className="modal-header">
          <div>
            <h2>Import Student Records</h2>
            <p>Upload your Excel masterlist and student photos.</p>
          </div>

          <button
            className="close-button"
            onClick={() => setShowImportModal(false)}
          >
            ×
          </button>
        </div>

        <div className="form-group">
          <label>1. Select Student Photos</label>
          <input
            type="file"
            accept="image/*"
            multiple
            onChange={handlePhotoFilesChange}
          />
          <small>Select all student photos from your Photos folder.</small>
        </div>

        <div className="form-group">
         
<label>2. Select Excel Masterlist</label>

<input
  type="file"
  accept=".xlsx,.xls"
  onChange={(event) => {
    const file = event.target.files[0];

    console.log("EXCEL BUTTON WORKS!");
    console.log("Selected file:", file);

    handleExcelUpload(event);
  }}
/>

{excelFileName && (
  <small>Selected file: {excelFileName}</small>
)}

<small>
  Use the Excel template and include the Photo column.
</small>
</div>


        {importMessage && (
  <p
    className={
      importMessage.startsWith("Success!")
        ? "form-success"
        : "form-error"
    }
  >
    {importMessage}
  </p>
)}  

{importRows.length > 0 && (
  <div className="import-preview">
    <h3>Import Preview</h3>

    <p>
      Total records: {importRows.length} |
      Valid: {importRows.filter((row) => row.errors.length === 0).length} |
      With errors: {importRows.filter((row) => row.errors.length > 0).length}
    </p>

    <div className="import-table-container">
      <table className="import-table">
        <thead>
          <tr>
            <th>LRN</th>
            <th>Full Name</th>
            <th>Grade & Section</th>
            <th>Status</th>
            <th>Validation</th>
          </tr>
        </thead>

        <tbody>
          {importRows.map((student, index) => (
            <tr key={index}>
              <td>{student.lrn}</td>
              <td>
                {student.firstName} {student.middleName} {student.lastName}
              </td>
              <td>
                {student.grade} - {student.section}
              </td>
              <td>{student.status}</td>
              <td>
                {student.errors.length === 0 ? (
                  <span className="import-valid">Valid</span>
                ) : (
                  <span className="import-invalid">
                    {student.errors.join(", ")}
                  </span>
                )}
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  </div>
)}


        
<div className="modal-actions">
  <button
    className="secondary-button"
    onClick={() => setShowImportModal(false)}
  >
    Cancel
  </button>

  <button
    className="primary-button"
    onClick={importValidStudents}
    disabled={importRows.length === 0}
  >
    Import Students
  </button>
</div>

      </div>
    </div>
  );
}

  function renderQrManagementPage() {
    const filteredQrStudents = students.filter((student) => {
      const name =
        `${student.firstName} ${student.middleName} ${student.lastName}`.toLowerCase();
      const term = qrSearchTerm.toLowerCase().trim();
      return (
        name.includes(term) ||
        student.lrn.toLowerLowerCase().includes(term)
      );
    });

    return (
      <div className="qr-management-page">
        <div className="module-header">
          <div>
            <h2>QR Management</h2>
            <p>
              Generate student QR codes and scan them for automatic
              attendance.
            </p>
          </div>
        </div>

        <div className="qr-layout">
          <div className="table-panel qr-scanner-panel">
            <div className="module-table-title">
              <h3>Scan Attendance</h3>
              <p>
                Allow camera access, then scan a student's QR code.
              </p>
            </div>
            <div
              id="qr-reader"
              className="qr-reader"
            />
            <div className="qr-scanner-actions">
              {!qrScannerActive ? (
                <button
                  className="primary-button"
                  onClick={startQrScanner}
                >
                  Start Camera Scanner
                </button>
              ) : (
                <button
                  className="secondary-button"
                  onClick={stopQrScanner}
                >
                  Stop Camera
                </button>
              )}
            </div>
            {qrScanMessage && (
              <div className="qr-message success">
                {qrScanMessage}
              </div>
            )}
            {qrScanError && (
              <div className="qr-message error">
                {qrScanError}
              </div>
            )}
          </div>

          <div className="table-panel qr-code-panel">
            <div className="module-table-title">
              <h3>Student QR Codes</h3>
              <p>
                Generate and download an individual QR code.
              </p>
            </div>
            <div className="students-toolbar">
              <div className="search-box">
                <span>⌕</span>
                <input
                  type="text"
                  placeholder="Search by student name or LRN..."
                  value={qrSearchTerm}
                  onChange={(event) =>
                    setQrSearchTerm(event.target.value)
                  }
                />
              </div>
            </div>
            <div className="table-responsive">
              <table className="students-table">
                <thead>
                  <tr>
                    <th>Student</th>
                    <th>LRN</th>
                    <th>Grade & Section</th>
                    <th>QR Code</th>
                    <th>Action</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredQrStudents.map((student) => (
                    <tr key={student.lrn}>
                      <td>
                        <strong>
                          {student.lastName}, {student.firstName}
                          {student.middleName
                            ? ` ${student.middleName}`
                            : ""}
                        </strong>
                      </td>
                      <td>{student.lrn}</td>
                      <td>
                        {student.grade} - {student.section}
                      </td>
                      <td>
                        {qrCodeData[student.lrn] ? (
                          <img
                            src={qrCodeData[student.lrn]}
                            alt={`QR code for ${student.firstName}`}
                            className="qr-code-preview"
                          />
                        ) : (
                          "Not generated"
                        )}
                      </td>
                      <td>
                        <div className="action-buttons">
                          <button
                            className="archive-button"
                            onClick={() =>
                              downloadStudentQr(student)
                            }
                          >
                            Download
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                  {filteredQrStudents.length === 0 && (
                    <tr>
                      <td
                        colSpan="5"
                        className="empty-state"
                      >
                        No student records found.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    );
  }

  function renderParentNotificationsPage() {
    async function changeParentPassword(event) {
      event.preventDefault();
      setParentPasswordMessage("");

      if (newParentPassword.length < 6) {
        setParentPasswordMessage(
          "Password must contain at least 6 characters."
        );
        return;
      }

      if (newParentPassword !== confirmParentPassword) {
        setParentPasswordMessage(
          "Passwords do not match."
        );
        return;
      }

      const { error } = await supabase.auth.updateUser({
        password: newParentPassword,
      });

      if (error) {
        setParentPasswordMessage(error.message);
        return;
      }

      setNewParentPassword("");
      setConfirmParentPassword("");
      setParentPasswordMessage(
        "Password changed successfully."
      );
    }

    async function openNotification(notification) {
      if (notification.readAt) return;

      try {
        await markNotificationRead(notification.id);
        setParentNotifications((previous) =>
          previous.map((item) =>
            item.id === notification.id
              ? {
                  ...item,
                  readAt: new Date().toISOString(),
                }
              : item
          )
        );
      } catch (error) {
        console.error(
          "Unable to mark notification as read:",
          error
        );
      }
    }

    return (
      <div className="parent-notifications-page">
        <div className="module-header">
          <div>
            <h2>Attendance Notifications</h2>
            <p>
              QR attendance updates for your linked student.
            </p>
          </div>

          <form
            className="parent-password-form"
            onSubmit={changeParentPassword}
          >
            <h3>Change Password</h3>
            <div className="form-grid">
              <div className="form-group">
                <label>New Password</label>
                <input
                  type="password"
                  value={newParentPassword}
                  onChange={(event) =>
                    setNewParentPassword(event.target.value)
                  }
                  required
                />
              </div>
              <div className="form-group">
                <label>Confirm Password</label>
                <input
                  type="password"
                  value={confirmParentPassword}
                  onChange={(event) =>
                    setConfirmParentPassword(event.target.value)
                  }
                  required
                />
              </div>
            </div>
            <button
              type="submit"
              className="primary-button"
            >
              Change Password
            </button>
            {parentPasswordMessage && (
              <p className="parent-password-message">
                {parentPasswordMessage}
              </p>
            )}
          </form>
        </div>

        {!parentNotificationsLoaded ? (
          <p className="attendance-loading">
            Loading notifications...
          </p>
        ) : parentNotifications.length === 0 ? (
          <div className="panel coming-soon">
            <h3>No attendance notifications</h3>
            <p>
              Notifications will appear here after your child scans
              their QR code.
            </p>
          </div>
        ) : (
          <div className="parent-notification-list">
            {parentNotifications.map((notification) => (
              <button
                key={notification.id}
                type="button"
                className={`parent-notification-card ${
                  notification.readAt ? "read" : "unread"
                }`}
                onClick={() =>
                  openNotification(notification)
                }
              >
                <div>
                  <strong>{notification.title}</strong>
                  <span>
                    {notification.attendanceDate} |{" "}
                    {notification.status}
                  </span>
                </div>
                <p>{notification.message}</p>
                <small>
                  LRN: {notification.studentLrn}
                </small>
              </button>
            ))}
          </div>
        )}
      </div>
    );
  }


  function renderAttendancePage() {
    return (
      <div className="attendance-page">
        <div className="module-header">
          <div>
            <h2>Attendance Records</h2>
            <p>
              Review daily, weekly, and monthly student attendance.
            </p>
          </div>
        </div>

        <div className="module-tabs attendance-report-tabs">
          {["Daily", "Weekly", "Monthly"].map((reportType) => (
            <button
              key={reportType}
              className={
                attendanceReportType === reportType
                  ? "active"
                  : ""
              }
              onClick={() =>
                setAttendanceReportType(reportType)
              }
            >
              {reportType}
            </button>
          ))}
        </div>

        <div className="attendance-controls">
          <div className="form-group">
            <label>School Year</label>
            <select
              value={selectedAttendanceSchoolYear}
              onChange={(event) => {
                setAttendanceSchoolYear(event.target.value);
                setAttendanceClassId("");
              }}
            >
              {attendanceSchoolYears.map((schoolYear) => (
                <option key={schoolYear} value={schoolYear}>
                  {schoolYear}
                </option>
              ))}
            </select>
          </div>

          <div className="form-group">
            <label>Class</label>
            <select
              value={selectedAttendanceClass?.id || ""}
              onChange={(event) =>
                setAttendanceClassId(event.target.value)
              }
              disabled={attendanceClassesForYear.length === 0}
            >
              {attendanceClassesForYear.length === 0 && (
                <option value="">No classes available</option>
              )}
              {attendanceClassesForYear.map((classRecord) => (
                <option
                  key={classRecord.id}
                  value={classRecord.id}
                >
                  {classRecord.grade} - {classRecord.section}
                </option>
              ))}
            </select>
          </div>

          {attendanceReportType === "Daily" && (
            <div className="form-group">
              <label>Date</label>
              <input
                type="date"
                value={attendanceDate}
                onChange={(event) =>
                  setAttendanceDate(event.target.value)
                }
              />
            </div>
          )}

          {attendanceReportType === "Weekly" && (
            <div className="form-group">
              <label>Week Starting</label>
              <input
                type="date"
                value={attendanceWeekStart}
                onChange={(event) =>
                  setAttendanceWeekStart(
                    getWeekStartDate(event.target.value)
                  )
                }
              />
            </div>
          )}

          {attendanceReportType === "Monthly" && (
            <div className="form-group">
              <label>Month</label>
              <input
                type="month"
                value={attendanceMonth}
                onChange={(event) =>
                  setAttendanceMonth(event.target.value)
                }
              />
            </div>
          )}
        </div>

        {!attendanceLoaded && (
          <p className="attendance-loading">
            Loading attendance records...
          </p>
        )}

        {attendanceError && (
          <div className="form-error storage-error">
            {attendanceError}
          </div>
        )}

        {selectedAttendanceClass ? (
          <>
            <div className="module-summary attendance-summary">
              <div>
                <span>Total Students</span>
                <strong>{attendanceRows.length}</strong>
              </div>
              <div>
                <span>Present</span>
                <strong>
                  {attendancePeriodSummary.Present}
                </strong>
              </div>
              <div>
                <span>Absent</span>
                <strong>
                  {attendancePeriodSummary.Absent}
                </strong>
              </div>
              <div>
                <span>Late</span>
                <strong>{attendancePeriodSummary.Late}</strong>
              </div>
              <div>
                <span>Not Scanned</span>
                <strong>
                  {attendancePeriodSummary["Not scanned"]}
                </strong>
              </div>
            </div>

            <div className="table-panel">
              <div className="module-table-title attendance-title">
                <div>
                  <h3>
                    {selectedAttendanceClass.grade} -{" "}
                    {selectedAttendanceClass.section}
                  </h3>
                  <p>
                    Adviser:{" "}
                    {getTeacherName(
                      selectedAttendanceClass.adviserId
                    )}
                  </p>
                  {selectedAttendanceClass.substituteTeacherId && (
                    <p>
                      Substitute Teacher:{" "}
                      {getTeacherName(
                        selectedAttendanceClass.substituteTeacherId
                      )}
                    </p>
                  )}
                  <p>
                    {selectedAttendanceClass.schoolYear} |{" "}
                    {attendanceReportType === "Daily"
                      ? attendanceDate
                      : attendanceReportType === "Weekly"
                        ? `${attendanceWeekStart} to ${
                            attendanceReportDates[6]
                          }`
                        : attendanceMonth}
                  </p>
                </div>
                {attendanceReportType !== "Daily" && (
                  <button
                    className="primary-button"
                    onClick={exportAttendanceReport}
                    disabled={
                      attendanceReportRows.length === 0
                    }
                  >
                    ↓ Download Excel
                  </button>
                )}
              </div>

              <div className="table-responsive">
                {attendanceReportType === "Daily" ? (
                  <table className="students-table">
                    <thead>
                      <tr>
                        <th>Student</th>
                        <th>LRN</th>
                        <th>Status</th>
                        <th>Remarks</th>
                      </tr>
                    </thead>
                    <tbody>
                      {attendanceRows.map((row) => (
                        <tr key={row.student.lrn}>
                          <td>
                            <strong>
                              {row.student.lastName},{" "}
                              {row.student.firstName}
                              {row.student.middleName
                                ? ` ${row.student.middleName}`
                                : ""}
                            </strong>
                          </td>
                          <td>{row.student.lrn}</td>
                          <td>
                            <span
                              className={`status-badge ${
                                row.status === "Present"
                                  ? "enrolled"
                                  : row.status === "Late"
                                    ? "pending"
                                    : "archived"
                              }`}
                            >
                              {row.status}
                            </span>
                          </td>
                          <td>{row.remarks || "—"}</td>
                        </tr>
                      ))}
                      {attendanceRows.length === 0 && (
                        <tr>
                          <td
                            colSpan="4"
                            className="empty-state"
                          >
                            No enrolled students found for this class.
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                ) : (
                  <table className="students-table attendance-report-table">
                    <thead>
                      <tr>
                        <th>Student</th>
                        <th>LRN</th>
                        {attendanceReportDates.map((date) => (
                          <th key={date}>{date}</th>
                        ))}
                        <th>Present</th>
                        <th>Absent</th>
                        <th>Late</th>
                        <th>Not Scanned</th>
                      </tr>
                    </thead>
                    <tbody>
                      {attendanceReportRows.map((row) => (
                        <tr key={row.student.lrn}>
                          <td>
                            <strong>
                              {row.student.lastName},{" "}
                              {row.student.firstName}
                              {row.student.middleName
                                ? ` ${row.student.middleName}`
                                : ""}
                            </strong>
                          </td>
                          <td>{row.student.lrn}</td>
                          {row.statuses.map((status, index) => (
                            <td
                              key={attendanceReportDates[index]}
                            >
                              <span
                                className={`attendance-status-cell ${
                                  status === "Present"
                                    ? "present"
                                    : status === "Late"
                                      ? "late"
                                      : status === "Absent"
                                        ? "absent"
                                        : "not-scanned"
                                }`}
                              >
                                {status}
                              </span>
                            </td>
                          ))}
                          <td>{row.summary.Present}</td>
                          <td>{row.summary.Absent}</td>
                          <td>{row.summary.Late}</td>
                          <td>{row.summary["Not scanned"]}</td>
                        </tr>
                      ))}
                      {attendanceReportRows.length === 0 && (
                        <tr>
                          <td
                            colSpan={
                              attendanceReportDates.length + 6
                            }
                            className="empty-state"
                          >
                            No enrolled students found for this class.
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
          </>
        ) : (
          <div className="panel coming-soon">
            <h3>No class available</h3>
            <p>
              Add a class in Advisers & Classes before recording
              attendance.
            </p>
          </div>
        )}
      </div>
    );
  }


  function renderDashboard() {
    return (
      <>
        <div className="dashboard-welcome">
          <div>
            <span className="dashboard-eyebrow">PROJECT E-ATTEND</span>
            <h2>Good day, Administrator!</h2>
            <p>
              Manage learner information, monitor attendance, and access
              important school records through one organized platform.
            </p>
          </div>
          <button
            className="primary-button"
            onClick={() => setActivePage("Students")}
          >
            Manage Students
          </button>
        </div>

        <div className="stats-grid">
          <div className="stat-card">
            <div className="stat-top">
              Total Students
              <span className="stat-icon purple">♙</span>
            </div>
            <h2>{students.length}</h2>
            <small>Registered learner records</small>
          </div>

          <div className="stat-card">
            <div className="stat-top">
              Enrolled Students
              <span className="stat-icon green">✓</span>
            </div>
            <h2>{enrolledCount}</h2>
            <small>Currently enrolled</small>
          </div>

          <div className="stat-card">
            <div className="stat-top">
              Archived Students
              <span className="stat-icon orange">!</span>
            </div>
            <h2>{archivedCount}</h2>
            <small>Archived records</small>
          </div>

          <div className="stat-card">
            <div className="stat-top">
              School Year
              <span className="stat-icon blue">▦</span>
            </div>
            <h2 className="school-year-number">2026–2027</h2>
            <small>Current academic year</small>
          </div>
        </div>

        <div className="content-grid">
          <div className="panel">
            <h3>Quick Actions</h3>
            <p className="panel-subtitle">
              Frequently used functions
            </p>

            <div className="quick-actions">
              <button onClick={openAddModal}>
                <span>＋</span> Register a Student
              </button>

              <button
                onClick={() => setActivePage("QR Management")}
              >
                <span>▦</span> QR Code Management
              </button>

              <button onClick={() => setActivePage("Reports")}>
                <span>▤</span> View Reports
              </button>
            </div>
          </div>
        </div>
      </>
    );
  }
console.log("PROJECT E-ATTEND: APP COMPONENT LOADED");
    if (authLoading) {
    return <div className="login-loading">Checking login session...</div>;
  }

  if (!session) {
    return (
      <div className="login-page">
        <div className="login-card">
          <img
            src={`${import.meta.env.BASE_URL}images/spis-logo.png`}
            alt="SPIS Logo"
            className="school-logo"
          />

          <h2>PROJECT E-ATTEND</h2>
          <p>San Pascual Integrated School</p>
          <h3>Account Login</h3>

          <form onSubmit={handleLogin}>
            <label>Username or Email Address</label>
            <input
              type="email"
              value={email}
              onChange={(event) => setEmail(event.target.value)}
              placeholder="Enter your username or email"
              required
            />

            <label>Password</label>
            <input
              type="password"
              value={password}
              onChange={(event) => setPassword(event.target.value)}
              placeholder="Enter your password"
              required
            />

            {authError && (
              <p className="form-error">{authError}</p>
            )}

            <button
              type="submit"
              className="primary-button"
              disabled={loginLoading}
            >
              {loginLoading ? "Signing in..." : "Sign In"}
            </button>
          </form>
        </div>
      </div>
    );
  }

  if (isParentAccount) {
    return (
      <div className="app-container parent-app-container">
        <main className="main-content parent-main-content">
          <header className="topbar">
            <div className="topbar-right">
              <div className="profile">
                <div className="avatar">P</div>
                <div className="profile-info">
                  <strong>Parent Account</strong>
                  <small>Attendance Notifications</small>
                </div>
              </div>
              <button
                type="button"
                className="logout-button"
                onClick={handleLogout}
              >
                Log Out
              </button>
            </div>
          </header>
          <section className="page-content">
            {renderParentNotificationsPage()}
          </section>
        </main>
      </div>
    );
  }

  return (
    <div className="app-container">
      <aside className={`sidebar ${collapsed ? "collapsed" : ""}`}>
        <div className="brand">
          <img
            src={`${import.meta.env.BASE_URL}images/spis-logo.png`}
            alt="San Pascual Integrated School Logo"
            className="school-logo"
          />

          {!collapsed && (
            <div className="brand-text">
              <p>SAN PASCUAL INTEGRATED SCHOOL</p>
              <h2>PROJECT E-ATTEND</h2>
              <span>Student Attendance System</span>
            </div>
          )}
        </div>

        {!collapsed && <div className="menu-label">MAIN MENU</div>}

        <nav className="navigation">
          {menuItems.map((item) => (
            <button
              key={item.name}
              className={`nav-item ${
                activePage === item.name ? "active" : ""
              }`}
              onClick={() => setActivePage(item.name)}
              title={collapsed ? item.name : ""}
            >
              <span className="nav-icon">{item.icon}</span>
              {!collapsed && <span>{item.name}</span>}
            </button>
          ))}
        </nav>

        {!collapsed && (
          <div className="sidebar-footer">
            School Attendance System
            <small>SY 2026–2027</small>
          </div>
        )}
      </aside>

      <main className="main-content">
        <header className="topbar">
          <button
            className="menu-toggle"
            onClick={() => setCollapsed(!collapsed)}
            aria-label="Toggle sidebar"
          >
            ☰
          </button>

          <div className="topbar-right">
            <button
              className="notification-button"
              aria-label="Notifications"
            >
              <svg viewBox="0 0 24 24" aria-hidden="true">
                <path d="M18 8a6 6 0 0 0-12 0c0 7-3 7-3 9h18c0-2-3-2-3-9" />
                <path d="M10 21h4" />
              </svg>
            </button>

            <div className="profile">
              <div className="avatar">A</div>
              <div className="profile-info">
                <strong>Administrator</strong>
                <small>School Admin</small>
              </div>
            </div>

            <button
              type="button"
              className="logout-button"
              onClick={handleLogout}
            >
              <svg viewBox="0 0 24 24" aria-hidden="true">
                <path d="M10 5H5v14h5" />
                <path d="M14 8l4 4-4 4M18 12H9" />
              </svg>
              <span>Log Out</span>
            </button>
          </div>
        </header>

       
<section className="page-content">
  <div className="welcome-section">
    <div>
      <h1>{activePage}</h1>
      <p>
        Welcome back! Here's your school's attendance overview.
      </p>
    </div>

    <span className="school-year-badge">
      SCHOOL YEAR 2026–2027
    </span>
  </div>

  {successMessage && (
    <div className="success-toast">
      <span>✓</span>
      {successMessage}
      <button onClick={() => setSuccessMessage("")}>
        ×
      </button>
    </div>
  )}

  {studentsError && (
    <div className="form-error storage-error">
      {studentsError}
    </div>
  )}

  {teachersClassesError && (
    <div className="form-error storage-error">
      {teachersClassesError}
    </div>
  )}


{activePage === "Dashboard" ? (
  renderDashboard()
) : activePage === "Students" ? (
  renderStudentsPage()
) : activePage === "Advisers & Classes" ? (
  renderTeachersClassesPage()
) : activePage === "Attendance" ? (
  renderAttendancePage()
) : activePage === "QR Management" ? (
  renderQrManagementPage()
) : (
  <div className="panel coming-soon">
    <h3>{activePage}</h3>
    <p>
      This module will be developed in the next stages of
      PROJECT E-ATTEND.
    </p>
  </div>
)}

{renderImportModal()}


          <footer className="app-footer">
            PROJECT E-ATTEND | San Pascual Integrated School
            <br />
            <span>School Year 2026–2027</span>
          </footer>
        </section>
      </main>

      {showModal && (
        <div className="modal-overlay" onClick={closeModal}>
          <div
            className="student-modal"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="modal-header">
              <div>
                <h2>
                  {editingId ? "Edit Student Record" : "Register Student"}
                </h2>
                <p>
                  Enter the learner's information in the fields below.
                </p>
              </div>

              <button
                className="close-button"
                onClick={closeModal}
                aria-label="Close"
              >
                ×
              </button>
            </div>

            <form onSubmit={handleSubmit}>
              <div className="form-section-title">
                LEARNER INFORMATION
              </div>

              <div className="form-group">
                <label>LRN *</label>
                <input
                  name="lrn"
                  value={formData.lrn}
                  onChange={handleInputChange}
                  placeholder="Enter 12-digit LRN"
                  maxLength="12"
                  inputMode="numeric"
                  required
                />
              </div>

              <div className="form-grid">
                <div className="form-group">
                  <label>First Name *</label>
                  <input
                    name="firstName"
                    value={formData.firstName}
                    onChange={handleInputChange}
                    placeholder="First name"
                    required
                  />
                </div>

                <div className="form-group">
                  <label>Middle Name</label>
                  <input
                    name="middleName"
                    value={formData.middleName}
                    onChange={handleInputChange}
                    placeholder="Middle name"
                  />
                </div>

                <div className="form-group">
                  <label>Last Name *</label>
                  <input
                    name="lastName"
                    value={formData.lastName}
                    onChange={handleInputChange}
                    placeholder="Last name"
                    required
                  />
                </div>

                <div className="form-group">
                  <label>Grade Level *</label>
                  <select
                    name="grade"
                    value={formData.grade}
                    onChange={handleInputChange}
                    required
                  >
                    <option value="">Select grade</option>
                    {Array.from({ length: 10 }, (_, index) => (
                      <option key={index}>Grade {index + 1}</option>
                    ))}
                  </select>
                </div>

                <div className="form-group">
                  <label>Section *</label>
                  <input
                    name="section"
                    value={formData.section}
                    onChange={handleInputChange}
                    placeholder="Enter section"
                    required
                  />
                </div>

                <div className="form-group">
                  <label>School Year *</label>
                  <input
                    name="schoolYear"
                    value={formData.schoolYear}
                    onChange={handleInputChange}
                    required
                  />
                </div>

                <div className="form-group">
                  <label>Enrollment Status</label>
                  <select
                    name="status"
                    value={formData.status}
                    onChange={handleInputChange}
                  >
                    <option>Enrolled</option>
                    <option>Archived</option>
                  </select>
                </div>

                {formData.parentUsername && (
                  <div className="form-group">
                    <label>Parent Username</label>
                    <input
                      value={formData.parentUsername}
                      readOnly
                    />
                    <small>
                      This username is generated automatically for
                      the parent account.
                    </small>
                  </div>
                )}

                <div className="form-group">
                  <label>Student Photo</label>
                  <input
                    type="file"
                    accept="image/*"
                    onChange={handlePhotoChange}
                  />
                </div>
              </div>

              {formData.photo && (
                <div className="photo-preview">
                  <img src={formData.photo} alt="Student preview" />
                  <button
                    type="button"
                    className="secondary-button"
                    onClick={() =>
                      setFormData((previous) => ({
                        ...previous,
                        photo: "",
                      }))
                    }
                  >
                    Remove Photo
                  </button>
                </div>
              )}

              {formError && (
                <div className="form-error">{formError}</div>
              )}

              <div className="modal-actions">
                <button
                  type="button"
                  className="secondary-button"
                  onClick={closeModal}
                >
                  Cancel
                </button>

                <button type="submit" className="primary-button">
                  {editingId ? "Save Changes" : "Register Student"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {selectedStudent && (
        <div
          className="modal-overlay"
          onClick={() => setSelectedStudent(null)}
        >
          <div
            className="student-modal"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="modal-header">
              <div>
                <h2>Student Profile</h2>
                <p>View learner record details.</p>
              </div>
              <button
                className="close-button"
                onClick={() => setSelectedStudent(null)}
              >
                ×
              </button>
            </div>

            <div className="student-detail">
              <div className="detail-avatar">
                {selectedStudent.photo ? (
                  <img src={selectedStudent.photo} alt="Student" />
                ) : (
                  selectedStudent.firstName.charAt(0)
                )}
              </div>

              <h3>
                {selectedStudent.firstName}{" "}
                {selectedStudent.middleName}{" "}
                {selectedStudent.lastName}
              </h3>

              <span
                className={`status-badge ${selectedStudent.status.toLowerCase()}`}
              >
                {selectedStudent.status}
              </span>

              <div className="detail-grid">
                <div>
                  <small>LRN</small>
                  <strong>{selectedStudent.lrn}</strong>
                </div>
                <div>
                  <small>Grade Level</small>
                  <strong>{selectedStudent.grade}</strong>
                </div>
                <div>
                  <small>Section</small>
                  <strong>{selectedStudent.section}</strong>
                </div>
                <div>
                  <small>School Year</small>
                  <strong>{selectedStudent.schoolYear}</strong>
                </div>
              </div>

              <button
                className="primary-button"
                onClick={() => {
                  const student = selectedStudent;
                  setSelectedStudent(null);
                  openEditModal(student);
                }}
              >
                Edit Student Record
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

export default App;
