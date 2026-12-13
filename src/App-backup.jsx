
import { useState } from "react";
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
  },
];

const menuItems = [
  { name: "Dashboard", icon: "▦" },
  { name: "Students", icon: "♙" },
  { name: "Teachers & Classes", icon: "♧" },
  { name: "Attendance", icon: "▣" },
  { name: "QR Management", icon: "▦" },
  { name: "Reports", icon: "▤" },
  { name: "Notifications", icon: "♧" },
  { name: "Settings", icon: "⚙" },
];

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
};

function App() {
  const [collapsed, setCollapsed] = useState(false);
  const [activePage, setActivePage] = useState("Dashboard");

  const [students, setStudents] = useState(initialStudents);
  const [searchTerm, setSearchTerm] = useState("");
  const [gradeFilter, setGradeFilter] = useState("All Grades");
  const [statusFilter, setStatusFilter] = useState("All Status");

  const [showModal, setShowModal] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [formData, setFormData] = useState(emptyForm);
  const [formError, setFormError] = useState("");

  const [selectedStudent, setSelectedStudent] = useState(null);

  const enrolledCount = students.filter(
    (student) => student.status === "Enrolled"
  ).length;

  const archivedCount = students.filter(
    (student) => student.status === "Archived"
  ).length;

  const filteredStudents = students.filter((student) => {
    const fullName = `${student.firstName} ${student.middleName} ${student.lastName}`.toLowerCase();

    const matchesSearch =
      fullName.includes(searchTerm.toLowerCase()) ||
      student.lrn.includes(searchTerm.trim());

    const matchesGrade =
      gradeFilter === "All Grades" || student.grade === gradeFilter;

    const matchesStatus =
      statusFilter === "All Status" || student.status === statusFilter;

    return matchesSearch && matchesGrade && matchesStatus;
  });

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
      [name]: value,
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

  function handleSubmit(event) {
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

    if (editingId !== null) {
      setStudents((previous) =>
        previous.map((student) =>
          student.id === editingId
            ? { ...formData, id: editingId }
            : student
        )
      );
    } else {
      setStudents((previous) => [
        ...previous,
        {
          ...formData,
          id: Date.now(),
        },
      ]);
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
          </div>

          <button
            className="primary-button"
            onClick={openAddModal}
          >
            + Add Student
          </button>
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

  function renderDashboard() {
    return (
      <>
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
            <h3>Welcome to PROJECT E-ATTEND</h3>
            <p className="panel-subtitle">
              Your school's centralized student and attendance management
              system.
            </p>

            <div className="welcome-card">
              <h2>Good day, Administrator!</h2>
              <p>
                Manage learner information, monitor attendance, and
                access important school records through one organized
                platform.
              </p>

              <button
                className="primary-button"
                onClick={() => setActivePage("Students")}
              >
                Manage Students
              </button>
            </div>
          </div>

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

  return (
    <div className="app-container">
      <aside className={`sidebar ${collapsed ? "collapsed" : ""}`}>
        <div className="brand">
          <img
            src="/images/spis-logo.png"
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
              ♧
            </button>

            <div className="profile">
              <div className="avatar">A</div>
              <div className="profile-info">
                <strong>Administrator</strong>
                <small>School Admin</small>
              </div>
            </div>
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

          {activePage === "Dashboard" ? (
            renderDashboard()
          ) : activePage === "Students" ? (
            renderStudentsPage()
          ) : (
            <div className="panel coming-soon">
              <h3>{activePage}</h3>
              <p>
                This module will be developed in the next stages of
                PROJECT E-ATTEND.
              </p>
            </div>
          )}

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
