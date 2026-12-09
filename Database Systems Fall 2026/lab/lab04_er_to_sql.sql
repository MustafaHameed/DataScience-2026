-- Database Systems Lab 04: Build an ER Diagram in MySQL
-- Prerequisite: Lab 01 created BSIT_DBMS.Students.

USE BSIT_DBMS;

-- 1. The Students table already exists from Lab 01 and Lab 02.
SELECT StudentID, StudentName, Semester, CGPA
FROM Students
ORDER BY StudentID;

-- 2. Create the COURSE entity.
CREATE TABLE IF NOT EXISTS Courses (
    CourseID    VARCHAR(10) PRIMARY KEY,
    CourseName  VARCHAR(60) NOT NULL,
    CreditHours INT NOT NULL,
    CHECK (CreditHours BETWEEN 1 AND 6)
);

-- 3. Resolve the STUDENT M:N COURSE relationship with a junction entity.
CREATE TABLE IF NOT EXISTS Enrollments (
    StudentID      INT NOT NULL,
    CourseID       VARCHAR(10) NOT NULL,
    EnrollmentDate DATE NOT NULL,
    PRIMARY KEY (StudentID, CourseID),
    CONSTRAINT fk_enrollment_student
        FOREIGN KEY (StudentID) REFERENCES Students(StudentID),
    CONSTRAINT fk_enrollment_course
        FOREIGN KEY (CourseID) REFERENCES Courses(CourseID)
);

-- 4. Add sample courses. The script can be run again safely.
INSERT INTO Courses (CourseID, CourseName, CreditHours)
VALUES
    ('CS101', 'Introduction to Computing', 3),
    ('CS103', 'Database Systems', 3),
    ('MATH101', 'Calculus I', 3)
AS new_courses
ON DUPLICATE KEY UPDATE
    CourseName = new_courses.CourseName,
    CreditHours = new_courses.CreditHours;

-- 5. Add sample enrollment relationships.
INSERT INTO Enrollments (StudentID, CourseID, EnrollmentDate)
VALUES
    (101, 'CS101', '2026-09-01'),
    (101, 'CS103', '2026-09-01'),
    (102, 'CS103', '2026-09-01'),
    (103, 'CS103', '2026-09-01'),
    (104, 'MATH101', '2026-09-01'),
    (105, 'CS101', '2026-09-01')
AS new_enrollments
ON DUPLICATE KEY UPDATE
    EnrollmentDate = new_enrollments.EnrollmentDate;

-- 6. Read data across the three related tables.
SELECT
    s.StudentID,
    s.StudentName,
    c.CourseID,
    c.CourseName,
    e.EnrollmentDate
FROM Students AS s
JOIN Enrollments AS e ON e.StudentID = s.StudentID
JOIN Courses AS c ON c.CourseID = e.CourseID
ORDER BY s.StudentID, c.CourseID;

-- 7. Inspect primary and foreign keys.
SHOW CREATE TABLE Courses;
SHOW CREATE TABLE Enrollments;
