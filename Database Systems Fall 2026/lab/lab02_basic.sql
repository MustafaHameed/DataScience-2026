-- Database Systems Lab 02: Basic SQL Operations
-- Prerequisite: Run lab01_setup.sql first.

USE BSIT_DBMS;

-- 1. View all students
SELECT StudentID, StudentName, Semester, CGPA
FROM Students
ORDER BY StudentID;

-- 2. Filter rows
SELECT StudentID, StudentName, CGPA
FROM Students
WHERE Semester = 3 AND CGPA >= 3.70;

-- 3. Sort by CGPA from highest to lowest
SELECT StudentID, StudentName, CGPA
FROM Students
ORDER BY CGPA DESC;

-- 4. Add a temporary student for this lab
-- This cleanup makes the exercise safe to run again.
DELETE FROM Students
WHERE StudentID = 106;

INSERT INTO Students (StudentID, StudentName, Semester, CGPA)
VALUES (106, 'Sana', 4, 3.60);

SELECT StudentID, StudentName, Semester, CGPA
FROM Students
WHERE StudentID = 106;

-- 5. Update the temporary student
UPDATE Students
SET CGPA = 3.75
WHERE StudentID = 106;

SELECT StudentID, StudentName, Semester, CGPA
FROM Students
WHERE StudentID = 106;

-- 6. Delete the temporary student
DELETE FROM Students
WHERE StudentID = 106;

-- Final check: the original five students should remain.
SELECT StudentID, StudentName, Semester, CGPA
FROM Students
ORDER BY StudentID;

SELECT COUNT(*) AS TotalStudents
FROM Students;
