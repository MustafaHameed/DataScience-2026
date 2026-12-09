CREATE DATABASE IF NOT EXISTS BSIT_DBMS;
USE BSIT_DBMS;
CREATE TABLE Students (
StudentID INT PRIMARY KEY,
StudentName VARCHAR(50) NOT NULL,
Semester INT,
CGPA DECIMAL(3,2)
);
INSERT INTO Students (StudentID, StudentName, Semester, CGPA)
VALUES
(101, 'Ali', 3, 3.45),
(102, 'Ahmed', 3, 3.70),
(103, 'Ayesha', 3, 3.85),
(104, 'Fatima', 3, 3.90),
(105, 'Usman', 3, 3.25);
SELECT StudentID, StudentName, Semester, CGPA
FROM Students
ORDER BY StudentID;