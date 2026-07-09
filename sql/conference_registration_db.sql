-- ========================================
-- Conference Registration Monitoring System
-- ========================================

-- Create Database
CREATE DATABASE conference_db;
USE conference_db;

-- ========================================
-- Table 1: participant
-- Stores information about conference participants/employees
-- ========================================
CREATE TABLE participant (
    empID INT PRIMARY KEY AUTO_INCREMENT,
    fname VARCHAR(100) NOT NULL,
    mi VARCHAR(5),
    lname VARCHAR(100) NOT NULL,
    email VARCHAR(150) UNIQUE NOT NULL,
    age INT,
    address VARCHAR(255),
    office VARCHAR(100),
    gender VARCHAR(10)
);

-- ========================================
-- Table 2: conference
-- Stores information about conferences
-- ========================================
CREATE TABLE conference (
    confID INT PRIMARY KEY AUTO_INCREMENT,
    title VARCHAR(200) NOT NULL,
    venue VARCHAR(255) NOT NULL,
    no_of_attendees INT DEFAULT 0
);

-- ========================================
-- Table 3: attends (Relationship Table)
-- Stores attendance records linking participants to conferences
-- ========================================
CREATE TABLE attends (
    attendanceID INT PRIMARY KEY AUTO_INCREMENT,
    empID INT,
    confID INT,
    fees_paid DECIMAL(10,2),
    date DATE,
    conf_title VARCHAR(200),
    participant_name VARCHAR(200),
    FOREIGN KEY (empID) REFERENCES participant(empID) ON DELETE CASCADE,
    FOREIGN KEY (confID) REFERENCES conference(confID) ON DELETE CASCADE
);

-- ========================================
-- Sample Data for Testing
-- ========================================

-- Insert Sample Participants
INSERT INTO participant (fname, mi, lname, email, age, address, office, gender) VALUES
('John', 'A', 'Doe', 'john.doe@email.com', 30, '123 Main St, Metro Manila', 'IT Department', 'Male'),
('Jane', 'B', 'Smith', 'jane.smith@email.com', 28, '456 Oak Ave, Quezon City', 'HR Department', 'Female'),
('Mike', 'C', 'Johnson', 'mike.j@email.com', 35, '789 Pine Rd, Makati', 'Finance Department', 'Male'),
('Sarah', 'D', 'Williams', 'sarah.w@email.com', 32, '321 Elm St, Pasig', 'Marketing Department', 'Female'),
('Robert', 'E', 'Brown', 'robert.b@email.com', 29, '654 Maple Dr, Taguig', 'Operations Department', 'Male');

-- Insert Sample Conferences
INSERT INTO conference (title, venue, no_of_attendees) VALUES
('Tech Summit 2025', 'Grand Hotel Convention Center', 150),
('Leadership Workshop', 'Business Hub Conference Room', 50),
('Innovation Forum', 'City Conference Hall', 200),
('Digital Transformation Seminar', 'SMX Convention Center', 300),
('Project Management Training', 'Marriott Hotel Ballroom', 75);

-- Insert Sample Attendance Records
INSERT INTO attends (empID, confID, fees_paid, date, conf_title, participant_name) VALUES
(1, 1, 500.00, '2025-11-15', 'Tech Summit 2025', 'John A Doe'),
(2, 2, 300.00, '2025-12-01', 'Leadership Workshop', 'Jane B Smith'),
(1, 3, 750.00, '2025-12-20', 'Innovation Forum', 'John A Doe'),
(3, 1, 500.00, '2025-11-15', 'Tech Summit 2025', 'Mike C Johnson'),
(4, 4, 1000.00, '2026-01-10', 'Digital Transformation Seminar', 'Sarah D Williams'),
(5, 5, 400.00, '2026-02-05', 'Project Management Training', 'Robert E Brown');

SELECT 'Participants Table' AS Table_Name, COUNT(*) AS Record_Count FROM participant
UNION ALL
SELECT 'Conferences Table', COUNT(*) FROM conference
UNION ALL
SELECT 'Attendance Records', COUNT(*) FROM attends;



