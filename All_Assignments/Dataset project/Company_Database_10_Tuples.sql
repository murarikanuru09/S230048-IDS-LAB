-- COMPANY DATABASE LAB DATA
-- Five relations used by the uploaded PDF: EMPLOYEE, DEPARTMENT, PROJECT, DEPENDENT, WORKSON
DROP DATABASE IF EXISTS company;
CREATE DATABASE company;
USE company;

CREATE TABLE department(
  Dnum INT PRIMARY KEY,
  Dname VARCHAR(50),
  manager_ssn VARCHAR(20)
);

CREATE TABLE employee(
  Fname VARCHAR(30), Lname VARCHAR(30), ssn VARCHAR(20) PRIMARY KEY,
  Age INT, starting_date DATE, Gender CHAR(1), salary DECIMAL(10,2),
  phoneno VARCHAR(20), address VARCHAR(100), designation VARCHAR(40),
  Dnum INT, sssn VARCHAR(20)
);

CREATE TABLE project(
  Pid INT PRIMARY KEY, Pname VARCHAR(80), Plocation VARCHAR(50), Dnum INT
);

CREATE TABLE dependent(
  dep_id INT PRIMARY KEY, essn VARCHAR(20), Dep_name VARCHAR(50)
);

CREATE TABLE workson(
  wssn VARCHAR(20), wPid INT, hours DECIMAL(6,2)
);

INSERT INTO department VALUES
(101,'research','S1001'),(102,'computer science','S1002'),
(103,'hr','S1003'),(104,'finance','S1004');

INSERT INTO employee VALUES
('John','Abraham','S1001',35,'2019-01-10','M',95000,'9000000001','Hyderabad','Manager',101,NULL),
('David','Krishna','S1002',30,'2020-02-15','M',85000,'9000000002','Hyderabad','Manager',102,NULL),
('Priya','Reddy','S1003',29,'2021-03-20','F',60000,'9000000003','Vijayawada','Manager',103,NULL),
('Daniel','Abraham','S1004',32,'2018-04-25','M',72000,'9000000004','Hyderabad','Manager',104,NULL),
('Sneha','Krishna','S1005',27,'2022-05-12','F',45000,'9000000005','Guntur','Developer',101,'S1001'),
('Arun','Patel','S1006',26,'2022-06-18','M',40000,'9000000006','Hyderabad','Developer',102,'S1002'),
('Divya','Martin','S1007',31,'2020-07-22','F',52000,'9000000007','Warangal','Analyst',102,'S1002'),
('Kiran','Singh','S1008',24,'2023-08-30','M',38000,'9000000008','Guntur','Developer',103,'S1003'),
('Suresh','Abraham','S1009',38,'2017-09-14','M',110000,'9000000009','Hyderabad','Architect',101,'S1001'),
('Lakshmi','Nair','S1010',29,'2021-10-05','F',48000,'9000000010','Nellore','Tester',104,'S1004');

INSERT INTO project VALUES
(111,'AI Research','Hyderabad',101),(114,'Crop Detection','Hyderabad',102),
(116,'Payroll System','Vijayawada',103),(121,'Banking App','Hyderabad',104),
(122,'HR Portal','Guntur',103),(123,'Data Lake','Hyderabad',101),
(124,'Mobile App','Nellore',102),(125,'Finance Analytics','Hyderabad',104),
(126,'Security Audit','Warangal',104),(127,'Cloud Migration','Guntur',102);

INSERT INTO dependent VALUES
(1,'S1001','Ravi'),(2,'S1002','Anu'),(3,'S1002','Kiran'),(4,'S1004','Meena'),
(5,'S1005','Rahul'),(6,'S1009','Asha'),(7,'S1009','Vijay'),(8,'S1003','Neha'),
(9,'S1007','Ishaan'),(10,'S1010','Pooja');

INSERT INTO workson VALUES
('S1001',111,20),('S1001',123,15),('S1002',114,30),('S1002',124,20),
('S1003',116,25),('S1004',121,18),('S1005',111,10),('S1006',114,12),
('S1007',124,16),('S1008',122,20);
