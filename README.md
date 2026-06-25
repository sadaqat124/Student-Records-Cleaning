# Student Records Data Cleaning Project

## Overview
Cleaned a messy student records dataset with 50 rows
using Microsoft Excel.

## Problems Found in Raw Data
- 2 duplicate entries
- Inconsistent name casing (ali hassan, SARA AHMED)
- Blank cells in Father Name and Contact columns
- Inconsistent contact formats (0300 123, 03001234)
- Inconsistent Status (pass, PASS, Pass)
- Extra space in header (marks )
- Percentage column had % symbol

## Solutions Applied
- Removed duplicates using Remove Duplicates tool
- Fixed name casing using PROPER() formula
- Filled blank cells with N/A
- Standardized contact format using Find & Replace
- Standardized Status column to Pass/Fail
- Fixed header name
- Removed % symbol using Find & Replace

## Tools Used
- Microsoft Excel
- PROPER() Formula
- Find and Replace
- Format as Table

## Files
- Student_Records_RAW.xlsx = Original messy data
- Student_Records_CLEAN.xlsx = Cleaned final data