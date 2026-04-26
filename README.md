# Exam Seating Planner

A desktop app for school IT officers to automatically generate exam seating plans.

## Features
- Import student database from Excel (.xlsx)
- Add exam rooms with custom capacity and layout
- Automatically assigns students following rules:
  - No same grade side-by-side or front/back
  - Max ±1 grade difference per room
- Exports a printable PDF seating plan

## Requirements
- Python 3.x
- openpyxl
- reportlab

## Installation
```bash
pip install openpyxl reportlab
python seating_app.py
```

## Usage
1. Upload your student Excel file (columns: StudentID, Name, Grade)
2. Add rooms with code, capacity and seats per row
3. Click Generate — PDF opens automatically