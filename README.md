# Task Tracker (CLI) - Python Capstone Project

A menu-driven Task Tracker built in Python with Excel persistence, validation, CRUD operations, and Stage-2 analytics.

## Features

### Stage-1 (Beginner)
- Menu-driven CLI (`while` + `if/elif/else`)
- Add task with:
  - `task_id`
  - `title`
  - `due_date` (`DD-MM-YYYY`)
  - `priority` (`High/Medium/Low`)
  - `status` (`Pending/Completed`)
- Duplicate `task_id` prevention
- View all tasks and single task by ID
- Update existing tasks
- Delete one task or all tasks
- Summary report:
  - total, pending, completed
  - priority-wise counts
  - overdue pending count
- Save/load tasks from Excel

### Stage-2 (Intermediate)
- `TaskManager` class (OOP)
- NumPy analytics:
  - `np.array`
  - `np.unique`
  - `np.where`
- Lambda-based sorting and auto-categorization
- Pandas-based filtering in analytics menu

## Project Files

- `My_Task_Tracker.py` - Main application script
- `task_tracker.xlsx` - Data storage file (created/updated automatically)
- `My_Task_Tracker_Section_Wise_Explanation.ipynb` - Section-wise code walkthrough notebook
- `Project Topic 03.docx` - Original assignment/problem statement

## Requirements

- Python 3.10+
- `pandas`
- `numpy`
- `openpyxl` (used by pandas for `.xlsx`)

Install dependencies:

```bash
pip install pandas numpy openpyxl
```

## How to Run

From the project folder:

```bash
python3 My_Task_Tracker.py
```

## Main Menu

1. Add Task  
2. View All Tasks  
3. View Task by ID  
4. Update Task  
5. Delete Task  
6. View Summary  
7. Delete All Tasks  
8. Exit  
9. Stage-2 Analytics Menu

## Stage-2 Analytics Menu

A. View Tasks by Priority (NumPy)  
B. Identify Overdue Tasks  
C. Sort Tasks by Priority (Lambda)  
D. Auto-categorize Tasks (Lambda)  
E. Filter Tasks (Pandas DataFrame)  
F. Exit Stage-2 Menu

## Data Model

Tasks are stored in-memory as a nested dictionary:

```python
{
    "T001": {
        "title": "Submit Assignment",
        "due_date": "10-03-2026",
        "priority": "High",
        "status": "Pending"
    }
}
```

## Notes

- Date format must be `DD-MM-YYYY`.
- Priority must be `High`, `Medium`, or `Low`.
- Status must be `Pending` or `Completed`.
- All changes are persisted to `task_tracker.xlsx`.
