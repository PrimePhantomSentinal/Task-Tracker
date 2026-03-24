
"""
Stage-1 Task Tracker (CLI).

This module provides a Command Line Interface (CLI) for tracking tasks.
It supports CRUD operations (Create, Read, Update, Delete), persists data 
using an Excel file via pandas, and provides summary statistics.

"""


from pathlib import Path 

# Third-party and standard-library imports.
import pandas as pd  # Used for reading/writing Excel files and data manipulation.
import numpy as np  # Used for Stage-2 analytics (array/count analysis).
from datetime import datetime  # Used for date validation and current date checks.

# ==============================================================================
# Configuration Constants 
# ==============================================================================

# Define the default Excel file path in the same directory as this script.
EXCEL_FILE = Path(__file__).with_name("task_tracker.xlsx")

# Define allowed values for task attributes to ensure data consistency.
PRIORITY_VALUES = {"High", "Medium", "Low"}
STATUS_VALUES = {"Pending", "Completed"}

# ==============================================================================
# Validation Functions
# ==============================================================================

def validate_date(date_text):
    
    try:
        # Attempt to parse the string according to the expected format.
        datetime.strptime(date_text, "%d-%m-%Y")
        return True 
    except ValueError:
        # If parsing fails, the format is incorrect.
        return False


def validate_priority(priority):
   
    # Normalize input by stripping whitespace and capitalizing first letter.
    clean = priority.strip().capitalize()
    return clean in PRIORITY_VALUES 


def validate_status(status):
    
    # Normalize input by stripping whitespace and capitalizing first letter.
    clean = status.strip().capitalize()
    return clean in STATUS_VALUES
    

def ask_until_valid(prompt, validator, transform=None, error_message="Invalid input"):
   
    while True:
        value = input(prompt).strip()
        
        # Apply transformation (e.g., capitalization) if provided.
        if transform is not None:
            value = transform(value)
        
        # Check if the value meets validation criteria.
        if validator(value):
            return value
         
        # Inform the user of the error and loop again.
        print(error_message)


# ==============================================================================
# Data Persistence (Excel)
# ==============================================================================

def load_from_excel(file_path=EXCEL_FILE):
    
    # Check if the file exists before attempting to read.
    if not file_path.exists():
        return {}
    
    try:
        # Read the Excel file into a pandas DataFrame.
        df = pd.read_excel(file_path)
    except Exception as e:
        print(f"Could not read '{file_path.name}': {e}")
        return {}

    # Handle potential column naming inconsistencies (e.g., 'id' vs 'task_id').
    if "id" in df.columns and "task_id" not in df.columns:
        df = df.rename(columns={"id": "task_id"})

    # Ensure all required columns are present in the file.
    required_cols = {"task_id", "title", "due_date", "priority", "status"}
    if not required_cols.issubset(df.columns):
        print("Excel columns are invalid. Starting with empty tasks.")
        return {}

    tasks = {}
    # Iterate over each row in the DataFrame to build the tasks dictionary.
    for _, row in df.iterrows():
        task_id = str(row["task_id"]).strip()
        
        # Skip rows with missing or NaN task IDs.
        if not task_id or task_id.lower() == "nan":
            continue

        tasks[task_id] = {
            "title": str(row["title"]).strip(),
            "due_date": str(row["due_date"]).strip(),
            # Normalize priority and status to ensure consistency (Capitalized).
            "priority": str(row["priority"]).strip().capitalize(),
            "status": str(row["status"]).strip().capitalize(),
        }

    return tasks
    

def save_to_excel(tasks, file_path=EXCEL_FILE):
    
    rows = []

    # Convert the dictionary structure into a list of row dictionaries.
    for task_id, details in tasks.items():
        row = {
            "task_id": task_id,
            "title": details["title"],
            "due_date": details["due_date"],
            "priority": details["priority"],
            "status": details["status"],
        }
        rows.append(row)

    # Create a DataFrame to leverage pandas' Excel writing capabilities.
    df = pd.DataFrame(
        rows,
        columns=["task_id", "title", "due_date", "priority", "status"],
    )
    # Write to Excel without including the pandas index column.
    df.to_excel(file_path, index=False) 


# ==============================================================================
# Stage-2 (Intermediate): OOP + Analytics
# ==============================================================================

def tasks_to_list(tasks):
    """
    Convert the task dictionary into a list of row-like dictionaries.

    This format is useful for:
    - list indexing/slicing
    - DataFrame creation
    - sorted/filtered output views

    Args:
        tasks (dict): In-memory task dictionary keyed by task_id.

    Returns:
        list[dict]: List where each item contains task_id + task fields.
    """
    return [{"task_id": task_id, **details} for task_id, details in tasks.items()]


class TaskManager:
    """
    Object-Oriented manager for Stage-2 operations.

    Responsibilities:
    - Hold the current task state (`self.tasks`)
    - Persist updates to Excel
    - Provide analytics and sorting/filtering helpers
    """

    def __init__(self, tasks=None, file_path=EXCEL_FILE):
        """
        Initialize TaskManager.

        Args:
            tasks (dict | None): Existing task dictionary. If None, loads from Excel.
            file_path (Path): Excel path used for persistence.
        """
        self.file_path = file_path
        self.tasks = tasks if tasks is not None else load_from_excel(file_path)

    def add_task_record(self, task_id, title, due_date, priority, status):
        """
        Add a task record using class-level API.

        Returns:
            tuple[bool, str]: (success_flag, message)
        """
        if task_id in self.tasks:
            return False, "Task ID already exists."
        self.tasks[task_id] = {
            "title": title,
            "due_date": due_date,
            "priority": priority,
            "status": status,
        }
        save_to_excel(self.tasks, self.file_path)
        return True, "Task added successfully."

    def update_task_record(self, task_id, updates):
        """
        Update an existing task using a dictionary of changed fields.

        Args:
            task_id (str): Existing task identifier.
            updates (dict): Fields to update (e.g., {"status": "Completed"}).

        Returns:
            tuple[bool, str]: (success_flag, message)
        """
        if task_id not in self.tasks:
            return False, "Task ID not found."
        self.tasks[task_id].update(updates)
        save_to_excel(self.tasks, self.file_path)
        return True, "Task updated successfully."

    def analyze_priorities_numpy(self):
        """
        Analyze priority distribution with NumPy.

        Uses:
            - np.array: build priority array
            - np.unique(..., return_counts=True): frequency distribution
            - np.where: detect max-frequency category indices

        Returns:
            tuple[dict, list]: ({priority: count}, [highest_workload_categories])
        """
        if not self.tasks:
            return {}, []

        priority_array = np.array([d["priority"] for d in self.tasks.values()])
        unique_priorities, counts = np.unique(priority_array, return_counts=True)

        distribution = {
            str(priority): int(count)
            for priority, count in zip(unique_priorities, counts)
        }

        max_count = counts.max()
        max_indices = np.where(counts == max_count)[0]
        highest_workload_categories = [str(unique_priorities[i]) for i in max_indices]
        return distribution, highest_workload_categories

    def identify_overdue_tasks(self):
        
        today = datetime.now().date()
        overdue = []
        for task_id, details in self.tasks.items():
            try:
                due_date_obj = datetime.strptime(details["due_date"], "%d-%m-%Y").date()
            except ValueError:
                continue
            if details["status"] == "Pending" and due_date_obj < today:
                overdue.append(task_id)
        return overdue

    def sort_tasks_by_priority_lambda(self):
        """
        Sort tasks by priority rank using a lambda key.

        Priority order:
            High -> Medium -> Low

        Returns:
            list[dict]: Sorted list of tasks.
        """
        priority_rank = {"High": 0, "Medium": 1, "Low": 2}
        sorted_items = sorted(
            self.tasks.items(),
            key=lambda item: priority_rank.get(item[1].get("priority", "Low"), 99),
        )
        return [{"task_id": task_id, **details} for task_id, details in sorted_items]

    def auto_categorize_tasks_lambda(self):
        """
        Auto-categorize tasks from priority using lambda.

        Mapping:
            High -> Critical
            Medium -> Planned
            Low -> Routine

        Returns:
            dict[str, str]: task_id -> category
        """ 
        categorizer = lambda p: "Critical" if p == "High" else ("Planned" if p == "Medium" else "Routine")
        return {
            task_id: categorizer(details.get("priority", "Low"))
            for task_id, details in self.tasks.items()
        } 

    def filter_tasks_dataframe(self, status=None, priority=None):
        """
        Reorganize and filter tasks using pandas DataFrame operations.

        Args:
            status (str | None): Optional status filter.
            priority (str | None): Optional priority filter.

        Returns:
            pd.DataFrame: Filtered task table.
        """
        df = pd.DataFrame(
            tasks_to_list(self.tasks),
            columns=["task_id", "title", "due_date", "priority", "status"],
        )
        if status:
            df = df[df["status"] == status]
        if priority:
            df = df[df["priority"] == priority]
        return df.reset_index(drop=True)


# ==============================================================================
# CRUD Operations (Create, Read, Update, Delete)
# ==============================================================================

def add_task(tasks):
    
    task_id = input("Enter task ID: ").strip()
    title = input("Enter task title: ").strip()

    # Validate that Task ID is not empty.
    if not task_id:
        print("Please enter a valid task_id to proceed.")
        return
    
    # Ensure Task ID is unique.
    if task_id in tasks:
        print("Please enter a different task_id, the task_id already exists.")
        return
    
    # Validate that Title is not empty.
    if not title:
        print("Please enter a valid title.")
        return

    # Use helper function to ensure date format is correct.
    due_date = ask_until_valid(
        "Enter due date (DD-MM-YYYY): ",
        validate_date,
        error_message="Invalid date format. Use DD-MM-YYYY.",
    )
    
    # Use helper function to ensure priority is valid.
    priority = ask_until_valid(
        "Enter priority (High/Medium/Low): ",
        validate_priority,
        transform=lambda x: x.capitalize(),
        error_message="Invalid priority. Use High, Medium, or Low.",
    )

    # Use helper function to ensure status is valid.
    status = ask_until_valid(
        "Enter status (Pending/Completed): ",
        validate_status,
        transform=lambda x: x.capitalize(),
        error_message="Invalid status. Use Pending or Completed.",
    )

    # Add the new task to the dictionary.
    tasks[task_id] = {
        "title": title,
        "due_date": due_date,
        "priority": priority,
        "status": status,
    }
    
    # Save changes to Excel immediately.
    save_to_excel(tasks)
    print("Task added successfully.")


def view_all_tasks(tasks):
    
    if not tasks:
        print("No tasks found.")
        return

    # Use list conversion + slicing/indexing to satisfy Stage-1 retrieval objective.
    all_tasks = tasks_to_list(tasks)[:]
    for index in range(len(all_tasks)):
        task = all_tasks[index]
        print(
            f"ID: {task['task_id']} | "
            f"Title: {task['title']} | "
            f"Due: {task['due_date']} | "
            f"Priority: {task['priority']} | "
            f"Status: {task['status']}"
        )


def view_task_by_id(tasks):
    
    task_id_required = input("Enter task ID: ").strip()

    if not task_id_required:
        print("Please enter a valid task_id to retrieve the information.")
        return

    # Retrieve individual task via list filtering + indexing.
    matching_tasks = [task for task in tasks_to_list(tasks) if task["task_id"] == task_id_required]
    if matching_tasks:
        details = matching_tasks[0]
        print(
            f"ID: {task_id_required} | "
            f"Title: {details['title']} | "
            f"Due: {details['due_date']} | "
            f"Priority: {details['priority']} | "
            f"Status: {details['status']}"
        )
    else:
        print("Task ID not found. Please enter a valid task_id.")


def update_task(tasks):
    
    task_id_required = input("Enter task ID to update: ").strip()
    
    if not task_id_required:
        print("Please enter a valid task_id.")
        return
    
    if task_id_required not in tasks:
        print("Task ID not found.")
        return

    # Show current details before updating.
    details_to_be_updated = tasks[task_id_required]
    print(
        f"ID: {task_id_required} | "
        f"Title: {details_to_be_updated['title']} | "
        f"Due: {details_to_be_updated['due_date']} | "
        f"Priority: {details_to_be_updated['priority']} | "
        f"Status: {details_to_be_updated['status']}"
    )

    # Display update menu options.
    print("\nUpdate Menu")
    print("1. Update Title")
    print("2. Update Due Date")
    print("3. Update Priority")
    print("4. Update Status")
    print("5. Update All Fields")
    print("6. Cancel")

    update_choice = input("Choose an option (1-6): ").strip()

    if update_choice == "1":
        new_title = input("Enter new title: ").strip()
        if not new_title:
            print("Title cannot be empty.")
            return
        details_to_be_updated["title"] = new_title

    elif update_choice == "2":
        new_due_date = ask_until_valid(
            "Enter new due date (DD-MM-YYYY): ",
            validate_date,
            error_message="Invalid date format. Use DD-MM-YYYY.",
        )
        details_to_be_updated["due_date"] = new_due_date

    elif update_choice == "3":
        new_priority = ask_until_valid(
            "Enter new priority (High/Medium/Low): ",
            validate_priority,
            transform=lambda x: x.capitalize(),
            error_message="Invalid priority. Use High, Medium, or Low.",
        )
        details_to_be_updated["priority"] = new_priority

    elif update_choice == "4":
        new_status = ask_until_valid(
            "Enter new status (Pending/Completed): ",
            validate_status,
            transform=lambda x: x.capitalize(),
            error_message="Invalid status. Use Pending or Completed.",
        )
        details_to_be_updated["status"] = new_status

    elif update_choice == "5":
        # Update all fields sequentially with validation.
        new_title = input("Enter new title: ").strip()
        if not new_title:
            print("Title cannot be empty.")
            return

        new_due_date = ask_until_valid(
            "Enter new due date (DD-MM-YYYY): ",
            validate_date,
            error_message="Invalid date format. Use DD-MM-YYYY.",
        )
        new_priority = ask_until_valid(
            "Enter new priority (High/Medium/Low): ",
            validate_priority,
            transform=lambda x: x.capitalize(),
            error_message="Invalid priority. Use High, Medium, or Low.",
        )
        new_status = ask_until_valid(
            "Enter new status (Pending/Completed): ",
            validate_status,
            transform=lambda x: x.capitalize(),
            error_message="Invalid status. Use Pending or Completed.",
        )

        details_to_be_updated["title"] = new_title
        details_to_be_updated["due_date"] = new_due_date
        details_to_be_updated["priority"] = new_priority
        details_to_be_updated["status"] = new_status

    elif update_choice == "6":
        print("Update cancelled.")
        return

    else:
        print("Invalid option. Choose a number from 1 to 6.")
        return

    # Save changes to Excel after successful update.
    save_to_excel(tasks)
    print("Task updated successfully.")


def delete_task(tasks):
    
    
    task_id_to_delete = input("Enter the task_id of the task you want to delete: ").strip()
    
    if not task_id_to_delete:
        print("Please enter a valid task_id.")
        return
    
    if task_id_to_delete not in tasks:
        print("Task ID not found.")
        return
    
    # Remove the task from the dictionary.
    tasks.pop(task_id_to_delete, None)
    
    # Persist changes to Excel.
    save_to_excel(tasks)
    print("Task deleted successfully.")
    


def delete_all_tasks(tasks):
    
    delete_choice = input("Do you want to delete all the tasks? \n Please press 1 (Yes) or 0 (No): ").strip()
    
    if delete_choice == "1":
        # Clear all items from the dictionary.
        tasks.clear()
        save_to_excel(tasks)
        print("All tasks have been deleted.")
    elif delete_choice == "0":
        print("Cancelled. Return to main menu.")
        return
    else:
        print("Invalid choice.")


# ==============================================================================
# Reporting & Summary
# ==============================================================================

def view_summary(tasks):
    
    if not tasks:
        print("No tasks found.")
        return

    rows = []
    today = datetime.now().date()
    overdue_pending = 0

    # Prepare data for DataFrame and calculate overdue stats.
    for task_id, details in tasks.items():
        rows.append({
            "task_id": task_id,
            "title": details["title"],
            "due_date": details["due_date"],
            "priority": details["priority"],
            "status": details["status"],
        })

        # Check for overdue pending tasks.
        try:
            due_date_obj = datetime.strptime(details["due_date"], "%d-%m-%Y").date()
            if details["status"] == "Pending" and due_date_obj < today:
                overdue_pending += 1
        except ValueError:
            # Ignore malformed dates while keeping summary usable.
            pass

    # Create DataFrame for formatted printing.
    df = pd.DataFrame(rows, columns=["task_id", "title", "due_date", "priority", "status"])
    
    # Calculate aggregate statistics using pandas boolean indexing.
    total_tasks = len(df)
    pending_tasks = int((df["status"] == "Pending").sum())
    completed_tasks = int((df["status"] == "Completed").sum())
    high_priority = int((df["priority"] == "High").sum())
    medium_priority = int((df["priority"] == "Medium").sum())
    low_priority = int((df["priority"] == "Low").sum())

    # Display the full task table.
    print("\nTask Data")
    print(df.to_string(index=False))

    # Display the summary statistics.
    print("\nTask Summary")
    print(f"Total tasks     : {total_tasks}")
    print(f"Pending tasks   : {pending_tasks}")
    print(f"Completed tasks : {completed_tasks}")
    print(f"High priority   : {high_priority}")
    print(f"Medium priority : {medium_priority}")
    print(f"Low priority    : {low_priority}")
    print(f"Overdue pending : {overdue_pending}")


def stage_2_menu(tasks):
    """
    Display and handle the Stage-2 analytics menu.

    Menu options:
        A -> NumPy priority analysis
        B -> Overdue task detection
        C -> Lambda-based sorting
        D -> Lambda-based auto-categorization
        E -> DataFrame filtering
        F -> Exit Stage-2 menu
    """
    manager = TaskManager(tasks=tasks, file_path=EXCEL_FILE)

    while True:
        print("\nTask Tracker - Stage 2 (Intermediate)")
        print("A. View Tasks by Priority (NumPy)")
        print("B. Identify Overdue Tasks")
        print("C. Sort Tasks by Priority (Lambda)")
        print("D. Auto-categorize Tasks (Lambda)")
        print("E. Filter Tasks (Pandas DataFrame)")
        print("F. Exit Stage-2 Menu")

        choice = input("Choose an option (A-F): ").strip().upper()

        if choice == "A":
            distribution, highest = manager.analyze_priorities_numpy()
            if not distribution:
                print("No tasks available for analysis.")
                continue

            print("\nTasks by Priority:")
            for priority in ("High", "Medium", "Low"):
                print(f"{priority}: {distribution.get(priority, 0)} task(s)")
            print(f"Highest workload category: {', '.join(highest)}")

        elif choice == "B":
            overdue_ids = manager.identify_overdue_tasks()
            print(f"Overdue Tasks Identified: {overdue_ids if overdue_ids else 'None'}")

        elif choice == "C":
            sorted_tasks = manager.sort_tasks_by_priority_lambda()
            if not sorted_tasks:
                print("No tasks available.")
                continue
            print("\nTasks Sorted by Priority:")
            for task in sorted_tasks:
                print(
                    f"ID: {task['task_id']} | Title: {task['title']} | "
                    f"Priority: {task['priority']} | Status: {task['status']}"
                )

        elif choice == "D":
            categories = manager.auto_categorize_tasks_lambda()
            if not categories:
                print("No tasks available.")
                continue
            print("\nAuto-categorized Tasks:")
            for task_id, category in categories.items():
                print(f"{task_id}: {category}")

        elif choice == "E":
            status_filter = input("Filter by status (Pending/Completed or Enter to skip): ").strip().capitalize()
            priority_filter = input("Filter by priority (High/Medium/Low or Enter to skip): ").strip().capitalize()

            if status_filter and status_filter not in STATUS_VALUES:
                print("Invalid status filter.")
                continue
            if priority_filter and priority_filter not in PRIORITY_VALUES:
                print("Invalid priority filter.")
                continue

            filtered_df = manager.filter_tasks_dataframe(
                status=status_filter or None,
                priority=priority_filter or None,
            )
            if filtered_df.empty:
                print("No tasks match the selected filters.")
            else:
                print("\nFiltered Tasks:")
                print(filtered_df.to_string(index=False))

        elif choice == "F":
            print("Exiting Stage-2 menu.")
            return

        else:
            print("Invalid option. Choose A to F.")


# ==============================================================================
# Main Application Loop
# ==============================================================================

def show_menu():
    """Display the main Stage-1 menu options."""
    print("\nTask Tracker - Stage 1")
    print("1. Add Task")
    print("2. View All Tasks")
    print("3. View Task by ID")
    print("4. Update Task")
    print("5. Delete Task")
    print("6. View Summary")
    print("7. Delete All Tasks")
    print("8. Exit")
    print("9. Stage-2 Analytics Menu")


def main():
    """Application entry point and menu loop."""
    # Load existing data from Excel at startup.
    tasks = load_from_excel()
    print(f"Loaded {len(tasks)} task(s) from '{EXCEL_FILE.name}'.")

    # Main infinite loop to keep the CLI running until user exits.
    while True:
        show_menu()
        choice = input("Choose an option (1-9): ").strip()

        if choice == "1": 
            add_task(tasks)
        elif choice == "2":
            view_all_tasks(tasks)
        elif choice == "3":
            view_task_by_id(tasks)
        elif choice == "4":
            update_task(tasks)
        elif choice == "5":
            delete_task(tasks)
        elif choice == "6":
            view_summary(tasks)
        elif choice == "7":
            delete_all_tasks(tasks)
        elif choice == "8":
            print("Goodbye.")
            break
        elif choice == "9":
            stage_2_menu(tasks)
        else:
            print("Invalid option. Choose a number from 1 to 9.")


if __name__ == "__main__":
    main()
