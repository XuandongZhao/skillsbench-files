#!/usr/bin/env python3
"""
Generate large synthetic employee data for the pdf-excel-diff task.

Creates:
1. original_employees.xlsx - The original complete dataset (10,000+ rows)
2. employees_current.xlsx - Modified version with deleted rows and changed values

Uses short field names to avoid PDF text wrapping issues.
"""

import json
import os
import random

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# Set random seed for reproducibility
random.seed(42)
np.random.seed(42)

# Shorter first names (max 8 chars)
FIRST_NAMES = [
    "James",
    "Mary",
    "John",
    "Pat",
    "Robert",
    "Jen",
    "Mike",
    "Linda",
    "William",
    "Liz",
    "David",
    "Barb",
    "Richard",
    "Susan",
    "Joe",
    "Jess",
    "Tom",
    "Sarah",
    "Charles",
    "Karen",
    "Chris",
    "Nancy",
    "Dan",
    "Lisa",
    "Matt",
    "Betty",
    "Tony",
    "Meg",
    "Mark",
    "Sandra",
    "Don",
    "Ashley",
    "Steve",
    "Kim",
    "Paul",
    "Emily",
    "Andrew",
    "Donna",
    "Josh",
    "Amy",
    "Ken",
    "Dorothy",
    "Kevin",
    "Carol",
    "Brian",
    "Amanda",
    "George",
    "Mel",
    "Tim",
    "Deborah",
    "Ron",
    "Steph",
    "Ed",
    "Rebecca",
    "Jason",
    "Sharon",
    "Jeff",
    "Laura",
    "Ryan",
    "Cindy",
    "Jacob",
    "Kate",
    "Gary",
    "Angie",
    "Nick",
    "Angela",
    "Eric",
    "Anna",
    "Jon",
    "Brenda",
    "Larry",
    "Pam",
    "Justin",
    "Emma",
    "Scott",
    "Nicole",
    "Ben",
    "Helen",
    "Sam",
    "Kay",
]

# Shorter last names (max 8 chars)
LAST_NAMES = [
    "Smith",
    "Johnson",
    "Williams",
    "Brown",
    "Jones",
    "Garcia",
    "Miller",
    "Davis",
    "Martin",
    "Lee",
    "Perez",
    "Thompson",
    "White",
    "Harris",
    "Clark",
    "Lewis",
    "Robinson",
    "Walker",
    "Young",
    "Allen",
    "King",
    "Wright",
    "Scott",
    "Torres",
    "Hill",
    "Green",
    "Adams",
    "Nelson",
    "Baker",
    "Hall",
    "Rivera",
    "Campbell",
    "Mitchell",
    "Carter",
    "Roberts",
    "Gomez",
    "Phillips",
    "Evans",
    "Turner",
    "Diaz",
    "Parker",
    "Cruz",
    "Edwards",
    "Collins",
    "Stewart",
    "Morris",
    "Murphy",
    "Cook",
    "Rogers",
    "Morgan",
    "Cooper",
    "Peterson",
    "Bailey",
    "Reed",
    "Kelly",
    "Howard",
    "Kim",
    "Cox",
    "Ward",
    "Watson",
    "Brooks",
    "Wood",
    "James",
    "Bennett",
    "Gray",
    "Ruiz",
    "Hughes",
    "Price",
    "Sanders",
    "Patel",
    "Myers",
    "Long",
]

# Short department names (max 10 chars)
DEPARTMENTS = ["Eng", "Sales", "Marketing", "Finance", "HR", "Ops", "Support", "Research", "Legal", "IT", "Product", "QA"]

# Short position names (max 12 chars)
POSITIONS = {
    "Eng": ["Engineer", "Sr Dev", "Tech Lead", "DevOps", "QA Eng", "Architect"],
    "Sales": ["Sales Rep", "Account Mgr", "Sales Dir", "BizDev Rep"],
    "Marketing": ["Mktg Analyst", "Content Mgr", "SEO Spec", "Brand Mgr"],
    "Finance": ["Accountant", "Fin Analyst", "Controller", "Auditor"],
    "HR": ["HR Spec", "Recruiter", "HR Manager", "Trainer"],
    "Ops": ["Ops Analyst", "Proj Mgr", "Process Eng", "Logistics"],
    "Support": ["Support", "Tech Supp", "CS Manager", "Help Desk"],
    "Research": ["Scientist", "Lab Tech", "Res Dir", "Analyst"],
    "Legal": ["Counsel", "Paralegal", "Contract Mgr", "Compliance"],
    "IT": ["Sys Admin", "Net Eng", "IT Manager", "DBA", "Cloud Eng"],
    "Product": ["Prod Mgr", "Prod Owner", "UX Design", "Tech Writer"],
    "QA": ["QA Lead", "Test Eng", "QA Manager", "Auto Eng"],
}

# Short locations (max 10 chars)
LOCATIONS = [
    "NYC",
    "SF",
    "LA",
    "Chicago",
    "Houston",
    "Phoenix",
    "Seattle",
    "Denver",
    "Boston",
    "Austin",
    "Atlanta",
    "Miami",
    "Dallas",
    "Portland",
    "San Diego",
    "Philly",
    "Remote",
]


def generate_employee_data(num_employees=10500):
    """Generate realistic employee data with short field values."""
    employees = []

    for i in range(1, num_employees + 1):
        first = random.choice(FIRST_NAMES)
        last = random.choice(LAST_NAMES)
        dept = random.choice(DEPARTMENTS)
        pos = random.choice(POSITIONS[dept])

        # Salary varies by department
        base_salary = random.randint(50, 180) * 1000
        years = random.randint(0, 20)
        location = random.choice(LOCATIONS)

        # Performance score
        perf_score = round(random.uniform(2.5, 5.0), 1)

        employees.append(
            {
                "ID": f"EMP{i:05d}",
                "First": first,
                "Last": last,
                "Dept": dept,
                "Position": pos,
                "Salary": base_salary,
                "Years": years,
                "Location": location,
                "Score": perf_score,
            }
        )

    return pd.DataFrame(employees)


def create_styled_excel(df, filename):
    """Create a well-formatted Excel file from dataframe."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Employees"

    # Define styles
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_alignment = Alignment(horizontal="center", vertical="center")

    thin_border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))

    # Write headers
    for col_idx, column in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=column)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    # Write data
    for row_idx, row in enumerate(df.itertuples(index=False), 2):
        for col_idx, value in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            if col_idx == 6:  # Salary column
                cell.number_format = "#,##0"

    # Set column widths - keep them wide enough to prevent wrapping
    column_widths = {
        "A": 12,  # ID
        "B": 10,  # First
        "C": 10,  # Last
        "D": 12,  # Dept
        "E": 14,  # Position
        "F": 10,  # Salary
        "G": 8,  # Years
        "H": 12,  # Location
        "I": 8,  # Score
    }

    for col, width in column_widths.items():
        ws.column_dimensions[col].width = width

    wb.save(filename)
    return wb


def modify_data(df):
    """
    Modify the dataframe by:
    1. Deleting some rows (15 random employees)
    2. Changing some values (20 random modifications)

    Returns: (modified_df, changes_dict)
    """
    modified_df = df.copy()
    changes = {"deleted_rows": [], "modified_values": []}

    # Select 15 random rows to delete (spread across the dataset)
    num_rows = len(df)
    delete_indices = sorted(random.sample(range(num_rows), 15))

    for idx in delete_indices:
        row_data = df.iloc[idx].to_dict()
        changes["deleted_rows"].append(row_data)

    # Get IDs of deleted employees
    deleted_ids = set(df.iloc[delete_indices]["ID"].tolist())

    # Drop deleted rows
    modified_df = modified_df.drop(index=delete_indices).reset_index(drop=True)

    # Select 20 random employees (not deleted ones) for modifications
    remaining_df = modified_df.copy()
    modify_indices = random.sample(range(len(remaining_df)), 20)

    # Only use modifications that work reliably with PDF extraction
    # Avoid floating point fields (Score) and focus on integers and short strings
    modification_types = [
        ("Salary", lambda x: x + random.choice([5000, 10000, 15000, 20000, -5000])),
        ("Dept", lambda x: random.choice([d for d in DEPARTMENTS if d != x])),
        ("Years", lambda x: max(0, x + random.choice([1, 2, -1]))),
        ("Salary", lambda x: x + random.choice([7000, 12000, 18000, 25000])),  # More salary changes
    ]

    for i, idx in enumerate(modify_indices):
        emp_id = remaining_df.iloc[idx]["ID"]

        # Cycle through modification types
        field, modifier = modification_types[i % len(modification_types)]
        old_value = remaining_df.iloc[idx][field]
        new_value = modifier(old_value)

        # Convert numpy types to Python native
        if isinstance(old_value, (np.integer, np.int64)):
            old_value = int(old_value)
        if isinstance(old_value, (np.floating, np.float64)):
            old_value = float(old_value)
        if isinstance(new_value, (np.integer, np.int64)):
            new_value = int(new_value)
        if isinstance(new_value, (np.floating, np.float64)):
            new_value = float(new_value)

        changes["modified_values"].append({"id": emp_id, "field": field, "old_value": old_value, "new_value": new_value})

        # Apply modification
        modified_df.loc[idx, field] = new_value

    return modified_df, changes


def main():
    # Output directory
    output_dir = "/Users/xuandongzhao/Desktop/Code/agent/"
    tests_dir = "/Users/xuandongzhao/Desktop/Code/agent/"

    # Generate original data with 10,500 employees
    print("Generating 10,500 employee records...")
    df_original = generate_employee_data(10500)
    print(f"Generated {len(df_original)} employees")

    # Create original Excel
    original_xlsx = os.path.join(output_dir, "original_employees.xlsx")
    print(f"Creating {original_xlsx}...")
    create_styled_excel(df_original, original_xlsx)

    # Modify data
    print("Creating modified version with deletions and changes...")
    df_modified, changes = modify_data(df_original)

    # Create modified Excel
    modified_xlsx = os.path.join(output_dir, "employees_current.xlsx")
    print(f"Creating {modified_xlsx}...")
    create_styled_excel(df_modified, modified_xlsx)

    # Print summary
    print("\n=== CHANGES MADE ===")
    print(f"\nDeleted {len(changes['deleted_rows'])} Employees:")
    for row in changes["deleted_rows"][:5]:
        print(f"  - {row['ID']}: {row['First']} {row['Last']} ({row['Dept']})")
    print(f"  ... and {len(changes['deleted_rows']) - 5} more")

    print(f"\nModified {len(changes['modified_values'])} Values:")
    for mod in changes["modified_values"][:5]:
        print(f"  - {mod['id']}: {mod['field']} changed from {mod['old_value']} to {mod['new_value']}")
    print(f"  ... and {len(changes['modified_values']) - 5} more")

    # Save expected output for testing
    expected_output = {
        "deleted_employees": sorted([r["ID"] for r in changes["deleted_rows"]]),
        "modified_employees": sorted(
            [
                {"id": m["id"], "field": m["field"], "old_value": m["old_value"], "new_value": m["new_value"]}
                for m in changes["modified_values"]
            ],
            key=lambda x: (x["id"], x["field"]),
        ),
    }

    expected_file = os.path.join(tests_dir, "expected_output.json")
    with open(expected_file, "w") as f:
        json.dump(expected_output, f, indent=2)

    print("\nFiles created:")
    print(f"  - {original_xlsx} ({len(df_original)} rows)")
    print(f"  - {modified_xlsx} ({len(df_modified)} rows)")
    print(f"  - {expected_file}")

    # File sizes
    orig_size = os.path.getsize(original_xlsx) / (1024 * 1024)
    mod_size = os.path.getsize(modified_xlsx) / (1024 * 1024)
    print("\nFile sizes:")
    print(f"  - Original Excel: {orig_size:.2f} MB")
    print(f"  - Modified Excel: {mod_size:.2f} MB")


if __name__ == "__main__":
    main()
