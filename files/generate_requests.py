#!/usr/bin/env python3
"""
Employee Profile & Door Access Request Generator
This script processes employee profile files (Excel/CSV) and generates
JSON request bodies for profiles and employees with department matching.
"""

import pandas as pd
import json
import sys
from pathlib import Path
from openpyxl import load_workbook
from difflib import SequenceMatcher

# Door mapping with IDs, codes, and names
DOORS = {
    1: {"code": "SMT_BARRIER_LIFT_IN", "name": "SMT Barrier Lift IN"},
    2: {"code": "SMT_BARRIER_LIFT_OUT", "name": "SMT Barrier Lift OUT"},
    3: {"code": "SMT_BARRIER_IN", "name": "SMT Barrier IN"},
    4: {"code": "SMT_BARRIER_OUT", "name": "SMT Barrier OUT"},
    5: {"code": "SMT_MAIN_ENTRY_NR_LIFT2", "name": "SMT Main Entry Nr Lift2"},
    6: {"code": "1ST_SMT_GATE", "name": "1st SMT Gate"},
    7: {"code": "STPL_BARRIER_IN", "name": "STPL Barrier IN"},
    8: {"code": "STPL_BARRIER_OUT", "name": "STPL Barrier OUT"},
    9: {"code": "STPL_BARRIER_LIFT_IN", "name": "STPL Barrier Lift IN"},
    10: {"code": "STPL_BARRIER_LIFT_OUT", "name": "STPL Barrier Lift OUT"},
    11: {"code": "STPL_MAIN_ENTRY_NR_LIFT_5", "name": "STPL Main Entry Nr Lift 5"},
    12: {"code": "STPL_RND_MAIN_ENTRY", "name": "FF STPL R&D Main Entry"},
    13: {"code": "STPL_LAB_MAIN_ENTRY", "name": "GF STPL LAB Main Entry"},
    14: {"code": "STPL_BUILDING_MAINGATE", "name": "STPL Building MainGate"},
    15: {"code": "GF_WORKSHOP_STORE_ROOM", "name": "GF WorkShope Store Room"},
    16: {"code": "GF_LASER_STORE_ROOM", "name": "GF Laser Store Room"},
    17: {"code": "GF_DEMO_STORE_ROOM", "name": "GF Demo Store Room"},
    18: {"code": "GF_CNC_STORE_ROOM", "name": "GF CNC Store Room"},
    19: {"code": "FNA_STORE_BASEMENT", "name": "FNA Store Basement"},
    20: {"code": "GF_LASER_ROOM", "name": "GF Laser Room"},
    21: {"code": "GF_DEMO_ROOM", "name": "GF Demo Room"},
    22: {"code": "GF_CNC_ROOM", "name": "GF CNC Room"},
    23: {"code": "GF_WORKSHOP_ROOM", "name": "GF WorkShop Room"},
    24: {"code": "FF_PROJ_MACHINEROOM", "name": "FF Proj MachineRoom"},
    25: {"code": "GF_STORE_MAIN_GATE", "name": "GF Store Main Gate"},
    26: {"code": "GF_STORE_BACK_SIDE", "name": "GF Store Back Side"},
    27: {"code": "RND_LAB_5", "name": "R&D Lab 5"},
    28: {"code": "RND_MECH_LAB4", "name": "R&D_Mech_Lab4"},
    29: {"code": "RND_LAB_3", "name": "R&D Lab 3"},
    30: {"code": "RND_SOFT_LAB2", "name": "R&D_Soft_Lab2"},
    31: {"code": "RND_LAB_9", "name": "R&D LAB 9"},
    32: {"code": "RND_LAB_1", "name": "R&D Lab 1"},
    33: {"code": "ELEC_LAB", "name": "Elec Lab"},
    34: {"code": "RND_LAB7", "name": "R&D Lab7"},
    35: {"code": "FF_MAIN_CABIN_LAB", "name": "FF Main Cabin Lab"},
    36: {"code": "NEW_OFFICE_2", "name": "New Office-2"},
    37: {"code": "NEW_OFFICE_1", "name": "New Office-1"},
    38: {"code": "CEO_OFFICE", "name": "CEO Office"},
    39: {"code": "SCM01", "name": "SCM01"},
    40: {"code": "SCM02", "name": "SCM02"},
    41: {"code": "IT_NOC", "name": "IT-NOC"},
    42: {"code": "BS_CUSTOMERSUPPORT_MAIN_GATE", "name": "Bs CustomerSupport Main Gate"},
    43: {"code": "EXPERIENCE_DOOR_04", "name": "EXPERIENCE DOOR 04"},
    44: {"code": "EXPERIENCE_MAIN_GATE", "name": "EXPERIANCE MAIN GATE"},
    45: {"code": "2ND_SLS_02", "name": "2nd_SLS_02"},
    46: {"code": "2ND_SLS_01", "name": "2nd_SLS_01"},
    47: {"code": "2ND_SLS_03", "name": "2nd_SLS 03"},
    48: {"code": "2ND_SLS_04", "name": "2nd_SLS 04"},
    49: {"code": "1ST_PROJ_MAIN_GATE", "name": "1st Proj Main Gate"},
    50: {"code": "1F_RND_2ND_LIFT_DOOR", "name": "1F RND 2nd Lift Door"},
    51: {"code": "1F_RND_3RD_LIFT_DOOR", "name": "1F RND 3rd Lift Door"},
    52: {"code": "1F_RND_4TH_LIFT_DOOR", "name": "1F RND 4th Lift Door"},
    53: {"code": "1F_RND_5TH_LIFT_DOOR", "name": "1F RND 5th Lift Door"},
    54: {"code": "RND_CABIN", "name": "Basement RND Cabin"},
    55: {"code": "GF_CONTROL_ROOM_GATE_FREE", "name": "GF Control Room Gate Free"},
    56: {"code": "GF_CONTROL_ROOM_PANEL", "name": "GF Control Room Panel"}
}

# Department mapping (ID -> Name)
DEPARTMENTS = {
    39: "AMT",
    40: "AMT Intern",
    41: "Admin",
    42: "Administration",
    43: "Construction",
    44: "Customer Support",
    45: "Dispatch",
    46: "FF_Proj1",
    47: "Finance & Account",
    48: "Guest STPL",
    49: "HR",
    50: "IT Networking",
    51: "IT-Web Design",
    52: "Industrial Laser",
    53: "Intern",
    54: "Intern-Web Design",
    55: "Intern HR",
    56: "Intern Marketing",
    57: "Intern R&D",
    58: "Intern 3D",
    59: "Job Work",
    60: "Laser Demo",
    61: "Legal",
    62: "Management",
    63: "Marketing",
    64: "Mechanical",
    65: "Planner Demo",
    66: "Production",
    67: "QA/QC",
    68: "Quality",
    69: "Quality - Sachin",
    70: "R&D",
    71: "R&D Intern",
    72: "RA",
    73: "SCM",
    74: "Sales",
    75: "Store",
    76: "TELECALLER"
}

# Manual mappings for column names that don't exactly match door names
COLUMN_MAPPINGS = {
    'SMT_Barrier_Lift_IN': 1,
    'SMT_Barrier_Lift_OUT': 2,
    'SMT_Barrier_IN': 3,
    'SMT_Barrier_OUT': 4,
    'STPL_Barrier_IN': 7,
    'STPL_Barrier_OUT': 8,
    'STPL_Barrier_Lift_IN': 9,
    'STPL_Barrier_Lift_OUT': 10,
    '1st_SMT_Gate': 6,
    'FF_Proj_MachineRoom': 24,
    'FNA Store': 19,
    'EXPERIANCE DOOR 04': 43,
    'GF Control Room Gate': 55,
    'Free GF Control Room Panel': 56
}


def similarity_score(str1, str2):
    """Calculate similarity score between two strings (case-insensitive)"""
    str1 = str1.lower().strip()
    str2 = str2.lower().strip()
    return SequenceMatcher(None, str1, str2).ratio()


def determine_company_from_department(department_name):
    """
    Determine company ID based on department name.
    Returns (company_id, should_null_department)

    Rules:
    - If department contains 'SMT' -> company_id = 2, department_id = null
    - If department contains 'SLS' -> company_id = 3, department_id = null
    - Otherwise -> use default company_id, keep department_id
    """
    if not department_name or pd.isna(department_name):
        return None, False

    dept_str = str(department_name).upper()

    if 'SMT' in dept_str:
        return 2, True
    elif 'SLS' in dept_str:
        return 3, True

    return None, False


def find_best_department_match(department_name, threshold=0.7):
    """
    Find the best matching department ID using fuzzy matching.
    Returns department_id if match found, None otherwise.

    Args:
        department_name: Department name from the file
        threshold: Minimum similarity score (0.0 to 1.0) to consider a match
    """
    if not department_name or pd.isna(department_name):
        return None

    department_name = str(department_name).strip()
    if not department_name:
        return None

    best_match_id = None
    best_score = 0.0

    for dept_id, dept_name in DEPARTMENTS.items():
        score = similarity_score(department_name, dept_name)
        if score > best_score:
            best_score = score
            best_match_id = dept_id

    # Return the match only if it exceeds the threshold
    if best_score >= threshold:
        return best_match_id

    return None


def convert_profile_number(profile_value):
    """Convert profile number to string, handling various input types"""
    if pd.isna(profile_value):
        return None

    profile_str = str(profile_value).strip()

    # Remove .0 from numeric strings like "6.0" -> "6"
    if '.' in profile_str:
        try:
            num = float(profile_str)
            if num.is_integer():
                return str(int(num))
        except:
            pass

    return profile_str if profile_str else None


def map_columns_to_doors(columns):
    """Map Excel/CSV column names to door IDs"""
    door_name_to_id = {info["name"]: door_id for door_id, info in DOORS.items()}
    column_to_door = {}

    for col in columns:
        if col in COLUMN_MAPPINGS:
            column_to_door[col] = COLUMN_MAPPINGS[col]
        elif col in door_name_to_id:
            column_to_door[col] = door_name_to_id[col]

    return column_to_door


def convert_employee_id(emp_id_value):
    """Convert employee ID to clean string format without .0 suffix"""
    if pd.isna(emp_id_value):
        return ""

    try:
        emp_id_str = str(emp_id_value).strip()

        # If it contains .0 at the end, remove it
        if '.' in emp_id_str:
            try:
                # Try to convert to int first to remove decimal
                num = float(emp_id_str)
                if num.is_integer():
                    return str(int(num))
                else:
                    return emp_id_str
            except:
                return emp_id_str

        return emp_id_str
    except:
        return str(emp_id_value)


def convert_card_number(card_value):
    """Convert card number to proper string format, handling various input types"""
    if pd.isna(card_value):
        return ""

    try:
        card_str = str(card_value).strip()

        # If it's already a clean string without scientific notation, return it
        if 'e' not in card_str.lower() and '.' not in card_str:
            return card_str

        # Handle scientific notation or float
        try:
            from decimal import Decimal
            num = Decimal(card_str)
            return str(int(num))
        except:
            num = float(card_str)
            return f"{num:.0f}".replace('.', '')
    except:
        return str(card_value)


def read_employee_file(file_path):
    """Read employee data from Excel or CSV file"""
    file_path = Path(file_path)

    if not file_path.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    if file_path.suffix.lower() in ['.xlsx', '.xls']:
        try:
            wb = load_workbook(file_path, data_only=True)
            ws = wb.active

            headers = [cell.value for cell in ws[1]]

            data = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] is not None:
                    data.append(list(row))

            df = pd.DataFrame(data, columns=headers)
            wb.close()
        except:
            df = pd.read_excel(file_path)
    elif file_path.suffix.lower() == '.csv':
        try:
            df = pd.read_csv(file_path, dtype={'Card Number': str})
        except:
            df = pd.read_csv(file_path)
    else:
        raise ValueError(f"Unsupported file format: {file_path.suffix}")

    return df


def generate_profile_requests(df, company_id=1):
    """Generate profile request bodies from employee data"""
    door_columns = df.columns[8:]
    column_to_door = map_columns_to_doors(door_columns)

    # Get unique profiles (now supports both numeric and string)
    unique_profiles = df['Profile Number'].dropna().unique()

    profile_requests = []
    for profile_num in unique_profiles:
        profile_name = convert_profile_number(profile_num)
        if profile_name is None:
            continue

        profile_employees = df[df['Profile Number'] == profile_num]

        profile_doors = set()
        for col, door_id in column_to_door.items():
            if (profile_employees[col] == 'Always').any():
                profile_doors.add(door_id)

        profile_request = {
            "profile_name": profile_name,
            "company_id": company_id,
            "department_id": None,
            "description": "",
            "is_active": True,
            "door_ids": sorted(list(profile_doors))
        }
        profile_requests.append(profile_request)

    return profile_requests


def generate_employee_requests(df, default_company_id=1, match_threshold=0.7):
    """Generate employee request bodies from employee data with department matching"""
    employee_requests = []
    department_matches = []
    company_overrides = []

    for idx, row in df.iterrows():
        # Convert employee ID properly
        employee_id = convert_employee_id(row['Emp.iD'])

        # Convert card number
        card_number = convert_card_number(row['Card Number'])

        inactive_date = None
        if pd.notna(row.get('Inactive date', None)):
            inactive_date_str = str(row['Inactive date']).strip()
            if inactive_date_str and inactive_date_str.lower() != 'nan':
                inactive_date = inactive_date_str

        # Handle profile - now supports strings
        profile_id = None
        profile_value = row.get('Profile Number', None)
        if pd.notna(profile_value):
            profile_id = convert_profile_number(profile_value)

        # Check department for company override and department matching
        department_name = row.get('Department', None)
        company_id = default_company_id
        department_id = None

        if department_name:
            # Check if department triggers company override
            override_company, should_null_dept = determine_company_from_department(department_name)

            if override_company:
                company_id = override_company
                department_id = None
                company_overrides.append({
                    'employee': f"{row['Name']} {row['Surname']}",
                    'department': str(department_name),
                    'company_id': company_id,
                    'reason': 'SMT' if 'SMT' in str(department_name).upper() else 'SLS'
                })
            else:
                # Normal department matching
                department_id = find_best_department_match(department_name, match_threshold)
                if department_id:
                    department_matches.append({
                        'employee': f"{row['Name']} {row['Surname']}",
                        'input': str(department_name),
                        'matched': DEPARTMENTS[department_id],
                        'dept_id': department_id,
                        'score': similarity_score(str(department_name), DEPARTMENTS[department_id])
                    })

        employee_request = {
            "employee_id": employee_id,
            "first_name": row['Name'],
            "middle_name": None,
            "last_name": row['Surname'],
            "company_id": company_id,
            "department_id": department_id,
            "profile_id": profile_id,
            "is_active": True if inactive_date is None else False,
            "inactive_date": inactive_date,
            "card_number": card_number,
            "card_expiry": None
        }
        employee_requests.append(employee_request)

    return employee_requests, department_matches, company_overrides


def print_summary(profile_requests, employee_requests, department_matches, company_overrides):
    """Print a summary of generated requests"""
    print("\n" + "=" * 80)
    print("GENERATION SUMMARY")
    print("=" * 80)

    for profile in profile_requests:
        print(f"\nProfile: '{profile['profile_name']}'")
        print(f"  - Company ID: {profile['company_id']}")
        print(f"  - Total Doors: {len(profile['door_ids'])}")
        print(f"  - Door IDs: {profile['door_ids']}")
        print(f"\n  Door Names:")
        for door_id in profile['door_ids']:
            if door_id in DOORS:
                print(f"    {door_id:2d}. {DOORS[door_id]['name']}")

    # Company override summary
    if company_overrides:
        print(f"\n" + "=" * 80)
        print("COMPANY OVERRIDES (SMT/SLS)")
        print("=" * 80)
        for override in company_overrides:
            print(f"  {override['employee']}:")
            print(f"    Department: '{override['department']}' -> Company ID: {override['company_id']} ({override['reason']})")
            print(f"    Department ID: null (overridden)")

    # Department matching summary
    if department_matches:
        print(f"\n" + "=" * 80)
        print("DEPARTMENT MATCHING RESULTS")
        print("=" * 80)
        for match in department_matches:
            print(f"  {match['employee']}:")
            print(f"    Input: '{match['input']}' -> Matched: '{match['matched']}' (ID: {match['dept_id']}, Score: {match['score']:.2f})")

    print(f"\n" + "=" * 80)
    print(f"Total Employees: {len(employee_requests)}")
    print("=" * 80)
    for emp in employee_requests:
        dept_name = DEPARTMENTS.get(emp['department_id'], 'None') if emp['department_id'] else 'None'
        print(f"  - {emp['employee_id']}: {emp['first_name']} {emp['last_name']}")
        print(f"      Company: {emp['company_id']} | Dept: {dept_name} ({emp['department_id']}) | Profile: '{emp['profile_id']}' | Card: {emp['card_number']}")

    print("=" * 80)


def main():
    """Main function to process employee file and generate requests"""
    if len(sys.argv) < 2:
        print("Usage: python generate_requests.py <employee_file.xlsx|csv> [company_id] [match_threshold]")
        print("\nArguments:")
        print("  employee_file    : Path to Excel or CSV file (required)")
        print("  company_id       : Default Company ID (default: 1)")
        print("  match_threshold  : Department fuzzy match threshold 0.0-1.0 (default: 0.7)")
        print("\nCompany ID Rules:")
        print("  - Department contains 'SMT' -> Company ID = 2, Department ID = null")
        print("  - Department contains 'SLS' -> Company ID = 3, Department ID = null")
        print("  - Otherwise -> Use default Company ID with department matching")
        print("\nNote:")
        print("  - Profile numbers can be numeric (6, 12) or strings ('Master', 'Admin')")
        print("\nExample:")
        print("  python generate_requests.py employee_with_profile.xlsx")
        print("  python generate_requests.py employee_with_profile.csv 1 0.8")
        sys.exit(1)

    file_path = sys.argv[1]
    default_company_id = int(sys.argv[2]) if len(sys.argv) > 2 else 1
    match_threshold = float(sys.argv[3]) if len(sys.argv) > 3 else 0.7

    print(f"Processing file: {file_path}")
    print(f"Default Company ID: {default_company_id}")
    print(f"Department match threshold: {match_threshold}")

    df = read_employee_file(file_path)
    print(f"Found {len(df)} employee(s)")

    profile_requests = generate_profile_requests(df, default_company_id)
    employee_requests, department_matches, company_overrides = generate_employee_requests(df, default_company_id, match_threshold)

    base_name = Path(file_path).stem

    if len(profile_requests) == 1:
        profile_filename = f"{base_name}_profile_request.json"
        with open(profile_filename, 'w') as f:
            json.dump(profile_requests[0], f, indent=2)
        print(f"\n✓ Saved profile request to: {profile_filename}")
    elif len(profile_requests) > 1:
        profile_filename = f"{base_name}_profile_requests.json"
        with open(profile_filename, 'w') as f:
            json.dump(profile_requests, f, indent=2)
        print(f"\n✓ Saved {len(profile_requests)} profile requests to: {profile_filename}")
    else:
        print(f"\n⚠ No valid profiles found to generate profile requests")

    employee_filename = f"{base_name}_employee_requests.json"
    with open(employee_filename, 'w') as f:
        json.dump(employee_requests, f, indent=2)
    print(f"✓ Saved {len(employee_requests)} employee request(s) to: {employee_filename}")

    print_summary(profile_requests, employee_requests, department_matches, company_overrides)

    if profile_requests:
        print("\n" + "=" * 80)
        print("SAMPLE OUTPUT - PROFILE REQUEST")
        print("=" * 80)
        print(json.dumps(profile_requests[0] if profile_requests else {}, indent=2))

    if employee_requests:
        print("\n" + "=" * 80)
        print("SAMPLE OUTPUT - FIRST EMPLOYEE REQUEST")
        print("=" * 80)
        print(json.dumps(employee_requests[0] if employee_requests else {}, indent=2))


if __name__ == "__main__":
    main()
