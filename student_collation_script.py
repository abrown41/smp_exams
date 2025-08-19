#!/usr/bin/env python3
"""
Student Data Collation Script

This script processes Excel spreadsheets containing mathematics module grade rosters
from multiple exam periods, collates student data by level, and outputs separate 
JSON files for each level.

Required libraries: openpyxl, glob
Install with: pip install openpyxl
"""

import os
import glob
import json
import argparse
import re
from openpyxl import load_workbook
from collections import defaultdict


def extract_level_from_module_code(module_code):
    """
    Extract the level number from a module code.
    
    Args:
        module_code (str): Module code like 'MTH1011', 'PHY2004', etc.
        
    Returns:
        int: Level number (1, 2, 3, 4, etc.) or None if not found
    """
    # Look for the first digit after letters
    match = re.search(r'[A-Z]+(\d)', module_code)
    if match:
        return int(match.group(1))
    return None


def parse_name(full_name):
    """
    Parse a full name to extract first name and surname for sorting.
    
    Args:
        full_name (str): Full name like "John Smith" or "Mary Jane Doe"
        
    Returns:
        tuple: (surname, first_names) for sorting purposes
    """
    if not full_name or not full_name.strip():
        return ("", "")
    
    name_parts = full_name.strip().split()
    if len(name_parts) == 0:
        return ("", "")
    elif len(name_parts) == 1:
        return (name_parts[0], "")
    else:
        # Assume last part is surname, everything else is first names
        surname = name_parts[-1]
        first_names = " ".join(name_parts[:-1])
        return (surname, first_names)


def extract_student_data_from_file(filepath, sheet_name='Main'):
    """
    Extract student data from a single Excel file.
    
    Args:
        filepath (str): Path to the Excel file
        sheet_name (str): Name of the worksheet to read from
        
    Returns:
        list: List of student records with module data
    """
    try:
        print(f"Processing: {os.path.basename(filepath)} [{sheet_name}]")
        
        # Load workbook
        workbook = load_workbook(filepath, data_only=True)
        
        # Check if sheet exists
        if sheet_name not in workbook.sheetnames:
            print(f"Warning: {sheet_name} sheet not found in {filepath}")
            return []
        
        sheet = workbook[sheet_name]
        
        # Extract module code from A1
        module_code = sheet['A1'].value
        if not module_code:
            print(f"Warning: No module code found in {filepath}")
            return []
        
        module_code = str(module_code).strip()
        
        # Determine the level from module code
        level = extract_level_from_module_code(module_code)
        if level is None:
            print(f"Warning: Could not determine level from module code '{module_code}' in {filepath}")
            return []
        
        print(f"  Module: {module_code}, Level: {level}")
        
        # Find the data range - look for student data
        # Typically starts after headers, look for student numbers in column B
        student_data = []
        
        # Scan column B for student numbers (8-digit numbers starting with 4)
        for row in range(41, sheet.max_row + 1):
            student_no_cell = sheet[f'B{row}']
            if not student_no_cell.value:
                continue
                
            # Check if this looks like a student number
            student_no_str = str(student_no_cell.value).strip()
            if re.match(r'^4\d{7}$', student_no_str):
                student_no = int(student_no_str)
                
                # Get student name from column A
                name_cell = sheet[f'A{row}']
                student_name = name_cell.value if name_cell.value else ""
                student_name = str(student_name).strip()
                
                # Get student mark from column C
                mark_cell = sheet[f'C{row}']
                mark_value = mark_cell.value if mark_cell.value else ""

                # Get student EBN from column D
                ebn_cell = sheet[f'D{row}']
                ebn_value = ebn_cell.value if ebn_cell.value else ""
                
                # Default values if not found
                if mark_value is None or mark_value == "":
                    mark_value = "??"
                if ebn_value is None or ebn_value == "":
                    ebn_value = "??"
                
                student_record = {
                    'student_no': student_no,
                    'name': student_name,
                    'level': level,
                    'module_code': module_code,
                    'mark': mark_value,
                    'ebn': ebn_value,
                    'filepath': filepath,
                    'sheet_name': sheet_name
                }
                
                student_data.append(student_record)
                print(f"    Student {student_no}: {student_name}, Mark: {mark_value}, EBN: {ebn_value}")
        
        return student_data
        
    except Exception as e:
        print(f"Error processing {filepath}: {str(e)}")
        return []


def process_directory(directory_path, sheet_name='Main', description=""):
    """
    Process all Excel files in a single directory.
    
    Args:
        directory_path (str): Directory containing Excel files
        sheet_name (str): Name of the worksheet to read from
        description (str): Description for logging purposes
        
    Returns:
        list: List of all student records from this directory
    """
    if not os.path.exists(directory_path):
        print(f"Warning: Directory '{directory_path}' does not exist")
        return []
    
    print(f"\n=== Processing {description} ===")
    print(f"Directory: {os.path.abspath(directory_path)}")
    print(f"Worksheet: {sheet_name}")
    
    # Find all Excel files
    excel_patterns = [
        os.path.join(directory_path, "*.xlsx"),
        os.path.join(directory_path, "*.xls")
    ]
    
    excel_files = []
    for pattern in excel_patterns:
        excel_files.extend(glob.glob(pattern))
    
    if not excel_files:
        print(f"No Excel files found in {directory_path}")
        return []
    
    print(f"Found {len(excel_files)} Excel files")
    
    # Process all files in this directory
    all_records = []
    for filepath in excel_files:
        records = extract_student_data_from_file(filepath, sheet_name)
        all_records.extend(records)
    
    print(f"Extracted {len(all_records)} student records from {description}")
    return all_records


def merge_student_data(main_records, supplementary_records):
    """
    Merge main exam data with supplementary exam data.
    Supplementary data overrides main data where present.
    
    Args:
        main_records (list): Records from main exam periods
        supplementary_records (list): Records from supplementary exam period
        
    Returns:
        list: Merged records
    """
    print(f"\n=== Merging Data ===")
    print(f"Main records: {len(main_records)}")
    print(f"Supplementary records: {len(supplementary_records)}")
    
    # Create a lookup for main records
    main_lookup = {}
    for record in main_records:
        key = (record['student_no'], record['module_code'])
        main_lookup[key] = record
    
    # Track what gets updated
    updated_count = 0
    new_count = 0
    
    # Process supplementary records
    for supp_record in supplementary_records:
        key = (supp_record['student_no'], supp_record['module_code'])
        
        if key in main_lookup:
            # Update existing record only if supplementary has actual data
            if supp_record['mark'] != "??" or supp_record['ebn'] != "??":
                print(f"  Updating: Student {supp_record['student_no']}, Module {supp_record['module_code']}")
                print(f"    Old: Mark={main_lookup[key]['mark']}, EBN={main_lookup[key]['ebn']}")
                print(f"    New: Mark={supp_record['mark']}, EBN={supp_record['ebn']}")
                main_lookup[key] = supp_record
                updated_count += 1
        else:
            # New record not in main data
            if supp_record['mark'] != "??" or supp_record['ebn'] != "??":
                print(f"  Adding new: Student {supp_record['student_no']}, Module {supp_record['module_code']}")
                main_lookup[key] = supp_record
                new_count += 1
    
    print(f"Updated {updated_count} existing records")
    print(f"Added {new_count} new records")
    
    return list(main_lookup.values())


def determine_student_current_level(student_modules):
    """
    Determine a student's current level based on the most prevalent module level.
    
    Args:
        student_modules (dict): Dictionary of module_code -> {level, ebn, mark}
        
    Returns:
        int: The student's current level
    """
    if not student_modules:
        return 1  # Default fallback
    
    # Count modules by level
    level_counts = defaultdict(int)
    for module_info in student_modules.values():
        level_counts[module_info['level']] += 1
    
    # Find the level with the most modules
    # In case of tie, prefer the higher level (current level)
    max_count = max(level_counts.values())
    levels_with_max_count = [level for level, count in level_counts.items() if count == max_count]
    current_level = max(levels_with_max_count)
    
    return current_level


def collate_all_student_data(all_records):
    """
    Collate student data from all records, grouping students by their current level
    (determined by most prevalent module level) with all their modules included.
    
    Args:
        all_records (list): All student records
        
    Returns:
        dict: Dictionary with levels as keys, containing student data
    """
    print(f"\n=== Collating Student Data ===")
    
    # First pass: Group all modules by student
    students_all_modules = defaultdict(lambda: {
        'studentno': None,
        'name': '',
        'modules': {}
    })
    
    for record in all_records:
        student_no = record['student_no']
        module_code = record['module_code']
        module_level = record['level']
        
        # Update student info
        student_data = students_all_modules[student_no]
        student_data['studentno'] = student_no
        if record['name']:  # Only update name if we have one
            student_data['name'] = record['name']
        
        # Add module data with level information
        student_data['modules'][module_code] = {
            'EBN': record['ebn'],
            'MARK': record['mark'],
            'level': module_level
        }
    
    # Second pass: Determine each student's current level and organize by level
    levels_data = defaultdict(dict)
    
    for student_no, student_info in students_all_modules.items():
        # Determine current level based on module distribution
        current_level = determine_student_current_level(student_info['modules'])
        
        # Prepare modules organized by level for this student
        modules_by_level = defaultdict(dict)
        for module_code, module_data in student_info['modules'].items():
            module_level = module_data['level']
            modules_by_level[module_level][module_code] = {
                'EBN': module_data['EBN'],
                'MARK': module_data['MARK']
            }
        
        # Create student record for their current level
        student_record = {
            'studentno': student_info['studentno'],
            'name': student_info['name']
        }
        
        # Add all their modules organized by level
        for level in sorted(modules_by_level.keys()):
            if level == 1:
                student_record['modules'] = modules_by_level[level]
            else:
                student_record[f'l{level}modules'] = modules_by_level[level]
        
        # Place student in their current level's data
        levels_data[current_level][student_no] = student_record
        
        # Log the student's level determination
        module_counts = defaultdict(int)
        for module_data in student_info['modules'].values():
            module_counts[module_data['level']] += 1
        
        module_summary = ", ".join([f"L{level}: {count}" for level, count in sorted(module_counts.items())])
        print(f"  Student {student_no} ({student_info['name']}): {module_summary} → Current Level: {current_level}")
    
    return levels_data


def format_level_data(level, level_data):
    """
    Format level data for JSON output, sorted by surname.
    Students in this level will have all their modules (from all levels) included.
    
    Args:
        level (int): Current level being processed
        level_data (dict): Raw level data for students at this level
        
    Returns:
        dict: Formatted data ready for JSON output
    """
    # Convert to list for sorting
    students_list = []
    for student_no, student_info in level_data.items():
        if student_info['name']:  # Only include students with names
            surname, first_names = parse_name(student_info['name'])
            students_list.append((surname.lower(), first_names.lower(), student_no, student_info))
    
    # Sort by surname, then first names
    students_list.sort(key=lambda x: (x[0], x[1]))
    
    # Create final formatted dictionary
    formatted_data = {}
    for _, _, student_no, student_info in students_list:
        # Student info is already properly formatted with all their modules
        # organized by level (modules, l2modules, l3modules, etc.)
        formatted_data[str(student_no)] = student_info
    
    return formatted_data


def generate_json_files(levels_data, output_dir="."):
    """
    Generate separate JSON files for each level.
    Each file contains students at that current level with ALL their modules.
    
    Args:
        levels_data (dict): Collated data by current level
        output_dir (str): Output directory for JSON files
    """
    if not levels_data:
        print("No data to output")
        return
    
    print(f"\n=== Generating JSON Files ===")
    
    for level, level_data in levels_data.items():
        if not level_data:
            continue
            
        formatted_data = format_level_data(level, level_data)
        
        if not formatted_data:
            print(f"No valid student data for level {level}")
            continue
        
        filename = f"level{level}.json"
        filepath = os.path.join(output_dir, filename)
        
        with open(filepath, 'w', encoding='utf-8') as f:
            json.dump(formatted_data, f, indent=3, ensure_ascii=False)
        
        student_count = len(formatted_data)
        
        # Count total modules across all levels for these students
        total_modules = 0
        level_module_counts = defaultdict(int)
        
        for student in formatted_data.values():
            # Count modules by level
            if 'modules' in student:
                level_module_counts[1] += len(student['modules'])
                total_modules += len(student['modules'])
            
            for key in student.keys():
                if key.startswith('l') and key.endswith('modules'):
                    module_level = int(key[1:-7])  # Extract level number
                    level_module_counts[module_level] += len(student[key])
                    total_modules += len(student[key])
        
        # Create summary of module distribution
        module_summary = ", ".join([f"L{lvl}: {count}" for lvl, count in sorted(level_module_counts.items())])
        
        print(f"Generated {filename}: {student_count} students, {total_modules} total modules ({module_summary})")
    
    print(f"\nAll JSON files generated in {output_dir}")
    print("\nNote: Students are grouped by their current level (based on most prevalent module level)")
    print("      but each student's record includes ALL their modules from all levels.")


def get_directories_interactively(include_supplementary=False):
    """
    Prompt user for directory locations.
    
    Args:
        include_supplementary (bool): Whether to ask for supplementary directory
        
    Returns:
        tuple: (dir1, dir2, supp_dir) where supp_dir may be None
    """
    print("\n=== Directory Setup ===")
    print("Please provide the locations of the examination directories:")
    
    while True:
        dir1 = input("First exam period directory: ").strip()
        if os.path.exists(dir1):
            break
        print(f"Directory '{dir1}' does not exist. Please try again.")
    
    while True:
        dir2 = input("Second exam period directory: ").strip()
        if os.path.exists(dir2):
            break
        print(f"Directory '{dir2}' does not exist. Please try again.")
    
    supp_dir = None
    if include_supplementary:
        while True:
            supp_dir = input("Supplementary exam period directory: ").strip()
            if os.path.exists(supp_dir):
                break
            print(f"Directory '{supp_dir}' does not exist. Please try again.")
    
    return dir1, dir2, supp_dir


def main():
    parser = argparse.ArgumentParser(
        description="Collate student data from Excel files across multiple exam periods",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python collate_students.py                                    # Interactive mode
  python collate_students.py -d1 /exam1 -d2 /exam2             # Specify two directories
  python collate_students.py -d1 /exam1 -d2 /exam2 --supplementary -ds /supp  # Include supplementary
  python collate_students.py -o /output/path                    # Specify output directory
        """
    )
    
    parser.add_argument(
        '-d1', '--directory1',
        help='First exam period directory'
    )
    
    parser.add_argument(
        '-d2', '--directory2',
        help='Second exam period directory'
    )
    
    parser.add_argument(
        '-ds', '--directory-supplementary',
        help='Supplementary exam period directory'
    )
    
    parser.add_argument(
        '-o', '--output',
        default='.',
        help='Output directory for JSON files (default: current directory)'
    )

    parser.add_argument(
        '-s', '--supplementary',
        action='store_true',
        help='Include supplementary examination data'
    )
    
    args = parser.parse_args()
    
    # Determine directories
    if args.directory1 and args.directory2:
        # Use command line arguments
        dir1 = args.directory1
        dir2 = args.directory2
        supp_dir = args.directory_supplementary if args.supplementary else None
        
        # Validate directories
        for desc, path in [("First", dir1), ("Second", dir2)]:
            if not os.path.exists(path):
                print(f"Error: {desc} directory '{path}' does not exist")
                exit(1)
        
        if args.supplementary and supp_dir and not os.path.exists(supp_dir):
            print(f"Error: Supplementary directory '{supp_dir}' does not exist")
            exit(1)
        elif args.supplementary and not supp_dir:
            print("Error: --supplementary specified but no supplementary directory provided (-ds)")
            exit(1)
    else:
        # Interactive mode
        if args.directory1 or args.directory2:
            print("Error: Both -d1 and -d2 must be specified, or neither for interactive mode")
            exit(1)
        
        dir1, dir2, supp_dir = get_directories_interactively(args.supplementary)
    
    # Validate output directory
    if not os.path.exists(args.output):
        print(f"Creating output directory: {args.output}")
        os.makedirs(args.output)
    
    print(f"\nOutput directory: {os.path.abspath(args.output)}")
    
    # Process directories
    all_records = []
    
    # Process main exam periods
    records1 = process_directory(dir1, 'Main', "First Exam Period")
    records2 = process_directory(dir2, 'Main', "Second Exam Period")
    
    # Combine main records
    main_records = records1 + records2
    
    # Process supplementary if requested
    if args.supplementary and supp_dir:
        supp_records = process_directory(supp_dir, 'Supplementary', "Supplementary Exam Period")
        all_records = merge_student_data(main_records, supp_records)
    else:
        all_records = main_records
    
    if all_records:
        # Collate data
        print(f"\n=== Final Collation ===")
        levels_data = collate_all_student_data(all_records)
        
        # Generate JSON files
        print(f"\n=== Generating Output Files ===")
        generate_json_files(levels_data, args.output)
        print(f"\nProcessing complete! JSON files generated in {args.output}")
    else:
        print("No student data found to process")


if __name__ == "__main__":
    main()
