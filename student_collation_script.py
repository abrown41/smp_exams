#!/usr/bin/env python3
"""
Student Data Collation Script

This script processes Excel spreadsheets containing mathematics module grade rosters,
collates student data by level, and outputs separate JSON files for each level.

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


def extract_student_data_from_file(filepath, sheetName='Main'):
    """
    Extract student data from a single Excel file.
    
    Args:
        filepath (str): Path to the Excel file
        
    Returns:
        list: List of student records with module data
    """
    try:
        print(f"Processing: {os.path.basename(filepath)}")
        
        # Load workbook
        workbook = load_workbook(filepath, data_only=True)
        
        # Check if Main sheet exists
        if sheetName not in workbook.sheetnames:
            print(f"Warning: {sheetName} sheet not found in {filepath}")
            return []
        
        main_sheet = workbook[sheetName]
        
        # Extract module code from A1
        module_code = main_sheet['A1'].value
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
        for row in range(41, main_sheet.max_row + 1):
            student_no_cell = main_sheet[f'B{row}']
            if not student_no_cell.value:
                continue
                
            # Check if this looks like a student number
            student_no_str = str(student_no_cell.value).strip()
            if re.match(r'^4\d{7}$', student_no_str):
                student_no = int(student_no_str)
                
                # Get student name from column A
                name_cell = main_sheet[f'A{row}']
                student_name = name_cell.value if name_cell.value else ""
                student_name = str(student_name).strip()
                
                # Get student mark from column C
                mark_cell = main_sheet[f'C{row}']
                mark_value = mark_cell.value if mark_cell.value else ""

                # Get student mark from column C
                EBN_cell = main_sheet[f'D{row}']
                ebn_value = EBN_cell.value if EBN_cell.value else ""
                
                
                # Default values if not found
                if mark_value is None:
                    mark_value = "??"
                if ebn_value is None:
                    ebn_value = "??"
                
                student_record = {
                    'student_no': student_no,
                    'name': student_name,
                    'level': level,
                    'module_code': module_code,
                    'mark': mark_value,
                    'ebn': ebn_value,
                    'filepath': filepath
                }
                
                student_data.append(student_record)
                print(f"    Student {student_no}: {student_name}, Mark: {mark_value}, EBN: {ebn_value}")
        
        return student_data
        
    except Exception as e:
        print(f"Error processing {filepath}: {str(e)}")
        return []


def collate_all_student_data(directory_path, sheetName):
    """
    Collate student data from all Excel files in the directory.
    
    Args:
        directory_path (str): Directory containing Excel files
        
    Returns:
        dict: Dictionary with levels as keys, containing student data
    """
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
        return {}
    
    print(f"Found {len(excel_files)} Excel files to process")
    
    # Collate all student records
    all_records = []
    for filepath in excel_files:
        records = extract_student_data_from_file(filepath, sheetName)
        all_records.extend(records)
    
    # Group by level and student
    levels_data = defaultdict(lambda: defaultdict(lambda: {
        'studentno': None,
        'name': '',
        'modules': {}
    }))
    
    for record in all_records:
        level = record['level']
        student_no = record['student_no']
        module_code = record['module_code']
        
        # Update student info
        student_data = levels_data[level][student_no]
        student_data['studentno'] = student_no
        if record['name']:  # Only update name if we have one
            student_data['name'] = record['name']
        
        # Add module data
        student_data['modules'][module_code] = {
            'EBN': record['ebn'],
            'MARK': record['mark']
        }
    
    return levels_data


def format_level_data(level, level_data):
    """
    Format level data for JSON output, sorted by surname.
    
    Args:
        level (int): which level (1,2,3,4)
        level_data (dict): Raw level data
        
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
        level_key = f"l{level}modules" if level > 1 else "modules"  # For level 1, just use "modules"
        
        formatted_student = {
            'studentno': student_info['studentno'],
            'name': student_info['name']
        }
        
        # Add the modules for this level
        if level == 1:
            formatted_student['modules'] = student_info['modules']
        else:
            formatted_student[f'l{level}modules'] = student_info['modules']
        
        formatted_data[str(student_no)] = formatted_student
    
    return formatted_data


def generate_json_files(levels_data, output_dir="."):
    """
    Generate separate JSON files for each level.
    
    Args:
        levels_data (dict): Collated data by level
        output_dir (str): Output directory for JSON files
    """
    if not levels_data:
        print("No data to output")
        return
    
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
        module_count = sum(len(student['modules'] if 'modules' in student else student.get(f'l{level}modules', {})) 
                          for student in formatted_data.values())
        
        print(f"Generated {filename}: {student_count} students, {module_count} module records")


def main():
    parser = argparse.ArgumentParser(
        description="Collate student data from Excel files and generate level-specific JSON files",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python collate_students.py                     # Process current directory
  python collate_students.py -d /path/to/files   # Process specific directory
  python collate_students.py -o /output/path     # Specify output directory
        """
    )
    
    parser.add_argument(
        '-d', '--directory',
        default='.',
        help='Directory containing Excel files (default: current directory)'
    )
    
    parser.add_argument(
        '-o', '--output',
        default='.',
        help='Output directory for JSON files (default: current directory)'
    )

    parser.add_argument(
        '-s', '--supplementary',
        default='Main',
        help='directory contains Excel files for the supplementary exam period (default: (False)',
        action='store_true'
    )
    
    args = parser.parse_args()
    
    if not os.path.exists(args.directory):
        print(f"Error: Input directory '{args.directory}' does not exist")
        exit(1)
    
    if not os.path.exists(args.output):
        print(f"Creating output directory: {args.output}")
        os.makedirs(args.output)
    
    print(f"Processing Excel files in: {os.path.abspath(args.directory)}")
    print(f"Output directory: {os.path.abspath(args.output)}")
    
    # Collate data
    if args.supplementary:
        sheetName='Supplementary'
    else:
        sheetName='Main'
    levels_data = collate_all_student_data(args.directory, sheetName)
    
    if levels_data:
        # Generate JSON files
        generate_json_files(levels_data, args.output)
        print(f"\nProcessing complete! JSON files generated in {args.output}")
    else:
        print("No student data found to process")


if __name__ == "__main__":
    main()
