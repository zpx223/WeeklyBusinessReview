import pandas as pd
import os
from datetime import datetime

def create_sample_data():
    """Create sample data for testing purposes"""
    sample_data = {
        'Date': ['2024-01-01', '2024-01-02', '2024-01-03', '2024-01-04', '2024-01-05'],
        'Event': ['Weekly Meeting', 'Client Call', 'Project Review', 'Team Sync', 'Status Update'],
        'Status': ['Completed', 'In Progress', 'Pending', 'Completed', 'In Progress'],
        'Priority': ['High', 'Medium', 'Low', 'Medium', 'High'],
        'Duration': [60, 30, 45, 15, 20]
    }
    return pd.DataFrame(sample_data)

def format_date(date_string):
    """Format date string to a more readable format"""
    try:
        date_obj = datetime.strptime(date_string, '%Y-%m-%d')
        return date_obj.strftime('%B %d, %Y')
    except ValueError:
        return date_string

def validate_file_path(file_path):
    """Check if a file path exists and is accessible"""
    if os.path.exists(file_path):
        return True, f"File exists: {file_path}"
    else:
        return False, f"File not found: {file_path}"

def get_file_size(file_path):
    """Get file size in human-readable format"""
    if os.path.exists(file_path):
        size_bytes = os.path.getsize(file_path)
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        else:
            return f"{size_bytes / (1024 * 1024):.1f} MB"
    return "File not found"
