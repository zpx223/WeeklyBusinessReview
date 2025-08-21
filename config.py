import os

# Project configuration
PROJECT_NAME = "Weekly Business Review"
VERSION = "1.0.0"

# File paths
CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
DATABASE_PATH = os.path.join(CURRENT_DIR, 'events.db')
SQL_FILE_PATH = os.path.join(CURRENT_DIR, 'data.sql')
EXCEL_FILE_PATH = os.path.join(CURRENT_DIR, 'WBR.xlsx')

# Excel settings
SHEET_NAMES = {
    'DATA': 'Data',
    'ANALYSIS': 'Analysis',
    'VISUALIZATION': 'Visualization'
}

# Email settings
EMAIL_RECIPIENT = 'recipient@example.com'
EMAIL_SUBJECT = 'Weekly Business Review - Data Update'

# Chart settings
CHART_IMAGE_NAME = 'chart_image.png'
CHART_IMAGE_PATH = os.path.join(CURRENT_DIR, CHART_IMAGE_NAME)
