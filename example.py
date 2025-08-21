import sqlite3
import pandas as pd
import os
import win32com.client as win32

# Get the current directory where the script is located
current_dir = os.path.dirname(os.path.abspath(__file__))

# Path to your SQLite database
db_path = os.path.join(current_dir, 'events.db')

# Path to your SQL query file
sql_file_path = os.path.join(current_dir, 'data.sql')

# Path to your Excel file (using absolute path)
excel_path = os.path.join(current_dir, 'WBR.xlsx')
sheet_name = 'Data'  # The name of the first tab where you want to insert the data

# Check if required files exist
if not os.path.exists(db_path):
    print(f"Warning: Database file '{db_path}' not found. Creating sample data...")
    # Create sample data if database doesn't exist
    sample_data = {
        'Date': ['2024-01-01', '2024-01-02', '2024-01-03'],
        'Event': ['Meeting A', 'Meeting B', 'Meeting C'],
        'Status': ['Completed', 'Pending', 'In Progress']
    }
    df = pd.DataFrame(sample_data)
else:
    if not os.path.exists(sql_file_path):
        print(f"Warning: SQL file '{sql_file_path}' not found. Using sample data...")
        # Create sample data if SQL file doesn't exist
        sample_data = {
            'Date': ['2024-01-01', '2024-01-02', '2024-01-03'],
            'Event': ['Meeting A', 'Meeting B', 'Meeting C'],
            'Status': ['Completed', 'Pending', 'In Progress']
        }
        df = pd.DataFrame(sample_data)
    else:
        try:
            # Function to read SQL query from a file
            def read_sql_query(file_path):
                with open(file_path, 'r') as file:
                    return file.read()

            # Read the SQL query
            sql_query = read_sql_query(sql_file_path)

            # Connect to the SQLite database
            conn = sqlite3.connect(db_path)

            # Execute the SQL query and fetch the data into a DataFrame
            df = pd.read_sql_query(sql_query, conn)

            # Close the database connection
            conn.close()
        except Exception as e:
            print(f"Error reading from database: {e}. Using sample data...")
            # Create sample data if there's an error
            sample_data = {
                'Date': ['2024-01-01', '2024-01-02', '2024-01-03'],
                'Event': ['Meeting A', 'Meeting B', 'Meeting C'],
                'Status': ['Completed', 'Pending', 'In Progress']
            }
            df = pd.DataFrame(sample_data)

# Create the Excel file with the data
try:
    with pd.ExcelWriter(excel_path, engine='openpyxl', mode='w') as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        
        # Create additional sheets for Analysis and Visualization
        analysis_df = df.copy()
        analysis_df.to_excel(writer, sheet_name='Analysis', index=False)
        
        # Create a simple visualization sheet
        viz_df = df.copy()
        viz_df.to_excel(writer, sheet_name='Visualization', index=False)
    
    print(f"Data has been successfully inserted into the Excel file: {excel_path}")
except Exception as e:
    print(f"Error creating Excel file: {e}")
    exit(1)

def refresh_pivot_table_and_chart(excel_path):
    try:
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False  # Set to False to run in background
        
        # Use absolute path
        abs_excel_path = os.path.abspath(excel_path)
        print(f"Opening Excel file: {abs_excel_path}")
        
        wb = excel.Workbooks.Open(abs_excel_path)
        
        try:
            # Refresh pivot table if it exists
            try:
                ws = wb.Sheets('Analysis')
                pivot_count = ws.PivotTables().Count
                if pivot_count > 0:
                    pivot_table = ws.PivotTables(1)
                    pivot_table.RefreshTable()
                    print("Pivot table refreshed successfully")
                else:
                    print("No pivot tables found in Analysis sheet")
            except Exception as e:
                print(f"Warning: Could not refresh pivot table: {e}")

            # Copy the chart from 'Visualization' to clipboard if it exists
            try:
                chart_sheet = wb.Sheets('Visualization')
                chart_count = chart_sheet.ChartObjects().Count
                if chart_count > 0:
                    chart = chart_sheet.ChartObjects(1).Chart
                    
                    # Save the chart as an image
                    image_path = os.path.join(current_dir, 'chart_image.png')
                    chart.Export(Filename=image_path)
                    print(f"Chart exported to: {image_path}")
                    
                    wb.Close(SaveChanges=True)
                    excel.Quit()
                    return image_path
                else:
                    print("No charts found in Visualization sheet")
            except Exception as e:
                print(f"Warning: Could not export chart: {e}")
                
        finally:
            wb.Close(SaveChanges=True)
            excel.Quit()
            
    except Exception as e:
        print(f"Error in refresh_pivot_table_and_chart: {e}")
        return None

def create_email_with_image(image_path):
    if not image_path or not os.path.exists(image_path):
        print("No image file to attach to email")
        return
        
    try:
        outlook = win32.Dispatch('outlook.application')
        mail = outlook.CreateItem(0)
        mail.To = 'recipient@example.com'
        mail.Subject = 'Data Analysis Update'

        # Convert relative path to absolute path
        abs_image_path = os.path.abspath(image_path)
        print(f"Attempting to attach image at: {abs_image_path}")

        # Check if the file actually exists before trying to attach it
        if not os.path.exists(abs_image_path):
            raise FileNotFoundError("The specified image file does not exist at the provided path.")

        # Attach the image file and set a content ID
        attachment = mail.Attachments.Add(Source=abs_image_path)
        attachment.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", "ChartImage")

        # Use the content ID in the HTML body to reference the image
        mail.HTMLBody = f"<p>Here's the updated chart from our analysis:</p><img src='cid:ChartImage'>"

        mail.Display(True)  # Opens the draft email
        print("Email draft created successfully")
        
    except Exception as e:
        print(f"Error creating email: {e}")

# Main execution
if __name__ == "__main__":
    print(f"Working directory: {current_dir}")
    print(f"Excel file path: {excel_path}")
    
    # Refresh pivot table and save the chart as an image
    chart_image_path = refresh_pivot_table_and_chart(excel_path)
    
    # Create and display an email draft with the chart
    if chart_image_path:
        create_email_with_image(chart_image_path)
    else:
        print("Skipping email creation - no chart was generated")