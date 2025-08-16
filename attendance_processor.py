import pandas as pd
import pyodbc
import schedule
import time
from datetime import datetime
from dotenv import load_dotenv
import os
import logging

# Set up logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('attendance.log'),
        logging.StreamHandler()
    ]
)

# Load environment variables
load_dotenv()

class AttendanceProcessor:
    def __init__(self):
        self.conn_str = (
            f"DRIVER={{SQL Server}};"
            f"SERVER={os.getenv('DB_SERVER')};"
            f"DATABASE={os.getenv('DB_DATABASE')};"
            f"UID={os.getenv('DB_USERNAME')};"
            f"PWD={os.getenv('DB_PASSWORD')};"
        )
        self.excel_file = 'attendance_report.xlsx'

    def connect_to_db(self):
        try:
            return pyodbc.connect(self.conn_str)
        except Exception as e:
            logging.error(f"Database connection error: {str(e)}")
            raise

    def get_attendance_data(self):
        try:
            conn = self.connect_to_db()
            query = """
                SELECT 
                    w.EmployeeID,
                    w.Name,
                    w.MobileNo,
                    CAST(p.PunchDateTime AS DATE) as PunchDate,
                    MIN(CASE WHEN p.PunchType = 'IN' THEN p.PunchDateTime END) as FirstInTime,
                    MAX(CASE WHEN p.PunchType = 'OUT' THEN p.PunchDateTime END) as LastOutTime
                FROM 
                    Workers w
                    JOIN PunchData p ON w.EmployeeID = p.EmployeeID
                WHERE 
                    CAST(p.PunchDateTime AS DATE) = CAST(GETDATE() AS DATE)
                GROUP BY 
                    w.EmployeeID, w.Name, w.MobileNo, CAST(p.PunchDateTime AS DATE)
            """
            
            df = pd.read_sql(query, conn)
            conn.close()
            return df
        except Exception as e:
            logging.error(f"Error fetching attendance data: {str(e)}")
            return None

    def determine_shift(self, time_str):
        if not pd.isna(time_str):
            time_obj = pd.to_datetime(time_str).time()
            if time_obj >= pd.to_datetime('06:00').time() and time_obj < pd.to_datetime('14:00').time():
                return 'A Shift (6am-2pm)'
            elif time_obj >= pd.to_datetime('14:00').time() and time_obj < pd.to_datetime('22:00').time():
                return 'B Shift (2pm-10pm)'
            elif time_obj >= pd.to_datetime('22:00').time() or time_obj < pd.to_datetime('06:00').time():
                return 'C Shift (10pm-6am)'
        return 'General Shift'

    def process_and_export(self):
        try:
            logging.info("Starting attendance processing...")
            
            # Get the data
            df = self.get_attendance_data()
            if df is None or df.empty:
                logging.warning("No attendance data found for today")
                return

            # Add shift information
            df['Shift'] = df['FirstInTime'].apply(self.determine_shift)

            # Calculate duration
            df['FirstInTime'] = pd.to_datetime(df['FirstInTime'])
            df['LastOutTime'] = pd.to_datetime(df['LastOutTime'])
            df['Duration'] = (df['LastOutTime'] - df['FirstInTime']).astype(str)

            # Format datetime columns
            df['FirstInTime'] = df['FirstInTime'].dt.strftime('%Y-%m-%d %H:%M:%S')
            df['LastOutTime'] = df['LastOutTime'].dt.strftime('%Y-%m-%d %H:%M:%S')

            # Export to Excel
            try:
                if os.path.exists(self.excel_file):
                    # Read existing Excel file
                    existing_df = pd.read_excel(self.excel_file)
                    # Append new data
                    combined_df = pd.concat([existing_df, df]).drop_duplicates(
                        subset=['EmployeeID', 'PunchDate'], 
                        keep='last'
                    )
                else:
                    combined_df = df

                # Sort by date and employee ID
                combined_df = combined_df.sort_values(['PunchDate', 'EmployeeID'])
                
                # Export to Excel with formatting
                with pd.ExcelWriter(self.excel_file, engine='openpyxl') as writer:
                    combined_df.to_excel(writer, index=False, sheet_name='Attendance Report')
                    
                    # Auto-adjust columns width
                    worksheet = writer.sheets['Attendance Report']
                    for idx, col in enumerate(combined_df.columns):
                        max_length = max(
                            combined_df[col].astype(str).apply(len).max(),
                            len(str(col))
                        )
                        worksheet.column_dimensions[chr(65 + idx)].width = max_length + 2

                logging.info(f"Data successfully exported to {self.excel_file}")
            except Exception as e:
                logging.error(f"Error exporting to Excel: {str(e)}")

        except Exception as e:
            logging.error(f"Error in process_and_export: {str(e)}")

def main():
    processor = AttendanceProcessor()
    
    # Schedule the job to run every 5 minutes
    schedule.every(5).minutes.do(processor.process_and_export)
    
    logging.info("Attendance processor started. Press Ctrl+C to exit.")
    
    # Run the first time immediately
    processor.process_and_export()
    
    # Keep the script running
    while True:
        schedule.run_pending()
        time.sleep(1)

if __name__ == "__main__":
    main() 