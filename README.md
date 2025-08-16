# Attendance Processing System

This system automatically processes punch-in and punch-out data from SQL Server and exports it to Excel. It calculates first in-time and last out-time for each worker per day, along with their shift information.

## Features

- Automatic data fetching from SQL Server
- Processes multiple shifts (A, B, C, and General shifts)
- Calculates work duration
- Exports data to Excel with proper formatting
- Runs continuously with automatic updates every 5 minutes
- Maintains log files for tracking and debugging

## Prerequisites

- Python 3.8 or higher
- SQL Server with attendance data
- Required Python packages (installed via requirements.txt)

## Setup Instructions

1. Install the required Python packages:
   ```bash
   pip install -r requirements.txt
   ```

2. Create a `.env` file in the project root with your database credentials:
   ```
   DB_SERVER=your_server_name
   DB_DATABASE=your_database_name
   DB_USERNAME=your_username
   DB_PASSWORD=your_password
   ```

3. Ensure your SQL Server database has the following tables:
   - Workers (EmployeeID, Name, MobileNo)
   - PunchData (EmployeeID, PunchDateTime, PunchType)

## Running the Application

1. Start the application:
   ```bash
   python attendance_processor.py
   ```

2. The script will:
   - Run immediately upon starting
   - Continue running and update every 5 minutes
   - Create/update 'attendance_report.xlsx'
   - Generate logs in 'attendance.log'

## Output

The Excel file (attendance_report.xlsx) will contain:
- Employee ID
- Name
- Mobile Number
- Punch Date
- First In Time
- Last Out Time
- Shift
- Duration

## Troubleshooting

Check the attendance.log file for any errors or issues. Common issues might include:
- Database connection problems
- Missing or incorrect environment variables
- Excel file being open while trying to write to it

## Note

Make sure the SQL Server credentials have appropriate permissions to access the required tables. 