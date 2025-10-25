import sqlite3
import pandas as pd
from datetime import datetime, timedelta
import time
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import shutil

# SQLite database file
DB_FILE = "flight_data.db"
BACKUP_DB_FILE = "flight_data_backup.db"
EXCEL_OUTPUT = "sqlite_flight_performance_results.xlsx"


def get_tail_numbers_from_csv(csv_file="Flight_delay.csv", n=200):
    """Get the first N unique tail numbers directly from CSV file"""
    try:
        import pandas as pd

        print(f"Reading tail numbers from {csv_file}...")
        df = pd.read_csv(csv_file)

        # Get unique tail numbers, drop nulls, sort, and take first N
        tail_numbers = df['TailNum'].dropna().unique()
        tail_numbers = sorted(tail_numbers)[:n]

        print(f"Retrieved {len(tail_numbers)} unique tail numbers from CSV")
        return tail_numbers

    except Exception as e:
        print(f"Error reading tail numbers from CSV: {str(e)}")
        return []


def create_database_backup():
    """Create a backup of the original database for reset purposes"""
    if os.path.exists(DB_FILE) and not os.path.exists(BACKUP_DB_FILE):
        shutil.copy2(DB_FILE, BACKUP_DB_FILE)
        print("Database backup created.")


def reset_database():
    """Reset the database to original state by restoring from backup"""
    if os.path.exists(BACKUP_DB_FILE):
        if os.path.exists(DB_FILE):
            os.remove(DB_FILE)
        shutil.copy2(BACKUP_DB_FILE, DB_FILE)
        print("Database reset to original state.")
    else:
        print("Warning: No backup database found. Cannot reset.")


def clear_database_cache():
    """Clear SQLite cache by closing and reopening connection"""
    if os.path.exists(DB_FILE + "-wal"):
        os.remove(DB_FILE + "-wal")
    if os.path.exists(DB_FILE + "-shm"):
        os.remove(DB_FILE + "-shm")


def count_flights_and_delay_for_tail_number(tail_number, start_date, end_date):
    """Count flights and calculate cumulative delay for a tail number in date range"""
    try:
        conn = sqlite3.connect(DB_FILE)

        # Disable SQLite optimizations to ensure consistent timing
        conn.execute("PRAGMA synchronous = OFF")
        conn.execute("PRAGMA journal_mode = OFF")
        conn.execute("PRAGMA cache_size = -2000")

        cursor = conn.cursor()
        query = '''
        SELECT COUNT(*) as FlightCount, 
               SUM(COALESCE(arr_delay, 0) + COALESCE(dep_delay, 0)) as CumulativeDelay
        FROM flights
        WHERE tail_number = ? AND date >= ? AND date <= ?
        '''
        cursor.execute(query, (tail_number, start_date, end_date))
        result = cursor.fetchone()
        conn.close()

        if result:
            return result[0], result[1] or 0
        else:
            return 0, 0

    except Exception as e:
        print(f"Error counting flights for {tail_number}: {str(e)}")
        return 0, 0


def calculate_end_date(start_date, months):
    """Calculate end date by adding months to start date"""
    start_dt = datetime.strptime(start_date, "%Y-%m-%d")

    # Add months
    year = start_dt.year
    month = start_dt.month + months

    # Handle year overflow
    while month > 12:
        year += 1
        month -= 12

    # Handle end of month edge cases
    day = start_dt.day
    try:
        end_dt = datetime(year, month, day)
    except ValueError:
        # If day doesn't exist in target month (e.g., Feb 30), use last day of month
        if month == 2:
            # February - handle leap year
            if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0):
                day = 29
            else:
                day = 28
        elif month in [4, 6, 9, 11]:
            day = 30
        else:
            day = 31
        end_dt = datetime(year, month, day)

    return end_dt.strftime("%Y-%m-%d")


def recursive_performance_test(tail_numbers, base_start_date, current_months, max_months, results_list):
    """Recursively test SQLite performance for different time periods"""

    if current_months > max_months:
        return results_list

    # Calculate end date for current period
    end_date = calculate_end_date(base_start_date, current_months)

    print(f"\nTesting period: {current_months} months ({base_start_date} to {end_date})")
    print("Resetting database...")

    # Reset database to ensure clean state
    reset_database()
    clear_database_cache()
    time.sleep(0.1)

    # Test ALL tail numbers, not just first 10
    test_tail_numbers = tail_numbers  # Use ALL tail numbers
    total_flights = 0
    total_delay = 0

    start_time = time.time()

    for i, tail_number in enumerate(test_tail_numbers):
        print(f"  Processing {i + 1}/{len(test_tail_numbers)}: {tail_number}")
        flight_count, cumulative_delay = count_flights_and_delay_for_tail_number(tail_number, base_start_date, end_date)
        total_flights += flight_count
        total_delay += cumulative_delay
        print(f"    Found {flight_count} flights, {cumulative_delay} total delay")

    end_time = time.time()
    total_execution_time = end_time - start_time

    result_entry = {
        'period_months': current_months,
        'flight_count': total_flights,
        'cumulative_delay': total_delay,
        'execution_time': total_execution_time
    }
    results_list.append(result_entry)

    print(f"Total flights found: {total_flights}")
    print(f"Total cumulative delay: {total_delay}")
    print(f"Total execution time: {total_execution_time:.4f} seconds")

    # Recursive call for next period
    return recursive_performance_test(tail_numbers, base_start_date, current_months + 1, max_months, results_list)


def export_to_excel(results_list, filename=EXCEL_OUTPUT):
    """Export results to Excel with formatting"""
    if not results_list:
        print("No results to export.")
        return

    # Create DataFrame
    df = pd.DataFrame(results_list)

    # Create Excel writer with openpyxl engine
    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='SQLite Performance Results', index=False)

        # Get workbook and worksheet
        workbook = writer.book
        worksheet = writer.sheets['SQLite Performance Results']

        # Define styles
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")

        # Format headers
        for cell in worksheet[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center')

        # Auto-adjust column widths
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width

        # Format execution time column with more decimal places
        execution_time_col = df.columns.get_loc('execution_time') + 1
        for row in range(2, len(df) + 2):
            cell = worksheet.cell(row=row, column=execution_time_col)
            if cell.value is not None:
                cell.number_format = '0.0000'

    print(f"Results exported to {filename}")


def generate_summary_stats(results_list, num_tail_numbers):
    """Generate and display summary statistics"""
    if not results_list:
        return

    df = pd.DataFrame(results_list)

    print("\n" + "=" * 80)
    print("SQLITE PERFORMANCE SUMMARY STATISTICS")
    print("=" * 80)

    print(f"Total test periods: {len(results_list)}")
    print(f"Tail numbers tested per period: {num_tail_numbers}")

    print(f"\nExecution Time Statistics:")
    print(f"  Minimum: {df['execution_time'].min():.4f} seconds")
    print(f"  Maximum: {df['execution_time'].max():.4f} seconds")
    print(f"  Average: {df['execution_time'].mean():.4f} seconds")
    print(f"  Median:  {df['execution_time'].median():.4f} seconds")

    print(f"\nFlight Count Statistics:")
    print(f"  Minimum: {df['flight_count'].min()}")
    print(f"  Maximum: {df['flight_count'].max()}")
    print(f"  Total across all periods: {df['flight_count'].sum()}")

    print(f"\nCumulative Delay Statistics:")
    print(f"  Minimum: {df['cumulative_delay'].min()}")
    print(f"  Maximum: {df['cumulative_delay'].max()}")
    print(f"  Total across all periods: {df['cumulative_delay'].sum()}")

    print("=" * 80)


def test_sqlite_connection():
    """Test SQLite connection before starting performance tests"""
    try:
        conn = sqlite3.connect(DB_FILE)
        cursor = conn.cursor()
        cursor.execute("SELECT 1")
        result = cursor.fetchone()
        conn.close()
        if result[0] == 1:
            print("SQLite connection successful.")
            return True
        else:
            print("SQLite connection test failed.")
            return False
    except Exception as e:
        print(f"SQLite connection failed: {str(e)}")
        return False


def inspect_database_structure():
    """Inspect the actual structure of your SQLite database"""
    try:
        conn = sqlite3.connect(DB_FILE)
        cursor = conn.cursor()

        # Check tables
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
        tables = cursor.fetchall()
        print("Tables in database:")
        for table in tables:
            print(f"  {table[0]}")

        # Check flights table structure
        if any('flights' in str(table) for table in tables):
            cursor.execute("PRAGMA table_info(flights);")
            columns = cursor.fetchall()
            print("\nFlights table columns:")
            for col in columns:
                print(f"  {col[1]} ({col[2]})")

        conn.close()

    except Exception as e:
        print(f"Error inspecting database: {str(e)}")


def main():
    """Main function to run the SQLite performance test"""
    # Simplified test parameters - MATCH Neo4j EXACTLY
    base_start_date = "2019-01-01"
    max_months = 6  # SAME as Neo4j
    num_tail_numbers = 200  # SAME as Neo4j

    print(f"{'=' * 80}")
    print(f"SQLITE FLIGHT DELAY PERFORMANCE TEST WITH CUMULATIVE DELAY")
    print(f"{'=' * 80}")
    print(f"Base Start Date: {base_start_date}")
    print(f"Testing periods: 1 month to {max_months} months")
    print(f"Output file: {EXCEL_OUTPUT}")

    # Test SQLite connection
    if not test_sqlite_connection():
        print("Cannot proceed without SQLite connection. Please check your database setup.")
        return

    # Inspect database structure first
    print("\nInspecting database structure...")
    inspect_database_structure()

    # Create database backup for reset functionality
    create_database_backup()

    # Get tail numbers from CSV file (not from database)
    print(f"\nRetrieving first {num_tail_numbers} tail numbers from CSV...")
    tail_numbers = get_tail_numbers_from_csv("Flight_delay.csv", num_tail_numbers)

    if not tail_numbers:
        print("No tail numbers found in CSV file. Please check your CSV file.")
        return

    print(f"Successfully retrieved {len(tail_numbers)} tail numbers")
    print(f"Sample tail numbers: {tail_numbers[:5]}")

    # Initialize results list
    results_list = []

    # Start recursive testing
    print(f"\nStarting SQLite performance testing...")
    final_results = recursive_performance_test(
        tail_numbers,
        base_start_date,
        1,  # Start with 1 month
        max_months,
        results_list
    )

    # Generate summary statistics
    generate_summary_stats(final_results, len(tail_numbers))  # Use actual number of tail numbers tested

    # Export to Excel
    export_to_excel(final_results)

    print(f"\nSQLite performance test completed!")
    print(f"Results saved to: {EXCEL_OUTPUT}")


if __name__ == "__main__":
    main()