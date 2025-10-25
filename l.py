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
EXCEL_OUTPUT = "flight_performance_results.xlsx"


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
    # Additional cache clearing measures
    if os.path.exists(DB_FILE + "-wal"):
        os.remove(DB_FILE + "-wal")
    if os.path.exists(DB_FILE + "-shm"):
        os.remove(DB_FILE + "-shm")


def query_flights(conn, tail_number, start_date, end_date):
    """Query flights within date range"""
    cursor = conn.cursor()
    query = '''
    SELECT origin, destination, date, dep_delay, arr_delay
    FROM flights
    WHERE tail_number = ? AND date >= ? AND date <= ?
    ORDER BY date
    '''
    return cursor.execute(query, (tail_number, start_date, end_date))


def analyze_flight_delays(tail_number, start_date, end_date, verbose=False):
    """Analyze flight delays for given parameters"""
    start_time = time.time()

    try:
        conn = sqlite3.connect(DB_FILE)

        # Disable SQLite optimizations to ensure consistent timing
        conn.execute("PRAGMA synchronous = OFF")
        conn.execute("PRAGMA journal_mode = OFF")
        conn.execute("PRAGMA cache_size = -2000")  # 2MB cache

        results = query_flights(conn, tail_number, start_date, end_date)

        total_delay = 0
        cumulative_delay = 0
        flight_count = 0

        if verbose:
            print(f"\n{'Date':<12} {'Origin':<10} {'Destination':<10} {'Delay':<8} {'Cumulative':<10}")
            print("-" * 70)

        for row in results:
            origin, destination, date, dep_delay, arr_delay = row

            # Use maximum of departure and arrival delay
            delay = max(dep_delay or 0, arr_delay or 0)
            cumulative_delay += delay
            total_delay += delay
            flight_count += 1

            if verbose:
                print(f"{date:<12} {origin:<10} {destination:<10} "
                      f"{delay:<8.2f} {cumulative_delay:<10.2f}")

        end_time = time.time()
        execution_time = end_time - start_time

        avg_delay = total_delay / flight_count if flight_count > 0 else 0

        return {
            'flight_count': flight_count,
            'total_delay': total_delay,
            'avg_delay': avg_delay,
            'execution_time': execution_time
        }

    except Exception as e:
        print(f"Error in analyze_flight_delays: {str(e)}")
        return None
    finally:
        conn.close()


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


def recursive_performance_test(tail_number, base_start_date, current_months, max_months, results_list):
    """Recursively test performance for different time periods"""

    if current_months > max_months:
        return results_list

    # Calculate end date for current period
    end_date = calculate_end_date(base_start_date, current_months)

    print(f"\nTesting period: {current_months} months ({base_start_date} to {end_date})")
    print("Resetting database...")

    # Reset database to ensure clean state
    reset_database()
    clear_database_cache()

    # Small delay to ensure file system operations complete
    time.sleep(0.1)

    # Run the analysis
    result = analyze_flight_delays(tail_number, base_start_date, end_date, verbose=False)

    if result:
        result_entry = {
            'period_months': current_months,
            'start_date': base_start_date,
            'end_date': end_date,
            'flight_count': result['flight_count'],
            'total_delay': result['total_delay'],
            'avg_delay': result['avg_delay'],
            'execution_time': result['execution_time']
        }
        results_list.append(result_entry)

        print(f"Flights found: {result['flight_count']}")
        print(f"Execution time: {result['execution_time']:.4f} seconds")
    else:
        print("Analysis failed for this period.")

    # Recursive call for next period
    return recursive_performance_test(tail_number, base_start_date, current_months + 1, max_months, results_list)


def export_to_excel(results_list, filename=EXCEL_OUTPUT):
    """Export results to Excel with formatting"""
    if not results_list:
        print("No results to export.")
        return

    # Create DataFrame
    df = pd.DataFrame(results_list)

    # Create Excel writer with openpyxl engine
    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Performance Results', index=False)

        # Get workbook and worksheet
        workbook = writer.book
        worksheet = writer.sheets['Performance Results']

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


def generate_summary_stats(results_list):
    """Generate and display summary statistics"""
    if not results_list:
        return

    df = pd.DataFrame(results_list)

    print("\n" + "=" * 80)
    print("PERFORMANCE SUMMARY STATISTICS")
    print("=" * 80)

    print(f"Total test periods: {len(results_list)}")
    print(f"Date range tested: {df['start_date'].iloc[0]} to {df['end_date'].iloc[-1]}")
    print(f"Max period tested: {df['period_months'].max()} months")

    print(f"\nExecution Time Statistics:")
    print(f"  Minimum: {df['execution_time'].min():.4f} seconds")
    print(f"  Maximum: {df['execution_time'].max():.4f} seconds")
    print(f"  Average: {df['execution_time'].mean():.4f} seconds")
    print(f"  Median:  {df['execution_time'].median():.4f} seconds")

    print(f"\nFlight Count Statistics:")
    print(f"  Minimum: {df['flight_count'].min()}")
    print(f"  Maximum: {df['flight_count'].max()}")
    print(f"  Total across all periods: {df['flight_count'].sum()}")

    print("=" * 80)


def main():
    """Main function to run the performance test"""
    # Test parameters
    tail_number = "N314SW"
    base_start_date = "2019-01-01"
    max_months = 24  # Test up to 2 years

    print(f"{'=' * 80}")
    print(f"RECURSIVE FLIGHT DELAY PERFORMANCE TEST")
    print(f"{'=' * 80}")
    print(f"Tail Number: {tail_number}")
    print(f"Base Start Date: {base_start_date}")
    print(f"Testing periods: 1 month to {max_months} months")
    print(f"Output file: {EXCEL_OUTPUT}")

    # Create database backup for reset functionality
    create_database_backup()

    # Initialize results list
    results_list = []

    # Start recursive testing
    print(f"\nStarting recursive performance testing...")
    final_results = recursive_performance_test(
        tail_number,
        base_start_date,
        1,  # Start with 1 month
        max_months,
        results_list
    )

    # Generate summary statistics
    generate_summary_stats(final_results)

    # Export to Excel
    export_to_excel(final_results)

    print(f"\nPerformance test completed!")
    print(f"Results saved to: {EXCEL_OUTPUT}")


if __name__ == "__main__":
    main()