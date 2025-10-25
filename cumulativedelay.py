import sqlite3
from datetime import datetime
import time

# SQLite database file
DB_FILE = "flight_data.db"


def query_flights(conn, tail_number, start_date, end_date):
    cursor = conn.cursor()
    query = '''
    SELECT origin, destination, date, dep_delay, arr_delay
    FROM flights
    WHERE tail_number = ? AND date >= ? AND date <= ?
    ORDER BY date
    '''
    return cursor.execute(query, (tail_number, start_date, end_date))


def main():
    # Hardcoded parameters for comparison
    tail_number = "N314SW"
    start_date = "2019-01-01"
    end_date = "2019-12-31"

    print(f"\n{'=' * 80}")
    print(f"SQLite Flight Analysis: {start_date} to {end_date}")
    print(f"{'=' * 80}")
    print(f"Analyzing tail number: {tail_number}")

    start_time = time.time()

    try:
        conn = sqlite3.connect(DB_FILE)
        results = query_flights(conn, tail_number, start_date, end_date)

        total_delay = 0
        cumulative_delay = 0
        flight_count = 0

        print(f"\n{'Date':<12} {'Origin':<10} {'Destination':<10} {'Delay':<8} {'Cumulative':<10}")
        print("-" * 70)

        for row in results:
            origin, destination, date, dep_delay, arr_delay = row

            # Use maximum of departure and arrival delay
            delay = max(dep_delay or 0, arr_delay or 0)
            cumulative_delay += delay
            total_delay += delay
            flight_count += 1

            print(f"{date:<12} {origin:<10} {destination:<10} "
                  f"{delay:<8.2f} {cumulative_delay:<10.2f}")

        end_time = time.time()
        execution_time = end_time - start_time

        print("\nSUMMARY STATISTICS")
        print("=" * 80)
        print(f"Total flights: {flight_count}")
        print(f"Total delay: {total_delay:.2f} minutes")
        print(f"Average delay: {(total_delay / flight_count if flight_count > 0 else 0):.2f} minutes")
        print(f"Execution time: {execution_time:.2f} seconds")
        print("=" * 80)

    except Exception as e:
        print(f"An error occurred: {str(e)}")
    finally:
        conn.close()


if __name__ == "__main__":
    main()