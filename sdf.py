import pandas as pd

# Read the original CSV file
df = pd.read_csv('Flight_delay.csv')

# Get the first 10 rows
first_10_rows = df.head(10)

# Save to a new CSV file
first_10_rows.to_csv('Flight_delay_first_10.csv', index=False)

print(f"Successfully copied first 10 rows to 'Flight_delay_first_10.csv'")
print(f"Original file has {len(df)} rows")