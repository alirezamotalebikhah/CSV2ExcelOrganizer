import pandas as pd

# Read the CSV file and handle repeated headers
file_path = "Line_data1.csv"  # Replace with your file path
data = []
current_line = None

with open(file_path, 'r') as file:
    for line in file:
        line = line.strip()
        if line.startswith('Line,busnam,voltage,angle'):
            continue  # Skip header rows
        parts = line.split(',')
        if len(parts) == 4:
            line_num, bus_num, voltage, angle = parts
            data.append({
                'Line': int(line_num),
                'busnam': int(bus_num),
                'voltage': float(voltage),
                'angle': float(angle)
            })

# Convert to DataFrame
df = pd.DataFrame(data)

# Get unique lines and buses
lines = sorted(df['Line'].unique())  # Get unique line numbers
buses = sorted(df['busnam'].unique())  # Get unique bus numbers (1 to 33)

# Create column names for the output DataFrame
columns = ['Line']
for bus in buses:
    columns.append(f'Bus_{bus}_Voltage')
    columns.append(f'Bus_{bus}_Angle')

# Initialize empty DataFrame
df_output = pd.DataFrame(columns=columns)

# Fill the DataFrame
for line in lines:
    # Filter data for the current line
    line_data = df[df['Line'] == line]

    # Create a row for the current line
    row = {'Line': line}

    # Fill voltage and angle for each bus
    for bus in buses:
        bus_data = line_data[line_data['busnam'] == bus]
        if not bus_data.empty:
            row[f'Bus_{bus}_Voltage'] = bus_data['voltage'].iloc[0]
            row[f'Bus_{bus}_Angle'] = bus_data['angle'].iloc[0]
        else:
            row[f'Bus_{bus}_Voltage'] = None  # If bus data is missing
            row[f'Bus_{bus}_Angle'] = None

    # Append row to DataFrame
    df_output = pd.concat([df_output, pd.DataFrame([row])], ignore_index=True)

# Save DataFrame to Excel
output_file = "output.xlsx"  # Output file name
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    df_output.to_excel(writer, sheet_name='0.01', index=False)

print("Excel file successfully saved as output.xlsx!")