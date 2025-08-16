import pandas as pd
import os

# Path to the folder containing CSV files
folder_path = r"C:\Users\ASUS\Desktop\works\Kamran\python\pythonProject1\New folder (2)\New folder (2)\50"

# Output Excel file
output_file = "output_50.xlsx"

# List of files to process (Line_data1.csv to Line_data5.csv)
files_to_process = [f"Line_data{i}.csv" for i in range(1, 101)]

# Create Excel writer object
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    # Track processed files
    processed_files = []

    # Iterate through the specified files
    for filename in files_to_process:
        if os.path.exists(os.path.join(folder_path, filename)):
            # Extract the number from filename (e.g., Line_data1.csv -> 1)
            try:
                file_number = filename.replace("Line_data", "").replace(".csv", "").strip()
                sheet_name = f"0.{file_number.zfill(2)}"  # Format as 0.01, 0.02, ..., 0.05
            except ValueError as e:
                print(f"Error in filename {filename}: {e}. Skipping...")
                continue

            # Read and process the CSV file
            file_path = os.path.join(folder_path, filename)
            data = []
            try:
                with open(file_path, 'r', encoding='utf-8-sig') as file:
                    for line in file:
                        line = line.strip()
                        if not line or line.startswith('Line,busnam,voltage,angle'):
                            continue  # Skip empty lines or header rows
                        parts = line.split(',')
                        if len(parts) >= 4:  # Allow extra columns, take first 4
                            try:
                                line_num, bus_num, voltage, angle = parts[:4]
                                if line_num and bus_num and voltage and angle:  # Check non-empty
                                    data.append({
                                        'Line': int(line_num),
                                        'busnam': int(bus_num),
                                        'voltage': float(voltage),
                                        'angle': float(angle)
                                    })
                                else:
                                    print(f"Empty field in file {filename}, line: {line}. Skipping...")
                            except ValueError as e:
                                print(f"Error in file {filename}, line: {line}. Skipping... ({e})")
                                continue
                        else:
                            print(f"Invalid line in file {filename}: {line}. Skipping...")
                            continue
            except Exception as e:
                print(f"Failed to process file {filename}: {e}")
                continue

            # Convert to DataFrame
            if not data:
                print(f"No valid data found in file {filename}. Skipping...")
                continue
            df = pd.DataFrame(data)

            # Get unique lines and buses
            lines = sorted(df['Line'].unique())
            buses = sorted(df['busnam'].unique())

            # Create column names for the output DataFrame
            columns = ['Line']
            for bus in buses:
                columns.append(f'Bus_{bus}_Voltage')
                columns.append(f'Bus_{bus}_Angle')

            # Initialize empty DataFrame
            df_output = pd.DataFrame(columns=columns)

            # Fill the DataFrame
            for line in lines:
                line_data = df[df['Line'] == line]
                row = {'Line': line}
                for bus in buses:
                    bus_data = line_data[line_data['busnam'] == bus]
                    if not bus_data.empty:
                        row[f'Bus_{bus}_Voltage'] = bus_data['voltage'].iloc[0]
                        row[f'Bus_{bus}_Angle'] = bus_data['angle'].iloc[0]
                    else:
                        row[f'Bus_{bus}_Voltage'] = None
                        row[f'Bus_{bus}_Angle'] = None
                df_output = pd.concat([df_output, pd.DataFrame([row])], ignore_index=True)

            # Write to Excel sheet
            df_output.to_excel(writer, sheet_name=sheet_name, index=False)
            processed_files.append(filename)
            print(f"Processed file {filename} into sheet {sheet_name}")
        else:
            print(f"File {filename} not found in folder. Skipping...")

    # Print any missing files
    missing_files = [f for f in files_to_process if f not in processed_files]
    if missing_files:
        print(f"Missing or unprocessed files: {missing_files}")

print(f"Excel file successfully saved as {output_file}!")