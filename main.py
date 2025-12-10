import os
import pandas as pd
from datetime import datetime
from channel_mapping import CHANNEL_MAP

# Base folder and sheets location
base_folder = r"F:\Shuja\NAS Management\2025\11-Nov"
sheets_folder = os.path.join(base_folder, "Sheets")
output_file = os.path.join(base_folder, "Outsource.xlsx")

# Required columns
required_columns = ["channel id", "channel name", "date", "start time", "end time", "remarks", "status"]
columns_to_keep = ["Channel ID", "Channel Name", "Date", "Start Time", "End Time", "Remarks", "Status"]

# Store data
filtered_data = pd.DataFrame(columns=columns_to_keep)

# Track skipped files
skipped_files = []

# Process each file
for file_name in os.listdir(sheets_folder):
    if file_name.endswith(".xlsx") or file_name.endswith(".xls"):
        file_path = os.path.join(sheets_folder, file_name)

        try:
            df = pd.read_excel(file_path, engine='openpyxl')

            # Normalize columns
            df.columns = [col.strip().lower() for col in df.columns]

            # Check for required columns
            if not all(col in df.columns for col in required_columns):
                skipped_files.append((file_name, "Missing required columns"))
                continue

            # Filter where status is NOT ok
            df = df[df['status'].str.lower() != 'ok']

            # Format date
            df['date'] = pd.to_datetime(df['date'], errors='coerce').dt.strftime('%#d-%b-%y')
            df['channel id'] = df['channel id'].astype(str)

            # Rebuild to match target column casing
            df_clean = pd.DataFrame({
                "Channel ID": df["channel id"],
                "Channel Name": df["channel id"].map(CHANNEL_MAP),
                "Date": df["date"],
                "Start Time": df["start time"],
                "End Time": df["end time"],
                "Remarks": df["remarks"],
                "Status": df["status"]
            })

            filtered_data = pd.concat([filtered_data, df_clean], ignore_index=True)

        except Exception as e:
            skipped_files.append((file_name, str(e)))

# Save final output
filtered_data.to_excel(output_file, index=False, engine='openpyxl')
print(f"Filtered data saved to: {output_file}")

# Report skipped files
if skipped_files:
    print("\n⚠️ Skipped Files:")
    for fname, reason in skipped_files:
        print(f"  - {fname}: {reason}")
else:
    print("\n✅ All files processed successfully.")
