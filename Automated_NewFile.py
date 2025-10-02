import pandas as pd

# File paths
master_file = "Event Attendance Tracker_2024-2026.xlsx"
event_file = "Farewell_attendees_2025_Copy.xlsx"

master_sheet = "Summer 2025"
event_sheet = "Updated_Attendees"

# Read only the Email column from both files
master_df = pd.read_excel(master_file, sheet_name=master_sheet, usecols=["Email"])
event_df  = pd.read_excel(event_file, sheet_name=event_sheet, usecols=["Email"])

# Clean Email columns
master_df['Email'] = master_df['Email'].astype(str).str.strip().str.lower()
event_df['Email']  = event_df['Email'].astype(str).str.strip().str.lower()

# Define event column
event_column = "Farewell Lunch July 18th"

# Mark YES/NO for master list
master_df[event_column] = master_df['Email'].isin(event_df['Email']).map({True: "YES", False: "NO"})

# Find attendees in event_df that are not in master_df
extra_attendees = event_df[~event_df['Email'].isin(master_df['Email'])].copy()
extra_attendees[event_column] = "YES"   # They attended even if missing from master

# Combine master_df and extra_attendees
final_df = pd.concat([master_df, extra_attendees], ignore_index=True)

# Save final output
output_file = "Event_Attendance_FarewellLunch_Only2.xlsx"
final_df.to_excel(output_file, index=False)

print(f"✅ Final file created with all emails, including extra attendees: {output_file}")
