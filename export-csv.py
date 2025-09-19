import json
import pandas as pd
from datetime import datetime

# Load the JSON data from file
with open('response.json', 'r') as file:
    data = json.load(file)

# Extract the users array
users = data.get('data', [])

# Convert to DataFrame
df = pd.DataFrame(users)

# Optional: Format datetime columns for better readability
datetime_columns = ['premium_expiration_date', 'createdAt', 'updatedAt']
for col in datetime_columns:
    if col in df.columns:
        df[col] = pd.to_datetime(df[col]).dt.strftime('%Y-%m-%d %H:%M:%S')

# Reorder columns for better organization (optional)
column_order = [
    '_id', 'first_name', 'last_name', 'email', 'phone_number', 
    'business_name', 'country', 'city', 'tin', 'license_number',
    'job_position', 'subscription_plan', 'premium_expiration_date',
    'role', 'verified', 'status', 'is_app_user',
    'device_type', 'device_manufacturer', 'system_version', 'device_ip_address',
    'shop_ids', 'privileges', 'createdAt', 'updatedAt'
]

# Only include columns that exist in the DataFrame
column_order = [col for col in column_order if col in df.columns]

# Export to Excel with auto-adjusted column widths
with pd.ExcelWriter('users_data.xlsx', engine='xlsxwriter') as writer:
    df[column_order].to_excel(writer, index=False, sheet_name='Users')
    
    # Auto-adjust column widths
    worksheet = writer.sheets['Users']
    for i, col in enumerate(df[column_order].columns):
        max_len = max((
            df[col].astype(str).map(len).max(),  # max value length
            len(str(col))                         # column name length
        )) + 1  # add a little extra space
        worksheet.set_column(i, i, max_len)

# Export to CSV
df[column_order].to_csv('users_data.csv', index=False)

print("Data exported successfully to users_data.xlsx and users_data.csv")