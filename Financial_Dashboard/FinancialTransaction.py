import pandas as pd 
import numpy as np

# Loading
df = pd.read_excel('C:/Users/PC/OneDrive/Desktop/Financial_Dashboard/Financial_Transactions.xlsx')

# Quick check
print(df.head())
print(df.info())

# Augment dataset (extra columns)
categories = ['Sales', 'Salary', 'Rent', 'Utilities', 'Marketing', 'Loan Repayment']
regions = ['Nairobi', 'Mombasa', 'Kisumu']

df['Category'] = np.random.choice(categories, size=len(df))
df['Region'] = np.random.choice(regions, size=len(df))

# Date/Month for grouping
df['Date'] = pd.to_datetime(df['Timestamp']).dt.date
df['Month'] = pd.to_datetime(df['Timestamp']).dt.to_period('M')

## KPIs
# Revenue: inflows
df['Revenue'] = df.apply(lambda x: x['TransactionAmount'] if x['TransactionType'] in ['transfer', 'deposit'] else 0, axis=1)

# Expenses: outflows
df['Expenses'] = df.apply(lambda x: x['TransactionAmount'] if x['TransactionType'] in ['withdrawal', 'payment'] else 0, axis=1)

# Gross Profit = Revenue - (direct costs e.g. Sales & Marketing)
df['GrossProfit'] = df['Revenue'] - df.apply(
    lambda x: x['TransactionAmount'] if x['Category'] in ['Sales', 'Marketing'] else 0, axis=1
)

# Net Profit = Revenue - All Expenses
df['NetProfit'] = df['Revenue'] - df['Expenses']

# Cash Flow = Running balance effect
df['CashFlow'] = df['Revenue'] - df['Expenses']

## Aggregation
# Daily summary
daily_summary = df.groupby(['Date']).agg({
    'Revenue': 'sum',
    'Expenses': 'sum',
    'NetProfit': 'sum',
    'CashFlow': 'sum',
    'AccountBalance': 'last'
}).reset_index()

# Monthly by Category
monthly_summary = df.groupby(['Month', 'Category']).agg({
    'Revenue': 'sum',
    'Expenses': 'sum',
    'NetProfit': 'sum',
    'CashFlow': 'sum',
    'AccountBalance': 'last'
}).reset_index()

# Save cleaned dataset
cleaned_file = 'C:/Users/PC/OneDrive/Desktop/Financial_Dashboard/Financial_Transactions_Cleaned.xlsx'
df.to_excel(cleaned_file, sheet_name='cleaned_data', index=False)
print("Cleaned file saved")

# Save summaries (daily + monthly)
summary_file = 'C:/Users/PC/OneDrive/Desktop/Financial_Dashboard/Financial_Transactions_Summary.xlsx'
with pd.ExcelWriter(summary_file, engine='openpyxl') as writer:
    daily_summary.to_excel(writer, sheet_name='daily_summary', index=False)
    monthly_summary.to_excel(writer, sheet_name='monthly_summary', index=False)

print("Summaries saved")
