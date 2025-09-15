import pandas as pd
import numpy as np
import os

# File paths
raw_file = 'C:/Users/PC/OneDrive/Desktop/Financial_Dashboard/Financial_Transactions.xlsx'
cleaned_file = 'C:/Users/PC/OneDrive/Desktop/Financial_Dashboard/Financial_Transactions_Cleaned.xlsx'
summary_file = 'C:/Users/PC/OneDrive/Desktop/Financial_Dashboard/Financial_Transactions_Summary.xlsx'

def process_data():
    # Load new raw data
    df_new = pd.read_excel(raw_file)
    
    # If cleaned file exists, load old cleaned data to append
    if os.path.exists(cleaned_file):
        df_old = pd.read_excel(cleaned_file)
        df = pd.concat([df_old, df_new], ignore_index=True)
        df = df.drop_duplicates(subset=['TransactionID'])  # avoid duplicates
    else:
        df = df_new.copy()

    # Augment dataset (extra columns)
    categories = ['Sales', 'Salary', 'Rent', 'Utilities', 'Marketing', 'Loan Repayment']
    regions = ['Nairobi', 'Mombasa', 'Kisumu']
    df['Category'] = np.random.choice(categories, size=len(df))
    df['Region'] = np.random.choice(regions, size=len(df))

    # Date/Month for grouping
    df['Date'] = pd.to_datetime(df['Timestamp']).dt.date
    df['Month'] = pd.to_datetime(df['Timestamp']).dt.to_period('M')

    # KPIs
    df['Revenue'] = df.apply(lambda x: x['TransactionAmount'] if x['TransactionType'] in ['transfer', 'deposit'] else 0, axis=1)
    df['Expenses'] = df.apply(lambda x: x['TransactionAmount'] if x['TransactionType'] in ['withdrawal', 'payment'] else 0, axis=1)
    df['GrossProfit'] = df['Revenue'] - df.apply(lambda x: x['TransactionAmount'] if x['Category'] in ['Sales', 'Marketing'] else 0, axis=1)
    df['NetProfit'] = df['Revenue'] - df['Expenses']
    df['CashFlow'] = df['Revenue'] - df['Expenses']

    # Aggregations
    daily_summary = df.groupby(['Date']).agg({
        'Revenue': 'sum',
        'Expenses': 'sum',
        'NetProfit': 'sum',
        'CashFlow': 'sum',
        'AccountBalance': 'last'
    }).reset_index()

    monthly_summary = df.groupby(['Month', 'Category']).agg({
        'Revenue': 'sum',
        'Expenses': 'sum',
        'NetProfit': 'sum',
        'CashFlow': 'sum',
        'AccountBalance': 'last'
    }).reset_index()

    # Save cleaned dataset
    df.to_excel(cleaned_file, sheet_name='cleaned_data', index=False)
    print("Cleaned file saved")

    # Save summaries
    with pd.ExcelWriter(summary_file, engine='openpyxl') as writer:
        daily_summary.to_excel(writer, sheet_name='daily_summary', index=False)
        monthly_summary.to_excel(writer, sheet_name='monthly_summary', index=False)
    print("Summaries saved")

if __name__ == "__main__":
    process_data()
    print("ETL Automation Run Completed")
