import pandas as pd 
import sys, os 
from loan_amortized import transform, loan_amortization, get_due

from pathlib import Path
parent_path = Path(__file__).parents[1]
os.makedirs(parent_path / 'report', exist_ok=True)
report_path = parent_path / 'report' / 'reports.xlsx'


from datetime import datetime
now = datetime.now().strftime('%Y%m%d%H%M%S')


def select_file():
    for file in os.listdir(parent_path):
        if file.startswith('bank_loans') and file.endswith('.xlsx'): 
            fullpath_file = os.path.join(parent_path, file)
            return fullpath_file


def import_info():
    loan_tb, loan = loan_amortization(select_file())
    balance_lst = list(loan_tb.keys())
    
    while True:
        balance_id = input(f'Input the balance code {balance_lst}: ').strip().lower()
        
        if balance_id not in balance_lst:
            print("Invalid balance code")
            continue
    
        get_loan_tb = loan_tb[balance_id]
        
        mode = 'a' if os.path.exists(report_path) else 'w'
        with pd.ExcelWriter(path=report_path, engine='openpyxl', mode=mode) as writer:
            get_loan_tb.to_excel(writer, index=False, sheet_name=f'{balance_id}_{now}')
        
        
        while True:
            exit_input = input('Exit? [0 = yes, 1 = continue]: ').strip()
            
            if exit_input in ['0', '1']:
                exit_input = int(exit_input)
                break
            else:
                print("Please enter 0 or 1.")
        
        if exit_input == 1:
            continue
        else:
            break



# ------------------------------------------------------------------------------------------------

def import_due():
    due = get_due(select_file())
    mode = 'a' if os.path.exists(report_path) else 'w'
    with pd.ExcelWriter(path=report_path, engine='openpyxl', mode=mode) as writer:
        due.to_excel(writer, index=False, sheet_name=f'due_{now}')
    



