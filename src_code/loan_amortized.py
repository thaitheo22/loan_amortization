import numpy_financial as npf 
import numpy as np 
import pandas as pd
from datetime import datetime, timedelta
import openpyxl

src = r'D:\workspace\loan_amortized\bank_loans.xlsx'

def transform(path):
    df = pd.read_excel(path)
    
    # --------------------------------------------------------
    
    df.columns = df.columns.str.strip().str.lower()
    obj_cols = df.select_dtypes(include='object').columns
    df[obj_cols] = df[obj_cols].apply(lambda x: x.str.strip())
    
    # --------------------------------------------------------
    
    df['ngay_dao_han'] = df.apply(
        lambda r: r['ngay_giai_ngan'] + pd.DateOffset(months=r['nper']),
        axis=1
    )
    # --------------------------------------------------------
    df['balance_id'] = df['bank_name'].str.lower() + "_" + df['balance_id'].astype(str)
    
    df = df.drop(columns=['bank_name'])
    
    # --------------------------------------------------------
    # check dao han 
    def check_dao_han(x):
        if x >= datetime.now():
            return 'upcoming'
        else:
            return 'over'
    df['check'] = df['ngay_dao_han'].apply(check_dao_han)
    
    df = df.loc[df['check']=='upcoming']
    
    return df



def loan_amortization(path):
    
    loan_list = transform(path)
    loan_amort_lst = {}

    for row in loan_list.itertuples():
        loan_amortization_tb = []    
        
        pv = row.pv 
        annual_rate = row.int_rate
        nper = int(row.nper)   
        
        monthly_rate = annual_rate / 12
        
        pmt = -npf.pmt(monthly_rate, nper, pv)

        balance_id = row.balance_id
        dates = row.ngay_giai_ngan
        begin_balance = pv
        
        for i in range(nper): 
            period = i + 1
            
            payment = pmt
            interest = begin_balance * monthly_rate
            principal = payment - interest
            end_balance = begin_balance - principal
            
            loan_amortization_tb.append([
                period, balance_id, dates,
                begin_balance, payment,
                interest, principal, end_balance
            ])
            begin_balance = end_balance 
            dates += pd.DateOffset(months=1)
            
        cols = ["period", "name", "dates", "begin_balance", "payment", "interest", "principal", "end_balance"]
        loan_df = pd.DataFrame(loan_amortization_tb, columns=cols)

        loan_amort_lst[loan_df['name'][0]] = loan_df
    
    return loan_amort_lst, [monthly_rate, nper, pv, pmt]



def get_due(path):
    loan_amortized_list, _ = loan_amortization(path)
    get_loan = []
    
    for _, loan in loan_amortized_list.items():        
        loan['due_days'] = (loan['dates'] - datetime.now()).dt.days 
        loan = loan.loc[(loan['due_days'] <= 30) & (loan['due_days'] >= 0)][['period', 'name', 'dates', 'payment', 'due_days']]
        
        get_loan.append(loan)

    due_days = pd.concat(get_loan)
    due_days = due_days.sort_values(by='due_days')
    due_days['payment'] = due_days['payment'].round(2)
    
    return due_days




    
     

