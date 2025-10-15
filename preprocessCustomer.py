import os
import pandas as pd
from tqdm import tqdm
tqdm.pandas()

map_kna1 = {
    "KUNNR": "Customer",
    "LAND1": "Country",
    "NAME1": "Name 1",
    "NAME2": "Name 2",
    "TELF1": "Telephone 1",
    "TELF2": "Telephone 2",
    "ORT01": "City",
    "STRAS": "Street",
    "ADRNR": "Address",   # Links to ADRC table for full address details
    "PSTLZ": "Postal Code",
    "PFACH": "PO Box",
    "PSTL2": "P.O. Box Postal Code",
    "KTOKD": "Account group",
    "STCD3": "Tax Number 3",
    "STCD1": "Tax Number 1",
    "STCEG": "VAT Registration No.",
    "BRSCH": "Industry",
    "ANRED": "Title",
    "ERNAM": "Created by",
    "ERDAT": "Created on",
    "KATR2": "Attribute 2"  # Could be KNVV/KNVP extension or Z-field
}

map_knb1 = {
    "KUNNR": "Customer",
    "BUKRS": "Company Code",
    "ERNAM": "Created by",
    "ERDAT": "Created on",
    "AKONT": "Reconciliation acct",
    "ZTERM": "Terms of Payment"
}

map_knkk = {
    "KUNNR": "Customer",
    "KLIMK": "Credit limit",
    "ERNAM": "Created by",
    "ERDAT": "Created on"
}

map_knvv = {
    "KUNNR": "Customer",
    "ERNAM": "Created By",
    "ERDAT": "Created On",
    "KTGRD": "Cust.Acct.Assg.Group",
    "AUFSD": "Order block for sales area",
    "VKORG": "Sales Organization",
    "VTWEG": "Distribution Channel",
    "SPART": "Division",
    "KALKS": "Cust.pric.procedure",
    "INCO1": "Incoterms",
    "INCO2": "Incoterms (Part 2)",
    "VSBED": "Shipping Conditions"
}

map_knb5 = {
    "KUNNR": "Customer",
    "MAHNA": "Dunning Procedure",
    "BUKRS": "Company Code"
}

map_adr6 = {
    "ADDRNUMBER": "Address Number",              
    "SMTP_ADDR": "E-Mail Address"
}

map_knb5 = {
    "KUNNR": "Customer",
    "MAHNA": "Dunning Procedure",
    "BUKRS": "Company Code"
}


def checkActive(table, row, activeList : list, visited : set, *cols):
    res = False
    for col in cols:
        if not (pd.isnull(row[col]) or str(row[col]).strip() == '' or str(row[col]).lower() == 'nan'):
            res = res or row[col]

    # if res:
    #     if 'SAP_Account_Number__c' in row.index.to_list():
    #         val = row['SAP_Account_Number__c']
    #     else:
    #         val = row['Customer']
            
    #     if val in visited:
    #         pass
    #     else:
    #         activeList.append(val)
    #         visited.add(val)
    return res

# def classifyActive(table, row, active: list):
#     if 'SAP_Account_Number__c' in row.index.to_list():
#         return row['SAP_Account_Number__c'] in active
#     else: 
#         return row['Customer'] in active

def preprocessCustomerData(customerMaster):
    try:
        kna1 = pd.read_excel(customerMaster, sheet_name='KNA1', dtype=str).rename(columns=map_kna1)
        knb1 = pd.read_excel(customerMaster, sheet_name='KNB1', dtype=str).rename(columns=map_knb1)
        knkk = pd.read_excel(customerMaster, sheet_name='KNKK', dtype=str).rename(columns=map_knkk)
        knvv = pd.read_excel(customerMaster, sheet_name='KNVV', dtype=str).rename(columns=map_knvv)
        # knvk = pd.read_excel(customerMaster, sheet_name='KNVK').rename(columns=map_knvk)
        knb5 = pd.read_excel(customerMaster, sheet_name='KNB5', dtype=str).rename(columns=map_knb5)
        adr6 = pd.read_excel(customerMaster, sheet_name='ADR6', dtype=str).rename(columns=map_adr6)
        # account = pd.read_excel(customerMaster, sheet_name='ACCOUNT')
    # contact = pd.read_excel(customerMaster, sheet_name='CONTACT')
    except:
        kna1 = pd.read_excel(customerMaster, sheet_name='KNA1', dtype=str)
        knb1 = pd.read_excel(customerMaster, sheet_name='KNB1', dtype=str)
        knkk = pd.read_excel(customerMaster, sheet_name='KNKK', dtype=str)
        knvv = pd.read_excel(customerMaster, sheet_name='KNVV', dtype=str)
        # knvk = pd.read_excel(customerMaster, sheet_name='KNVK').rename(columns=map_knvk)
        knb5 = pd.read_excel(customerMaster, sheet_name='KNB5', dtype=str)
        adr6 = pd.read_excel(customerMaster, sheet_name='ADR6', dtype=str)
        
    output_dir = "/".join(customerMaster.split('/')[:-1])
    
    output_path = os.path.join(output_dir, 'activeCustomerMaster.xlsx')
    tables = [kna1, knb1, knvv, knkk, knb5, adr6]
    sheets = ["KNA1", 'KNB1', "KNVV", 'KNKK', 'KNB5', 'ADR6'] #, 'ACCOUNT', 'CONTACT']
    
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        for idx, table in enumerate(tables):
            table.to_excel(writer, sheet_name=sheets[idx], index=False)
            
    return output_path
    
    # activeCustomers = []
    # visited = set()
    
    # kna1['IsActive'] = kna1.progress_apply(lambda row: checkActive(kna1, row, activeCustomers, visited,
    #                                             'Open Pipeline', 'All Time Customer', 'Open Project?',
    #                                             'Open Sales Order?', 'Open Invoices'), axis=1)
    # account['IsActive'] = account.progress_apply(lambda row: checkActive(kna1, row, activeCustomers, visited,
    #                                                'Open Pipeline', 'All Time Customer', 'Open Project?',
    #                                                'Open Sales Order?', 'Open Invoices'), axis=1)
    # knb1['IsActive'] = knb1.progress_apply(lambda row: checkActive(kna1, row, activeCustomers, visited,
    #                                                'Open Pipeline', 'All Time Customer', 'Open Project?',
    #                                                'Open Sales Order?', 'Open Invoices'), axis=1)
    # knkk['IsActive'] = knkk.progress_apply(lambda row: checkActive(kna1, row, activeCustomers, visited,
    #                                                'Open Pipeline', 'All Time Customer', 'Open Project?',
    #                                                'Open Sales Order?', 'Open Invoices'), axis=1)
    # knvv['IsActive'] = knvv.progress_apply(lambda row: checkActive(kna1, row, activeCustomers, visited,
    #                                                'Open Pipeline', 'All Time Customer', 'Open Project?',
    #                                                'Open Sales Order?', 'Open Invoices'), axis=1)
    # knvk['IsActive'] = knvk.progress_apply(lambda row: checkActive(kna1, row, activeCustomers, visited,
    #                                                'Open Pipeline', 'All Time Customer', 'Open Project?',
    #                                                'Open Sales Order?', 'Open Invoices'), axis=1)
    # knb5['IsActive'] = knb5.progress_apply(lambda row: checkActive(kna1, row, activeCustomers, visited,
    #                                                'Open Pipeline', 'All Time Customer', 'Open Project?',
    #                                                'Open Sales Order?', 'Open Invoices'), axis=1)
    # adr6['IsActive'] = adr6.progress_apply(lambda row: checkActive(kna1, row, activeCustomers, visited,
    #                                                'Open Pipeline', 'All Time Customer', 'Open Project?',
    #                                                'Open Sales Order?', 'Open Invoices'), axis=1)
    # contact['IsActive'] = contact.progress_apply(lambda row: checkActive(kna1, row, activeCustomers, visited,
    #                                                'Open Pipeline', 'All Time Customer', 'Open Project?',
    #                                                'Open Sales Order?', 'Open Invoices'), axis=1)
    
    # # kna1['IsActive'] = kna1.progress_apply(lambda row: classifyActive(kna1, row, activeCustomers), axis=1)
    # # knb1['IsActive'] = knb1.progress_apply(lambda row: classifyActive(knb1, row, activeCustomers), axis=1)
    # # knvv['IsActive'] = knvv.progress_apply(lambda row: classifyActive(knvv, row, activeCustomers), axis=1)
    # # knvk['IsActive'] = knvk.progress_apply(lambda row: classifyActive(knvk, row, activeCustomers), axis=1)
    # # knkk['IsActive'] = knkk.progress_apply(lambda row: classifyActive(knkk, row, activeCustomers), axis=1)
    # # knb5['IsActive'] = knb5.progress_apply(lambda row: classifyActive(knb5, row, activeCustomers), axis=1)
    # # adr6['IsActive'] = adr6.progress_apply(lambda row: classifyActive(adr6, row, activeCustomers), axis=1)
    # # account['IsActive'] = account.progress_apply(lambda row: classifyActive(account, row, activeCustomers), axis=1)
    # # contact['IsActive'] = contact.progress_apply(lambda row: classifyActive(contact, row, activeCustomers), axis=1)

    # # Comment [line 62 - 76] for Active Customer output
    # kna1_active = kna1[kna1['IsActive']==True]
    # knb1_active = knb1[knb1['IsActive']==True]
    # knkk_active = knkk[knkk['IsActive']==True]
    # knvv_active = knvv[knvv['IsActive']==True]
    # knvk_active = knvk[knvk['IsActive']==True]
    # knb5_active = knb5[knb5['IsActive']==True]
    # adr6_active = adr6[adr6['IsActive']==True]
    # account_active = account[account['IsActive']==True]
    # contact_active = contact[contact['IsActive']==True]
    
    # output_dir = "/".join(customerMaster.split('/')[:-1])
    # output_path = os.path.join(output_dir, 'activeCustomerMaster.xlsx')
    # tables = [kna1_active, knb1_active, knvv_active, knkk_active, knvk_active, knb5_active, adr6_active, 
    #           account_active, contact_active]
    # sheets = ["KNA1", 'KNB1', "KNVV", 'KNKK', 'KNVK', 'KNB5', 'ADR6', 'ACCOUNT', 'CONTACT']
    
    # # Comment [line 79 - 93] for Inactive Customer output
    # # kna1_inactive = kna1[kna1['IsActive']==False]
    # # knb1_inactive = knb1[knb1['IsActive']==False]
    # # knkk_inactive = knkk[knkk['IsActive']==False]
    # # knvv_inactive = knvv[knvv['IsActive']==False]
    # # knvk_inactive = knvk[knvk['IsActive']==False]
    # # knb5_inactive = knb5[knb5['IsActive']==False]
    # # adr6_inactive = adr6[adr6['IsActive']==False]
    # # account_inactive = account[account['IsActive']==False]
    # # contact_inactive = contact[contact['IsActive']==False]
    
    # # output_dir = "/".join(customerMaster.split('/')[:-1])
    # # output_path = os.path.join(output_dir, 'inactiveCustomerMaster.xlsx')
    # # tables = [kna1_inactive, knb1_inactive, knvv_inactive, knkk_inactive, knvk_inactive, knb5_inactive, adr6_inactive, 
    # #           account_inactive, contact_inactive]
    # # sheets = ["KNA1", 'KNB1', "KNVV", 'KNKK', 'KNVK', 'KNB5', 'ADR6', 'ACCOUNT', 'CONTACT']
 
    # with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    #     for idx, table in enumerate(tables):
    #         table.to_excel(writer, sheet_name=sheets[idx], index=False)
            
    # return output_path