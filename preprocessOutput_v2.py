import re
import pandas as pd
import os
import ast
import logging
from azure.storage.blob import BlobServiceClient
import io
from datetime import date
 
def filter_issues(col, issues):
    filtered = issues.split(', ')
    res = []
    for i in filtered:
        if col in i:
            res.append(i)
    return ', '.join(res)
 
def load_storage_config():
    """Load ADLS storage configuration from file"""
    config_file = r"ADLS_AccessKey.txt"
    try:
        with open(config_file, 'r') as f:
            content = f.read().strip()
        if content.startswith('{'):
            storage_config = ast.literal_eval(content)
        else:
            # Parse line by line format
            config = {}
            for line in content.split('\n'):
                if ':' in line:
                    key, value = line.split(':', 1)
                    key = key.strip().strip("'\"")
                    value = value.strip().strip("',\"")
                    config[key] = value
            storage_config = config
        print(f"ADLS config loaded: {storage_config['account_name']}")
        return storage_config
    except Exception as e:
        print(f"ADLS config error: {e}")
        print(f"Expected file: {config_file}")
        return None
 
def upload_to_adls(df, blob_path, storage_config):
    """Upload DataFrame to ADLS as CSV"""
    try:
        # Create connection string
        connection_string = f"DefaultEndpointsProtocol=https;AccountName={storage_config['account_name']};AccountKey={storage_config['account_key']};EndpointSuffix=core.windows.net"
        # Create BlobServiceClient
        blob_service_client = BlobServiceClient.from_connection_string(connection_string)
        # Convert DataFrame to CSV string
        csv_buffer = io.StringIO()
        df.to_csv(csv_buffer, index=False, encoding='utf-8')
        csv_data = csv_buffer.getvalue()
        # Upload to blob
        blob_client = blob_service_client.get_blob_client(
            container=storage_config['container_name'], 
            blob=blob_path
        )
        blob_client.upload_blob(csv_data, overwrite=True)
        print(f"Successfully uploaded Summary sheet to ADLS: {blob_path}")
        return True
    except Exception as e:
        print(f"Error uploading to ADLS: {e}")
        return False
 
def preprocessOutput(df: pd.DataFrame, adls_summary: pd.DataFrame, output_path, dom, sys, tbName, mType=''):
    
    summary = []
    issues = df['Issues']
    categories = df['Issue categories']
    mapping = {}
    for i_list, c_list in zip(issues, categories):
        for issue, category in zip(i_list.split(','), c_list.split(',')):
            mapping[issue.strip()] = category.strip()
    issueList = list(sorted(set([i.strip() for i in ','.join(df['Issues'].to_list()).split(',') if i.strip()])))
    i = 1
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Results', index=False)
        for issue in issueList:
            if issue.strip().split(' ')[0].lower() == 'column':
                continue
            dimension = mapping[issue]
            filter_df = df[df['Issues'].str.contains(re.escape(f"{issue}"), na=False)]
            filter_df['Issues'] = filter_df['Issues'].progress_apply(lambda x: filter_issues(issue,x))
            summary.append({
                'S.No.' : f'Annexure {i}', 
                'Particulars' : issue, 
                'Total Records': filter_df.shape[0], 
                'Domain': dom,
                'System': sys,
                'Table Name': tbName,
                'Material Type': mType,
                'Dimension': dimension,
                'Total Rows': df.shape[0],
                'Created Date': date.today()
            })
            filter_df.to_excel(writer, sheet_name=f'Annexure {i}', index=False)
            i+=1
        # Create summary DataFrame
        summary_df = pd.DataFrame(summary)
        adls_summary = pd.concat([adls_summary, summary_df])
        summary_df.to_excel(writer, sheet_name='Summary', index=False)
    # Upload Summary sheet to ADLS
    # print("\n[UPLOADING SUMMARY TO ADLS]...")
    # storage_config = load_storage_config()
    # if storage_config:
    #     blob_path = "DMO/Annexures.csv"
    #     upload_success = upload_to_adls(adls_summary, blob_path, storage_config)
    #     if upload_success:
    #         print(f"[SUMMARY UPLOADED TO ADLS: {blob_path}]")
    #     else:
    #         print("[ADLS UPLOAD FAILED]")
    # else:
    #     print("[ADLS CONFIG NOT LOADED - SKIPPING UPLOAD]")
    return output_path, adls_summary