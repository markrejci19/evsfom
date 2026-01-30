#!/usr/bin/env python
# coding: utf-8

# In[1]:


import time
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys

from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.keys import Keys
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.action_chains import ActionChains


from datetime import datetime as dt
from datetime import timedelta
from time import sleep

import re
import os
import shutil
import os.path
import random
import urllib.parse as urlparse

import pandas as pd
import csv
import numpy as np

from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Alignment, Font, PatternFill

import warnings
warnings.filterwarnings('ignore')


from IPython.display import display, HTML
display(HTML("<style>.container { width:90% !important; }</style>"))
pd.set_option('display.max_columns', None)

today = dt.today()
ngay_du_lieu = today.strftime("%d-%m-%Y")




path = 'Input\Chưa xử lý'
copy_path = 'Input\Đã xử lý'
file_list = os.listdir(path)
file_list = [i for i in file_list if "~$" not in i and ".xls" in i]


if len(file_list) > 0:
    data = pd.read_excel(path + '/' + file_list[0], dtype='str')
    try:
        if "SĐT liên hệ" in data.columns:
            print("Đang xử lý ================================")
            keys = data['SĐT liên hệ']

            print(f"Số lượng cần tra cứu: {len(keys)}")
    except: 
        pass


try:
    setting = pd.read_excel('Setting.xlsx', dtype='str')
    user = setting.User[0]
    pw = setting.Password[0]
except:
    pass


# In[ ]:


if len(keys) > 0:
    options = Options()
    options.add_argument('--ignore-certificate-errors')
    options.add_argument('--ignore-ssl-errors')

    driver = webdriver.Chrome(options=options)

    driver.get('https://rbadmin.tpb.vn/gateway/bank-admin/login#/')

    # user, password, etoken ==============================================================
    try:
        search_user = WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.ID, 'txt_username'))
                )
        search_user.send_keys(user)

        search_pw = WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.ID, 'txt_password'))
                )
        search_pw.send_keys(pw)
    except: 
        pass


    # login part
    try:
        main_page_element = WebDriverWait(driver, 100).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, 'a.nav-link.d-flex.justify-content-between.pl-md-2[title="Tạo yêu cầu mở khóa Sổ tiết kiệm"]'))  
        )
        print("Login successful, main page loaded.")
    except:
        print("Login failed or main page did not load in time.")
        driver.quit()
        sleep(60)
    
    # option request unlock STK =======================================================
    sleep(2)    
    link_element = WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, 'a.nav-link.d-flex.justify-content-between.pl-md-2[title="Tạo yêu cầu mở khóa Sổ tiết kiệm"]'))
                )
    ActionChains(driver).move_to_element(link_element).perform()

    link_element.click()
    sleep(1)
    
    # option search by sđt =======================================================
    option = WebDriverWait(driver, 15).until(
                EC.presence_of_element_located((By.XPATH, "//span[text()='Số CIF']"))
                )
    option.click()
    sleep(1)
    option_ = WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.XPATH, "//span[@class='mat-option-text' and text()=' SĐT ']"))
        )
    sleep(1)
    option_.click()
    
    
    DF = pd.DataFrame()
    for key in keys:
        print(key)
        try:

            # Input phone number
            search_number = driver.find_element(By.CSS_SELECTOR, "input.mat-input-element[formcontrolname='text']")
            search_number.click()
            search_number.clear()
            search_number.send_keys(key)

            button = driver.find_element(By.XPATH, '//button[.//span[contains(text(), "Tìm kiếm")]]')
            button.click()
            sleep(2)
            ## Overal table =======================================================
#             table = WebDriverWait(driver, 60).until(
#                                 EC.presence_of_element_located((By.CLASS_NAME, 'mat-table'))
#                                 )
#             # ---- Get headers ----
#             headers = [th.text.strip() for th in table.find_elements(By.CSS_SELECTOR, "thead th") if th.text.strip()]
#             headers = headers[0:-1]
#             # ---- Get all rows ----
#             rows = []
#             for row in table.find_elements(By.CSS_SELECTOR, "tbody tr.example-element-row"):  
#                 cells = row.find_elements(By.CSS_SELECTOR, "td span.warp-text")
#                 row_data = [cell.text.strip() for cell in cells]
#                 rows.append(row_data)

#             # Convert to DataFrame (optional)
#             table_data = pd.DataFrame(rows, columns=headers)
#             sleep(2)        
            
            table = WebDriverWait(driver, 60).until(
                                            EC.presence_of_element_located((By.CLASS_NAME, 'mat-table'))
                                            )
            # ---- Get headers ----
            headers = [th.text.strip() for th in table.find_elements(By.CSS_SELECTOR, "thead th") if th.text.strip()]
            headers = headers[0:-1]

            all_rows = []

            while True:
                # Collect rows from current page
                rows = driver.find_elements(By.CSS_SELECTOR, "tbody tr.example-element-row")
                for row in rows:
                    cells = row.find_elements(By.CSS_SELECTOR, "td span.warp-text")
                    row_data = [cell.text.strip() for cell in cells]
                    all_rows.append(row_data)

                # Try find "Next" button
                try:
                    next_button = WebDriverWait(driver, 5).until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, "button.mat-paginator-navigation-next"))
                    )
                    ActionChains(driver).move_to_element(next_button).perform()
                    # Check if disabled
                    if next_button.get_attribute("disabled"):
                        break
                    # Click next and wait a bit for rows to refresh
                    next_button.click()
                    sleep(2)  # small wait for table refresh
                except Exception:
                    break

            # Build DataFrame
            table_data = pd.DataFrame(all_rows, columns=headers)
            sleep(2)
            DF = pd.concat([DF, table_data], axis=0).reset_index(drop = True)
        except:
            sleep(2)
            pass
    driver.quit()


# In[4]:


def save_file(df):
    wb = Workbook()
    ws = wb.active
    
    
    # Append DataFrame rows to the worksheet
    for r in dataframe_to_rows(df, index=False, header=True):
        ws.append(r)

    # Set the width of each column to 25 and height of each row to 20
    for col in ws.columns:
        max_length = 20  # Fixed width for all columns
        column = col[0].column_letter  # Get the column name
        ws.column_dimensions[column].width = max_length

    # Set row height
    # for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
    #     ws.row_dimensions[row[0].row].height = 20

    # Set wrap text for all cells
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')

    # Bold the header and add fill color
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="063970", end_color="063970", fill_type="solid")  # Yellow fill

    for cell in ws[1]:  # First row (header)
        cell.font = header_font
        cell.fill = header_fill
        
    
    column_a_index = []
    for cell in ws[1]:
        if cell.value in ['MK_STK']:
            column_a_index.append(cell.column)

    # Fill color
    if len(column_a_index) > 0:
        for index in column_a_index:
            green_fill = PatternFill(start_color="ace8bc", end_color="ace8bc", fill_type="solid")  # Green fill
            red_fill = PatternFill(start_color="e8bbac", end_color="e8bbac", fill_type="solid")  # Red fill
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=index, max_col=index):
                for cell in row:
                    if cell.value == 'Không đạt':  
                        cell.fill = red_fill
                    elif cell.value == 'Đạt':  
                        cell.fill = green_fill
             


    # Save the workbook to an Excel file
    wb.save(f'Output/Check_{ngay_du_lieu}.xlsx')


# In[5]:


def stk_code_extract(text):
    return re.findall(r'[A-Za-z0-9]{11}', text)

def check(sdt1, sdt2, stk_code, stk_code2):
    out = 'Không đạt'
    
    if sdt1 == sdt2:
        if stk_code2 in stk_code:
            out = 'Đạt'
    return out

def is_empty_row(row):
    return all(isinstance(x, list) and len(x) == 0 for x in row)


# In[6]:


if len(DF) > 0:
    try:
        # Lọc bỏ dòng toàn list trống
        DF = DF[~DF.apply(is_empty_row, axis=1)].reset_index(drop=True)
        COMBINED = data.merge(DF[['CMND/CCCD/HC', 'SĐT', 'Họ và tên', 'Mã tiết kiệm',
                           'Mã sổ tiết kiệm', 'Block ID', 'Ngày khóa']],
                                 how = 'left',
                                right_on='SĐT',
                                left_on='SĐT liên hệ')
        COMBINED['STK_CODE'] = COMBINED['Description'].apply(lambda x: stk_code_extract(str(x)))
        

        COMBINED['MK_STK'] = ''
        try:
            COMBINED.loc[COMBINED['Topic LV2'].str.contains('(?i)MKS'), 'MK_STK'] = \
                COMBINED.loc[COMBINED['Topic LV2'].str.contains('(?i)MKS')].apply(lambda row: check(sdt1=str(row['SĐT liên hệ']),
                                                                                                    sdt2=str(row['SĐT']),
                                                                                                    stk_code=row['STK_CODE'],
                                                                                                    stk_code2=row['Mã sổ tiết kiệm']), axis=1)
        except: pass
        
        for col in ['STK_CODE']:
            COMBINED[col] = COMBINED[col].apply(lambda x: '\n'.join(x) if isinstance(x, list) else x)

        save_file(df=COMBINED)
        print("Hoàn tất =========================")
    except:
        print('Xử lý lỗi ========================')
        
sleep(120)


# In[7]:


COMBINED


# In[ ]:




