import requests
import json
import pandas as pd
import xlwings as xw
import time
import datetime

symbol = 'TATAMOTORS'
exp_date = '30-Jan-2025'
excel_file = xw.Book('option-chain-data.xlsx')
sh1 = excel_file.sheets('oc-data')
sh2 = excel_file.sheets('exp-dates')

threshold_B = 100  # Define your own threshold for column B
threshold_D = 200

def get_oc_data(symbol, exp_date):
    #url = "https://www.nseindia.com/api/option-chain-equities?symbol=TATAMOTORS"
    url = "https://www.nseindia.com/api/option-chain-equities?symbol=TATAMOTORS"
    headers = {'accept-encoding' : 'gzip, deflate, br, zstd',
               'accept-language' : 'en-US,en;q=0.9',
               #'referer' : 'https://www.nseindia.com/get-quotes/derivatives?symbol=' + symbol,,
               'referer' : 'https://www.nseindia.com/get-quotes/derivatives?symbol=TATAMOTORS',
               'user-agent' : 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/132.0.0.0 Safari/537.36'}
                            #Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/132.0.0.0 Safari/537.36
    
    response = requests.get(url, headers=headers).text
    #print(response)
    
    data = json.loads(response)
    #print(data)   
    #d = data['records']['data']
    # print(type(d))
    # print(len(d))
    exp_list = data['records']['expiryDates']
    #ce - call options
    #pe - put options
    
    ce = {}
    pe = {}
    n = 0
    m = 0
    
    for i in data['records']['data']:
      if i['expiryDate'] == exp_date:
        try:
          ce[n] = i['CE']
          n = n+1
        except:
          pass
        try:
          pe[m] = i['PE']
          m = m+1
        except:
          pass

    ce_df = pd.DataFrame.from_dict(ce).transpose()
    ce_df.columns += "_CE"
    # print(ce_df)
    
    pe_df = pd.DataFrame.from_dict(pe).transpose()
    pe_df.columns += "_PE"
    # print(pe_df)
    
    df = pd.concat([ce_df, pe_df], axis=1)
    # print(df)
    return exp_list, df


while True:
  try:
    current_time = datetime.datetime.now().time()
    # Set the condition to exit the loop after 3:30 PM
    end_time = datetime.time(15, 30)  # 3:30 PM in 24-hour format
    oc_data = get_oc_data(symbol, exp_date)   
    sh1.range('A1').value = oc_data[1] #main data df
    sh2.range('A1').options(transpose = True).value = oc_data[0]  #exp list

    ####################
    # Apply color coding for column B and D
    last_row = sh1.range('A1').end('down').row  # Find the last row of data

    # Iterate over rows in column B and D and apply formatting
    for row in range(2, last_row + 1):  # Start from row 2 to skip headers
        cell_B = sh1.range(f'G{row}')
        cell_D = sh1.range(f'H{row}')
        
        # Apply green color if value in column B exceeds threshold_B
        if cell_B.value > threshold_B:
            cell_B.color = (0, 255, 0)  # RGB for green
        else:
            cell_B.color = None  # Clear color if condition not met
        
        # Apply green color if value in column D exceeds threshold_D
        if cell_D.value > threshold_D:
            cell_D.color = (0, 255, 0)  # RGB for green
        else:
            cell_D.color = None  # Clear color if condition not met
    ####################
    print('Successfully, data fetched and updated to excel file! and waiting for 30 seconds to fetch again')
    time.sleep(30)
    # If current time is greater than 3:30 PM, break the loop
    if current_time > end_time:
        print("Current time is past 3:30 PM, exiting the loop.")
        break
  except:
    print('Retrying')
    time.sleep(5)





# try:
#   oc_data = get_oc_data(symbol, exp_date)   
#   sh1.range('A1').value = oc_data[1] #main data df
#   sh2.range('A1').options(transpose = True).value = oc_data[0]  #exp list
#   time.sleep(60)
# except:
#   print('Retrying')
#   time.sleep(5)
