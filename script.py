import pprint

import openpyxl

master_data = openpyxl.load_workbook('master_sheet.xlsx')
daily_data = openpyxl.load_workbook('daily_sheet.xlsx')

ms = master_data['Sheet1']
ds = daily_data['Sheet1']

is_daily_data = True
daily_row_count = 0

while is_daily_data:
    daily_row_count += 1
    data = ds.cell(row=daily_row_count, column=1).value

    if data == None:
        is_daily_data = False

print(daily_row_count)

is_master_data = True
master_row_count = 0

while is_master_data:
    master_row_count += 1
    data = ms.cell(row=master_row_count, column=1).value

    if data == None:
        is_master_data = False

print(master_row_count)

today_data = []
for i in range(1, daily_row_count):
    row_data = {}
    data_id = ds.cell(row=i, column=1).value
    purchase = ds.cell(row=i, column=2).value
    reward = ds.cell(row=i, column=3).value

    row_data.update({'id': data_id, 'purchase': purchase, 'reward': reward})
    today_data.append(row_data)

# {'id': 'ID', 'purchase': "Today's Purchases", 'reward': "Today's Reward"}

for i in range(2,master_row_count):
    master_id = ms.cell(row=i, column=1).value

    for row in today_data:
        if row['id'] == master_id:
            todays_purchase = int(row['purchase'])
            todays_reward = int(row['reward'])

            total_purchase = ms.cell(row=i, column=6).value
            lifetime_reward = ms.cell(row=i, column=7).value

            new_total_purchase = total_purchase + todays_purchase
            new_lifetime_reward = lifetime_reward + todays_reward

            ms.cell(row=i, column=6).value = new_total_purchase
            ms.cell(row=i, column=7).value = new_lifetime_reward

master_data.save('master_sheet.xlsx')