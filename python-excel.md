```python 

#!/usr/bin/python
# -*- coding: UTF-8 -*-

import openpyxl
import re

# 打开excel文件,获取工作簿对象
wb_datum = openpyxl.load_workbook('D:/test-files/test02.xlsx')
wb_completion = openpyxl.load_workbook('D:/test-files/test05.xlsx')

sheet_datum = wb_datum.get_sheet_by_name('Sheet1')
sheet_completion = wb_completion.get_sheet_by_name('Sheet1')

# datum基准数据
list_datum = []
# 待补全数据
list_completion = []

# datum基准数据
flag = 0
for row in sheet_datum.rows:
    if len(row) == 4 and row[0].value is not None:
        list_datum.append({
            "company_name": row[0].value.strip(),
            "name": row[1].value.strip(),
            "mobile": row[2].value.strip(),
            "email": row[3].value.strip(),
            "no": flag
        })
    else:
        flag += 1
# print(list_datum)

# 待补全数据
flag = 0
for row in sheet_completion.rows:
    if len(row) == 4 and row[0].value is not None:
        list_completion.append({
            "company_name": row[0].value.strip(),
            "name": row[1].value.strip(),
            "mobile": row[2].value.strip(),
            "email": row[3].value.strip(),
            "no": flag
        })
    else:
        flag += 1
# print(list_completion)

ws = wb_completion.create_sheet("邮箱和手机处理")

for c_item in list_completion:
    for d_item in list_datum:
        ccMobile = c_item["mobile"].replace("****", "(.*)")
        ccEmail = c_item["email"].replace("****", "(.*)")
        # print(ccMobile, " ", ccEmail)
        # print(d_item["mobile"], " ", d_item["email"])
        match_mobile = re.match( r''+ ccMobile +'$', d_item["mobile"], re.M|re.I)
        match_email = re.match( r''+ ccEmail +'$', d_item["email"], re.M|re.I)
        if match_mobile and match_email:
            print("找到匹配：", d_item)
            ws.append([d_item['company_name'], d_item['name'], d_item['mobile'], d_item['email'], c_item['no']])
            break

wb_completion.save(filename="D:/test-files/test06.xlsx")

```