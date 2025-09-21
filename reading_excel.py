'''
To read the excel files in selenium, we use xlrd

STEP1   :   import xlrd
STEP2   :   Open the excel file
STEP3   :   Open the worksheet
STEP4   :   Convert the sheet object to the generator object
STEP5   :   Traverse through the generator object and fetch the values

'''

import xlrd

## open the excel file
workbook = xlrd.open_workbook(r'C:\Users\Ramya\PycharmProjects\Sel-E16-May20\files_\student_details.xlsx')
# print(workbook)         ## Book object

## open the worksheet
worksheet = workbook.sheet_by_name('stu_data')
# print(worksheet)        ## Sheet object

## Convert the sheet object to the generator object
rows = worksheet.get_rows()
# print(rows)             ## generator object

##------------------------------------------------------------------------------------
# for ele in rows:
#     print(ele)
#
# ## [text:'name', text:'place', text:'sslc-regno', text:'sslc-marks']
# ## [text:'Soumya', text:'Mangalore', number:1100.0, number:90.0]
# ## [text:'Paramesh', text:'Mumbai', number:1111.0, number:85.0]
# ## [text:'Ajay', text:'Delhi', number:1122.0, number:92.0]
# ## [text:'Shahida', text:'Kolkatta', number:1133.0, number:90.0]
# ## [text:'Shaziya', text:'Bengaluru', number:1144.0, number:94.0]

##------------------------------------------------------------------------------------
# for ele in rows:
#     print(ele[0], ele[1], ele[2], ele[3])
#
# ## text:'name' text:'place' text:'sslc-regno' text:'sslc-marks'
# ## text:'Soumya' text:'Mangalore' number:1100.0 number:90.0
# ## text:'Paramesh' text:'Mumbai' number:1111.0 number:85.0
# ## text:'Ajay' text:'Delhi' number:1122.0 number:92.0
# ## text:'Shahida' text:'Kolkatta' number:1133.0 number:90.0
# ## text:'Shaziya' text:'Bengaluru' number:1144.0 number:94.0

##------------------------------------------------------------------------------------
for ele in rows:
    print(ele[0].value, ele[1].value, ele[2].value, ele[3].value)

## name place sslc-regno sslc-marks
## Soumya Mangalore 1100.0 90.0
## Paramesh Mumbai 1111.0 85.0
## Ajay Delhi 1122.0 92.0
## Shahida Kolkatta 1133.0 90.0
## Shaziya Bengaluru 1144.0 94.0

































