import openpyxl
Wb = openpyxl.Workbook()     #Creating a workbook
sheet = Wb.active           # Accessing the current sheet
sheet.title ="EmpData"      # Changing its tilte

# Providing the Headers
sheet["A1"] ="Name"
sheet["B1"]="Age"
sheet["C1"]="City" 

# The values are mentioned in the List

name =["Ram","Rohit","Mohit","Rksha","Deepak"]
Age =[23,34,32,35,31]
City =["Pune","Mumbai","Delhi","Mumbai","Banglore"]

# Looping through list

for i in range(len(name)):
    sheet.cell(row=i+2,column=1,value=name[i])
    sheet.cell(row=i+2,column=2,value=Age[i])
    sheet.cell(row=i+2,column=3,value=City[i])

Wb.save("EmployeeData.xlsx")
print("New Workbook Created successfully !!! ")    


