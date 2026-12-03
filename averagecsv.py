"""
Calculate student grade averages from an Excel or Csv file and save a report.
"""

import csv
import sys
from statistics import mean
import openpyxl

my_dict={}
try:
    with open("D:/learning/grades.csv", "r", encoding="utf-8") as f:
        reader=csv.reader(f)
        for row in reader:
            try:
                name=row[0]
            except IndexError:
                continue
            try:
                these_grades=[int(g) for g in row[1:]]
            except ValueError:
                print(f"Skipping {name}: invalid grade")
                continue
            avg= mean(these_grades)
            my_dict[name]= avg
            print(f"average of {name} grades is {avg:.2f}")
except FileNotFoundError:
    sys.exit("file not found")

best_name = max(my_dict, key=my_dict.get)
worst_name = min(my_dict, key=my_dict.get)

print(f'Highest score: {best_name} ({my_dict[best_name]:.2f})')
print(f'Lowest score: {worst_name} ({my_dict[worst_name]:.2f})')

#for xlsx files
try:
    wb = openpyxl.load_workbook(r"C:\Users\HP\Desktop\number.xlsx")
except FileNotFoundError:
    sys.exit("Excel file not found. Check the path.")

new_wb = openpyxl.Workbook()
ws= wb.active
new_ws = new_wb.active
averages = {}

new_ws.append(["Name", "Average"])  # header

for row in ws.iter_rows(min_row=2, min_col=1, max_col=7, values_only=True):
    name = row[0]
    if name is None:
        continue
    scores = [0 if v is None else v for v in row[1:]]
    averages[name] = sum(scores) / len(scores)
    new_ws.append([name , averages[name]])

best_name = max(averages,key=averages.get)
worst_name = min(averages,key=averages.get)

new_ws.append([])  #space for separation
new_ws.append(["best",best_name,round(averages[best_name],2)])
new_ws.append(["worst",worst_name,round(averages[worst_name],2)])

print(averages)
print(f'balatarin nomre ro {best_name} ba nomre {averages[best_name]:.2f} kasb karde')
print(f'paintarin nomre ro {worst_name} ba nomre {averages[worst_name]:.2f} kasb karde')

try:
    new_wb.save("D:/learning/result/grade_average.xlsx")
except PermissionError:
    print("Cannot save. Close grade_average.xlsx in Excel and try again")
except FileNotFoundError:
    print("wrong path")
else:
    print("Report saved to grade_average.xlsx")
