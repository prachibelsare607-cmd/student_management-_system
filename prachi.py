import os
from openpyxl import Workbook, load_workbook

FILE_NAME = "Student_Management.xlsx"

# Create Excel file
if not os.path.exists(FILE_NAME):
    wb = Workbook()
    ws = wb.active
    ws.title = "Students"

    ws.append(["Name", "Contact", "Address", "Class", "Age"])
    wb.save(FILE_NAME)

def add_student():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    print("\n--- Add New Student ---")

    name = input("Enter Name: ")
    contact = input("Enter Contact Number: ")

    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[1]) == contact:
            print("Student already exists!")
            wb.close()
            return

    address = input("Enter Address: ")
    student_class = input("Enter Class: ")
    age = input("Enter Age: ")

    ws.append([name, contact, address, student_class, age])

    wb.save(FILE_NAME)
    wb.close()

    print("Student Successfully Added!")

def view_student():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    print("\n--- Student Records ---")

    if ws.max_row == 1:
        print("No student records found.")
    else:
        for row in ws.iter_rows(min_row=2, values_only=True):
            print(row)

    wb.close()

def delete_student():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    contact = input("Enter Contact Number to Delete: ")
    found = False

    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 2).value) == contact:
            ws.delete_rows(row)
            found = True
            break

    wb.save(FILE_NAME)
    wb.close()

    if found:
        print("Student Deleted Successfully!")
    else:
        print("Student Not Found!")

def update_student():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    contact = input("Enter Contact Number to Update: ")
    found = False

    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 2).value) == contact:

            print("Enter New Details")

            ws.cell(row, 1).value = input("Enter New Name: ")
            ws.cell(row, 3).value = input("Enter New Address: ")
            ws.cell(row, 4).value = input("Enter New Class: ")
            ws.cell(row, 5).value = input("Enter New Age: ")

            found = True
            break

    wb.save(FILE_NAME)
    wb.close()

    if found:
        print("Student Updated Successfully!")
    else:
        print("Student Not Found!")

def search_student():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    contact = input("Enter Contact Number to Search: ")
    found = False

    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[1]) == contact:
            print("Student Found:", row)
            found = True
            break

    if not found:
        print("Student Not Found!")

    wb.close()

def menu():

    while True:

        print("\n================================")
        print("   STUDENT MANAGEMENT SYSTEM")
        print("================================")
        print("1. Add New Student")
        print("2. View All Students")
        print("3. Delete Student")
        print("4. Update Student")
        print("5. Search Student")
        print("6. Exit")

        choice = input("Enter Your Choice: ")

        if choice == "1":
            add_student()

        elif choice == "2":
            view_student()

        elif choice == "3":
            delete_student()

        elif choice == "4":
            update_student()

        elif choice == "5":
            search_student()

        elif choice == "6":
            print("Thank You for Using Student Management System!")
            break

        else:
            print("Invalid Choice! Please Try Again.")

menu()
