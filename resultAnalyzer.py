from openpyxl import Workbook, load_workbook
import os
import matplotlib.pyplot as plt

def save_to_excel(name, roll, total, percentage, grade, status):
    file_name = "results.xlsx"

    if os.path.exists(file_name):
        wb = load_workbook(file_name)
        sheet = wb.active
    else:
        wb = Workbook()
        sheet = wb.active
        sheet.append(["Name", "Roll", "Total", "Percentage", "Grade", "Status"])
    
    sheet.append([name, str(roll), total, percentage, grade, status])
    wb.save(file_name)

    

def add_student_result():
    name = input("Enter student name:")
    roll = input("Enter student Roll no:")
    
    subjects = ["Physics", "Chemistry", "Mathematics", "English", "Computer Science"]
    total_marks = 0
    for subject in subjects:
        while True:
            try:
                marks = float(input(f"Enter marks obtained in {subject} (out of 100): "))
                if marks < 0 or marks > 100:
                    print("Please enter valid marks between 0 and 100.")
                    continue
                total_marks += marks
                break
            except ValueError:
                print("Invalid input. Please enter numeric value for marks.")
    total = total_marks
    
    percentage = (total / 500) * 100

    if percentage >= 90:
        grade = 'A+'
        status = 'Distinction'
    elif percentage >= 80:
        grade = 'A'
        status = 'First Class'
    elif percentage >= 70:
        grade = 'B+'
        status = 'First Class'
    elif percentage >= 60:
        grade = 'B'
        status = 'Second Class'
    elif percentage >= 50:
        grade = 'C'
        status = 'Second Class'
    elif percentage >= 40:
        grade = 'D'
        status = 'Pass'
    else:
        grade = 'F'
        status = 'Fail'
        

    print(f"\nStudent Name: {name}")
    print(f"Roll No: {roll}")
    print(f"Total Marks: {total}")
    print(f"Percentage: {percentage:.2f}%")
    print(f"Grade: {grade}")
    print(f"Status: {status}")

    
    save_to_excel(name, roll, total, percentage, grade, status)
    print("Student result saved to excel successfully.")


def view_all_results():
    try:
        wb = load_workbook("results.xlsx")
        sheet = wb.active

        print("\n--- All Student Results ---\n")
        for row in sheet.iter_rows(min_row=2, values_only=True):
            name, roll, total, percentage, grade, status = row
            print(f"{name} | Roll: {roll} | %: {percentage:.2f} | {grade} | {status}")

    except FileNotFoundError:
        print("No records available.")


def search_by_roll_no():
    roll_search = input("Enter Roll No to search: ").strip()

    try:
        wb = load_workbook("results.xlsx")
        sheet = wb.active

        found = False

        for row in sheet.iter_rows(min_row=2, values_only=True):
            name, roll, total, percentage, grade, status = row

            # normalize roll number
            roll_in_file = str(roll).strip()
            if roll_in_file.endswith(".0"):
                roll_in_file = roll_in_file[:-2]

            if roll_in_file == roll_search:
                print("\n--- Student Found ---")
                print(f"Name: {name}")
                print(f"Roll: {roll_in_file}")
                print(f"Total: {total}")
                print(f"Percentage: {percentage:.2f}%")
                print(f"Grade: {grade}")
                print(f"Status: {status}")
                found = True
                break

        if not found:
            print("No student found with the given Roll No.")

    except FileNotFoundError:
        print("No records available.")


def delete_by_roll():
    roll_delete = input("Enter Roll No to delete: ").strip()

    try:
        wb = load_workbook("results.xlsx")
        sheet = wb.active

        rows = list(sheet.iter_rows(values_only=True))
        header = rows[0]
        data_rows = rows[1:]

        new_rows = [header]
        deleted = False

        for row in data_rows:
            roll_in_file = str(row[1]).strip()
            if roll_in_file.endswith(".0"):
                roll_in_file = roll_in_file[:-2]

            if roll_in_file != roll_delete:
                new_rows.append(row)
            else:
                deleted = True

        if deleted:
            sheet.delete_rows(1, sheet.max_row)
            for row in new_rows:
                sheet.append(row)
            wb.save("results.xlsx")
            print("Student record deleted successfully.")
        else:
            print("Roll number not found.")

    except FileNotFoundError:
        print("No records available.")


def delete_all_records():
    confirm = input("Are you sure you want to delete ALL records? (yes/no): ").lower()

    if confirm != "yes":
        print("Operation cancelled.")
        return

    try:
        wb = load_workbook("results.xlsx")
        sheet = wb.active

        sheet.delete_rows(2, sheet.max_row)
        wb.save("results.xlsx")

        print("All student records deleted.")

    except FileNotFoundError:
        print("No records available.")



def update_student_result():
    roll_update = input("Enter Roll No to update: ").strip()

    try:
        wb = load_workbook("results.xlsx")
        sheet = wb.active

        for row in sheet.iter_rows(min_row=2):
            roll_cell = str(row[1].value).strip()
            if roll_cell.endswith(".0"):
                roll_cell = roll_cell[:-2]

            if roll_cell == roll_update:
                print("Student found. Enter new marks.")

                subjects = ["Physics", "Chemistry", "Mathematics", "English", "Computer Science"]
                total_marks = 0

                for subject in subjects:
                    while True:
                        try:
                            marks = float(input(f"Enter marks in {subject}: "))
                            if 0 <= marks <= 100:
                                total_marks += marks
                                break
                            else:
                                print("Marks must be between 0 and 100.")
                        except ValueError:
                            print("Enter numeric value only.")

                percentage = (total_marks / 500) * 100

                if percentage >= 90:
                    grade, status = "A+", "Distinction"
                elif percentage >= 80:
                    grade, status = "A", "First Class"
                elif percentage >= 70:
                    grade, status = "B+", "First Class"
                elif percentage >= 60:
                    grade, status = "B", "Second Class"
                elif percentage >= 50:
                    grade, status = "C", "Second Class"
                elif percentage >= 40:
                    grade, status = "D", "Pass"
                else:
                    grade, status = "F", "Fail"

                row[2].value = total_marks
                row[3].value = percentage
                row[4].value = grade
                row[5].value = status

                wb.save("results.xlsx")
                print("Student record updated successfully.")
                return

        print("Roll number not found.")

    except FileNotFoundError:
        print("No records available.")

def show_visualization():
    try:
        wb = load_workbook("results.xlsx")
        sheet = wb.active

        rolls = []
        percentages = []
        grades = []

        for row in sheet.iter_rows(min_row=2, values_only=True):
            name, roll, total, percentage, grade, status = row
            rolls.append(str(roll))
            percentages.append(percentage)
            grades.append(grade)

        if not rolls:
            print("No records acailable for visualization.")
            return
        
        # -------- Bar Chart: Percentage per Student --------
        plt.figure()
        plt.bar(rolls, percentages)
        plt.xlabel('Roll Number')
        plt.ylabel('Percentage')
        plt.title('Student Percentage Visualization')
        plt.show()

        # -------- Pie Chart: Grade Distribution --------
        grade_count = {}
        for g in grades:
            grade_count[g] = grade_count.get(g, 0) + 1

        plt.figure()
        plt.pie(
            grade_count.values(),
            labels=grade_count.keys(),
            autopct="%1.1f%%",
            startangle=90
        )
        plt.title("Grade Distribution")
        plt.show()

    except FileNotFoundError:
        print("No records found. Please add student results first.")



def exit_program():
    confirmation = input("Are you sure you want to exit? (yes/no): ").lower()
    if confirmation != 'yes':
        return
   
    print("Thank you for using Student Result Analyzer.")
    print("Program exited successfully.")
    exit()


# Menu-driven interface
while True:
    print("\n-----Student Result Analyzer-----\n")

    print("1. Add Student result")
    print("2. View All Student results")
    print("3. Search by roll number")
    print("4. Delete by roll number")
    print("5. Delete all records")
    print("6. Update student result")
    print("7. show performance visualization")
    print("8. Exit")

    choice = input("Enter your choice (1 - 8):")

    if choice == '1':
        add_student_result()

    elif choice == '2':
        view_all_results()

    elif choice == '3':
        search_by_roll_no()

    elif choice == '4':
        delete_by_roll()

    elif choice == '5': 
        delete_all_records()

    elif choice == '6':
        update_student_result()
    
    elif choice == '7':
        show_visualization()
    elif choice == '8':
        exit_program()
        break

    else:
        print("Invalid choice. please enter a valid option (1 - 8).")



