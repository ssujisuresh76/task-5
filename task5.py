
import pandas as pd
import os
import matplotlib.pyplot as plt
from graphviz import Digraph

from data import data


# File Names
file = "students.xlsx"
total_file = "total.xlsx"


# Create Excel File
if not os.path.exists(file):

    df = pd.DataFrame(data)
    df.to_excel(file, index=False)


# Calculate Total and Result
def calculate():

    df = pd.read_excel(file)

    subjects = [
        "Tamil", "English", "Maths",
        "Science", "Computer"
    ]

    df["Total"] = df[subjects].sum(axis=1)

    df["Result"] = df[subjects].apply(
        lambda row: "PASS" if all(row >= 35) else "FAIL",
        axis=1
    )

    result = df[["ID", "Name", "Total", "Result"]]

    result.to_excel(total_file, index=False)


# INSERT
def insert():

    df = pd.read_excel(file)

    sid = int(input("Enter ID: "))

    if sid in df["ID"].values:
        print("ID Already Exists")
        return

    name = input("Enter Name: ")
    dept = input("Enter Department: ")
    age = int(input("Enter Age: "))

    tamil = int(input("Enter Tamil Mark: "))
    english = int(input("Enter English Mark: "))
    maths = int(input("Enter Maths Mark: "))
    science = int(input("Enter Science Mark: "))
    computer = int(input("Enter Computer Mark: "))

    marks = [tamil, english, maths, science, computer]

    if any(mark < 0 or mark > 100 for mark in marks):
        print("Invalid Marks!")
        return

    new_data = pd.DataFrame([{
        "ID": sid,
        "Name": name,
        "Department": dept,
        "Age": age,
        "Tamil": tamil,
        "English": english,
        "Maths": maths,
        "Science": science,
        "Computer": computer
    }])

    df = pd.concat([df, new_data], ignore_index=True)

    df = df.sort_values(by="ID").reset_index(drop=True)

    df.to_excel(file, index=False)

    calculate()

    print("Student Inserted Successfully!")


# VIEW
def view():

    df = pd.read_excel(file)

    print("\n1. View All")
    print("2. View Single")

    ch = input("Enter Choice: ")

    if ch == "1":

        print(df.to_string(index=False))

    elif ch == "2":

        sid = int(input("Enter ID: "))

        result = df[df["ID"] == sid]

        if not result.empty:
            print(result.to_string(index=False))

        else:
            print("Student Not Found")

    else:
        print("Invalid Choice")


# UPDATE
def update():

    df = pd.read_excel(file)

    sid = int(input("Enter ID: "))

    if sid not in df["ID"].values:
        print("Student Not Found")
        return

    print("\n1. Update Name")
    print("2. Update Department")
    print("3. Update Marks")

    ch = input("Enter Choice: ")

    if ch == "1":

        name = input("Enter New Name: ")
        df.loc[df["ID"] == sid, "Name"] = name

    elif ch == "2":

        dept = input("Enter New Department: ")
        df.loc[df["ID"] == sid, "Department"] = dept

    elif ch == "3":

        print("\n1. Tamil")
        print("2. English")
        print("3. Maths")
        print("4. Science")
        print("5. Computer")

        subjects = {
            "1": "Tamil",
            "2": "English",
            "3": "Maths",
            "4": "Science",
            "5": "Computer"
        }

        sub = input("Select Subject: ")

        if sub not in subjects:
            print("Invalid Subject")
            return

        mark = int(input("Enter New Mark: "))

        if mark < 0 or mark > 100:
            print("Invalid Mark")
            return

        df.loc[df["ID"] == sid, subjects[sub]] = mark

    else:
        print("Invalid Choice")
        return

    df.to_excel(file, index=False)

    calculate()

    print("Student Updated Successfully!")


# DELETE
def delete():

    df = pd.read_excel(file)

    sid = int(input("Enter ID: "))

    if sid not in df["ID"].values:
        print("Student Not Found")
        return

    df = df[df["ID"] != sid]

    df.to_excel(file, index=False)

    calculate()

    print("Student Deleted Successfully!")


# ENTER MARKS
def enter_marks():

    df = pd.read_excel(file)

    sid = int(input("Enter Student ID: "))

    if sid not in df["ID"].values:
        print("Student Not Found")
        return

    print("Enter 5 Subject Marks")

    subjects = [
        "Tamil", "English", "Maths",
        "Science", "Computer"
    ]

    marks = []

    for sub in subjects:

        mark = int(input(f"{sub}: "))

        if mark < 0 or mark > 100:
            print("Invalid Marks")
            return

        marks.append(mark)

    for i, sub in enumerate(subjects):

        df.loc[df["ID"] == sid, sub] = marks[i]

    df.to_excel(file, index=False)

    calculate()

    print("Marks Entered Successfully!")


# VIEW TOTAL
def view_total():

    calculate()

    df = pd.read_excel(total_file)

    print("\nSTUDENT TOTAL MARKS")

    print(df[["ID", "Name", "Total"]].to_string(index=False))


# VIEW RESULT
def view_result():

    calculate()

    df = pd.read_excel(total_file)

    print("\nSTUDENT RESULTS")

    print(df[["ID", "Name", "Result"]].to_string(index=False))


# CHARTS

def charts():

    while True:

        print("\n===== STUDENT ANALYSIS =====")

        print("\n1. Student Results")
        print("1. Pass Students")
        print("2. Fail Students")
        print("3. Overall Pass Percentage")
        print("4. Overall Fail Percentage")
        print("5. Grade-wise Student Count")
        print("6. A Grade Students")
        print("7. B Grade Students")
        print("8. C Grade Students")
        print("9. D Grade Students")
        print("10. Students Below Pass Mark")

        print("\n2. Marks Analysis")
        print("11. Highest Total Marks")
        print("12. Lowest Total Marks")
        print("13. Average Total Marks")
        print("14. Maximum Subject Marks")
        print("15. Minimum Subject Marks")
        print("16. Average Subject Marks")
        print("17. Total Marks Distribution")
        print("18. Students Scoring 90-100")
        print("19. Students Scoring 75-89")
        print("20. Students Scoring 50-74")

        print("\n3. Subject Analysis")
        print("21. Tamil Subject Performance")
        print("22. English Subject Performance")
        print("23. Maths Subject Performance")
        print("24. Science Subject Performance")
        print("25. Computer Subject Performance")

        print("26. Back")

        ch = input("Enter Choice: ")

        df = pd.read_excel(file)

        subjects = [
            "Tamil", "English", "Maths",
            "Science", "Computer"
        ]

        df["Total"] = df[subjects].sum(axis=1)
        df["Average"] = df["Total"] / 5

        df["Result"] = df[subjects].apply(
            lambda row: "PASS" if all(row >= 35) else "FAIL",
            axis=1
        )

        # Grade Calculation
        df["Grade"] = pd.cut(
            df["Average"],
            bins=[0, 50, 60, 70, 80, 101],
            labels=["D", "C", "B", "A", "A+"],
            include_lowest=True
        )

        passed = df[df["Result"] == "PASS"]
        failed = df[df["Result"] == "FAIL"]

        # 1. Pass Students
        if ch == "1":

            plt.bar(
                ["Pass", "Fail"],
                [len(passed), len(failed)]
            )
            plt.title("Pass Students Analysis")
            plt.ylabel("Student Count")

        # 2. Fail Students
        elif ch == "2":

            plt.pie(
                [len(failed), len(passed)],
                labels=["Fail", "Pass"],
                autopct="%1.1f%%"
            )
            plt.title("Fail Students Analysis")

        # 3. Pass Percentage
        elif ch == "3":

            percentage = len(passed) / len(df) * 100

            plt.bar(
                ["Pass Percentage"],
                [percentage]
            )
            plt.ylim(0, 100)
            plt.title("Overall Pass Percentage")
            plt.ylabel("Percentage")

        # 4. Fail Percentage
        elif ch == "4":

            percentage = len(failed) / len(df) * 100

            plt.bar(
                ["Fail Percentage"],
                [percentage]
            )
            plt.ylim(0, 100)
            plt.title("Overall Fail Percentage")
            plt.ylabel("Percentage")

        # 5. Grade-wise Count
        elif ch == "5":

            grade_count = df["Grade"].value_counts().sort_index()

            plt.bar(
                grade_count.index.astype(str),
                grade_count.values
            )
            plt.title("Grade-wise Student Count")
            plt.xlabel("Grade")
            plt.ylabel("Students")

        # 6. A Grade
        elif ch == "6":

            count = (df["Grade"] == "A").sum()

            plt.pie(
                [count, len(df) - count],
                labels=["A Grade", "Others"],
                autopct="%1.1f%%"
            )
            plt.title("A Grade Students")

        # 7. B Grade
        elif ch == "7":

            count = (df["Grade"] == "B").sum()

            plt.bar(
                ["B Grade", "Others"],
                [count, len(df) - count]
            )
            plt.title("B Grade Students")

        # 8. C Grade
        elif ch == "8":

            count = (df["Grade"] == "C").sum()

            plt.pie(
                [count, len(df) - count],
                labels=["C Grade", "Others"],
                autopct="%1.1f%%"
            )
            plt.title("C Grade Students")

        # 9. D Grade
        elif ch == "9":

            count = (df["Grade"] == "D").sum()

            plt.bar(
                ["D Grade", "Others"],
                [count, len(df) - count]
            )
            plt.title("D Grade Students")

        # 10. Below Pass Mark
        elif ch == "10":

            count = (df[subjects] < 35).sum()

            plt.bar(count.index, count.values)
            plt.title("Students Below Pass Mark")
            plt.ylabel("Failed Marks Count")

        # 11. Highest Total
        elif ch == "11":

            plt.bar(
                ["Highest"],
                [df["Total"].max()]
            )
            plt.title("Highest Total Marks")

        # 12. Lowest Total
        elif ch == "12":

            plt.bar(
                ["Lowest"],
                [df["Total"].min()]
            )
            plt.title("Lowest Total Marks")

        # 13. Average Total
        elif ch == "13":

            plt.bar(
                ["Average"],
                [df["Total"].mean()]
            )
            plt.title("Average Total Marks")

        # 14. Maximum Subject Marks
        elif ch == "14":

            plt.plot(
                subjects,
                df[subjects].max(),
                marker="o"
            )
            plt.title("Maximum Subject Marks")

        # 15. Minimum Subject Marks
        elif ch == "15":

            plt.bar(
                subjects,
                df[subjects].min()
            )
            plt.title("Minimum Subject Marks")

        # 16. Average Subject Marks
        elif ch == "16":

            plt.scatter(
                subjects,
                df[subjects].mean()
            )
            plt.title("Average Subject Marks")

        # 17. Total Distribution
        elif ch == "17":

            plt.hist(
                df["Total"],
                bins=10,
                edgecolor="black"
            )
            plt.title("Total Marks Distribution")

        # 18. 90-100
        elif ch == "18":

            count = (df[subjects].ge(90) & df[subjects].le(100)).sum()

            plt.bar(subjects, count)
            plt.title("Students Scoring 90-100")

        # 19. 75-89
        elif ch == "19":

            count = ((df[subjects] >= 75) & (df[subjects] <= 89)).sum()

            plt.bar(subjects, count)
            plt.title("Students Scoring 75-89")

        # 20. 50-74
        elif ch == "20":

            count = ((df[subjects] >= 50) & (df[subjects] <= 74)).sum()

            plt.plot(subjects, count, marker="o")
            plt.title("Students Scoring 50-74")

        # 21. Tamil
        elif ch == "21":

            plt.boxplot(df["Tamil"])
            plt.title("Tamil Subject Performance")

        # 22. English
        elif ch == "22":

            plt.hist(df["English"], bins=10, edgecolor="black")
            plt.title("English Subject Performance")

        # 23. Maths
        elif ch == "23":

            plt.scatter(df["ID"], df["Maths"])
            plt.title("Maths Subject Performance")

        # 24. Science
        elif ch == "24":

            plt.plot(df["Name"], df["Science"], marker="o")
            plt.title("Science Subject Performance")
            plt.xticks(rotation=45)

        # 25. Computer
        elif ch == "25":

            plt.bar(df["Name"], df["Computer"])
            plt.title("Computer Subject Performance")
            plt.xticks(rotation=45)

        elif ch == "26":

            break

        else:

            print("Invalid Choice")
            continue

        plt.tight_layout()
        plt.show()


         

# FLOWCHART
def flowchart():

    dot = Digraph("Student Management System")

    dot.attr(rankdir="TB")

    dot.node("A", "START", shape="oval")
    dot.node("B", "STUDENT MANAGEMENT SYSTEM")
    dot.node("C", "SELECT OPERATION", shape="diamond")

    dot.node("D", "INSERT")
    dot.node("E", "VIEW")
    dot.node("F", "UPDATE")
    dot.node("G", "DELETE")
    dot.node("H", "VIEW TOTAL")
    dot.node("I", "VIEW RESULT")
    dot.node("J", "STUDENT ANALYSIS")
    dot.node("K", "EXIT", shape="oval")

    dot.edge("A", "B")
    dot.edge("B", "C")

    dot.edge("C", "D", label="1")
    dot.edge("C", "E", label="2")
    dot.edge("C", "F", label="3")
    dot.edge("C", "G", label="4")
    dot.edge("C", "H", label="5")
    dot.edge("C", "I", label="6")
    dot.edge("C", "J", label="7")
    dot.edge("C", "K", label="8")

    dot.render(
        "Student_Flowchart",
        format="png",
        view=True,
        cleanup=True
    )


# INITIAL CALCULATION
calculate()


# MAIN MENU
while True:

    print("\n===== STUDENT MANAGEMENT SYSTEM =====")

    print("1. Insert")
    print("2. View")
    print("3. Update")
    print("4. Delete")
    print("5. View Total Marks")
    print("6. View Result")
    print("7. Charts")
    print("8. Flowchart")
    print("9. Exit")

    ch = input("Enter Choice: ")

    if ch == "1":
        insert()

    elif ch == "2":
        view()

    elif ch == "3":
        update()

    elif ch == "4":
        delete()

    elif ch == "5":
        view_total()

    elif ch == "6":
        view_result()

    elif ch == "7":
        charts()

    elif ch == "8":
        flowchart()

    elif ch == "9":
        print("Thank You!")
        break

    else:
        print("Invalid Choice")
