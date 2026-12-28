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
import pandas as pd
import matplotlib.pyplot as plt


file = "students.xlsx"

def charts():

    df = pd.read_excel(file)

    subjects = ["Tamil", "English", "Maths", "Science", "Computer"]

    df["Total"] = df[subjects].sum(axis=1)

    df["Result"] = df[subjects].apply(
        lambda row: "PASS" if all(row >= 35) else "FAIL",
        axis=1
    )

    print("\n========== STUDENT ANALYSIS CHARTS ==========")

    print("\n--- 1. Subject Comparison ---")
    print("1. Highest Scoring Subject")
    print("2. Lowest Scoring Subject")
    print("3. Most Difficult Subject")
    print("4. Best Performing Subject")
    print("5. Subject-wise Average Comparison")
    print("6. Subject-wise Pass Comparison")
    print("7. Subject-wise Fail Comparison")
    print("8. Subject-wise Maximum Score")
    print("9. Subject-wise Minimum Score")
    print("10. Subject-wise Performance Ranking")

    print("\n--- 2. Marks Categories ---")
    print("11. Students Scoring 0-10")
    print("12. Students Scoring 11-15")
    print("13. Students Scoring 16-20")
    print("14. Students Scoring 21-25")
    print("15. Students Scoring Exactly 25")
    print("16. Students Scoring Above 20")
    print("17. Students Scoring Below 10")
    print("18. Students Scoring Above Average")
    print("19. Students Scoring Below Average")
    print("20. Students Scoring Equal to Average")

    print("\n--- 3. Additional Analysis ---")
    print("21. Department-wise Pass Count")
    print("22. Department-wise Fail Count")
    print("23. Department-wise Average Marks")
    print("24. Department-wise Topper")
    print("25. Department-wise Lowest Performer")

    print("\n26. Back")

    while True:

        choice = int(input("\nEnter your choice: "))

        if choice == 26:
            break

        elif choice == 1:
            avg = df[subjects].mean()
            highest = avg.idxmax()

            plt.bar(avg.index, avg.values)
            plt.title("Highest Scoring Subject")
            plt.ylabel("Average Marks")
            print("Highest Scoring Subject:", highest)

        elif choice == 2:
            avg = df[subjects].mean()
            lowest = avg.idxmin()

            plt.bar(avg.index, avg.values)
            plt.title("Lowest Scoring Subject")
            plt.ylabel("Average Marks")
            print("Lowest Scoring Subject:", lowest)

        elif choice == 3:
            fail = (df[subjects] < 35).sum()

            plt.bar(fail.index, fail.values)
            plt.title("Most Difficult Subject")
            plt.ylabel("Fail Count")
            print("Most Difficult Subject:", fail.idxmax())

        elif choice == 4:
            avg = df[subjects].mean()

            plt.plot(avg.index, avg.values, marker="o")
            plt.title("Best Performing Subject")
            plt.ylabel("Average Marks")
            print("Best Performing Subject:", avg.idxmax())

        elif choice == 5:
            avg = df[subjects].mean()

            plt.bar(avg.index, avg.values)
            plt.title("Subject-wise Average Comparison")
            plt.ylabel("Average Marks")

        elif choice == 6:
            passed = (df[subjects] >= 35).sum()

            plt.bar(passed.index, passed.values)
            plt.title("Subject-wise Pass Comparison")
            plt.ylabel("Pass Count")

        elif choice == 7:
            failed = (df[subjects] < 35).sum()

            plt.bar(failed.index, failed.values)
            plt.title("Subject-wise Fail Comparison")
            plt.ylabel("Fail Count")

        elif choice == 8:
            maximum = df[subjects].max()

            plt.scatter(maximum.index, maximum.values)
            plt.title("Subject-wise Maximum Score")
            plt.ylabel("Maximum Marks")

        elif choice == 9:
            minimum = df[subjects].min()

            plt.bar(minimum.index, minimum.values)
            plt.title("Subject-wise Minimum Score")
            plt.ylabel("Minimum Marks")

        elif choice == 10:
            avg = df[subjects].mean().sort_values(ascending=False)

            plt.bar(avg.index, avg.values)
            plt.title("Subject-wise Performance Ranking")
            plt.ylabel("Average Marks")

        elif choice == 11:
            count = ((df[subjects] >= 0) & (df[subjects] <= 10)).sum().sum()

            plt.bar(["0-10"], [count])
            plt.title("Students Scoring 0-10")

        elif choice == 12:
            count = ((df[subjects] >= 11) & (df[subjects] <= 15)).sum().sum()

            plt.bar(["11-15"], [count])
            plt.title("Students Scoring 11-15")

        elif choice == 13:
            count = ((df[subjects] >= 16) & (df[subjects] <= 20)).sum().sum()

            plt.bar(["16-20"], [count])
            plt.title("Students Scoring 16-20")

        elif choice == 14:
            count = ((df[subjects] >= 21) & (df[subjects] <= 25)).sum().sum()

            plt.bar(["21-25"], [count])
            plt.title("Students Scoring 21-25")

        elif choice == 15:
            count = (df[subjects] == 25).sum().sum()

            plt.bar(["Exactly 25"], [count])
            plt.title("Students Scoring Exactly 25")

        elif choice == 16:
            count = (df[subjects] > 20).sum().sum()

            plt.bar(["Above 20"], [count])
            plt.title("Students Scoring Above 20")

        elif choice == 17:
            count = (df[subjects] < 10).sum().sum()

            plt.bar(["Below 10"], [count])
            plt.title("Students Scoring Below 10")

        elif choice == 18:
            average = df[subjects].values.mean()
            above = (df[subjects] > average).sum().sum()
            others = df[subjects].size - above

            plt.pie(
                [above, others],
                labels=["Above Average", "Others"],
                autopct="%1.1f%%"
            )
            plt.title("Students Scoring Above Average")

        elif choice == 19:
            average = df[subjects].values.mean()
            below = (df[subjects] < average).sum().sum()

            plt.bar(["Below Average"], [below])
            plt.title("Students Scoring Below Average")

        elif choice == 20:
            average = df[subjects].values.mean()
            equal = (df[subjects] == average).sum().sum()

            plt.bar(["Equal to Average"], [equal])
            plt.title("Students Scoring Equal to Average")

        elif choice == 21:
            passed = df[df["Result"] == "PASS"].groupby("Department")["ID"].count()

            plt.bar(passed.index, passed.values)
            plt.title("Department-wise Pass Count")
            plt.ylabel("Pass Count")

        elif choice == 22:
            failed = df[df["Result"] == "FAIL"].groupby("Department")["ID"].count()

            plt.bar(failed.index, failed.values)
            plt.title("Department-wise Fail Count")
            plt.ylabel("Fail Count")

        elif choice == 23:
            avg = df.groupby("Department")["Total"].mean()

            plt.bar(avg.index, avg.values)
            plt.title("Department-wise Average Marks")
            plt.ylabel("Average Total Marks")

        elif choice == 24:
            topper = df.loc[df.groupby("Department")["Total"].idxmax()]

            plt.bar(topper["Department"], topper["Total"])
            plt.title("Department-wise Topper")
            plt.ylabel("Total Marks")

            print(topper[["Department", "Name", "Total"]])

        elif choice == 25:
            lowest = df.loc[df.groupby("Department")["Total"].idxmin()]

            plt.scatter(lowest["Department"], lowest["Total"])
            plt.title("Department-wise Lowest Performer")
            plt.ylabel("Total Marks")

            print(lowest[["Department", "Name", "Total"]])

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