import tkinter as tk
from tkinter import ttk
from openpyxl import Workbook, load_workbook
import os

file_name = "student_details.xlsx"


def save_to_excel():

    student_name = (
        student_first.get() + " " +
        student_middle.get() + " " +
        student_last.get()
    ).strip()

    father_name = (
        father_first.get() + " " +
        father_middle.get() + " " +
        father_last.get()
    ).strip()

    standard = class_box.get()
    age = age_slider.get()


    # Validation

    if student_first.get() == "":
        result.config(text="Enter student name")
        return

    if father_first.get() == "":
        result.config(text="Enter father name")
        return

    if standard == "Select Class":
        result.config(text="Select class")
        return

    if age == 0:
        result.config(text="Select age")
        return


    # Save to Excel

    if not os.path.exists(file_name):

        workbook = Workbook()
        sheet = workbook.active

        sheet.append([
            "Student Name",
            "Class",
            "Father Name",
            "Age"
        ])

        workbook.save(file_name)


    workbook = load_workbook(file_name)
    sheet = workbook.active

    sheet.append([
        student_name,
        standard,
        father_name,
        age
    ])

    workbook.save(file_name)


    # Show result

    display.config(
        text=
        "Student Name: " + student_name +
        "\nClass: " + standard +
        "\nFather Name: " + father_name +
        "\nAge: " + str(age)
    )

    result.config(text="Saved successfully!")


# Window

window = tk.Tk()
window.title("Student Information")
window.geometry("700x350")


# Student Name

tk.Label(window, text="Student Name").grid(row=0, column=0)

tk.Label(window, text="First").grid(row=0, column=1)
student_first = tk.Entry(window, width=15)
student_first.grid(row=1, column=1)

tk.Label(window, text="Middle").grid(row=0, column=2)
student_middle = tk.Entry(window, width=15)
student_middle.grid(row=1, column=2)

tk.Label(window, text="Last").grid(row=0, column=3)
student_last = tk.Entry(window, width=15)
student_last.grid(row=1, column=3)



# Class

tk.Label(window, text="Class").grid(row=2, column=0)

classes = ["PreKG", "LKG", "UKG"] + [str(i) for i in range(1,13)]

class_box = ttk.Combobox(
    window,
    values=classes,
    width=12
)

class_box.grid(row=2, column=1)
class_box.set("Select Class")



# Father Name

tk.Label(window, text="Father Name").grid(row=3, column=0)

tk.Label(window, text="First").grid(row=3, column=1)
father_first = tk.Entry(window, width=15)
father_first.grid(row=4, column=1)


tk.Label(window, text="Middle").grid(row=3, column=2)
father_middle = tk.Entry(window, width=15)
father_middle.grid(row=4, column=2)


tk.Label(window, text="Last").grid(row=3, column=3)
father_last = tk.Entry(window, width=15)
father_last.grid(row=4, column=3)



# Age

tk.Label(window, text="Age").grid(row=5, column=0)

age_slider = tk.Scale(
    window,
    from_=0,
    to=100,
    orient="horizontal",
    length=200
)

age_slider.grid(row=5, column=1)



# Save button

tk.Button(
    window,
    text="Save",
    command=save_to_excel
).grid(row=6, column=1)



result = tk.Label(window, text="")
result.grid(row=7, column=1)



# Display saved information

display = tk.Label(
    window,
    text="",
    justify="left",
    font=("Arial", 12)
)

display.grid(row=8, column=1, columnspan=3)



window.mainloop()