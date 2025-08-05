import tkinter
from tkinter import ttk

window = tkinter.Tk()
window.title("Data Entry Form")

def enter_data():
    print("hi")

def GP_entry_data():
    first_name = first_name_entry.get()
    last_name = last_name_entry.get()
    title = title_combobox.get()
    age = age_spinbox.get()
    dateofbirth = dateofbirth_entry.get()
    address = address_entry.get()
    contact = contact_entry.get()
    emergency_name = emergencyname_entry.get()
    emergency_relation = emergencyrel_entry.get()
    emergency_number = emergencynum_entry.get()

    # Path to Excel file
    path = Path(r"D:\codefirst.io\Tkinter Excel App\people.xlsx")
    
    # Create workbook if it does not exist
    if not path.exists():
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        # Write header row
        headers = ["First Name", "Last Name", "Title", "Age", "Date of Birth",
                   "Address", "Contact Number", "Emergency Contact Name",
                   "Emergency Contact Relationship", "Emergency Contact Number"]
        for col_num, header in enumerate(headers, 1):
            sheet.cell(row=1, column=col_num).value = header
        workbook.save(path)
    
    workbook = openpyxl.load_workbook(path)
    sheet = workbook.active

    # Find next empty row
    next_row = sheet.max_row + 1

    data = [first_name, last_name, title, age, dateofbirth,
            address, contact, emergency_name, emergency_relation, emergency_number]

    for col_num, entry in enumerate(data, 1):
        sheet.cell(row=next_row, column=col_num).value = entry
    
    workbook.save(path)
    print("Data saved successfully!")
             
frame = tkinter.Frame(window)  
frame.pack() 

# Saving User Info
user_info_frame =tkinter.LabelFrame(frame, text="GP Patient Registration Form")
user_info_frame.grid(row=0, column=0, padx=20, pady=10)

first_name_label = tkinter.Label(user_info_frame, text="First Name")
first_name_label.grid(row=0, column=0)
last_name_label = tkinter.Label(user_info_frame, text="Last Name")
last_name_label.grid(row=0, column=1)

first_name_entry = tkinter.Entry(user_info_frame)
last_name_entry = tkinter.Entry(user_info_frame)
first_name_entry.grid(row=1, column=0)
last_name_entry.grid(row=1, column=1)

title_label = tkinter.Label(user_info_frame, text="Title")
title_combobox = ttk.Combobox(user_info_frame, values=["Mr", "Miss", "Mrs", "Ms", "Other"])
title_label.grid(row=0, column=2)
title_combobox.grid(row=1, column=2)

age_label = tkinter.Label(user_info_frame, text="Age")
age_spinbox = tkinter.Spinbox(user_info_frame, from_=18, to=110)
age_label.grid(row=2, column=0)
age_spinbox.grid(row=3, column=0)

dateofbirth_label = tkinter.Label(user_info_frame, text="Date Of Birth")
dateofbirth_entry = ttk.Entry(user_info_frame)
dateofbirth_label.grid(row=2, column=1)
dateofbirth_entry.grid(row=3, column=1)


for widget in user_info_frame.winfo_children():
    widget.grid_configure(padx=10, pady=5)

# Saving Course Info
course_frame = tkinter.LabelFrame(frame)
course_frame.grid(row=1, column=0, sticky="news", padx=20, pady=10)

contact_label = tkinter.Label(course_frame, text="Patient Contact Information")
contact_label.grid(row=0, column=0)
contact_check = tkinter.Checkbutton(course_frame, text="Living In UK")
contact_check.grid(row=1,column=0) 

address_label = tkinter.Label(course_frame, text="Address")
address_entry = ttk.Entry(course_frame)
address_label.grid(row=0, column=1)
address_entry.grid(row=1, column=1)

contact_label = tkinter.Label(course_frame, text="Contact Number")
contact_entry = ttk.Entry(course_frame)
contact_label.grid(row=0, column=2)
contact_entry.grid(row=1, column=2)

for widget in course_frame.winfo_children():
    widget.grid_configure(padx=10, pady=5)

emergencyname_label = tkinter.Label(course_frame, text="Emergency Contact Name")
emergencyname_entry = ttk.Entry(course_frame)
emergencyname_label.grid(row=2, column=0)
emergencyname_entry.grid(row=3, column=0)

emergencyrel_label = tkinter.Label(course_frame, text="Emergency Contact Relationship")
emergencyrel_entry = tkinter.Entry(course_frame)
emergencyrel_label.grid(row=2, column=1)
emergencyrel_entry.grid(row=3, column=1)

emergencynum_label = tkinter.Label(course_frame, text="Emergency Contact Number")
emergencynum_entry = tkinter.Entry(course_frame)
emergencynum_label.grid(row=2, column=2)
emergencynum_entry.grid(row=3, column=2)

# Accept terms
terms_frame = tkinter.LabelFrame(frame, text="Terms & Conditions")
terms_frame.grid(row=2, column=0, sticky="news", padx=20, pady=10)

terms_check = tkinter.Checkbutton(terms_frame, text="Iaccept the terms and conditions")
terms_check.grid(row=0, column=0)

# Button
button = tkinter.Button(frame, text="Save data", command= enter_data)
button.grid(row=3, column=0, sticky="news", padx=20, pady=10)

window.mainloop()