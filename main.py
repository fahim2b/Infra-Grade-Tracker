# from openpyxl import load_workbook
# import platform
# from openpyxl import Workbook, load_workbook
# from fpdf.enums import XPos, YPos
import os
import os.path
from datetime import date
from tkinter import *
from tkinter import filedialog, messagebox

from fpdf import FPDF
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

student_window = None
teacher_window = None

# Create the main window with a bigger size and new bg color
root = Tk()
root.title("Dashboard")
root.geometry("800x600")  # Window size
root.configure(bg="#e0f7df")  # Mint green background color
root.resizable(False, False)

department_semester_subjects = {
    ("Computer Science", "Semester 1"): [
        "English I",
        "Mathematics I",
        "Physics I",
        "Bangla I",
        "Basic Electricity",
    ],
    ("Computer Science", "Semester 2"): [
        "Bangla II",
        "English II",
        "Chemistry",
        "Mathematics II",
        "Python Programming",
        "Basic Electronics",
    ],
    ("Computer Science", "Semester 3"): [
        "Social Science",
        "Physics II",
        "Mathematics III",
        "Application Development Using Python",
        "IT Support Services",
        "Digital Electronics I",
    ],
    ("Computer Science", "Semester 4"): [
        "Business Communication",
        "Java Programming",
        "Data Structure & Algorithm",
        "Computer Peripherals & Interfacing",
        "Web Design & Development I",
        "Digital Electronics II",
        "Environmental Studies",
    ],
    ("Computer Science", "Semester 5"): [
        "Accounting",
        "Application Development Using Java",
        "Web Design & Development II",
        "Computer Architecture & Microprocessor",
        "Data Communication",
        "Operating System",
    ],
    ("Computer Science", "Semester 6"): [
        "Principles of Marketing",
        "Industrial Management",
        "Database Management System",
        "Computer Networking",
        "Sensor & IoT System",
        "Surveillance Security System",
        "Microcontroller Based System Design & Development",
    ],
    ("Computer Science", "Semester 7"): [
        "Apps Development Project",
        "Multimedia & Animation",
        "Innovation Entrepreneurship",
        "Digital Marketing Technique",
        "Cyber Security & Ethics",
        "Network Administration & Services",
    ],
    ("Computer Science", "Semester 8"): [],
    ("Civil", "Semester 1"): [
        "Bangla I",
        "English I",
        "Social Science",
        "Mathematics I",
        "Chemistry",
        "Civil Engineering Materials",
        "Basic Electricity",
    ],
    ("Civil", "Semester 2"): [
        "Bangla II",
        "English II",
        "Physics I",
        "Mathematics II",
        "Civil Engineering Drawing",
        "Basic Electronics",
    ],
    ("Civil", "Semester 3"): [
        "Business Communication",
        "Physics II",
        "Mathematics III",
        "Structural Mechanics",
        "Surveying I",
        "Construction Process I",
    ],
    ("Civil", "Semester 4"): [
        "Accounting",
        "Construction Process II",
        "Estimating & Costing I",
        "Civil CAD I",
        "Surveying II",
        "Geotechnical Engineering",
        "Hydrology",
        "Wood Workshop Practice",
    ],
    ("Civil", "Semester 5"): [
        "Industrial Management",
        "Foundation Engineering",
        "Civil CAD II",
        "Surveying III",
        "Theory of Structure",
        "Water Supply Engineering",
    ],
    ("Civil", "Semester 6"): [
        "Water Resources Engineering",
        "Advance Surveying",
        "Transportation Engineering I",
        "Design of Structure I",
        "Steel Structures",
        "Advance Construction",
        "Environmental Studies",
    ],
    ("Civil", "Semester 7"): [
        "Principle of Marketing",
        "Innovation & Entrepreneurship",
        "Sanitary Engineering",
        "Transportation Engineering II",
        "Design of Structure II",
        "Estimating & Costing II",
        "Construction Management & Documentation",
    ],
    ("Civil", "Semester 8"): [],
    ("Architecture", "Semester 1"): [
        "Bangla I",
        "English I",
        "Mathematics I",
        "Chemistry",
        "Creativity & Concept Development",
        "Basic Electricity",
    ],
    ("Architecture", "Semester 2"): [
        "Bangla II",
        "English II",
        "Physics I",
        "Mathematics II",
        "Architectural Design I",
        "Civil Engineering Materials",
    ],
    ("Architecture", "Semester 3"): [
        "Physics II",
        "Mathematics III",
        "Architectural Design II",
        "Architectural Graphics",
        "Working Drawing I",
        "Climatology",
    ],
    ("Architecture", "Semester 4"): [
        "Social Science",
        "Accounting",
        "Architectural Design III",
        "History of Architecture I",
        "Working Drawing II",
        "Basic Construction Process",
        "Basic Estimating & Costing",
    ],
    ("Architecture", "Semester 5"): [
        "Business Communication",
        "Architectural Design IV",
        "History of Architecture II",
        "Structural Mechanics",
        "Water Supply & Sanitary Engineering",
    ],
    ("Architecture", "Semester 6"): [
        "Industrial Management",
        "Architectural Design V",
        "Landscape Design",
        "Modern Architecture",
        "Interior Design I",
        "Design of Structure I",
        "Environmental Studies",
    ],
    ("Architecture", "Semester 7"): [
        "Principle of Marketing",
        "Innovation & Entrepreneurship",
        "Architectural Project",
        "Urban Planning",
        "Professional Practice",
        "Interior Design II",
        "Fundamental Surveying",
    ],
    ("Architecture", "Semester 8"): [],
    ("Mechanical", "Semester 1"): [
        "Bangla I",
        "English I",
        "Mathematics I",
        "Physics I",
        "Basic Workshop Practice",
        "Machine Shop Practice I",
    ],
    ("Mechanical", "Semester 2"): [
        "Bangla II",
        "English II",
        "Chemistry",
        "Mathematics II",
        "Physics II",
        "Basic Electricity",
        "Mechanical Engineering Drawing",
    ],
    ("Mechanical", "Semester 3"): [
        "Social Science",
        "Business Communication",
        "Mathematics III",
        "Mechanical Engineering Materials",
        "Machine Shop Practice II",
        "RAC Cycles and Components",
    ],
    ("Mechanical", "Semester 4"): [
        "Accounting",
        "Basic Electronics",
        "Engineering Mechanics",
        "Machine Shop Practice III",
        "Metallurgy",
        "Engineering Thermodynamics",
        "Environmental Studies",
    ],
    ("Mechanical", "Semester 5"): [
        "Industrial Management",
        "Fluid Mechanics & Machineries",
        "Mechanical Estimating & Costing",
        "Advanced Welding I",
        "Foundry & Pattern Making",
        "Manufacturing Process",
        "Programming in C",
    ],
    ("Mechanical", "Semester 6"): [
        "Principle of Marketing",
        "Automobile Fundamentals",
        "Strength of Materials",
        "Mechanical Measurement & Metrology",
        "CAD & CAM",
        "Advanced Welding II",
        "Plant Engineering & Maintenance",
    ],
    ("Mechanical", "Semester 7"): [
        "Innovation & Entrepreneurship",
        "Design of Machine Elements",
        "Tool Design",
        "Heat Treatment of Metal",
        "Production Planning & Control",
        "Mechatronics & PLC",
    ],
    ("Mechanical", "Semester 8"): [],
    ("Electrical", "Semester 1"): [
        "Bangla I",
        "English I",
        "Mathematics I",
        "Physics I",
        "Basic Electricity",
        "Electrical Engineering Materials",
    ],
    ("Electrical", "Semester 2"): [
        "Bangla II",
        "English II",
        "Mathematics II",
        "Physics II",
        "Electrical Circuits I",
        "Electrical Engineering Drawing",
        "Basic Electronics",
    ],
    ("Electrical", "Semester 3"): [
        "Mathematics III",
        "Chemistry",
        "Electrical Circuits II",
        "Electrical Appliances",
        "Industrial Electronics",
    ],
    ("Electrical", "Semester 4"): [
        "Social Science",
        "Accounting",
        "Electrical Installation, Planning and Estimating",
        "DC Machine",
        "Digital Electronics",
        "Applied Mechanics",
    ],
    ("Electrical", "Semester 5"): [
        "Principle of Marketing",
        "Industrial Management",
        "Generation of Electrical Power",
        "Electrical & Electronic Measurements I",
        "Testing and Maintenance of Electrical Equipment",
        "Microprocessor & Microcontroller",
    ],
    ("Electrical", "Semester 6"): [
        "Programming in C",
        "AC Machine I",
        "Transmission and Distribution of Electrical Power I",
        "Electrical & Electronic Measurements II",
        "Communication Engineering",
        "Environmental Studies",
    ],
    ("Electrical", "Semester 7"): [
        "Business Communication",
        "Innovation & Entrepreneurship",
        "AC Machine II",
        "Transmission and Distribution of Electrical Power II",
        "Switch Gear and Protection",
        "Automation Engineering & PLC",
    ],
    ("Electrical", "Semester 8"): [],
    ("Electronics", "Semester 1"): [
        "Bangla I",
        "English I",
        "Basic Electronics",
        "Mathematics I",
        "Physics I",
        "Basic Electricity",
    ],
    ("Electronics", "Semester 2"): [
        "Bangla II",
        "English II",
        "Social Science",
        "Chemistry",
        "Mathematics II",
        "Electrical Circuits I",
        "Electronic Devices and Circuits",
    ],
    ("Electronics", "Semester 3"): [
        "Digital Electronics I",
        "Power Electronics",
        "Physics II",
        "Mathematics III",
        "Electrical Circuits II",
    ],
    ("Electronics", "Semester 4"): [
        "Accounting",
        "Digital Electronics II",
        "Communication Engineering",
        "Networks, Filters and Transmission lines",
        "Electrical Installation, Planning and Estimating",
        "DC Machine",
    ],
    ("Electronics", "Semester 5"): [
        "Principles of Marketing",
        "Industrial Management",
        "Programming in C",
        "Electrical & Electronic Measurements I",
        "Television Engineering",
        "Electronic Appliances",
        "Bio Medical Instruments",
        "Generation of Electrical Power",
    ],
    ("Electronics", "Semester 6"): [
        "Electrical & Electronic Measurements II",
        "TV Studio and  Broadcasting",
        "Microcontroller and Embedded System",
        "Environmental Studies",
        "AC Machine I",
        "Transmission and Distribution of  Electrical  Power",
    ],
    ("Electronics", "Semester 7"): [
        "Business Communication",
        "Innovation & Entrepreneurship",
        "Microwave  Radar and Navigation Aids",
        "AC Machine II",
        "Industrial Automation and PLC",
        "Control System and Robotics",
    ],
    ("Electronics", "Semester 8"): [],
    ("Automobile", "Semester 1"): [
        "Bangla I",
        "English I",
        "Automobile Fundamentals",
        "Mathematics I",
        "Physics I",
        "Basic Electricity",
    ],
    ("Automobile", "Semester 2"): [
        "Bangla II",
        "English II",
        "Automotive Engine System I",
        "Chemistry",
        "Mathematics II",
        "Physics II",
    ],
    ("Automobile", "Semester 3"): [
        "Machine Shop Practice I",
        "Social Science",
        "Automotive Engine System II",
        "Basic Electronics",
        "Mechanical Engineering Materials",
        "Mathematics III",
    ],
    ("Automobile", "Semester 4"): [
        "Accounting",
        "Automotive Body Building",
        "Engineering Mechanics",
        "Metallurgy",
        "Fuels & Lubricants",
        "Environmental Studies",
        "Engineering Thermodynamics",
    ],
    ("Automobile", "Semester 5"): [
        "Industrial Management",
        "Automobile Air Conditioning",
        "Advance Automotive Mechanisms & Vehicle driving",
        "Mechanical Estimating & Costing",
        "Advanced Welding I",
        "Fluid Mechanics & Machineries",
        "Manufacturing Process",
    ],
    ("Automobile", "Semester 6"): [
        "Business Communication"
        "Principles of Marketing"
        "Engine Overhauling & Inspection",
        "Suspension, Brake, Steering & Transmission System of Vehicle",
        "Specialized Vehicles, Two & Three Wheelers",
        "Foundry & Pattern Making",
        "Mechanical Measurement & Metrology",
        "Strength of Materials",
    ],
    ("Automobile", "Semester 7"): [
        "Innovation & Entrepreneurship",
        "Electrical, Electronic & Vehicle Networking System",
        "Automotive Testing & Emission Control",
        "Shop Equipment, Service Station Operation & Workshop Practice",
        "Design of Machine Elements",
        "Mechatronics & PLC",
    ],
    ("Automobile", "Semester 8"): [],
    ("Surveying", "Semester 1"): [
        "Bangla I",
        "English I",
        "Social Science",
        "Civil Engineering Materials",
        "Mathematics I",
        "Physics I",
        "Basic Electricity",
    ],
    ("Surveying", "Semester 2"): [
        "Bangla II",
        "English II",
        "Basic Electronics",
        "Basic Surveying",
        "Mathematics II",
        "Physics II",
    ],
    ("Surveying", "Semester 3"): [
        "Survey CAD,Statistics",
        "Basic Construction Process",
        "Leveling ",
        "Geography of Bangladesh",
        "Geodetic Surveying",
        "Chemistry",
        "Mathematics III",
    ],
    ("Surveying", "Semester 4"): [
        "Aerial Photography and Photogrammetry",
        "Business Communication",
        "Structural Mechanics",
        "Basic Estimating & Costing",
        "Fundamentals of GIS",
        "Advanced Surveying I",
        "Digital Cartography",
    ],
    ("Surveying", "Semester 5"): [
        "Accounting",
        "Theory of Structure",
        "Python Programming",
        "Advanced GIS",
        "Hydraulics & Hydrology",
        "Advanced Surveying II",
        "Land Laws of Bangladesh",
        "Environmental  Studies",
    ],
    ("Surveying", "Semester 6"): [
        "Industrial Management",
        "Transportation Engineering I",
        "Design of Structure I",
        "Principles of Topographic Survey",
        "Hydrographic Surveying ",
        "Preparation and Maintainers of Land Records",
    ],
    ("Surveying", "Semester 7"): [
        "Principles of Marketing",
        "Innovation & Entrepreneurship",
        "Transportation Engineering II",
        "Design of Structure II",
        "Mine Surveying",
        "Remote Sensing",
        "Construction Management & Document",
    ],
    ("Surveying", "Semester 8"): [],
    ("Shipbuilding", "Semester 1"): [
        "Bangla I",
        "English I",
        "Social Science,Mathematics I",
        "Physics I",
        "Basic Electricity",
    ],
    ("Shipbuilding", "Semester 2"): [
        "Machine Shop Practice I",
        "General Ship Knowledge",
        "Bangla II",
        "English II",
        "Basic Electronics,Chemistry",
        "Mathematics II ",
        "Physics II",
    ],
    ("Shipbuilding", "Semester 3"): [
        "Engineering Mechanics",
        "Marine IC Engine I,Mathematics III",
        "Engineering Thermodynamics",
    ],
    ("Shipbuilding", "Semester 4"): [
        "Welding ,Accounting",
        "Metallurgy,Strength of Materials",
        "Marine IC Engine II",
        "Naval Architecture",
    ],
    ("Shipbuilding", "Semester 5"): [
        "Marine Auxiliary Systems",
        "Marine Fuels & Lubricants",
        "Basic Safety & Security",
        "Maritime Laws",
        "Shipyard Practice",
        "Ship Construction & Repair",
    ],
    ("Shipbuilding", "Semester 6"): [
        "CAD & CAM",
        "Shipboard Deck machinery, Out fittings & Bridge Equipment",
        "Industrial Management",
        "Marine Electrical Installation & Instrumentation",
        "Marine Propulsion & Steering System",
        "Marine Environmental Science",
        "Ship Design",
    ],
    ("Shipbuilding", "Semester 7"): [
        "Marine  IC Engine Operation & Maintenance",
        "Principles of Marketing",
        "Innovation & Entrepreneurship",
        "Marine Boiler & Steam Engineering",
        "Leadership & Professional Ethics",
        "Career Guideline  in Maritime Sector",
        "Fluid Mechanics & Hydraulic Machinery",
        "Applied Mechanics",
        "Control Engineering & Mechatronics",
    ],
    ("Shipbuilding", "Semester 8"): [],
    ("Marine", "Semester 1"): [
        "Bangla I",
        "English I",
        "Mathematics I",
        "Physics I",
        "Basic Electricity",
    ],
    ("Marine", "Semester 2"): [
        "Machine Shop Practice I",
        "General Ship Knowledge",
        "Bangla II",
        "English I",
        "Basic Electronics",
        "Chemistry",
        "Mathematics II",
        "Physics II",
    ],
    ("Marine", "Semester 3"): [
        "Machine Shop Practice II",
        "Social Science",
        "Engineering Mechanics",
        "Marine IC Engine I",
        "Mathematics III",
        "Engineering Thermodynamics",
    ],
    ("Marine", "Semester 4"): [
        "Welding,Accounting",
        "Metallurgy,Fluid Mechanics & Hydraulic Machinery",
        "Marine IC Engine II",
        "Naval Architecture",
    ],
    ("Marine", "Semester 5"): [
        "Marine IC Engine Operation & Maintenance",
        "Marine Auxiliary Systems",
        "Marine Boiler & Steam Engineering",
        "Marine Fuels & Lubricants",
        "Basic Safety & Security",
        "Maritime Laws",
        "Ship Construction & Repair",
    ],
    ("Marine", "Semester 6"): [
        "CAD & CAM",
        "Power System Protection",
        "Shipboard Deck machinery",
        "Out fittings & Bridge Equipment",
        "Industrial Management",
        "Marine Electrical Installation & Instrumentation",
        "Marine Propulsion & Steering System",
        "Marine Environmental Science",
        "Strength of Materials",
    ],
    ("Marine", "Semester 7"): [
        "Marine IC Engine Overhauling and Record Keeping",
        "Principles of Marketing",
        "Innovation & Entrepreneurship",
        "Leadership & Professional Ethics",
        "Career Guideline in Maritime Sector",
        "Applied Heat,Applied Mechanics",
        "Control Engineering & Mechatronics",
    ],
    ("Marine", "Semester 8"): [],
}

subjects_out_of_10 = [
    "Web Design & Development II",
    "Surveillance Security System",
    "Apps Development Project",
    "Creative and Concept Development",
    "Working Drawing I",
    "Architectural Design V",
    "Landscape Design",
    "Interior Design I",
    "Architectural Project",
    "Civil CAD I",
    "Civil CAD II",
    "Electrical Engineering Drawing",
    "Machine Shop Practice I",
    "Mechanical Engineering Drawing",
    "Machine Shop Practice II",
    "Machine Shop Practice III",
    "Survey CAD,Aerial Photography and Photogrammetry",
    "General Ship Knowledge",
    "Welding",
    "CAD & CAM",
    "Shipboard Deck machinery",
    "Out fittings & Bridge Equipment",
    "Marine IC Engine Operation & Maintenance",
    "Power System Protection",
    "Marine IC  Engine Overhauling and Record Keeping" "Wood Workshop Practice",
    "Civil Engineering Drawing",
]

subjects_out_of_20 = [
    "Web Design & Development I",
    "Bangla I",
    "English I",
    "Bangla II",
    "English II",
    "Python Programming",
    "Basic Electronics",
    "Social Science",
    "Application Development Using Python",
    "IT Support Services",
    "Digital Electronics I",
    "Business Communication",
    "Java Programming",
    "Data Structure & Algorithm",
    "Digital Electronics II",
    "Environmental Studies",
    "Accounting",
    "Application Development Using Java",
    "Operating System",
    "Principle of Marketing",
    "Industrial Management",
    "Database Management System",
    "Computer Networking",
    "Sensor & IoT System",
    "Microcontroller Based System Design & Development",
    "Innovation & Entrepreneurship",
    "Digital Marketing Technique",
    "Cyber Security & Ethics",
    "Multimedia & Animation",
    "Architectural Design I",
    "Civil Engineering Materials",
    "Architectural Graphics",
    "Climatology",
    "Architectural Design III",
    "History of Architecture I",
    "Working Drawing II",
    "Basic Construction Process",
    "Basic Estimating & Costing",
    "Architectural Design IV",
    "History of Architecture II",
    "Structural Mechanics",
    "Modern Architecture",
    "Design of Structure I",
    "Urban Planning",
    "Interior Design II",
    "Fundamental Surveying",
    "Surveying I",
    "Construction Process I",
    "Construction Process II",
    "Estimating & Costing I",
    "Surveying II",
    "Geotechnical Engineering",
    "Hydrology",
    "Foundation Engineering",
    "Surveying III",
    "Theory of Structure",
    "Water Supply Engineering",
    "Hydraulics",
    "Water Resources Engineering",
    "Advance Surveying",
    "Transportation Engineering I",
    "Steel Structures",
    "Advanced Construction",
    "Sanitary Engineering",
    "Transportation Engineering II",
    "Design of Structure II",
    "Estimating & Costing II",
    "Construction Management & Documentation",
    "Electrical Engineering Materials",
    "Electrical Appliances",
    "Applied Mechanics",
    "Electrical & Electronic Measurements I",
    "Testing and Maintenance of Electrical Equipment's",
    "Programming in C",
    "Electrical & Electronic Measurements II",
    "Power Electronics",
    "Communication Engineering",
    "Networks, Filters and Transmission lines",
    "Television Engineering",
    "Electronic Appliances",
    "Bio Medical Instruments",
    "TV Studio and  Broadcasting",
    "Microcontroller and Embedded System",
    "Microwave  Radar and Navigation Aids",
    "Automobile Fundamentals",
    "Automotive Engine System I",
    "Automotive Engine System II",
    "Mechanical Engineering Materials",
    "Automotive Body Building",
    "Engineering Mechanics",
    "Metallurgy",
    "Fuels & Lubricants",
    "Automobile Air Conditioning",
    "Advance Automotive Mechanisms & Vehicle driving",
    "Mechanical Estimating & Costing",
    "Advanced Welding I",
    "Engine Overhauling & Inspection",
    "Suspension, Brake, Steering & Transmission System of Vehicle",
    "Specialized Vehicles, Two & Three Wheelers",
    "Foundry & Pattern Making",
    "Mechanical Measurement & Metrology",
    "Electrical, Electronic & Vehicle Networking System",
    "Automotive Testing & Emission Control",
    "Shop Equipment, Service Station Operation & Workshop Practice",
    "RAC Cycles and Components",
    "Advanced Welding II",
    "Plant Engineering & Maintenance",
    "Heat Treatment of Metal",
    "Basic Surveying",
    "Statistics",
    "Leveling",
    "Geography of Bangladesh",
    "Geodetic Surveying",
    "Structural Mechanics",
    "Fundamentals of GIS",
    "Advanced Surveying I",
    "Digital Cartography",
    "Advanced GIS",
    "Hydraulics & Hydrology",
    "Advanced Surveying II",
    "Land Laws of Bangladesh",
    "Environmental Studies",
    "Design of Structure I",
    "Principles of Topographic Survey",
    "Hydrographic Surveying",
    "Preparation and Maintainers of Land Records",
    "Design of Structure II",
    "Mine Surveying",
    "Remote Sensing",
    "Construction Management & Document",
    "Marine IC Engine I",
    "Marine Auxiliary Systems",
    "Marine Fuels & Lubricants",
    "Basic Safety & Security",
    "Maritime Laws",
    "Marine Electrical Installation & Instrumentation",
    "Marine Propulsion & Steering System",
    "Marine Environmental Science",
    "Marine Boiler & Steam Engineering",
    "Leadership & Professional Ethics",
    "Career Guideline in Maritime Sector",
    "Applied Heat",
]

subjects_out_of_30 = [
    "Mathematics I",
    "Physics I",
    "Basic Electricity",
    "Chemistry",
    "Mathematics II",
    "Physics II",
    "Mathematics III",
    "Computer Peripherals & Interfacing",
    "Computer Architecture & Microprocessor",
    "Data Communication",
    "Network Administration & Services",
    "Architectural Design II",
    "Water Supply and Sanitary Engineering",
    "Professional Practice",
    "Electrical Circuits I",
    "Electrical Circuits II",
    "Industrial Electronics",
    "Electrical Installation, Planning and Estimating",
    "DC Machine",
    "Digital Electronics",
    "Generation of Electrical Power",
    "Microprocessor & Microcontroller",
    "AC Machine I",
    "Transmission and Distribution of Electrical Power I",
    "Communication Engineering",
    "AC Machine II",
    "Transmission and Distribution of Electrical Power II",
    "Switch Gear and Protection",
    "Automation Engineering & PLC",
    "Electronic Devices and Circuits",
    "Transmission and Distribution of Electrical Power",
    "Industrial Automation and PLC",
    "Control System and Robotics",
    "Engineering Thermodynamics",
    "Fluid Mechanics & Machineries",
    "Manufacturing Process",
    "Strength of Materials",
    "Design of Machine Elements",
    "Mechatronics & PLC",
    "Tool Design",
    "Production Planning & Control",
    "Marine IC Engine II",
    "Naval Architecture",
    "Shipyard Practice",
    "Ship Construction & Repair",
    "Ship Design",
    "Fluid Mechanics & Hydraulic Machinery",
    "Applied Mechanics",
    "Control Engineering & Mechatronics",
]


def fahim():
    global student_window
    if student_window is None or not student_window.winfo_exists():
        SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
        SAMPLE_SPREADSHEET_ID = "1JDaqFK9AfhRT43UCNaUK0SPrvJ7K0cmAq9DycwEfO2Q"
        SAMPLE_RANGE_NAME = "Class Data"

        # Create the main window for Tkinter
        student_window = Toplevel(root)
        student_window.title("Student Form")
        student_window.geometry("700x700")
        student_window.configure(bg="#f8f9fa")
        student_window.resizable(False, False)

        # Subjects with maximum marks
        # Combine all subjects into a dictionary with their maximum marks
        subject_max_marks = {}

        for subject in subjects_out_of_10:
            subject_max_marks[subject] = 10

        for subject in subjects_out_of_20:
            subject_max_marks[subject] = 20

        for subject in subjects_out_of_30:
            subject_max_marks[subject] = 30

        # StringVars to track the form fields
        department_var = StringVar()
        department_var.set("Select Department")
        semester_var = StringVar()
        semester_var.set("Select Semester")
        board_roll_var = StringVar()

        # Variables to hold dynamic subject entries
        subject_entries = []
        subject_labels = []

        # Function to update subject labels dynamically
        def update_subject_labels(*args):
            # Clear previous labels and entries
            for label in subject_labels:
                label.destroy()
            for entry in subject_entries:
                entry.destroy()

            # Reset subject entries and labels lists
            subject_entries.clear()
            subject_labels.clear()

            # Get subjects based on the selected department and semester
            subjects = department_semester_subjects.get(
                (department_var.get(), semester_var.get()), []
            )

            # Create new labels and entries dynamically
            for i, subject in enumerate(subjects):
                subject_label = Label(
                    student_window, text=subject, width=30, anchor="w", bg="#f7fafc"
                )
                subject_label.place(x=50, y=250 + i * 50)
                subject_labels.append(subject_label)

                subject_var = StringVar()
                subject_entry = Entry(
                    student_window, textvariable=subject_var, width=33
                )
                subject_entry.place(x=250, y=250 + i * 50)
                subject_entries.append(subject_entry)

        # Function to validate marks
        def validate_marks():
            for i, entry in enumerate(subject_entries):
                subject_name = subject_labels[i].cget("text")
                max_marks = subject_max_marks.get(subject_name, None)
                entered_value = entry.get()

                if entered_value:
                    try:
                        entered_marks = int(entered_value)
                        if max_marks and entered_marks > max_marks:
                            # Show a pop-up warning message
                            messagebox.showwarning(
                                "Invalid Input",
                                f"Marks for {subject_name} cannot exceed {max_marks}.",
                            )
                            return False  # Validation failed
                    except ValueError:
                        messagebox.showwarning(
                            "Invalid Input",
                            f"Please enter a valid number for {subject_name}.",
                        )
                        return False
            return True

        def search(roll_number=None):
            creds = None
            if os.path.exists("token.json"):
                creds = Credentials.from_authorized_user_file("token.json", SCOPES)
            if not creds or not creds.valid:
                if creds and creds.expired and creds.refresh_token:
                    creds.refresh(Request())
                else:
                    flow = InstalledAppFlow.from_client_secrets_file(
                        "credentials.json", SCOPES
                    )
                    creds = flow.run_local_server(port=0)
                with open("token.json", "w") as token:
                    token.write(creds.to_json())
            try:
                service = build("sheets", "v4", credentials=creds)
                sheet = service.spreadsheets()
                if roll_number:
                    board_roll = roll_number
                else:
                    board_roll = board_roll_var.get()

                result = (
                    sheet.values()
                    .get(spreadsheetId=SAMPLE_SPREADSHEET_ID, range="Class Data")
                    .execute()
                )
                values = result.get("values", [])

                if not values:
                    print("No data found.")
                    return

                roll_row_index = None
                for i, row in enumerate(
                    values[1:], start=2
                ):  # Start from row 2 (index 1)
                    if (
                        len(row) > 0 and row[3] == board_roll
                    ):  # Assuming board roll is in column D (index 3)
                        roll_row_index = i
                        break

                if roll_row_index is None:
                    messagebox.showinfo(
                        "Not Found", f"Roll number '{board_roll}' not found."
                    )
                    return

                # Populate the form with existing marks for the subjects
                student_data = values[roll_row_index - 1]

                for i, subject_label in enumerate(subject_labels):
                    subject_name = subject_label.cget("text").strip()
                    subject_col_index = None

                    # Find the subject column in Google Sheets
                    for j, sheet_subject in enumerate(values[0]):
                        if (
                            sheet_subject.strip().lower()
                            == subject_name.strip().lower()
                        ):
                            subject_col_index = j
                            break

                    # If subject column exists and the student has a mark for that subject, populate the entry
                    if (
                        subject_col_index is not None
                        and len(student_data) > subject_col_index
                    ):
                        subject_entries[i].delete(0, END)  # Clear existing value
                        subject_entries[i].insert(
                            0, student_data[subject_col_index]
                        )  # Insert the existing mark

            except HttpError as err:
                messagebox.showerror("Error", f"An error occurred: {err}")

        # Function to submit form data and update Google Sheets
        def submit_form():
            # Validate marks before submission
            if not validate_marks():
                return  # Stop the submission if validation fails

            # Initialize Google Sheets API
            creds = None
            if os.path.exists("token.json"):
                creds = Credentials.from_authorized_user_file("token.json", SCOPES)
            if not creds or not creds.valid:
                if creds and creds.expired and creds.refresh_token:
                    creds.refresh(Request())
                else:
                    flow = InstalledAppFlow.from_client_secrets_file(
                        "credentials.json", SCOPES
                    )
                    creds = flow.run_local_server(port=0)
                with open("token.json", "w") as token:
                    token.write(creds.to_json())

            try:
                service = build("sheets", "v4", credentials=creds)
                sheet = service.spreadsheets()

                # Get data from the form
                board_roll = board_roll_var.get()

                # Fetch the entire sheet dynamically (no specific column limits)
                result = (
                    sheet.values()
                    .get(spreadsheetId=SAMPLE_SPREADSHEET_ID, range="Class Data")
                    .execute()
                )
                values = result.get("values", [])

                if not values:
                    print("No data found.")
                    return

                # Search for the board roll in the sheet (assuming board roll is in one of the columns)
                roll_row_index = None
                for i, row in enumerate(
                    values[1:], start=2
                ):  # Start from row 2 (index 1)
                    if (
                        len(row) > 0 and row[3] == board_roll
                    ):  # Assuming board roll is in column D (index 3)
                        roll_row_index = i
                        break

                if roll_row_index is None:
                    messagebox.showinfo(
                        "Not Found", f"Roll number '{board_roll}' not found."
                    )
                    return

                # Function to convert column index to column letter
                def get_column_letter(col_index):
                    col_letter = ""
                    while col_index > 0:
                        col_index, remainder = divmod(col_index - 1, 26)
                        col_letter = chr(65 + remainder) + col_letter
                    return col_letter

                # Iterate over subjects entered and update each one dynamically
                for i, subject_entry in enumerate(subject_entries):
                    subject_name = subject_labels[i].cget("text")
                    subject_value = subject_entry.get()

                    if subject_value:
                        # Find the subject column in Google Sheets dynamically
                        subject_col_index = None
                        for j, subject_in_sheet in enumerate(values[0]):
                            if (
                                subject_in_sheet.strip().lower()
                                == subject_name.strip().lower()
                            ):
                                subject_col_index = (
                                    j + 1
                                )  # Convert 0-based index to 1-based for column (A=1, B=2,...)
                                break

                        if subject_col_index is None:
                            print(f"Subject '{subject_name}' not found.")
                            continue

                        # Calculate the correct column letter
                        column_letter = get_column_letter(subject_col_index)

                        # Update Google Sheets with the new mark for the correct subject and row
                        range_to_update = f"Class Data!{column_letter}{roll_row_index}"
                        body = {"values": [[subject_value]]}
                        sheet.values().update(
                            spreadsheetId=SAMPLE_SPREADSHEET_ID,
                            range=range_to_update,
                            valueInputOption="RAW",
                            body=body,
                        ).execute()

                        print(
                            f"Updated roll number {board_roll}'s mark for {subject_name} to {subject_value}."
                        )

                # Clear the form and search for the next roll number (optional)
                board_roll_var.set("")  # Clear the roll number
                for entry in subject_entries:
                    entry.delete(0, END)  # Clear subject marks

                next_roll_index = (
                    roll_row_index + 1 if roll_row_index + 1 <= len(values) else None
                )

                if next_roll_index:
                    next_roll = values[next_roll_index - 1][
                        3
                    ]  # Get the next roll number from column D
                    board_roll_var.set(
                        next_roll
                    )  # Set the next roll number in the form
                    search(next_roll)  # Automatically load the next roll's data

            except HttpError as err:
                messagebox.showerror("Error", f"An error occurred: {err}")

        header_label_st = Label(
            student_window,
            text="Student Information",
            font=("Helvetica", 24, "bold"),
            bg="#f8f9fa",
            fg="#007bff",
        )
        header_label_st.pack(pady=20)

        # Update subjects when department or semester is changed
        department_var.trace("w", update_subject_labels)
        semester_var.trace("w", update_subject_labels)

        # Department dropdown
        Label(
            student_window,
            text="DEPARTMENT",
            width=12,
            anchor="w",
            bg="#f8f9fa",
            font=("Arial", 12),
        ).place(x=50, y=100)
        department_menu = OptionMenu(
            student_window,
            department_var,
            "Computer Science",
            "Civil",
            "Electrical",
            "Mechanical",
            "Marine",
            "Automobile",
            "Architecture",
            "Surveying",
            "Textile",
            "Apparel Manufacturing",
            "Ship-Building",
        )
        department_menu.config(width=30, font=("Helvetica", 12))
        department_menu.place(x=250, y=100)

        # Semester dropdown
        Label(
            student_window,
            text="SEMESTER",
            width=12,
            anchor="w",
            bg="#f8f9fa",
            font=("Arial", 12),
        ).place(x=50, y=150)
        semester_menu = OptionMenu(
            student_window, semester_var, *[f"Semester {i}" for i in range(1, 9)]
        )
        semester_menu.config(width=30, font=("Arial", 12))
        semester_menu.place(x=250, y=150)

        # Board Roll entry
        Label(
            student_window,
            text="Class Roll",
            width=12,
            anchor="w",
            bg="#f8f9fa",
            font=("Arial", 12),
        ).place(x=50, y=200)
        Entry(student_window, textvariable=board_roll_var, width=33).place(x=250, y=200)

        footer_frame1 = Frame(student_window, bg="#f8f9fa")
        footer_frame1.place(relx=1, rely=1, anchor="se", x=-10, y=-10)

        # Submit button
        Button(
            footer_frame1,
            text="SUBMIT",
            command=submit_form,
            borderwidth=2,
            bg="#28a745",
            fg="white",
            font=("Arial", 10),
            width=10,
        ).grid(row=0, column=0, padx=5)
        # Search button
        Button(
            footer_frame1,
            text="SEARCH",
            command=search,
            borderwidth=2,
            bg="#ffc107",
            fg="black",
            font=("Arial", 10),
            width=10,
        ).grid(row=0, column=1, padx=5)
        # Exit button
        Button(
            footer_frame1,
            text="EXIT",
            command=student_window.destroy,
            borderwidth=2,
            bg="#dc3545",
            fg="white",
            font=("Arial", 10),
            width=10,
        ).grid(row=0, column=2, padx=5)

        # Run the application


def abdulla():
    global teacher_window
    if teacher_window is None or not teacher_window.winfo_exists():

        SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
        SAMPLE_SPREADSHEET_ID = "1JDaqFK9AfhRT43UCNaUK0SPrvJ7K0cmAq9DycwEfO2Q"
        SAMPLE_RANGE_NAME = "Class Data!D:Z"  # Start from column D onward

        teacher_window = Toplevel(root)
        teacher_window.geometry("900x770")
        teacher_window.configure(bg="#f7e8e6")
        teacher_window.title("Grade Calculator")
        teacher_window.resizable(False, False)

        label = Label(
            teacher_window,
            text="Infra Polytechnic Institute",
            bg="#f7e8e6",
            font=("Times", 22, "bold"),
        )
        label.place(x=295, y=20)

        departments = [
            "Computer Science",
            "Civil",
            "Electrical",
            "Mechanical",
            "Marine",
            "Automobile",
            "Architecture",
            "Surveying",
            "Textile",
            "Apparel Manufacturing",
            "Ship-Building",
        ]
        semesters = [f"Semester {i}" for i in range(1, 9)]

        # Student name
        student_name = Label(
            teacher_window,
            text="Student Name:",
            bg="#f7e8e6",
            font=("Times", 14, "bold"),
        )
        student_name.place(x=50, y=150)

        student_entry = Entry(
            teacher_window,
            bg="#f7e8e6",
            font=("Times", 14, "bold"),
            highlightthickness=2,
            width=20,
        )
        student_entry.place(x=250, y=150)

        # Father name
        father_name = Label(
            teacher_window,
            text="Father Name:",
            bg="#f7e8e6",
            font=("Times", 14, "bold"),
        )
        father_name.place(x=50, y=200)

        father_entry = Entry(
            teacher_window,
            bg="#f7e8e6",
            font=("Times", 14, "bold"),
            highlightthickness=2,
            width=20,
        )
        father_entry.place(x=250, y=200)

        # Mother name
        # mother_name = Label(teacher_window, text="Mother Name:", bg='#f7e8e6', font=('Times', 14, 'bold'))
        # mother_name.place(x=50, y=250)

        # mother_entry = Entry(teacher_window, bg='#f7e8e6', font=('Times', 14, 'bold'), highlightthickness=2, width=20)
        # mother_entry.place(x=250, y=250)

        department_var = StringVar()
        department_var.set("Select Department")
        semester_var = StringVar()
        semester_var.set("Select Semester")
        board_roll_var = StringVar()

        # Variables to hold dynamic subject entries
        subject_entries = []
        subject_labels = []

        Label(
            teacher_window, text="Class Roll", bg="#f7e8e6", font=("Times", 14, "bold")
        ).place(x=500, y=150)
        Entry(
            teacher_window,
            textvariable=board_roll_var,
            bg="#f7e8e6",
            font=("Times", 14, "bold"),
            highlightthickness=2,
            width=20,
        ).place(x=620, y=150)

        def update_subject_labels(*args):
            # Clear previous labels and entries
            for label in subject_labels:
                label.destroy()
            for entry in subject_entries:
                entry.destroy()

            # Reset subject entries and labels lists
            subject_entries.clear()
            subject_labels.clear()

            # Get subjects based on the selected department and semester
            subjects = department_semester_subjects.get(
                (department_var.get(), semester_var.get()), []
            )

            # Create new labels and entries dynamically
            for i, subject in enumerate(subjects):
                subject_label = Label(
                    teacher_window, text=subject, width=30, anchor="w", bg="#f7e8e6"
                )
                subject_label.place(x=50, y=370 + i * 50)
                subject_labels.append(subject_label)
                subject_var = StringVar()
                subject_entry = Entry(
                    teacher_window, textvariable=subject_var, width=33
                )
                subject_entry.place(x=250, y=370 + i * 50)
                subject_entries.append(subject_entry)

        # Function to search for a roll number in the Google Sheets
        def search(roll_number=None):
            # Initialize Google Sheets API
            creds = None
            if os.path.exists("token.json"):
                creds = Credentials.from_authorized_user_file("token.json", SCOPES)
            if not creds or not creds.valid:
                if creds and creds.expired and creds.refresh_token:
                    creds.refresh(Request())
                else:
                    flow = InstalledAppFlow.from_client_secrets_file(
                        "credentials.json", SCOPES
                    )
                    creds = flow.run_local_server(port=0)
                with open("token.json", "w") as token:
                    token.write(creds.to_json())

            try:
                service = build("sheets", "v4", credentials=creds)
                sheet = service.spreadsheets()

                # Get the board roll entered by the user
                if roll_number:
                    board_roll = roll_number
                else:
                    board_roll = board_roll_var.get()

                # Fetch the entire sheet dynamically (no specific column limits)
                result = (
                    sheet.values()
                    .get(spreadsheetId=SAMPLE_SPREADSHEET_ID, range="Class Data")
                    .execute()
                )
                values = result.get("values", [])

                if not values:
                    print("No data found.")
                    return

                # Search for the board roll in the sheet (assuming board roll is in column D)
                roll_row_index = None
                for i, row in enumerate(
                    values[1:], start=2
                ):  # Start from row 2 (index 1)
                    if (
                        len(row) > 0 and row[3] == board_roll
                    ):  # Assuming board roll is in column D (index 3)
                        roll_row_index = i
                        break

                if roll_row_index is None:
                    messagebox.showinfo(
                        "Not Found", f"Roll number '{board_roll}' not found."
                    )
                    return

                # Populate the form with existing student, father, and mother names
                student_data = values[roll_row_index - 1]

                if len(student_data) > 0:
                    father_entry.delete(0, END)
                    father_entry.insert(0, student_data[0])  # Father's name (Column A)

                # if len(student_data) > 1:
                # mother_entry.delete(0, END)
                # mother_entry.insert(0, student_data[1])  # Mother's name (Column B)

                if len(student_data) > 2:
                    student_entry.delete(0, END)
                    student_entry.insert(
                        0, student_data[2]
                    )  # Student's name (Column C)

                # Populate the form with existing marks for the subjects
                for i, subject_label in enumerate(subject_labels):
                    subject_name = subject_label.cget("text").strip()
                    subject_col_index = None

                    # Find the subject column in Google Sheets
                    for j, sheet_subject in enumerate(values[0]):
                        if (
                            sheet_subject.strip().lower()
                            == subject_name.strip().lower()
                        ):
                            subject_col_index = j
                            break

                    # If subject column exists and the student has a mark for that subject, populate the entry
                    if (
                        subject_col_index is not None
                        and len(student_data) > subject_col_index
                    ):
                        subject_entries[i].delete(0, END)  # Clear existing value
                        subject_entries[i].insert(
                            0, student_data[subject_col_index]
                        )  # Insert the existing mark

            except HttpError as err:
                messagebox.showerror("Error", f"An error occurred: {err}")

        # Search button
        Button(teacher_window, text="SEARCH", command=search, borderwidth=2).place(
            x=650, y=200
        )
        # Update subjects when department or semester is changed

        department_var.trace("w", update_subject_labels)
        semester_var.trace("w", update_subject_labels)

        # Department dropdown
        Label(
            teacher_window, text="DEPARTMENT", width=12, anchor="w", bg="#f7e8e6"
        ).place(x=50, y=260)
        department_menu = OptionMenu(
            teacher_window,
            department_var,
            "Computer Science",
            "Civil",
            "Electrical",
            "Mechanical",
            "Marine",
            "Automobile",
            "Architecture",
            "Surveying",
            "Textile",
            "Apparel Manufacturing",
            "Shipbuilding",
            "Electronics",
        )
        department_menu.config(width=30)
        department_menu.place(x=200, y=260)

        # Semester dropdown
        Label(
            teacher_window, text="SEMESTER", width=12, anchor="w", bg="#f7e8e6"
        ).place(x=50, y=310)
        semester_menu = OptionMenu(
            teacher_window, semester_var, *[f"Semester {i}" for i in range(1, 9)]
        )
        semester_menu.config(width=30)
        semester_menu.place(x=200, y=310)

        # Function to calculate grades and points out of 20
        def calculate_out_of_20():
            for i, subject in enumerate(subject_labels):
                subject_name = subject.cget("text").strip()
                if subject_name in subjects_out_of_20:
                    score = float(subject_entries[i].get() or 0)
                    grade, points = calculate_grade_points(score, 20)
                    # Display grade and points beside entry fields
                    Label(
                        teacher_window, text=f"{grade} ({points})", bg="#FFFFFF"
                    ).place(x=530, y=450 + i * 50)

        # Function to calculate grades and points out of 30
        def calculate_out_of_30():
            for i, subject in enumerate(subject_labels):
                subject_name = subject.cget("text").strip()
                if subject_name in subjects_out_of_30:
                    score = float(subject_entries[i].get() or 0)
                    grade, points = calculate_grade_points(score, 30)
                    # Display grade and points beside entry fields
                    Label(
                        teacher_window, text=f"{grade} ({points})", bg="#FFFFFF"
                    ).place(x=530, y=450 + i * 50)

        # Function to calculate grades and points out of 10
        def calculate_out_of_10():
            for i, subject in enumerate(subject_labels):
                subject_name = subject.cget("text").strip()
                if subject_name in subjects_out_of_10:
                    score = float(subject_entries[i].get() or 0)
                    grade, points = calculate_grade_points(score, 10)
                    # Display grade and points beside entry fields
                    Label(
                        teacher_window, text=f"{grade} ({points})", bg="#FFFFFF"
                    ).place(x=530, y=450 + i * 50)

        # Function to calculate grade and points based on score and total marks
        def calculate_grade_points(score, total):
            percentage = (score / total) * 100
            if percentage >= 80:
                return "A+", 4.00
            elif percentage >= 75:
                return "A", 3.75
            elif percentage >= 70:
                return "A-", 3.50
            elif percentage >= 65:
                return "B+", 3.25
            elif percentage >= 60:
                return "B", 3.00
            elif percentage >= 55:
                return "B-", 2.75
            elif percentage >= 50:
                return "C+", 2.50
            elif percentage >= 45:
                return "C", 2.25
            elif percentage >= 40:
                return "D", 2.00
            else:
                return "F", 0.00

        # Button to trigger the GPA calculation
        # Combined function to calculate all grades and total GPA
        def calculate_all():
            total_points = 0
            total_credits = 0
            has_fail = False  # To track if any subject has an "F"

            for i, subject in enumerate(subject_labels):
                subject_name = subject.cget("text").strip()
                score = float(subject_entries[i].get() or 0)

                # Determine whether the subject is out of 20, 30, or 10
                if subject_name in subjects_out_of_20:
                    grade, points = calculate_grade_points(score, 20)
                elif subject_name in subjects_out_of_30:
                    grade, points = calculate_grade_points(score, 30)
                elif subject_name in subjects_out_of_10:
                    grade, points = calculate_grade_points(score, 10)
                else:
                    continue

                # Display grade and points beside entry fields
                Label(teacher_window, text=f"{grade} ({points})", bg="#FFFFFF").place(
                    x=530, y=370 + i * 50
                )

                # Check if the grade is "F"
                if grade == "F":
                    has_fail = True

                # Only add to total points and credits if it's not an "F"
                total_points += points
                total_credits += 1

            # If any subject has an "F", mark GPA as N/A
            if has_fail:
                total_gpa_label.config(text="Total GPA: N/A")
                average_grade.config(text="Average Grade: F")
            elif total_credits > 0:
                total_gpa = total_points / total_credits
                total_gpa_label.config(text=f"Total GPA: {total_gpa:.2f}")
                average_grade.config(
                    text=f"Average Grade: {get_letter_grade(total_gpa)}"
                )
            else:
                total_gpa_label.config(text="Total GPA: N/A")
                average_grade.config(text="Average Grade: N/A")

        # Function to calculate average CGPA (only)
        def calculate_average_gpa():
            total_points = 0
            total_credits = 0
            has_fail = False  # To track if any subject has an "F"

            for i, subject in enumerate(subject_labels):
                subject_name = subject.cget("text").strip()
                score = float(subject_entries[i].get() or 0)

                if subject_name in subjects_out_of_20:
                    grade, points = calculate_grade_points(score, 20)
                elif subject_name in subjects_out_of_30:
                    grade, points = calculate_grade_points(score, 30)
                elif subject_name in subjects_out_of_10:
                    grade, points = calculate_grade_points(score, 10)
                else:
                    continue

                # If the grade is "F", GPA should be marked as "N/A"
                if grade == "F":
                    has_fail = True

                total_points += points
                total_credits += 1

            # If any subject has an "F", mark GPA as N/A
            if has_fail:
                average_grade.config(text="Average Grade: F")
            elif total_credits > 0:
                average_gpa = total_points / total_credits
                average_grade.config(
                    text=f"Average Grade: {get_letter_grade(average_gpa)}"
                )
            else:
                average_grade.config(text="Average Grade: N/A")

        # Button to calculate all grades and total GPA
        Button(
            teacher_window, text="Calculate All (CGPA)", command=calculate_all
        ).place(x=700, y=400)

        # Button to calculate only the average GPA
        # Button(teacher_window, text="Calculate Average GPA", command=calculate_average_gpa).place(x=200, y=350)

        # Function to determine letter grade based on GPA
        def get_letter_grade(gpa):
            if gpa >= 4.00:
                return "A+"
            elif gpa >= 3.75:
                return "A"
            elif gpa >= 3.50:
                return "A-"
            elif gpa >= 3.25:
                return "B+"
            elif gpa >= 3.00:
                return "B"
            elif gpa >= 2.75:
                return "B-"
            elif gpa >= 2.50:
                return "C+"
            elif gpa >= 2.25:
                return "C"
            elif gpa >= 2.00:
                return "C-"
            else:
                return "F"

        # Button to calculate results
        # Button(teacher_window, text="Calculate Out of 20", command=calculate_out_of_20).place(x=50, y=350)
        # Button(teacher_window, text="Calculate Out of 30", command=calculate_out_of_30).place(x=200, y=350)
        # Button(teacher_window, text="Calculate Out of 10", command=calculate_out_of_10).place(x=350, y=350)
        # Button(teacher_window, text="Calculate Total GPA", command=calculate_total_gpa).place(x=500, y=350)

        # Tkinter Labels for displaying results
        total_gpa_label = Label(
            teacher_window,
            text="Total GPA: N/A",
            font=("Times", 14, "bold"),
            bg="#f7e8e6",
        )
        total_gpa_label.place(x=700, y=350)

        average_grade = Label(
            teacher_window,
            text="Average Grade: N/A",
            font=("Times", 14, "bold"),
            bg="#f7e8e6",
        )
        average_grade.place(x=700, y=370)

        # newleble=Label(teacher_window ,text="If you want to generate a PDF\n then click that button",font=10 ,fg="black",bg="#f7e8e6")
        # newleble.place(x=660, y=500)

        exitbutton = Button(
            teacher_window, text="Exit", bg="Red", command=teacher_window.destroy
        )
        exitbutton.place(x=800, y=720)

        selected_file_path = None

        folder_name = "Student_Data"

        def generate_pdf():
            # Retrieve data from entries and variables
            student_name_val = student_entry.get()
            father_name_val = father_entry.get()
            # mother_name_val = mother_entry.get()
            board_roll_val = board_roll_var.get()
            department_val = department_var.get()
            semester_val = semester_var.get()

            # Create an instance of FPDF
            pdf = FPDF()
            pdf.add_page()

            # Add a watermark
            pdf.set_font("Arial", "B", 50)
            pdf.set_text_color(200, 200, 200)
            pdf.rotate(45, x=100, y=100)
            pdf.text(2, 130, "Infra Polytechnic Institute")
            pdf.rotate(0)  # Reset rotation

            # Add font for normal text
            pdf.set_font("Arial", "B", 16)
            pdf.set_text_color(0, 0, 0)

            # Set title and header
            pdf.cell(0, 10, "Infra Polytechnic Institute", 0, 1, "C")
            pdf.cell(0, 10, "Grade Report", 0, 1, "C")
            pdf.ln(10)  # Leave some space before student info

            # Student Info
            pdf.set_font("Arial", size=12)
            pdf.cell(0, 10, f"Student Name: {student_name_val}", 0, 1)
            pdf.cell(0, 10, f"Father's Name: {father_name_val}", 0, 1)
            # pdf.cell(0, 10, f"Mother's Name: {mother_name_val}", 0, 1)
            pdf.cell(0, 10, f"Class Roll: {board_roll_val}", 0, 1)
            pdf.cell(0, 10, f"Department: {department_val}", 0, 1)
            pdf.cell(0, 10, f"Semester: {semester_val}", 0, 1)
            pdf.ln(5)  # Leave space before the table

            # Subject Marks Table
            pdf.set_font("Arial", "B", 12)
            pdf.cell(70, 10, "Subject", 1, 0, "C")
            pdf.cell(40, 10, "Marks", 1, 0, "C")
            pdf.cell(40, 10, "Grade", 1, 0, "C")
            pdf.cell(40, 10, "Points", 1, 1, "C")

            total_points = 0
            total_credits = 0

            # Loop through the subjects and add them to the PDF
            for i, subject in enumerate(subject_labels):
                subject_name = subject.cget("text").strip()
                score = float(subject_entries[i].get() or 0)

                # Determine grade and points based on total marks
                if subject_name in subjects_out_of_20:
                    grade, points = calculate_grade_points(score, 20)
                elif subject_name in subjects_out_of_30:
                    grade, points = calculate_grade_points(score, 30)
                elif subject_name in subjects_out_of_10:
                    grade, points = calculate_grade_points(score, 10)
                else:
                    continue

                # Add subject details to the table in the PDF
                pdf.set_font("Arial", size=12)
                pdf.cell(70, 10, subject_name, 1)
                pdf.cell(40, 10, f"{int(score)}", 1, 0, "C")
                pdf.cell(40, 10, grade, 1, 0, "C")
                pdf.cell(40, 10, f"{points:.2f}", 1, 1, "C")

                total_points += points
                total_credits += 1

            # Calculate GPA
            if total_credits > 0:
                total_gpa = total_points / total_credits
                pdf.set_font("Arial", "B", 12)
                pdf.cell(0, 10, f"CGPA: {total_gpa:.2f}", 0, 1)
                pdf.cell(0, 10, f"Average Grade: {get_letter_grade(total_gpa)}", 0, 1)
            else:
                pdf.cell(0, 10, "Total GPA: N/A", 0, 1)

            # Add Remarks
            pdf.ln(5)
            pdf.set_font("Arial", "B", 12)
            pdf.cell(0, 10, "Remarks:", 0, 1)

            avg_grade = get_letter_grade(total_gpa) if total_credits > 0 else "N/A"
            remarks = ""
            if avg_grade == "F" or avg_grade == "N/A":
                remarks = "Don't be discouraged by the results. Keep working hard and stay determined. Success is within your reach!"
            else:
                remarks = "Great job! Keep up the excellent work and continue striving for success."

            pdf.set_font("Arial", size=12)
            pdf.multi_cell(0, 10, remarks)  # Use multi_cell to handle multi-line text

            # Add Issued Date, Principal Signature, and Parent's Signature
            pdf.ln(2)
            pdf.set_font("Arial", "B", 12)
            pdf.cell(0, 10, f"Issued On: {date.today().strftime('%d-%m-%Y')}", 0, 1)
            pdf.ln(5)
            pdf.cell(0, 10, "Teacher's Signature:", 0, 1)
            pdf.ln(5)  # Leave space for signatures
            pdf.cell(0, 10, "Parent's Signature:", 0, 1)

            # Prompt user to save the PDF file
            file_path = filedialog.asksaveasfilename(
                defaultextension=".pdf", filetypes=[("PDF files", "*.pdf")]
            )
            if file_path:
                pdf.output(file_path)
                messagebox.showinfo(
                    "PDF Generated",
                    f"PDF report has been successfully saved to {file_path}.",
                )

        # Button to trigger PDF generation
        Button(
            teacher_window, text="Generate PDF", command=generate_pdf, borderwidth=2
        ).place(x=700, y=450)


def exit_program():
    root.quit()


token_file = "token.json"


def delete():
    """Delete the token.json file if it exists."""
    if os.path.exists(token_file):
        os.remove(token_file)
        print(f"{token_file} has been deleted.")
    else:
        print(f"{token_file} not found.")


# Header label for title
header_label = Label(
    root,
    text="Welcome to the Dashboard",
    font=("Arial", 24, "bold"),
    bg="#e0f7df",
    fg="#333",
)
header_label.pack(pady=50)

# Create a frame to hold the buttons, keeping it centered
button_frame = Frame(root, bg="#e0f7df")
button_frame.pack(pady=50)

# Teacher Button with a clean and simple design
button1 = Button(
    button_frame,
    text="Mark Input",
    command=fahim,
    width=18,
    height=2,
    font=("Verdana", 16),
    bg="#3498db",
    fg="white",
    relief=RAISED,
    bd=3,
)
button1.grid(row=0, column=0, padx=25, pady=15)

# Student Button with a clean and simple design
button2 = Button(
    button_frame,
    text="Result",
    command=abdulla,
    width=18,
    height=2,
    font=("Verdana", 16),
    bg="#e74c3c",
    fg="white",
    relief=RAISED,
    bd=3,
)
button2.grid(row=0, column=1, padx=25, pady=15)

# Footer frame for action buttons like Exit and About
footer_frame = Frame(root, bg="#e0f7df")
footer_frame.pack(side=BOTTOM, pady=30)

# About Button with a flat design
Button(
    footer_frame,
    text="About",
    width=12,
    height=1,
    font=("Verdana", 12),
    bg="#2ecc71",
    fg="white",
    relief=FLAT,
).grid(row=0, column=0, padx=15)

# Delete Token Button with hover effect
delete_btn = Button(
    footer_frame,
    text="Delete Token",
    command=delete,
    width=14,
    height=1,
    font=("Verdana", 12),
    bg="#f39c12",
    fg="white",
    relief=FLAT,
)
delete_btn.grid(row=0, column=1, padx=15)

# Exit Button with hover effect
exit_btn = Button(
    footer_frame,
    text="Exit",
    command=exit_program,
    width=12,
    height=1,
    font=("Verdana", 12),
    bg="#e74c3c",
    fg="white",
    relief=FLAT,
)
exit_btn.grid(row=0, column=2, padx=15)

root.mainloop()
