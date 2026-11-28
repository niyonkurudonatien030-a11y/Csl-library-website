from manual_helpers import *
from docx.shared import Cm
A = "/home/claude/report_assets/"

def B(text):
    """Bullet line."""
    p = d.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    p.add_run(text)
    return p

_n = [0]
def N(text):
    _n[0] += 1
    p = d.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.first_line_indent = Cm(-0.6)
    p.add_run(f"{_n[0]}.  " + text)
    return p

def shot(name, caption):
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True; p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(A + name, width=Cm(14.5))
    P(caption, italic=True, size=9.5, align="c", after=10)

# ---------------- cover
P("University of Rwanda - College of Science and Technology", bold=True, size=13, align="c", after=2)
P("Department of Electrical and Electronics Engineering", size=12, align="c", after=2)
P("ET80363 Python Programming, Year 2 ETE, 2026-2027", size=12, align="c", after=40)
P("UR-CST LIBRARY PORTAL", bold=True, size=24, align="c", after=6)
P("User Manual", bold=True, size=18, align="c", after=30)
P("How to install, run and use the portal as a student, a librarian or a guest, and how to demonstrate it to examiners.", italic=True, size=12, align="c", after=40)
P("Group 10", bold=True, size=13, align="c", after=4)
for n in ["Niyonkuru Donatien (225051725)", "Ineza Cyntia (225057198)", "Mbohoza Sano Nelson (225086151)",
          "Ishimwe Chris (225074035)", "Masengesho Hybert (225084346)", "Byiringiro Germie (225069486)",
          "Iradukunda Thisie (225075104)"]:
    P(n, size=11, align="c", after=1)
d.add_page_break()

# ---------------- contents
H("Contents", 15)
for t in ["1  What the portal does", "2  Installing and starting the program", "3  Library rules built into the portal",
          "4  Logging in", "5  Student guide", "6  Librarian guide", "7  Guest guide",
          "8  Demonstration script for examiners", "9  Troubleshooting", "10  Files in the project folder"]:
    P(t, after=3)
d.add_page_break()

# ---------------- 1
H("1  What the portal does")
P("The UR-CST Library Portal is a desktop program written in Python. It lets students see which books are available, which are borrowed, what they hold themselves, which are lost and what they must pay. It sends reminder messages on each of the three days before a book is due and adds a fine of RWF 500 for every late day. Librarians lend and receive books, record payments, approve donated books and see an analysis dashboard drawn with NumPy and Matplotlib.")
P("Sample data is loaded when the program starts. Changes are kept only while the program is open, because the data is held in memory and not in a database.")

# ---------------- 2
_n[0] = 0
H("2  Installing and starting the program")
P("You need Python 3.10 or newer. Open a terminal in the project folder (ur_cst_library) and follow these steps.")
N("Install the two extra packages: pip install -r requirements.txt (this installs matplotlib and numpy).")
N("On Linux only, install the window toolkit if it is missing: sudo apt install python3-tk. On Windows and macOS tkinter comes with Python.")
N("Start the portal: python library_gui.py")
N("The login window opens. See section 4.")
P("To check the rules without opening a window, run: python test_library.py. The result must read 29 of 29 tests passed.", after=8)

# ---------------- 3
H("3  Library rules built into the portal")
table([
    ["Loan period", "A book can be kept for 14 days at most."],
    ["Late fine", "RWF 500 for every day after the due date (late days x 500)."],
    ["Reminders", "One message on each of the three days before the due date (3, 2 and 1 day left). Each reminder is sent once. After the due date a late warning is sent each day."],
    ["Lost books", "The cost of the book, plus any late fine, is added to the student's debts. Librarians receive a notification."],
    ["Books at a time", "A student can hold 3 books. This limit is our assumption and can be changed in library_logic.py (MAX_BOOKS)."],
    ["Payments", "A librarian records a payment at the desk and the student's debts are cleared."],
], [3.8, 12.4], ["Rule", "What the portal does"])

# ---------------- 4
H("4  Logging in")
shot("shot_login.png", "Figure 1: The login window.")
table([
    ["Student", "Choose Student, type a 9-digit registration number, for example 222001001, 222001002 or 222001003, then press Enter."],
    ["Librarian", "Choose Librarian, type the PIN 2026 (shown as stars) and press Enter."],
    ["Guest", "Choose Guest and press Enter. A guest can look at books and e-books and suggest a donation, but cannot borrow."],
], [3.8, 12.4], ["Role", "How to enter"])
P("A registration number with letters, or one that is not in the school list, is refused with a clear message.")

# ---------------- 5
H("5  Student guide")
P("After login a reminder pop-up appears when a book is due in 3 days or less or is already late. The student window has six tabs.")
H("5.1  Library books", 12)
P("Shows every book with its status (Available, Borrowed or Lost). Type in the search box to find a title, author or subject, choose a status filter or a sort order (for example Newest first or Title A-Z). Select an available book and press Borrow selected book. The due date is shown at once and is exactly 14 days later.")
shot("shot_student_books.png", "Figure 2: Library books tab with search, filter and sort.")
H("5.2  My books", 12)
P("Lists the books the student holds, the due date, and the days left or the fine running if the book is late. The buttons Return selected book and Report selected book as LOST work on the selected line. Books reported lost are listed in a second table below.")
shot("shot_student_mybooks.png", "Figure 3: My books tab.")
H("5.3  What I pay", 12)
P("Shows each debt (late fine or lost book) and the total to pay. The student pays at the library desk, and the librarian records the payment.")
shot("shot_student_pay.png", "Figure 4: What I pay tab.")
H("5.4  Messages", 12)
P("Reminders and late warnings sent by the library appear here with their date.")
shot("shot_student_messages.png", "Figure 5: Messages tab.")
H("5.5  E-books and Donate", 12)
P("E-books lists books that can be read on screen: select one and press Read selected e-book. Donate lets a student offer a book: fill in the form and press Send donation. The year and the cost must be numbers; a wrong entry is refused. A librarian approves or rejects the donation.")

# ---------------- 6
H("6  Librarian guide")
P("Log in with the PIN 2026. The header has the buttons Next day (demo), explained in section 8, and Sign out. The librarian window has seven tabs.")
table([
    ["Books", "All books, including hidden ones. Buttons: Add book, Hide / show to students, Remove book."],
    ["Loans", "Every book on loan with its status. Select a loan and press Record return (the late fine is added to the debts) or Mark as lost."],
    ["Students", "Registered students, books held and what each owes. Buttons: Record payment of recorded debts and Register student (checked with regular expressions)."],
    ["Donations", "Select a donated book and press Approve (it joins the available books) or Reject."],
    ["Lost reports", "Every lost book, the student and the cost charged."],
    ["Messages", "Every message sent to students. The button Send reminders now runs the reminder job at once."],
    ["Analysis", "Library numbers (mean, median, standard deviation with NumPy) and four Matplotlib charts. Save charts as picture stores them as a PNG file."],
], [3.2, 13.0], ["Tab", "Use"])
shot("shot_lib_loans.png", "Figure 6: Loans tab.")
shot("shot_lib_students.png", "Figure 7: Students tab.")
shot("shot_lib_analysis.png", "Figure 8: Analysis tab.")

# ---------------- 7
H("7  Guest guide")
P("A guest sees three tabs: Books, E-books and Donate. A guest cannot borrow, because the portal must know whom to send reminders to and whom to charge.")

# ---------------- 8
_n[0] = 0
H("8  Demonstration script for examiners")
P("The program has a demo clock so that 14 days can be shown in a minute. The button Next day (demo) moves the portal clock forward one day and runs the reminder job. Follow these steps.")
N("Start python library_gui.py and log in as student 222001001. Open Library books, select an available book and press Borrow. Note the due date (14 days ahead). Log out.")
N("Log in as Librarian with PIN 2026.")
N("Press Next day (demo) 11 times. On day 11 three days are left: the student receives the first reminder. Days 12 and 13 produce the reminders for 2 days and 1 day left.")
N("Press the button 15 times in total: the book is now 1 day late. Each further press sends a late warning and the fine grows by RWF 500 (1 day late = RWF 500, 2 days = RWF 1,000, 3 days = RWF 1,500).")
N("Log out and log in again as student 222001001. The pop-up and the Messages tab show the reminders. My books shows the days late. What I pay shows the fine.")
N("As librarian, open Loans, select the loan and press Record return. The fine moves into the student's debts. Select another loan and press Mark as lost to see the book cost go into the debts and the librarian notification appear.")
N("Open the Analysis tab to show the numbers and the four charts. Close the window.")
P("Tip: log in as 222001003 to see a student who already owes RWF 12,000 and has a lost book (ART-102).")

# ---------------- 9
H("9  Troubleshooting")
table([
    ["No module named tkinter", "Linux: sudo apt install python3-tk. Windows: reinstall Python and tick tcl/tk."],
    ["No module named matplotlib or numpy", "Run pip install -r requirements.txt (use pip3 or python -m pip if pip is not found)."],
    ["Window does not open on a server", "The program needs a screen. Run it on a computer with a display."],
    ["Student number refused", "Use exactly 9 digits from the school list: 222001001, 222001002 or 222001003."],
    ["My changes disappeared", "Data is kept in memory only. Closing the program resets the sample data."],
    ["Reminder does not appear", "A reminder is sent only when 3, 2 or 1 day is left. Use Next day (demo) to reach those days."],
], [5.6, 10.6], ["Problem", "Solution"])

# ---------------- 10
H("10  Files in the project folder")
table([
    ["library_gui.py", "The program to run: windows, tabs and buttons (tkinter)."],
    ["library_logic.py", "All rules: borrowing, reminders, fines, debts, validation."],
    ["library_analysis.py", "Statistics with NumPy and charts with Matplotlib."],
    ["books_data.py, students_data.py, librarians_data.py", "Sample data modules."],
    ["test_library.py", "29 automatic test cases."],
    ["README.md, requirements.txt", "Short instructions and the packages to install."],
], [6.0, 10.2], ["File", "Purpose"])

d.save("/home/claude/User_Manual_Group10.docx")
print("saved")
