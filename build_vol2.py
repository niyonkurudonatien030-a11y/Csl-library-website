from manual_helpers import *
from docx.shared import Cm
A = "/home/claude/report_assets/"; W = "/home/claude/web_shots/"

def B(text):
    p = d.add_paragraph(style="List Bullet"); p.paragraph_format.space_after = Pt(3); p.add_run(text); return p
def fig(path, caption, width=15):
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True; p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(path, width=Cm(width))
    P(caption, italic=True, size=9.5, align="c", after=10)

# ------------------------------------------------------------- cover
P("UR-CST LIBRARY PORTAL", bold=True, size=26, align="c", after=4).paragraph_format.space_before = Pt(60)
P("Volume Two: The Web Edition", bold=True, size=20, align="c", after=6)
P("From a Python desktop program to a web system with a SQL database, a Node.js backend and an HTML/JavaScript frontend", italic=True, size=12.5, align="c", after=40)
P("Owner and author", size=11, align="c", after=0)
P("Niyonkuru Donatien", bold=True, size=16, align="c", after=0)
P("Reg. No 225051725 · Year 2, Electronics and Telecommunications Engineering", size=11, align="c", after=30)
P("University of Rwanda, College of Science and Technology", bold=True, size=12, align="c", after=2)
P("Course ET80363 Python Programming · Academic year 2026-2027", size=11, align="c", after=2)
P("Volume One (the Python edition) was prepared by Group 10.", size=10.5, italic=True, align="c", after=2)
P("Edition date: 28 November 2026", size=10.5, align="c", after=2)
d.add_page_break()

# ------------------------------------------------------------- contents
H("Contents", 15)
for t in ["Summary", "1  Why a second edition", "2  The two editions compared", "3  Requirements of the web edition",
          "4  Architecture", "5  Database design", "6  Backend: rules, API and security", "7  Frontend: what users see",
          "8  Testing and measured results", "9  Deployment and operation", "10  Limits and risks",
          "11  Ownership, selling the system and next steps", "Appendix A  Running the system", "Appendix B  List of automatic tests", "Appendix C  Files of the project"]:
    P(t, after=3)
d.add_page_break()

# ------------------------------------------------------------- summary
H("Summary")
P("Volume One described the UR-CST Library Portal as a Python desktop program (tkinter, NumPy, Matplotlib). It proved the library rules: a book is kept at most 14 days, a late day costs RWF 500, a reminder is sent on each of the three days before the due date, and the cost of a lost book is added to the student's debts. Its limits were clear: it ran on one computer, kept data only while the window was open, and had no real passwords.")
P("Volume Two describes the same rules rebuilt as a web system that a university can host on a server. Data is stored in a SQL database, a Node.js backend applies the rules and offers a REST API, and an HTML, CSS and JavaScript frontend works in a browser on a computer or a phone. The web edition has 17 automatic tests (all passing) and was also walked through in a real browser for the student, librarian and guest roles. This volume records what was kept, what changed, what was lost on the way, how the system was tested, and what still has to be done before it is sold.")
P("The performance figures in this volume come from our own runs on one machine and are not a general benchmark.", italic=True)

# ------------------------------------------------------------- 1
H("1  Why a second edition")
P("The Python edition was written to meet the mini-project requirements and it did that. The project was then welcomed by UR-CST, and the owner decided to extend it into a product that can be offered to a library for real use. A real library needs things a classroom demo does not:")
for t in ["Many students must use it at the same time, from their own phones, without installing Python.",
          "Records must survive when the program is closed or the computer restarts.",
          "Each person needs a private password, and students must not see each other's debts.",
          "Reminders must be produced by the server every day, not only while one window is open.",
          "The system must be hosted, backed up and updated by someone other than the author."]:
    B(t)
P("These needs lead directly to the three technologies named in the title of this volume: SQL for storage, JavaScript and HTML for the screens, and a backend program on a server to connect them.")

# ------------------------------------------------------------- 2
H("2  The two editions compared")
P("Table 1 sets the Python edition against the web edition. Facts in the table were checked in the code of both editions.")
table([
    ["Type of program", "Desktop window (tkinter)", "Website: browser plus Node.js server"],
    ["Where it runs", "One computer", "A server; users open it from any browser, also on phones"],
    ["Users at once", "One", "Many (each with own login and session)"],
    ["Data storage", "Python lists and dictionaries in memory; reset when the program closes", "SQL database (SQLite file, 9 tables) that survives restarts"],
    ["Login", "Student: Reg. No only. Librarian: one shared PIN", "Reg. No or username plus password for everyone; passwords hashed (scrypt); sessions; 10 failed tries per 15 minutes then blocked"],
    ["Reminders", "Checked hourly while the window is open; messages stored in memory", "Server job every hour and on a button; each reminder is recorded in a table so it is never sent twice; optional SMS"],
    ["Analysis", "NumPy statistics and Matplotlib charts", "Statistics from SQL and JavaScript; four charts drawn as SVG in the browser"],
    ["Student actions", "Borrow, return, report lost", "Borrow, report lost. Returns are recorded by the librarian at the desk"],
    ["Registration", "Librarian types student details", "Same, plus a temporary password shown once; password reset by librarian"],
    ["Automatic tests", "29 test cases", "17 tests (14 on the rules and data, 3 on the API with login)"],
    ["Code size", "about 1,690 lines of Python", "about 1,620 lines (JavaScript, SQL, CSS, HTML), tests included"],
    ["Hosting", "Not possible", "Docker and nginx kit provided (not yet tried on a live server)"],
], [3.2, 6.0, 7.4], ["Topic", "Python edition (Volume 1)", "Web edition (Volume 2)"])
P("Table 1: The two editions.", italic=True, size=9.5, after=8)
H("2.1  What stayed the same", 12)
P("The rules are identical: 14 days, RWF 500 per late day, reminders when 3, 2 and 1 days are left and a late warning each day afterwards, a limit of 3 books per student (our assumption from Volume 1, now a setting), and lost-book cost plus late fine added to debts. Search by words and six sort orders, hidden books, donations that a librarian approves, e-books, and input checks with regular expressions were all carried over. The sample data is the same 15 titles, 3 students and 3 librarians.")
H("2.2  What changed on purpose", 12)
for t in ["Students no longer record the return of a book themselves. In a real library the librarian receives the book and decides whether it is damaged or late, so only the librarian records returns. A student can still report a book lost.",
          "Debts are stored as rows (one per fine or lost book) with the loan they came from, so a student sees why each amount is owed and a librarian can see when it was paid.",
          "The date comes from the server. In demo mode the librarian can move the date forward one day at a time, as in Volume 1; in real use this button is switched off."]:
    B(t)
H("2.3  What was lost or is weaker (honest list)", 12)
for t in ["NumPy and Matplotlib are not used in the web edition, because they are Python libraries. The same numbers (mean, median, standard deviation) and four charts are produced with SQL, JavaScript and SVG. The Python edition remains the right one to show NumPy and Matplotlib work.",
          "The web edition has 17 tests against 29 in Volume 1. They cover every rule, but the older list also checked some small cases separately. More tests should be added, especially on the screens.",
          "On one test of 1,000 loans the reminder job is slower than in Python (section 8.3). The Python figure was measured on data held only in memory; the web figure includes writing every message to the database."]:
    B(t)

# ------------------------------------------------------------- 3
H("3  Requirements of the web edition")
table([
    ["R1", "A student sees every book and its status (available, borrowed, lost), with search, filter and sort."],
    ["R2", "A student sees the books held, days left, books lost, and what must be paid."],
    ["R3", "A book is kept at most 14 days; each late day costs RWF 500."],
    ["R4", "A reminder is sent on each of the three days before the due date, once each, and a late warning each day after it."],
    ["R5", "A lost book adds its cost (plus any late fine) to the student's debts, and librarians are told."],
    ["R6", "Librarians record returns, lost books and payments, register students, approve donations and manage books."],
    ["R7", "Guests can browse books and e-books and suggest a donation, but cannot borrow."],
    ["R8", "Data is kept in a SQL database and survives restarts."],
    ["R9", "Everyone signs in with a password; a student can only see their own records."],
    ["R10", "The system can be hosted on a server and used from a phone."],
], [1.4, 15.2], ["No.", "Requirement"])
P("R1 to R5 and R7 come from the library rules given in Volume 1; R6 and R8 to R10 are new for the web edition.", italic=True, size=10)

# ------------------------------------------------------------- 4
H("4  Architecture")
P("The browser never touches the database. It sends requests to the server (over HTTPS in a live installation); the server checks who is calling, applies the rules in one module, and reads or writes the SQL database. A job inside the server runs the reminders every hour.")
fig(A + "fig_web_arch.png", "Figure 1: Architecture of the web edition.", 16)
table([
    ["Browser (public/)", "Pages and screens in HTML, CSS and JavaScript without any framework. Server text is inserted as plain text, never as HTML."],
    ["Server (src/)", "Express routes, login and sessions, input checks, the rules module and the reminder job."],
    ["Database (db/)", "schema.sql creates 9 tables; seed.js loads the sample data for demonstrations."],
    ["Hosting kit (deploy/)", "Dockerfile, docker-compose.yml, nginx configuration, systemd unit and a backup script."],
], [4.0, 12.6], ["Layer", "Content"])

# ------------------------------------------------------------- 5
H("5  Database design")
P("SQLite was chosen because the whole library is one file that is easy to back up and needs no separate database server. All SQL uses prepared statements. Table 2 lists the tables.")
table([
    ["users", "Students and librarians: login id (Reg. No or username), role, name, contacts, password hash"],
    ["sessions", "Hashed session tokens with an expiry time (8 hours)"],
    ["books", "One row per book: code, title, author, subject, cost, status (available, borrowed, lost), hidden"],
    ["loans", "Who borrowed which book, borrowed date, due date, closing date and status (active, returned, lost)"],
    ["reminders", "One row per reminder sent (loan, kind 3, 2, 1 or late, date); a unique key prevents duplicates"],
    ["messages", "Every message shown to a student or a librarian"],
    ["debts", "Fines and lost-book costs with reason, amount, date and payment date"],
    ["donations", "Donated books waiting for approval, approved or rejected"],
    ["ebooks, settings", "Free e-books; settings such as the demo date offset"],
], [3.4, 13.2], ["Table", "Purpose"])
P("Table 2: Tables of the database.", italic=True, size=9.5, after=8)
P("Rules are also protected inside the database: status values are limited with CHECK constraints, costs cannot be negative, a debt must be greater than zero, and foreign keys are switched on so that a loan cannot point to a book or student that does not exist.")

# ------------------------------------------------------------- 6
H("6  Backend: rules, API and security")
H("6.1  The rules module", 12)
P("All library rules live in one file, rules.js. Borrowing, returning, reporting a lost book and sending reminders run inside database transactions, so a book cannot be borrowed by two students at once and a half-finished action is not saved. The reminder job works like this:")
for t in ["For every active loan, compute days left = due date minus today.",
          "If days left is 3, 2 or 1 and no reminder of that kind exists for the loan, add a message and a reminder record.",
          "If days left is below 0 and no late warning was recorded today, add a late warning that states the fine so far (late days x RWF 500).",
          "Running the job twice on the same day sends nothing new."]:
    B(t)
H("6.2  The API", 12)
table([
    ["POST /api/login, /logout", "All", "Sign in and out (HttpOnly cookie)"],
    ["GET /api/books", "Everyone", "Search, filter and sort the catalogue; hidden books only for librarians"],
    ["GET /api/ebooks, POST /api/donations", "Everyone", "Read e-books; suggest a donation (checked)"],
    ["POST /api/loans", "Student", "Borrow a book (14-day due date, 3-book limit)"],
    ["GET /api/my/loans, /debts, /messages", "Student", "Own books, own payments, own messages"],
    ["POST /api/my/loans/:id/lost", "Student", "Report own book lost"],
    ["/api/admin/loans, /lost, /students", "Librarian", "Loans, lost books, students; return, lost and payment actions; register student; reset password"],
    ["/api/admin/donations, /books", "Librarian", "Approve or reject donations; add, hide or remove books"],
    ["/api/admin/stats, /messages, /reminders/run", "Librarian", "Analysis numbers, all messages, send reminders now"],
    ["POST /api/admin/demo/next-day", "Librarian (demo only)", "Move the date forward one day"],
], [5.6, 2.8, 8.2], ["Endpoint", "Who", "Purpose"])
H("6.3  Security measures", 12)
table([
    ["Passwords", "Hashed with scrypt and a random salt; never stored or shown in clear text"],
    ["Sessions", "Random 256-bit token in an HttpOnly, SameSite=Strict cookie; only a hash of it is stored; 8-hour expiry"],
    ["Brute force", "10 failed logins per 15 minutes per user and address, then blocked"],
    ["SQL injection", "Prepared statements only; a test sends a DROP TABLE text and checks that the table is untouched"],
    ["Cross-site scripting", "The frontend uses text insertion only; a test donated a title containing HTML tags and the page showed it as plain text; a strict Content-Security-Policy is set"],
    ["Access control", "Every route checks the role; a student cannot read another student's loans or report another student's book lost"],
    ["Input checks", "Regular expressions for Reg. No (9 digits), phone (07[2389]xxxxxxx), e-mail; years, costs and subjects validated"],
], [3.6, 13.0], ["Area", "What is done"])
P("These measures follow common good practice but have not been reviewed by an independent security expert. Such a review is advised before the system holds real student data.", italic=True, size=10)

# ------------------------------------------------------------- 7
H("7  Frontend: what users see")
P("The screens follow the structure of Volume One so that users of the Python edition find the same tabs. Students have six tabs (Library books, My books, What I pay, Messages, E-books, Donate); librarians have seven (Books, Loans, Students, Donations, Lost reports, Messages, Analysis); guests have three (Books, E-books, Donate).")
fig(W + "login.png", "Figure 2: Login page with Student, Librarian and Guest choices.", 12.5)
fig(W + "student_books.png", "Figure 3: Student view of the library books with the reminder banner and Borrow buttons.", 15)
fig(W + "student_mybooks.png", "Figure 4: My books, with days left and the Report lost button.", 15)
fig(W + "student_pay.png", "Figure 5: What I pay: total, recorded debts and fines still running.", 15)
fig(W + "lib_loans.png", "Figure 6: Librarian view of loans; late loans are shown in red.", 15)
fig(W + "lib_students.png", "Figure 7: Librarian view of students, what each holds and owes.", 15)
fig(W + "lib_analysis.png", "Figure 8: Analysis tab with library numbers and four charts.", 14)
fig(W + "phone.png", "Figure 9: The same portal on a phone-sized screen.", 6.5)

# ------------------------------------------------------------- 8
H("8  Testing and measured results")
H("8.1  Automatic tests", 12)
P("Running npm test gives 17 tests, all passing. 14 test the rules and the data directly with an in-memory database filled with the sample data (Appendix B). 3 start the real server and call the API like a browser: they check sign-in, the refusal of actions the role may not do, borrowing and returning with fines, a full demo of 11 days that produces the reminder for 3 days left, input refusal, and the SQL-injection text.")
H("8.2  Walk-through in a real browser", 12)
P("A browser script (Chromium) signed in as a student and as a librarian and checked these points: a wrong password is refused with a message; the reminder banner appears for a book due in 2 days; a book is borrowed with a due date 14 days ahead; the e-book reader works; a donation with HTML tags in its title is shown as plain text; the Next day button was pressed 11 times and late loans turned red; a donation was approved; the Students, Messages and Analysis tabs showed their tables and charts; a phone-sized screen was checked. The only browser console message was the expected 401 answer to the wrong password. This script is a one-time check and is not part of the delivered test suite.")
H("8.3  Speed", 12)
P("The same kind of test was run on both editions: 1,000 active loans, all due in 3 days, and then the reminder job run twice. Figures are from one machine, in memory databases, and are only for comparison between the editions.")
table([
    ["First run of the reminder job (1,000 messages)", "2.5 ms", "about 160 ms"],
    ["Second run the same day (no new messages)", "1.3 ms", "about 8 ms"],
    ["Search for a word", "2.6 ms", "about 7 ms"],
    ["Sort by title", "2.0 ms", "about 55 ms"],
    ["Statistics for the dashboard", "21.3 ms", "about 10 ms"],
], [8.2, 4.2, 4.2], ["Operation", "Python edition", "Web edition"])
P("Table 3: Timing on 1,000 loans. The web edition does more work in the first run because it writes 1,000 messages and 1,000 reminder records to the database. Even so it is far below the time of a human click, and the job runs only once per hour. The sort figure is higher because the web query joins books with loans; for a library of a few thousand books this was not a problem in our tests, but it has not been measured on a live server with many users.", italic=True, size=9.5, after=8)

# ------------------------------------------------------------- 9
H("9  Deployment and operation")
P("The folder contains a ready kit: a Dockerfile and docker-compose.yml (the database is kept in a volume), an nginx configuration with HTTPS, a systemd unit for installation without Docker, and a nightly backup script. The step-by-step guide is in DEPLOY.md. For a live installation: no sample data, a real librarian account created with the create-librarian command, demo mode off, HTTPS on, backups copied to another place, and the sample passwords never used.")
P("Status of the kit: the server was tested to start in production mode with an empty database, to accept the created librarian login and to send its security headers. The Docker files could not be built where this volume was prepared, and the SMS sending to Africa's Talking has not been run against a real account. Both must be tried once on the real server before the first customer.", bold=False)

# ------------------------------------------------------------- 10
H("10  Limits and risks")
table([
    ["One copy per book code", "A title with five copies must be entered five times. A copies column is the next change to the database."],
    ["SQLite", "Good for one library. For a service to many libraries at once, move to PostgreSQL."],
    ["Password reset", "Only by the librarian at the desk; there is no e-mail reset yet."],
    ["SMS", "Written, not tested with a provider; each message costs money."],
    ["Security review", "None by an outside expert yet."],
    ["Payments", "A librarian records a payment made at the desk; there is no mobile-money link."],
    ["Language", "English only. Kinyarwanda screens would help many users."],
    ["Test depth", "No automatic tests of the screens yet."],
], [4.2, 12.4], ["Limit", "Detail and next step"])

# ------------------------------------------------------------- 11
H("11  Ownership, selling the system and next steps")
H("11.1  Ownership", 12)
P("The owner and author of this web edition is Niyonkuru Donatien. Volume One was a group submission by Group 10, and the project began as a university assignment. Before the system is sold, the owner should agree in writing with UR-CST, and with the Group 10 members who worked on Volume One, who may use and sell the system. This section is a reminder and not legal advice.")
H("11.2  A path to a first customer", 12)
for t in ["Pilot: install it at the UR-CST library for one semester at no charge, and collect a written reference and a list of problems.",
          "Fix the pilot findings and finish the live-server tests: Docker build, HTTPS, backups, one real SMS.",
          "Prepare a simple offer, for example a set-up fee plus a yearly support fee per school. The prices have not been decided and should be set after the pilot, when the real work is known.",
          "Write a short privacy notice. The system keeps students' names, phone numbers and e-mails; Rwanda's personal data protection law applies, so get proper advice."]:
    B(t)
H("11.3  Next versions", 12)
table([
    ["2.1", "Copies per title; password reset by e-mail; Kinyarwanda screens; screen tests"],
    ["2.2", "Mobile-money payment of fines; export of lists to Excel and PDF; printed receipts"],
    ["2.3", "PostgreSQL for many libraries; one administrator view across schools; mobile app using the same API"],
], [1.8, 14.8], ["Version", "Planned content"])

# ------------------------------------------------------------- appendices
H("Appendix A  Running the system")
mono("""cd ur_cst_library_web
npm install
SEED_ON_EMPTY=true DEMO_MODE=true npm start
# open http://localhost:3000
npm test""")
P("Sample logins (demonstration only): students 222001001, 222001002, 222001003 with password student2026; librarian: librarian with password library2026. In demo mode the librarian presses Next day (demo) 11 times to reach the first reminder, then late warnings and RWF 500 per day.")

H("Appendix B  List of automatic tests")
table([[str(i+1), t] for i, t in enumerate([
    "Due date is exactly 14 days after lending; the book leaves the shelf",
    "A fourth book is refused",
    "A borrowed or hidden book cannot be borrowed",
    "Hidden books are not in the student catalogue but are for librarians",
    "Search, sort and status filter",
    "Reminders on 3, 2 and 1 days left, then daily late warnings, no duplicates",
    "3 late days = RWF 1,500, added to debts when returned",
    "A book that is not late has no fine",
    "Lost book: cost goes to debts and librarians are told",
    "A student cannot report another student's loan lost",
    "Payment clears recorded debts",
    "An approved donation joins the shelf",
    "Regular expression checks (Reg. No, phone, year, cost)",
    "The dashboard counts 15 titles",
    "API: login, permissions, borrowing, librarian actions, demo clock",
    "API: demo button off when demo mode is off; bad input refused; student registration",
    "API: SQL injection text is only text; session ends at logout"])], [1.2, 15.4], ["No.", "Test"])

H("Appendix C  Files of the project")
table([
    ["db/schema.sql, db/seed.js, db/seed-data.json", "Tables and sample data"],
    ["src/app.js, auth.js, rules.js, stats.js, validate.js", "Routes, login, rules, statistics, input checks"],
    ["src/server.js, config.js, db.js, dates.js, notify.js", "Start-up, settings, database, dates, SMS"],
    ["public/index.html, styles.css, app.js", "The website"],
    ["test/*.test.js", "Automatic tests"],
    ["Dockerfile, docker-compose.yml, deploy/, DEPLOY.md, README.md", "Hosting kit and guides"],
], [8.0, 8.6], ["File", "Content"])

d.save("/home/claude/UR-CST_Library_Portal_Volume2_Web_Edition.docx"); print("saved")
