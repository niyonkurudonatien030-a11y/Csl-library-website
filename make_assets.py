import sys, os, json
sys.path.insert(0, "/home/claude/ur_cst_library")
from tkinter import messagebox
for n in ("showinfo","showwarning","showerror"):
    setattr(messagebox, n, lambda *a, **k: None)
messagebox.askyesno = lambda *a, **k: True
from PIL import ImageGrab
import library_gui as G, library_logic as lg, books_data as bd, students_data as sd, library_analysis as an
OUT="/home/claude/report_assets/"
app = G.LibraryApp(); app.geometry("1120x700+0+0"); app.update()
def snap(name):
    app.update_idletasks(); app.update()
    x,y,w,h = app.winfo_rootx(), app.winfo_rooty(), app.winfo_width(), app.winfo_height()
    ImageGrab.grab(bbox=(x,y,x+w,y+h), xdisplay=os.environ["DISPLAY"]).save(OUT+name+".png")
def login(role, secret=""):
    app.show_login(); app.update(); app.role.set(role); app.role_changed(); app.secret.set(secret)
    app.login(); app.update()
def tab(name):
    for i,t in enumerate(app.tabs):
        if app.notebook.tab(i,"text")==name: app.notebook.select(i); return t
app.update(); snap("shot_login")
login("Student","222001001"); snap("shot_student_books")
tab("My books"); snap("shot_student_mybooks")
tab("Messages"); snap("shot_student_messages")
login("Student","222001002"); tab("What I pay"); snap("shot_student_pay")
login("Librarian","2026"); tab("Loans"); snap("shot_lib_loans")
tab("Students"); snap("shot_lib_students")
tab("Analysis"); app.update(); snap("shot_lib_analysis")
app.destroy()
an.save_dashboard(OUT+"fig_dashboard.png")
# ---- reminder demo table (3-day rule) with the clock
import importlib, books_data, students_data
for m in (books_data, students_data): importlib.reload(m)
lg._day_offset = 0
lg.borrow_book("222001003","MTH-101")
loan = [l for l in lg.student_loans("222001003")][0]
rows=[]
for day in range(0,17):
    if day: lg.advance_days(1)
    b=len(sd.messages); lg.send_reminders()
    new=sd.messages[b:]
    mine=[m for m in new if m["reg_no"]=="222001003"]
    rows.append((day, lg.date_text(lg.today()), lg.days_left(loan), lg.fine_for(loan), mine[0]["text"][:0]+("Reminder" if mine and lg.days_left(loan)>=0 else "LATE warning" if mine else "-")))
json.dump(rows, open(OUT+"reminder_table.json","w"))
print(rows)
