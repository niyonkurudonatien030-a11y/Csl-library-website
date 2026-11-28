import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Polygon
OUT="/home/claude/report_assets/"
NAVY="#102a43"; BLUE="#176b87"; TEAL="#2a9d8f"; AMB="#e9a23b"; RED="#b42318"; INK="#243447"
def box(ax,x,y,w,h,text,fc="#e3edf4",ec=NAVY,fs=9,bold=False):
    ax.add_patch(FancyBboxPatch((x,y),w,h,boxstyle="round,pad=0.02,rounding_size=0.08",fc=fc,ec=ec,lw=1.4))
    ax.text(x+w/2,y+h/2,text,ha="center",va="center",fontsize=fs,color=INK,fontweight="bold" if bold else "normal",linespacing=1.35)
def arrow(ax,x1,y1,x2,y2,text=None,both=False,color=NAVY,tx=0,ty=0.08):
    ax.add_patch(FancyArrowPatch((x1,y1),(x2,y2),arrowstyle="<|-|>" if both else "-|>",mutation_scale=12,color=color,lw=1.3))
    if text: ax.text((x1+x2)/2+tx,(y1+y2)/2+ty,text,fontsize=8,color=INK,ha="center")
# ---------- A architecture
fig,ax=plt.subplots(figsize=(9,6.2)); ax.set_xlim(0,10); ax.set_ylim(0,7); ax.axis("off")
for i,(t,sub) in enumerate([("STUDENT","browse, borrow, return,\nreport lost, see payments"),("LIBRARIAN","manage books, loans,\npayments, donations, analysis"),("GUEST","see available books,\nread e-books, donate")]):
    box(ax,0.4+i*3.2,5.7,2.8,1.05,t+"\n"+sub,fc="#dbeaf3",fs=8.5)
    arrow(ax,1.8+i*3.2,5.7,1.8+i*3.2,5.05,both=True)
box(ax,0.4,4.0,9.2,1.0,"library_gui.py  -  graphical user interface (tkinter)\nlogin  |  tabs  |  tables  |  forms  |  pop-up reminders  |  hourly timer",fc="#fff1cc",fs=9,bold=True)
arrow(ax,2.6,4.0,2.6,3.35,both=True); arrow(ax,7.4,4.0,7.4,3.35,both=True)
box(ax,0.4,2.25,5.0,1.05,"library_logic.py  -  rules\n14-day loan | RWF 500 fine | reminders 3-2-1 days\nlost books | validation (re) | search & sort (lambda)",fc="#fde7e2",fs=8.5)
box(ax,5.7,2.25,3.9,1.05,"library_analysis.py\nNumPy statistics + Matplotlib charts",fc="#e1f3ee",fs=8.5)
arrow(ax,5.4,2.77,5.7,2.77,both=True)
arrow(ax,2.2,2.25,2.2,1.55,both=True); arrow(ax,4.6,2.25,4.6,1.55,both=True); arrow(ax,7.6,2.25,6.9,1.55,both=True)
for i,(t,s) in enumerate([("books_data.py","available, borrowed,\nlost, donated, e-books"),("students_data.py","students, debts ledger,\nmessage log"),("librarians_data.py","librarians, PIN,\nlost-book alerts")]):
    box(ax,0.4+i*3.2,0.4,2.8,1.1,t+"\n"+s,fc="#e6f4ea",fs=8.5)
ax.text(5,0.08,"import books_data, students_data, librarians_data",ha="center",fontsize=8,style="italic",color=INK)
fig.savefig(OUT+"fig_architecture.png",dpi=170,bbox_inches="tight",facecolor="white"); plt.close(fig)
# ---------- B flowchart reminder job
fig,ax=plt.subplots(figsize=(8.2,7.4)); ax.set_xlim(0,10.6); ax.set_ylim(0,10.4); ax.axis("off")
def dia(x,y,w,h,text):
    ax.add_patch(Polygon([(x,y+h/2),(x+w/2,y+h),(x+w,y+h/2),(x+w/2,y)],closed=True,fc="#fff1cc",ec=NAVY,lw=1.4))
    ax.text(x+w/2,y+h/2,text,ha="center",va="center",fontsize=8.5,color=INK)
box(ax,3.2,9.5,3.6,0.7,"START  (program start / every hour /\nafter 'Next day')",fc="#dbeaf3",fs=8)
arrow(ax,5,9.5,5,8.95)
box(ax,3.2,8.2,3.6,0.7,"Take the next borrowed book (loan)",fs=8.5)
arrow(ax,5,8.2,5,7.65)
box(ax,3.2,6.9,3.6,0.7,"left = due date - today (days)",fs=8.5)
arrow(ax,5,6.9,5,6.35)
dia(2.9,5.2,4.2,1.15,"left is 3, 2 or 1\nand not yet messaged?")
arrow(ax,7.1,5.78,8.1,5.78,"yes",ty=0.12)
box(ax,8.1,5.3,1.8,0.95,"send reminder SMS,\nremember this\nday (3/2/1)",fc="#e1f3ee",fs=7.5)
arrow(ax,5,5.2,5,4.65,"no",tx=0.3,ty=0)
dia(2.9,3.5,4.2,1.15,"left < 0 (late) and not\nwarned today?")
arrow(ax,7.1,4.08,8.1,4.08,"yes",ty=0.12)
box(ax,8.1,3.6,1.8,0.95,"send LATE SMS\nwith fine =\nlate days x 500",fc="#fde7e2",fs=7.5)
arrow(ax,5,3.5,5,2.95,"no",tx=0.3,ty=0)
box(ax,3.2,2.2,3.6,0.75,"done with this loan",fs=8.5)
ax.plot([9.9,10.3],[5.78,5.78],color=NAVY,lw=1.3); ax.plot([9.9,10.3],[4.08,4.08],color=NAVY,lw=1.3)
ax.plot([10.3,10.3],[5.78,2.57],color=NAVY,lw=1.3); arrow(ax,10.3,2.57,6.8,2.57)
arrow(ax,5,2.2,5,1.55)
dia(2.9,0.4,4.2,1.15,"more loans?")
arrow(ax,2.9,0.98,1.2,0.98,"yes",ty=0.12); ax.plot([1.2,1.2],[0.98,8.55],color=NAVY,lw=1.3); arrow(ax,1.2,8.55,3.2,8.55)
ax.text(5,0.05,"no  ->  END (messages are stored in the message log)",ha="center",fontsize=8,color=INK)
fig.savefig(OUT+"fig_flowchart.png",dpi=170,bbox_inches="tight",facecolor="white"); plt.close(fig)
# ---------- C book life cycle
fig,ax=plt.subplots(figsize=(9,3.8)); ax.set_xlim(0,10.6); ax.set_ylim(-0.3,4.2); ax.axis("off")
box(ax,0.2,1.7,1.9,0.8,"DONATED\n(waiting)",fc="#eceff3",fs=9)
box(ax,3.3,1.7,1.9,0.8,"AVAILABLE",fc="#d7f0ec",ec=TEAL,fs=9,bold=True)
box(ax,6.4,1.7,1.9,0.8,"BORROWED",fc="#fbe9c8",ec=AMB,fs=9,bold=True)
box(ax,6.4,0.0,1.9,0.8,"LOST",fc="#f7d9d5",ec=RED,fs=9,bold=True)
arrow(ax,2.1,2.1,3.3,2.1,"librarian\napproves",ty=0.12)
arrow(ax,5.2,2.3,6.4,2.3,"student borrows\n(due in 14 days)",ty=0.18)
arrow(ax,6.4,1.9,5.2,1.9,"return (fine if late)",ty=-0.4)
arrow(ax,7.35,1.7,7.35,0.8,"report lost: cost\n+ fine to debts",tx=1.15,ty=0)
arrow(ax,4.25,2.5,4.25,3.35); ax.text(4.25,3.5,"hidden / shown by librarian (librarian-only view)",ha="center",fontsize=8,color=INK)
fig.savefig(OUT+"fig_lifecycle.png",dpi=170,bbox_inches="tight",facecolor="white"); plt.close(fig)
