import sys, time, json
sys.path.insert(0,"/home/claude/ur_cst_library")
import books_data as bd, students_data as sd, library_logic as lg, library_analysis as an
from datetime import timedelta
import numpy as np
N=1000
# 1000 students, 1000 loans at different due dates
for i in range(N):
    reg=f"3{i:08d}"
    sd.students[reg]=sd.make_student(reg,f"Student {i}","s@example.com","0788000000",20,"Year 1","ETE")
    book=bd.make_book(f"TST-{101+i}",f"Test book {i}","Author","Pub",2020,1,"978",
                      "Other",10000+i,"")
    bd.borrowed_books.append({"book":book,"reg_no":reg,"borrow_date":lg.today(),
        "due_date":lg.today()+timedelta(days=(i%20)-3),"renewals":0,"reminders_sent":[],"overdue_notified_on":None})
t=time.perf_counter(); n=lg.send_reminders(); t1=(time.perf_counter()-t)*1000
t=time.perf_counter(); lg.send_reminders(); t2=(time.perf_counter()-t)*1000
t=time.perf_counter(); rows=lg.catalogue_rows(sort_by="Title A-Z"); t3=(time.perf_counter()-t)*1000
t=time.perf_counter(); rows=lg.catalogue_rows(keyword="test book 99"); t4=(time.perf_counter()-t)*1000
t=time.perf_counter(); an.statistics(); t5=(time.perf_counter()-t)*1000
res=dict(loans=N,messages=n,t_first=round(t1,1),t_second=round(t2,1),t_sort=round(t3,1),t_search=round(t4,1),t_stats=round(t5,1))
print(res); json.dump(res,open("/home/claude/report_assets/perf.json","w"))
