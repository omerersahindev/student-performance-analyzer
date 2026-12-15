import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import date
import pandas as pd
import numpy as np
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

ROOT = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(ROOT, "data")
REPORTS = os.path.join(ROOT, "reports")
FILES = {
    "students": os.path.join(DATA, "students.xlsx"),
    "courses": os.path.join(DATA, "courses.xlsx"),
    "attendance": os.path.join(DATA, "attendance.xlsx"),
    "exams": os.path.join(DATA, "exams.xlsx"),
}
STUDENT_COLS = ["Student ID", "Name", "Course", "Midterm", "Final", "Final Grade", "Letter Grade", "Status"]
COURSE_COLS = ["Course Code", "Course Name", "Instructor", "Credits"]
ATT_COLS = ["Date", "Student ID", "Student Name", "Course", "Status", "Hours"]
TOTAL_COURSE_HOURS = 14 * 3  # 14 weeks x 3 course hours per week
ABSENCE_LIMIT = 13  # 13th missed hour exceeds the 30% allowance (12.6 hours)
EXAM_COLS = ["Exam ID", "Course", "Exam Type", "Exam Date", "Start Time", "Room", "Notes"]

def letter_grade(x):
    for cutoff, grade in [(90,"AA"),(85,"BA"),(80,"BB"),(75,"CB"),(70,"CC"),(65,"DC"),(60,"DD"),(50,"FD")]:
        if x >= cutoff: return grade
    return "FF"

def calculate_students(df):
    df = df.copy()
    for c in ["Student ID", "Name", "Course", "Midterm", "Final"]:
        if c not in df: df[c] = ""
    df["Student ID"] = df["Student ID"].astype(str).str.strip()
    df["Name"] = df["Name"].astype(str).str.strip()
    df["Course"] = df["Course"].astype(str).str.strip()
    df["Midterm"] = pd.to_numeric(df["Midterm"], errors="coerce")
    df["Final"] = pd.to_numeric(df["Final"], errors="coerce")
    df = df.replace({"": np.nan, "nan": np.nan}).dropna(subset=["Student ID","Name","Course","Midterm","Final"])
    df = df[df["Midterm"].between(0,100) & df["Final"].between(0,100)]
    df["Final Grade"] = (df["Midterm"]*.4 + df["Final"]*.6).round(1)
    df["Letter Grade"] = df["Final Grade"].apply(letter_grade)
    df["Status"] = np.where(df["Final Grade"] >= 50, "Passed", "Failed")
    return df[STUDENT_COLS].reset_index(drop=True)

def read_excel(key, columns):
    path = FILES[key]
    if os.path.exists(path):
        try:
            df = pd.read_excel(path)
            for c in columns:
                if c not in df: df[c] = ""
            return df[columns].fillna("")
        except Exception:
            pass
    return pd.DataFrame(columns=columns)

def write_excel(key, df):
    os.makedirs(DATA, exist_ok=True)
    df.to_excel(FILES[key], index=False)

def initialize():
    os.makedirs(DATA, exist_ok=True)
    os.makedirs(REPORTS, exist_ok=True)
    if not os.path.exists(FILES["students"]):
        s = pd.DataFrame([
            ["1001","Ali Yilmaz","Mathematics",70,80],["1002","Ayse Demir","Programming",90,95],
            ["1003","Mehmet Kaya","Physics",45,60],["1004","Zeynep Acar","Mathematics",85,90],
            ["1005","Can Arslan","Programming",55,50],["1006","Elif Sari","Physics",78,88],
            ["1007","Deniz Kurt","Database",92,84],["1008","Ece Yildiz","Database",40,45],
            ["1009","Mert Demir","Programming",76,69],["1010","Selin Can","Mathematics",63,72]
        ], columns=["Student ID","Name","Course","Midterm","Final"])
        write_excel("students", calculate_students(s))
    if not os.path.exists(FILES["courses"]):
        write_excel("courses", pd.DataFrame([
            ["MTH101","Mathematics","Dr. A. Demir",5],
            ["CSE101","Programming","Dr. B. Kaya",6],
            ["PHY101","Physics","Dr. S. Yilmaz",4],
            ["DBS201","Database","Dr. E. Acar",5],
        ], columns=COURSE_COLS))
    if not os.path.exists(FILES["attendance"]):
        write_excel("attendance", pd.DataFrame(columns=ATT_COLS))
    if not os.path.exists(FILES["exams"]):
        write_excel("exams", pd.DataFrame(columns=EXAM_COLS))

class App:
    NAVY="#17233D"; NAVY2="#243653"; PURPLE="#7167E8"; BG="#F3F5FA"
    TEXT="#202B42"; MUTED="#7B879B"; WHITE="#FFFFFF"; BORDER="#E4E8F0"
    GREEN="#22977F"; RED="#D96C6C"; ORANGE="#E5A13A"

    def __init__(self, root):
        self.root=root
        root.title("Student Performance Analyzer | Academic Management Suite")
        root.geometry("1370x850"); root.minsize(1120,720); root.configure(bg=self.BG)
        initialize()
        self.students=calculate_students(read_excel("students",STUDENT_COLS))
        self.courses=read_excel("courses",COURSE_COLS)
        self.attendance=read_excel("attendance",ATT_COLS)
        self.exams=read_excel("exams",EXAM_COLS)
        self.page="Dashboard"
        self.style()
        self.shell()
        self.dashboard()

    def style(self):
        st=ttk.Style(); st.theme_use("clam")
        st.configure("Treeview",background="white",foreground=self.TEXT,fieldbackground="white",
                     rowheight=32,font=("Segoe UI",9),borderwidth=0)
        st.configure("Treeview.Heading",background="#E9EDF5",foreground="#34415A",
                     font=("Segoe UI",9,"bold"),padding=8,relief="flat")
        st.map("Treeview",background=[("selected","#E5E7FF")],foreground=[("selected",self.TEXT)])
        st.configure("TEntry",padding=7); st.configure("TCombobox",padding=7)

    def shell(self):
        self.side=tk.Frame(self.root,bg=self.NAVY,width=232); self.side.pack(side="left",fill="y"); self.side.pack_propagate(False)
        tk.Label(self.side,text="✦  STUDENT\n    ANALYZER",bg=self.NAVY,fg="white",
                 font=("Segoe UI",18,"bold"),justify="left").pack(anchor="w",padx=22,pady=(26,4))
        tk.Label(self.side,text="ACADEMIC MANAGEMENT SUITE",bg=self.NAVY,fg="#9EABC4",
                 font=("Segoe UI",8,"bold")).pack(anchor="w",padx=24,pady=(0,28))
        nav=[("▦","Dashboard",self.dashboard),("♙","Students",self.students_page),
             ("▤","Courses",self.courses_page),("◷","Attendance",self.attendance_page),
             ("▣","Exam Schedule",self.exams_page),("▥","Analytics",self.analytics_page)]
        for ic,label,cmd in nav:
            tk.Button(self.side,text=f"{ic}   {label}",command=cmd,anchor="w",bg=self.NAVY2,fg="white",
                      activebackground=self.PURPLE,activeforeground="white",relief="flat",bd=0,
                      font=("Segoe UI",10,"bold"),padx=17,pady=12,cursor="hand2").pack(fill="x",padx=12,pady=4)
        tk.Label(self.side,text="DATA TOOLS",bg=self.NAVY,fg="#8998B5",
                 font=("Segoe UI",8,"bold")).pack(anchor="w",padx=23,pady=(28,7))
        self.side_btn("⇧   Import Students",self.import_students)
        self.side_btn("⇩   Export Students",self.export_students)
        self.side_btn("▧   Full Excel Report",self.full_report)
        tk.Frame(self.side,bg="#3B4A67",height=1).pack(fill="x",padx=20,pady=(24,12))
        tk.Label(self.side,text="MIDTERM 40%  •  FINAL 60%\nPASSING GRADE: 50",
                 bg=self.NAVY,fg="#AAB6CC",font=("Segoe UI",8,"bold"),justify="left").pack(side="bottom",anchor="w",padx=23,pady=22)
        self.main=tk.Frame(self.root,bg=self.BG); self.main.pack(side="right",fill="both",expand=True)
        head=tk.Frame(self.main,bg="white",height=72); head.pack(fill="x"); head.pack_propagate(False)
        self.title=tk.Label(head,text="Dashboard",bg="white",fg=self.TEXT,font=("Segoe UI",19,"bold"))
        self.title.pack(side="left",padx=28)
        tk.Label(head,text="ACADEMIC INSIGHTS  /  MANAGEMENT",bg="white",fg="#8B95A8",
                 font=("Segoe UI",8,"bold")).pack(side="right",padx=28)
        self.body=tk.Frame(self.main,bg=self.BG); self.body.pack(fill="both",expand=True,padx=26,pady=22)

    def side_btn(self,text,cmd):
        tk.Button(self.side,text=text,command=cmd,anchor="w",bg=self.NAVY,fg="#D8E0F0",
                  activebackground=self.NAVY2,relief="flat",font=("Segoe UI",9),padx=17,pady=9).pack(fill="x",padx=12)

    def clear(self,title):
        for w in self.body.winfo_children(): w.destroy()
        self.title.config(text=title); self.page=title
        self.students=calculate_students(read_excel("students",STUDENT_COLS))
        self.courses=read_excel("courses",COURSE_COLS)
        self.attendance=read_excel("attendance",ATT_COLS)
        self.exams=read_excel("exams",EXAM_COLS)

    def card(self,parent,label,value,sub,color):
        f=tk.Frame(parent,bg="white",highlightbackground=self.BORDER,highlightthickness=1)
        tk.Frame(f,bg=color,width=5).pack(side="left",fill="y")
        b=tk.Frame(f,bg="white"); b.pack(side="left",fill="both",expand=True,padx=14,pady=12)
        tk.Label(b,text=label.upper(),bg="white",fg=self.MUTED,font=("Segoe UI",8,"bold")).pack(anchor="w")
        tk.Label(b,text=value,bg="white",fg=self.TEXT,font=("Segoe UI",22,"bold")).pack(anchor="w",pady=2)
        tk.Label(b,text=sub,bg="white",fg="#929BAD",font=("Segoe UI",8)).pack(anchor="w")
        return f

    def button(self,parent,text,cmd,primary=False):
        return tk.Button(parent,text=text,command=cmd,bg=self.PURPLE if primary else "#E8ECF5",
                         fg="white" if primary else self.TEXT,activebackground="#5B52CF",
                         activeforeground="white",relief="flat",font=("Segoe UI",9,"bold"),
                         padx=13,pady=9,cursor="hand2")

    def tree(self,parent,cols,widths=None,height=12):
        wrap=tk.Frame(parent,bg="white",highlightbackground=self.BORDER,highlightthickness=1)
        tv=ttk.Treeview(wrap,columns=cols,show="headings",height=height)
        for i,c in enumerate(cols):
            tv.heading(c,text=c); tv.column(c,width=(widths[i] if widths else 130),anchor="center")
        sy=ttk.Scrollbar(wrap,orient="vertical",command=tv.yview); tv.configure(yscrollcommand=sy.set)
        tv.pack(side="left",fill="both",expand=True,padx=7,pady=7); sy.pack(side="right",fill="y",pady=7)
        return wrap,tv

    def dashboard(self):
        self.clear("Dashboard"); d=self.students; total=len(d)
        avg=f"{d['Final Grade'].mean():.1f}" if total else "0.0"
        rate=f"{(d['Status']=='Passed').mean()*100:.0f}%" if total else "0%"
        cards=tk.Frame(self.body,bg=self.BG); cards.pack(fill="x")
        vals=[("Student Records",str(total),"Across all courses",self.PURPLE),
              ("Class Average",avg,"Weighted final grade",self.GREEN),
              ("Pass Rate",rate,"Overall academic success",self.ORANGE),
              ("Active Courses",str(len(self.courses)),"Courses in catalog","#4D83D8")]
        for i,v in enumerate(vals):
            self.card(cards,*v).grid(row=0,column=i,sticky="nsew",padx=(0 if i==0 else 9,0)); cards.grid_columnconfigure(i,weight=1)
        row=tk.Frame(self.body,bg=self.BG); row.pack(fill="both",expand=True,pady=(18,0))
        left=tk.Frame(row,bg="white",highlightbackground=self.BORDER,highlightthickness=1); left.pack(side="left",fill="both",expand=True,padx=(0,10))
        right=tk.Frame(row,bg="white",width=310,highlightbackground=self.BORDER,highlightthickness=1); right.pack(side="right",fill="y"); right.pack_propagate(False)
        tk.Label(left,text="Academic Performance Overview",bg="white",fg=self.TEXT,font=("Segoe UI",12,"bold")).pack(anchor="w",padx=17,pady=(15,0))
        fig=Figure(figsize=(6.4,3.8),dpi=100,facecolor="white"); ax=fig.add_subplot(111)
        if total:
            bins=[0,50,60,70,80,90,101]; labs=["0-49","50-59","60-69","70-79","80-89","90-100"]
            counts=pd.cut(d["Final Grade"],bins=bins,right=False,labels=labs).value_counts().sort_index()
            ax.bar(labs,counts.values,color=self.PURPLE,width=.62); ax.grid(axis="y",alpha=.18)
            ax.spines[["top","right","left"]].set_visible(False); ax.set_ylabel("Records")
        else: ax.text(.5,.5,"No student records",ha="center")
        fig.tight_layout(); canvas=FigureCanvasTkAgg(fig,master=left); canvas.draw(); canvas.get_tk_widget().pack(fill="both",expand=True,padx=10,pady=5)
        tk.Label(right,text="Quick Actions",bg="white",fg=self.TEXT,font=("Segoe UI",12,"bold")).pack(anchor="w",padx=17,pady=(15,10))
        for label,cmd in [("+ Add Student",self.students_page),("+ Add Course",self.courses_page),("Mark Attendance",self.attendance_page),("Schedule Exam",self.exams_page),("View Analytics",self.analytics_page)]:
            self.button(right,label,cmd,primary=(label=="+ Add Student")).pack(fill="x",padx=16,pady=5)
        tk.Label(right,text="RECENT ACADEMIC SNAPSHOT",bg="white",fg=self.MUTED,font=("Segoe UI",8,"bold")).pack(anchor="w",padx=17,pady=(18,5))
        tk.Label(right,text=f"{len(self.exams)} scheduled exam(s)\n{len(self.attendance)} attendance record(s)",
                 bg="white",fg=self.TEXT,font=("Segoe UI",10),justify="left").pack(anchor="w",padx=17)

    def students_page(self):
        self.clear("Student Management")
        header=tk.Frame(self.body,bg=self.BG)
        header.pack(fill="x",pady=(0,10))
        self.search=tk.StringVar()
        search=ttk.Entry(header,textvariable=self.search,width=32)
        search.pack(side="left",ipady=5)
        search.insert(0,"")
        search.bind("<KeyRelease>",lambda event:self.fill_students())
        self.button(header,"+ Add Student",self.add_student,True).pack(side="right",padx=3)
        self.button(header,"Edit Course Grade",self.edit_student).pack(side="right",padx=3)
        self.button(header,"Delete Student",self.delete_student).pack(side="right",padx=3)

        tk.Label(self.body,text="Students",bg=self.BG,fg=self.TEXT,
                 font=("Segoe UI",12,"bold")).pack(anchor="w",pady=(0,5))
        tk.Label(self.body,text="Select a student to view all courses they are enrolled in.",
                 bg=self.BG,fg=self.MUTED,font=("Segoe UI",9)).pack(anchor="w",pady=(0,7))
        self.wrap,self.tv=self.tree(self.body,["Student ID","Student Name","Courses","Average Grade"],
                                    [150,300,120,160],8)
        self.wrap.pack(fill="x",pady=(0,12))
        self.tv.bind("<<TreeviewSelect>>",self.on_student_selected)

        self.detail_title=tk.Label(self.body,text="Enrolled Courses",bg=self.BG,fg=self.TEXT,
                                   font=("Segoe UI",12,"bold"))
        self.detail_title.pack(anchor="w",pady=(0,5))
        self.detail_subtitle=tk.Label(self.body,text="Choose a student above to see their course list.",
                                      bg=self.BG,fg=self.MUTED,font=("Segoe UI",9))
        self.detail_subtitle.pack(anchor="w",pady=(0,7))
        self.course_wrap,self.course_tv=self.tree(
            self.body,["Course","Midterm","Final","Final Grade","Letter","Academic Status"],
            [260,110,110,130,100,170],10)
        self.course_wrap.pack(fill="both",expand=True)
        self.fill_students()

    def fill_students(self):
        if not hasattr(self,"tv") or not self.tv.winfo_exists(): return
        self.tv.delete(*self.tv.get_children())
        q=self.search.get().lower().strip()
        d=self.students.copy()
        if q:
            d=d[d[["Student ID","Name"]].astype(str).apply(
                lambda col:col.str.lower().str.contains(q,na=False)).any(axis=1)]
        grouped=d.groupby("Student ID",sort=True)
        for sid,g in grouped:
            name=str(g.iloc[0]["Name"])
            avg=float(g["Final Grade"].mean())
            self.tv.insert("","end",values=[sid,name,len(g),f"{avg:.1f}"])

    def on_student_selected(self,event=None):
        if not self.tv.selection(): return
        vals=self.tv.item(self.tv.selection()[0],"values")
        sid=str(vals[0])
        d=self.students[self.students["Student ID"].astype(str)==sid].copy()
        self.course_tv.delete(*self.course_tv.get_children())
        if d.empty: return
        self.detail_title.config(text=f"{d.iloc[0]['Name']}  •  Enrolled Courses")
        self.detail_subtitle.config(text=f"Student ID: {sid}     |     Total courses: {len(d)}")
        for _,r in d.iterrows():
            self.course_tv.insert("","end",values=[
                r["Course"],r["Midterm"],r["Final"],r["Final Grade"],r["Letter Grade"],r["Status"]
            ])

    def selected_student(self):
        if not self.tv.selection():
            messagebox.showwarning("Select student","Select a student from the list first.")
            return None
        vals=self.tv.item(self.tv.selection()[0],"values")
        d=self.students[self.students["Student ID"].astype(str)==str(vals[0])]
        return d.iloc[0] if not d.empty else None

    def student_dialog(self,title,row=None):
        w=tk.Toplevel(self.root); w.title(title); w.geometry("420x590"); w.configure(bg="white"); w.resizable(False,False); w.transient(self.root); w.grab_set()
        tk.Label(w,text=title,bg="white",fg=self.TEXT,font=("Segoe UI",17,"bold")).pack(anchor="w",padx=25,pady=(22,5))
        tk.Label(w,text="Enter student and assessment details.",bg="white",fg=self.MUTED).pack(anchor="w",padx=25,pady=(0,10))
        es={}
        for c in ["Student ID","Name","Course","Midterm","Final"]:
            tk.Label(w,text=c,bg="white",fg="#526078",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=25,pady=(7,2))
            x=ttk.Entry(w,width=42); x.pack(padx=25,ipady=5); es[c]=x
            if row is not None: x.insert(0,str(row[c]))
        out={"ok":False}
        def save():
            try:
                vals=[es[c].get().strip() for c in ["Student ID","Name","Course"]]
                mid=float(es["Midterm"].get()); fin=float(es["Final"].get())
                if not vals[0].isdigit() or not vals[1] or not vals[2]: raise ValueError("Enter a numeric ID, name and course.")
                if not (0<=mid<=100 and 0<=fin<=100): raise ValueError("Grades must be between 0 and 100.")
                out.update(ok=True,vals=vals+[mid,fin]); w.destroy()
            except Exception as ex: messagebox.showerror("Invalid input",str(ex),parent=w)
        self.button(w,"Save Student",save,True).pack(pady=22); self.root.wait_window(w); return out

    def add_student(self):
        r=self.student_dialog("Add Student")
        if r["ok"]:
            vals=r["vals"]
            if ((self.students["Student ID"].astype(str)==vals[0])&(self.students["Course"]==vals[2])).any():
                messagebox.showerror("Duplicate","This student already has a record for this course."); return
            raw=pd.concat([self.students[["Student ID","Name","Course","Midterm","Final"]],pd.DataFrame([vals],columns=["Student ID","Name","Course","Midterm","Final"])],ignore_index=True)
            self.students=calculate_students(raw); write_excel("students",self.students); self.fill_students()

    def edit_student(self):
        if not self.tv.selection():
            messagebox.showwarning("Select student","Select a student first.")
            return
        if not self.course_tv.selection():
            messagebox.showwarning("Select course","Select one of the student's courses in the lower table.")
            return
        sid=str(self.tv.item(self.tv.selection()[0],"values")[0])
        course=str(self.course_tv.item(self.course_tv.selection()[0],"values")[0])
        found=self.students[(self.students["Student ID"].astype(str)==sid)&(self.students["Course"].astype(str)==course)]
        if found.empty:return
        r=found.iloc[0]
        old=(sid,course); result=self.student_dialog("Edit Course Grade",r)
        if result["ok"]:
            vals=result["vals"]; mask=(self.students["Student ID"].astype(str)==old[0])&(self.students["Course"]==old[1])
            raw=self.students[["Student ID","Name","Course","Midterm","Final"]].copy()
            raw.loc[mask]=vals; self.students=calculate_students(raw); write_excel("students",self.students); self.fill_students()

    def delete_student(self):
        r=self.selected_student()
        if r is None:return
        if messagebox.askyesno("Confirm",f"Delete {r['Name']} and all of their course records?"):
            sid=str(r["Student ID"])
            self.students=self.students[self.students["Student ID"].astype(str)!=sid].reset_index(drop=True)
            self.attendance=self.attendance[self.attendance["Student ID"].astype(str)!=sid].reset_index(drop=True)
            write_excel("students",self.students)
            write_excel("attendance",self.attendance)
            self.fill_students()
            self.course_tv.delete(*self.course_tv.get_children())
            self.detail_title.config(text="Enrolled Courses")
            self.detail_subtitle.config(text="Choose a student above to see their course list.")

    def student_profile(self):
        r=self.selected_student()
        if r is None:return
        d=self.students[self.students["Student ID"].astype(str)==str(r["Student ID"])]
        w=tk.Toplevel(self.root); w.title("Student Profile"); w.geometry("620x480"); w.configure(bg=self.BG)
        tk.Label(w,text=r["Name"],bg=self.NAVY,fg="white",font=("Segoe UI",19,"bold"),anchor="w",padx=22,pady=18).pack(fill="x")
        tk.Label(w,text=f"Student ID: {r['Student ID']}   •   Average: {d['Final Grade'].mean():.1f}   •   Courses: {len(d)}",
                 bg=self.BG,fg=self.TEXT,font=("Segoe UI",11)).pack(anchor="w",padx=22,pady=16)
        wrap,tv=self.tree(w,["Course","Midterm","Final","Grade","Letter","Status"],[150,80,80,90,80,90],8); wrap.pack(fill="both",expand=True,padx=18,pady=8)
        for _,x in d.iterrows(): tv.insert("","end",values=[x["Course"],x["Midterm"],x["Final"],x["Final Grade"],x["Letter Grade"],x["Status"]])

    def courses_page(self):
        self.clear("Course Management")
        bar=tk.Frame(self.body,bg=self.BG); bar.pack(fill="x",pady=(0,12))
        tk.Label(bar,text="Manage the course catalog, instructors and credit values.",bg=self.BG,fg=self.MUTED).pack(side="left")
        self.button(bar,"+ Add Course",self.add_course,True).pack(side="right")
        self.button(bar,"Delete Selected",self.delete_course).pack(side="right",padx=5)
        wrap,self.course_tv=self.tree(self.body,COURSE_COLS,[130,260,220,100],14); wrap.pack(fill="both",expand=True)
        for _,r in self.courses.iterrows(): self.course_tv.insert("","end",values=[r[c] for c in COURSE_COLS])

    def add_course(self):
        vals=self.form_dialog("Add Course",[("Course Code",""),("Course Name",""),("Instructor",""),("Credits","")])
        if vals:
            if (self.courses["Course Code"].astype(str)==vals[0]).any(): messagebox.showerror("Duplicate","Course code already exists."); return
            try: credits=int(vals[3]); assert 1<=credits<=10
            except: messagebox.showerror("Invalid","Credits must be an integer from 1 to 10."); return
            self.courses=pd.concat([self.courses,pd.DataFrame([[vals[0],vals[1],vals[2],credits]],columns=COURSE_COLS)],ignore_index=True)
            write_excel("courses",self.courses); self.courses_page()

    def delete_course(self):
        if not self.course_tv.selection(): messagebox.showwarning("Select","Select a course first."); return
        code=self.course_tv.item(self.course_tv.selection()[0],"values")[0]
        if messagebox.askyesno("Confirm",f"Delete course {code}?"):
            self.courses=self.courses[self.courses["Course Code"].astype(str)!=str(code)].reset_index(drop=True)
            write_excel("courses",self.courses); self.courses_page()

    def form_dialog(self,title,fields):
        w=tk.Toplevel(self.root); w.title(title); w.geometry("410x500"); w.configure(bg="white"); w.resizable(False,False); w.transient(self.root); w.grab_set()
        tk.Label(w,text=title,bg="white",fg=self.TEXT,font=("Segoe UI",17,"bold")).pack(anchor="w",padx=24,pady=20)
        entries=[]
        for label,default in fields:
            tk.Label(w,text=label,bg="white",fg=self.MUTED,font=("Segoe UI",9,"bold")).pack(anchor="w",padx=24,pady=(7,2))
            e=ttk.Entry(w,width=42); e.pack(padx=24,ipady=5); e.insert(0,default); entries.append(e)
        out={"v":None}
        def save():
            vals=[e.get().strip() for e in entries]
            if any(not x for x in vals): messagebox.showerror("Missing data","Please complete every field.",parent=w); return
            out["v"]=vals; w.destroy()
        self.button(w,"Save",save,True).pack(pady=24); self.root.wait_window(w); return out["v"]

    def attendance_page(self):
        self.clear("Attendance Management")

        # Student lookup: entering an ID and pressing Enter immediately fills the course table.
        lookup=tk.Frame(self.body,bg="white",highlightbackground=self.BORDER,highlightthickness=1)
        lookup.pack(fill="x",pady=(0,10))
        tk.Label(lookup,text="Student absence report",bg="white",fg=self.TEXT,
                 font=("Segoe UI",12,"bold")).grid(row=0,column=0,sticky="w",padx=15,pady=(12,5))
        self.absence_lookup_id=tk.StringVar()
        search_entry=ttk.Entry(lookup,textvariable=self.absence_lookup_id,width=22)
        search_entry.grid(row=1,column=0,sticky="w",padx=15,pady=(2,12))
        search_entry.bind("<Return>",lambda event:self.show_absence_summary())
        self.button(lookup,"View Student",self.show_absence_summary,True).grid(row=1,column=1,sticky="w",padx=8,pady=(2,12))
        self.absence_name_label=tk.Label(lookup,text="Enter a Student ID to see all registered courses.",
                 bg="white",fg=self.MUTED,font=("Segoe UI",9),anchor="w")
        self.absence_name_label.grid(row=1,column=2,sticky="w",padx=12,pady=(2,12))

        tk.Label(self.body,text="Course-by-course absence summary",bg=self.BG,fg=self.TEXT,
                 font=("Segoe UI",11,"bold")).pack(anchor="w",pady=(0,5))
        swrap,self.abs_tv=self.tree(self.body,["Course","Absent Hours","Total Hours","Absence %","Result"],
                                    [260,130,130,130,220],6)
        swrap.pack(fill="x",pady=(0,12))
        self.show_absence_summary(initial=True)

        # Simple attendance form with fewer visual elements and clear grouping.
        form=tk.Frame(self.body,bg="white",highlightbackground=self.BORDER,highlightthickness=1)
        form.pack(fill="x",pady=(0,10))
        tk.Label(form,text="Add attendance record",bg="white",fg=self.TEXT,
                 font=("Segoe UI",12,"bold")).grid(row=0,column=0,columnspan=5,sticky="w",padx=15,pady=(12,8))
        self.att_id=tk.StringVar()
        self.att_course=tk.StringVar()
        self.att_status=tk.StringVar(value="Absent")
        self.att_date=tk.StringVar(value=str(date.today()))
        self.att_hours=tk.StringVar(value="1")

        labels=["Student ID","Course","Date","Status","Class hours"]
        for i,label in enumerate(labels):
            tk.Label(form,text=label,bg="white",fg=self.MUTED,font=("Segoe UI",8,"bold")).grid(
                row=1,column=i,sticky="w",padx=12,pady=(0,3))
        ttk.Entry(form,textvariable=self.att_id,width=16).grid(row=2,column=0,padx=12,pady=(0,13),sticky="ew")
        ttk.Combobox(form,textvariable=self.att_course,
                     values=sorted(self.courses["Course Name"].astype(str).tolist()),width=20).grid(
                         row=2,column=1,padx=12,pady=(0,13),sticky="ew")
        ttk.Entry(form,textvariable=self.att_date,width=15).grid(row=2,column=2,padx=12,pady=(0,13),sticky="ew")
        ttk.Combobox(form,textvariable=self.att_status,values=["Absent","Present","Excused"],
                     state="readonly",width=12).grid(row=2,column=3,padx=12,pady=(0,13),sticky="ew")
        ttk.Combobox(form,textvariable=self.att_hours,values=["1","2","3"],
                     state="readonly",width=9).grid(row=2,column=4,padx=12,pady=(0,13),sticky="ew")
        self.button(form,"Save Record",self.save_attendance,True).grid(row=2,column=5,padx=15,pady=(0,13))

        tk.Label(self.body,text="Attendance rule: 14 weeks × 3 hours = 42 hours per course. "
                 "12 absence hours are allowed; 13 or more means FAILED DUE TO ABSENCE.",
                 bg=self.BG,fg=self.MUTED,font=("Segoe UI",9),wraplength=1100,justify="left").pack(anchor="w",pady=(0,9))

        summary=tk.Frame(self.body,bg=self.BG); summary.pack(fill="x",pady=(0,9))
        total=len(self.attendance)
        absent_hours=self.absence_hours_total()
        failed_count=len(self.failed_absence_courses())
        self.card(summary,"Attendance Records",str(total),"Saved class records",self.PURPLE).pack(side="left",fill="x",expand=True,padx=(0,8))
        self.card(summary,"Absent Hours",str(absent_hours),"Unexcused hours",self.RED).pack(side="left",fill="x",expand=True,padx=8)
        self.card(summary,"Failed Student-Courses",str(failed_count),"13+ absence hours",self.ORANGE).pack(side="left",fill="x",expand=True,padx=(8,0))

        tk.Label(self.body,text="Recent attendance records",bg=self.BG,fg=self.TEXT,
                 font=("Segoe UI",11,"bold")).pack(anchor="w",pady=(0,5))
        wrap,self.att_tv=self.tree(self.body,ATT_COLS,[120,100,170,170,100,70],5)
        wrap.pack(fill="both",expand=True)
        for _,r in self.attendance.tail(100).iterrows():
            self.att_tv.insert("","end",values=[r.get(c,"") for c in ATT_COLS])

    def absence_hours_total(self):
        if self.attendance.empty: return 0
        df=self.attendance.copy()
        df["Hours"]=pd.to_numeric(df.get("Hours",1),errors="coerce").fillna(1)
        return int(df.loc[df["Status"].astype(str)=="Absent","Hours"].sum())

    def failed_absence_courses(self):
        if self.attendance.empty: return set()
        df=self.attendance.copy()
        df["Hours"]=pd.to_numeric(df.get("Hours",1),errors="coerce").fillna(1)
        absent=df[df["Status"].astype(str)=="Absent"].groupby(["Student ID","Course"])["Hours"].sum()
        return set((str(sid),str(course)) for (sid,course),hours in absent.items() if hours >= ABSENCE_LIMIT)

    def show_absence_summary(self, initial=False):
        if not hasattr(self,"abs_tv"): return
        for item in self.abs_tv.get_children(): self.abs_tv.delete(item)
        sid="" if initial else self.absence_lookup_id.get().strip()
        if not sid:
            self.absence_name_label.config(text="Showing all students is not selected." if not initial else
                                           "Enter a Student ID to view absence totals for each course.")
            return
        student=self.students[self.students["Student ID"].astype(str)==sid]
        if student.empty:
            self.absence_name_label.config(text="Student ID not found.")
            return
        name=str(student.iloc[0]["Name"])
        failed_courses=self.failed_absence_courses()
        failed_names=[c for student_id,c in failed_courses if student_id==sid]
        name_status=f" — FAILED DUE TO ABSENCE: {', '.join(failed_names)}" if failed_names else " — No absence failure"
        self.absence_name_label.config(text=f"{name} (ID: {sid}){name_status}",
                                       fg="#C0392B" if failed_names else self.GREEN)
        courses=student["Course"].astype(str).drop_duplicates().tolist()
        df=self.attendance[self.attendance["Student ID"].astype(str)==sid].copy()
        if not df.empty:
            df["Hours"]=pd.to_numeric(df.get("Hours",1),errors="coerce").fillna(1)
        for course in courses:
            rows=df[df["Course"].astype(str)==course] if not df.empty else pd.DataFrame()
            absent=int(rows.loc[rows["Status"].astype(str)=="Absent","Hours"].sum()) if not rows.empty else 0
            percent=absent/TOTAL_COURSE_HOURS*100
            failed=absent>=ABSENCE_LIMIT
            result="FAILED - ABSENCE" if failed else "Eligible"
            self.abs_tv.insert("","end",values=[course,absent,TOTAL_COURSE_HOURS,f"{percent:.1f}%",result],
                               tags=("failed",) if failed else ())
        self.abs_tv.tag_configure("failed",foreground="#C0392B")

    def save_attendance(self):
        sid=self.att_id.get().strip()
        course=self.att_course.get().strip()
        dt=self.att_date.get().strip()
        status=self.att_status.get()
        try:
            hours=int(self.att_hours.get().strip())
            if hours < 1 or hours > 3: raise ValueError()
        except Exception:
            messagebox.showerror("Invalid hours","Enter 1, 2 or 3 class hours.")
            return
        match=self.students[self.students["Student ID"].astype(str)==sid]
        if match.empty:
            messagebox.showerror("Student not found","Enter an existing Student ID.")
            return
        try:
            pd.to_datetime(dt,format="%Y-%m-%d")
        except Exception:
            messagebox.showerror("Invalid date","Use YYYY-MM-DD format.")
            return
        name=match.iloc[0]["Name"]
        if course not in match["Course"].astype(str).tolist():
            messagebox.showerror("Course mismatch","This student has no grade record for the selected course.")
            return
        if status not in ["Present","Absent","Excused"]:
            messagebox.showerror("Invalid status","Choose Present, Absent or Excused.")
            return
        row=pd.DataFrame([[dt,sid,name,course,status,hours]],columns=ATT_COLS)
        self.attendance=pd.concat([self.attendance,row],ignore_index=True)
        write_excel("attendance",self.attendance)
        self.attendance_page()
        self.absence_lookup_id.set(sid)
        self.show_absence_summary()
    def exams_page(self):
        self.clear("Exam Schedule")
        bar=tk.Frame(self.body,bg=self.BG); bar.pack(fill="x",pady=(0,12))
        tk.Label(bar,text="Create and manage upcoming examinations.",bg=self.BG,fg=self.MUTED).pack(side="left")
        self.button(bar,"+ Schedule Exam",self.add_exam,True).pack(side="right")
        self.button(bar,"Delete Selected",self.delete_exam).pack(side="right",padx=5)
        wrap,self.exam_tv=self.tree(self.body,EXAM_COLS,[75,150,110,110,100,100,220],14); wrap.pack(fill="both",expand=True)
        if not self.exams.empty:
            for _,r in self.exams.iterrows(): self.exam_tv.insert("","end",values=[r[c] for c in EXAM_COLS])

    def add_exam(self):
        course_names=sorted(self.courses["Course Name"].astype(str).str.strip().unique().tolist())
        course_names=[name for name in course_names if name]
        if not course_names:
            messagebox.showwarning("No courses","Add a course before scheduling an exam.")
            return

        # Dedicated dialog: action buttons stay visible at the bottom of the window.
        # The previous generic 500px dialog pushed the Save button below the visible area.
        w=tk.Toplevel(self.root)
        w.title("Schedule Exam")
        w.geometry("560x700")
        w.minsize(520,650)
        w.configure(bg="white")
        w.resizable(True,True)
        w.transient(self.root)
        w.grab_set()
        w.update_idletasks()
        x=self.root.winfo_rootx()+(self.root.winfo_width()-560)//2
        y=self.root.winfo_rooty()+(self.root.winfo_height()-700)//2
        w.geometry(f"560x700+{max(0,x)}+{max(0,y)}")

        tk.Label(w,text="Schedule Exam",bg="white",fg=self.TEXT,
                 font=("Segoe UI",18,"bold")).pack(anchor="w",padx=28,pady=(22,14))
        form=tk.Frame(w,bg="white")
        form.pack(fill="both",expand=True,padx=28,pady=(0,8))

        exam_id=tk.StringVar(value="EX"+str(len(self.exams)+1))
        course=tk.StringVar(value=course_names[0])
        exam_type=tk.StringVar(value="Midterm")
        exam_date=tk.StringVar(value=str(date.today()))
        start_time=tk.StringVar(value="10:00")
        room=tk.StringVar()
        notes=tk.StringVar()
        fields=[
            ("Exam ID",exam_id,"entry"),
            ("Course",course,"course"),
            ("Exam Type",exam_type,"type"),
            ("Exam Date (YYYY-MM-DD)",exam_date,"entry"),
            ("Start Time (HH:MM)",start_time,"entry"),
            ("Room",room,"entry"),
            ("Notes (Optional)",notes,"entry"),
        ]
        for row,(label,var,kind) in enumerate(fields):
            tk.Label(form,text=label,bg="white",fg=self.MUTED,
                     font=("Segoe UI",9,"bold")).grid(row=row*2,column=0,sticky="w",pady=(7,3))
            if kind=="course":
                widget=ttk.Combobox(form,textvariable=var,values=course_names,state="readonly")
            elif kind=="type":
                widget=ttk.Combobox(form,textvariable=var,values=["Midterm","Final","Quiz","Make-up"],state="readonly")
            else:
                widget=ttk.Entry(form,textvariable=var)
            widget.grid(row=row*2+1,column=0,sticky="ew",ipady=7)
        form.grid_columnconfigure(0,weight=1)

        result={"saved":False}
        def save_exam():
            eid=exam_id.get().strip()
            selected_course=course.get().strip()
            etype=exam_type.get().strip()
            edate=exam_date.get().strip()
            etime=start_time.get().strip()
            exam_room=room.get().strip()
            exam_notes=notes.get().strip()
            if not all([eid,selected_course,etype,edate,etime,exam_room]):
                messagebox.showerror("Missing data","Please complete Exam ID, Course, Exam Type, Date, Start Time and Room.",parent=w)
                return
            if selected_course not in course_names:
                messagebox.showerror("Invalid course","Please select a course from the list.",parent=w)
                return
            try:
                pd.to_datetime(edate,format="%Y-%m-%d",errors="raise")
            except Exception:
                messagebox.showerror("Invalid date","Use YYYY-MM-DD format.",parent=w)
                return
            try:
                pd.to_datetime(etime,format="%H:%M",errors="raise")
            except Exception:
                messagebox.showerror("Invalid time","Use 24-hour HH:MM format, for example 10:00.",parent=w)
                return
            if (self.exams["Exam ID"].astype(str).str.strip()==eid).any():
                messagebox.showerror("Duplicate Exam ID","This Exam ID already exists. Please use a different ID.",parent=w)
                return
            duplicate=self.exams[
                (self.exams["Course"].astype(str).str.strip()==selected_course) &
                (self.exams["Exam Type"].astype(str).str.strip()==etype) &
                (self.exams["Exam Date"].astype(str).str.strip()==edate) &
                (self.exams["Start Time"].astype(str).str.strip()==etime)
            ]
            if not duplicate.empty:
                messagebox.showerror("Duplicate Exam","An exam with the same course, type, date and time already exists.",parent=w)
                return
            row=[eid,selected_course,etype,edate,etime,exam_room,exam_notes]
            updated=pd.concat([self.exams,pd.DataFrame([row],columns=EXAM_COLS)],ignore_index=True)
            try:
                write_excel("exams",updated)
            except Exception as exc:
                messagebox.showerror("Save failed",f"The exam could not be saved to exams.xlsx.\n\n{exc}",parent=w)
                return
            self.exams=updated
            result["saved"]=True
            w.destroy()

        actions=tk.Frame(w,bg="white",highlightbackground=self.BORDER,highlightthickness=1)
        actions.pack(side="bottom",fill="x",padx=0,pady=0)
        self.button(actions,"Cancel",w.destroy).pack(side="right",padx=(6,24),pady=14)
        self.button(actions,"Save Exam",save_exam,True).pack(side="right",padx=6,pady=14)
        w.bind("<Return>",lambda event:save_exam())
        w.bind("<Escape>",lambda event:w.destroy())
        self.root.wait_window(w)
        if result["saved"]:
            self.exams_page()
            messagebox.showinfo("Exam Saved","The exam was successfully saved to exams.xlsx.")

    def delete_exam(self):
        if not self.exam_tv.selection(): messagebox.showwarning("Select","Select an exam first."); return
        examid=self.exam_tv.item(self.exam_tv.selection()[0],"values")[0]
        self.exams=self.exams[self.exams["Exam ID"].astype(str)!=str(examid)].reset_index(drop=True)
        write_excel("exams",self.exams); self.exams_page()

    def analytics_page(self):
        self.clear("Academic Analytics")
        d=self.students
        if d.empty: tk.Label(self.body,text="No student records available.",bg=self.BG,fg=self.MUTED).pack(pady=50); return
        summary=d.groupby("Course").agg(Students=("Student ID","count"),Average=("Final Grade","mean"),Passed=("Status",lambda x:(x=="Passed").sum())).reset_index()
        summary["Average"]=summary["Average"].round(1); summary["Pass Rate"]=(summary["Passed"]/summary["Students"]*100).round(0).astype(int).astype(str)+"%"
        tk.Label(self.body,text="Course Performance Comparison",bg=self.BG,fg=self.TEXT,font=("Segoe UI",14,"bold")).pack(anchor="w",pady=(0,10))
        wrap,tv=self.tree(self.body,["Course","Students","Average","Passed","Pass Rate"],[220,120,140,120,140],5); wrap.pack(fill="x",pady=(0,12))
        for _,r in summary.iterrows(): tv.insert("","end",values=[r[c] for c in ["Course","Students","Average","Passed","Pass Rate"]])
        fig=Figure(figsize=(9,3.5),dpi=100,facecolor=self.BG); a=fig.add_subplot(121); b=fig.add_subplot(122)
        a.bar(summary["Course"],summary["Average"],color=self.PURPLE); a.set_ylim(0,100); a.set_title("Average by Course"); a.tick_params(axis="x",rotation=20,labelsize=8); a.grid(axis="y",alpha=.2)
        b.pie([(d["Status"]=="Passed").sum(),(d["Status"]=="Failed").sum()],labels=["Passed","Failed"],autopct="%1.0f%%",colors=[self.GREEN,"#E58B83"]); b.set_title("Pass / Fail")
        fig.tight_layout(); canvas=FigureCanvasTkAgg(fig,master=self.body); canvas.draw(); canvas.get_tk_widget().pack(fill="both",expand=True)

    def import_students(self):
        path=filedialog.askopenfilename(filetypes=[("Excel/CSV","*.xlsx *.xls *.csv")])
        if not path:return
        try:
            raw=pd.read_csv(path) if path.lower().endswith(".csv") else pd.read_excel(path)
            need=["Student ID","Name","Course","Midterm","Final"]
            missing=[c for c in need if c not in raw]
            if missing: raise ValueError("Missing columns: "+", ".join(missing))
            self.students=calculate_students(raw[need]); write_excel("students",self.students); messagebox.showinfo("Import complete",f"{len(self.students)} records imported."); self.students_page()
        except Exception as e: messagebox.showerror("Import failed",str(e))

    def export_students(self):
        path=filedialog.asksaveasfilename(defaultextension=".xlsx",initialfile="students_export.xlsx",filetypes=[("Excel","*.xlsx")])
        if path:self.students.to_excel(path,index=False); messagebox.showinfo("Export","Student data exported.")

    def full_report(self):
        path=filedialog.asksaveasfilename(defaultextension=".xlsx",initialfile="academic_management_report.xlsx",filetypes=[("Excel","*.xlsx")])
        if not path:return
        try:
            with pd.ExcelWriter(path,engine="openpyxl") as w:
                self.students.to_excel(w,sheet_name="Student Results",index=False)
                self.courses.to_excel(w,sheet_name="Courses",index=False)
                self.attendance.to_excel(w,sheet_name="Attendance",index=False)
                self.exams.to_excel(w,sheet_name="Exam Schedule",index=False)
            messagebox.showinfo("Report exported","Workbook exported with four worksheets.")
        except Exception as e:messagebox.showerror("Export failed",str(e))

if __name__=="__main__":
    root=tk.Tk(); app=App(root); root.mainloop()
