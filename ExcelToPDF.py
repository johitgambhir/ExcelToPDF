"""
ExcelToPDF GUI
Requirements:
    pip install pywin32
Build:
    pyinstaller --onefile --windowed ExcelToPDF.py
Requires Microsoft Excel installed.
"""
import os
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
import win32com.client

class App:
    def __init__(self, root):
        self.root=root
        root.title("Excel to PDF Converter")
        root.geometry("600x340")

        self.in_var=tk.StringVar()
        self.out_var=tk.StringVar()
        self.mode=tk.StringVar(value="all")
        self.sheet=tk.StringVar()

        def row(label,var,browse):
            f=tk.Frame(root);f.pack(fill="x",padx=10,pady=5)
            tk.Label(f,text=label,width=12,anchor="w").pack(side="left")
            tk.Entry(f,textvariable=var).pack(side="left",fill="x",expand=True)
            tk.Button(f,text="Browse",command=browse).pack(side="left",padx=4)

        row("Input",self.in_var,self.pick_in)
        row("Output",self.out_var,self.pick_out)

        lf=tk.LabelFrame(root,text="Sheets")
        lf.pack(fill="x",padx=10,pady=8)
        for txt,val in [("Active","active"),("First","first"),("All","all"),("Specific","specific")]:
            tk.Radiobutton(lf,text=txt,variable=self.mode,value=val).pack(anchor="w")
        tk.Entry(lf,textvariable=self.sheet).pack(fill="x",padx=20,pady=4)

        self.pb=ttk.Progressbar(root,length=560,mode="determinate")
        self.pb.pack(pady=8)
        self.lbl=tk.Label(root,text="")
        self.lbl.pack()
        tk.Button(root,text="Convert",command=self.convert).pack(pady=8)

    def pick_in(self):
        d=filedialog.askdirectory()
        if d:
            self.in_var.set(d)
            if not self.out_var.get():
                self.out_var.set(os.path.join(d,"Output_PDF"))

    def pick_out(self):
        d=filedialog.askdirectory()
        if d:self.out_var.set(d)

    def convert(self):
        inf=self.in_var.get(); outf=self.out_var.get()
        if not os.path.isdir(inf):
            messagebox.showerror("Error","Select input folder"); return
        os.makedirs(outf,exist_ok=True)
        files=[f for f in os.listdir(inf) if f.lower().endswith((".xls",".xlsx",".xlsm"))]
        self.pb["maximum"]=len(files)
        excel=win32com.client.Dispatch("Excel.Application")
        excel.Visible=False
        ok=0
        try:
            for i,f in enumerate(files,1):
                wb=excel.Workbooks.Open(os.path.join(inf,f))
                try:
                    m=self.mode.get()
                    if m=="active":
                        wb.ActiveSheet.ExportAsFixedFormat(0,os.path.join(outf,os.path.splitext(f)[0]+".pdf"))
                    elif m=="first":
                        wb.Worksheets(1).ExportAsFixedFormat(0,os.path.join(outf,os.path.splitext(f)[0]+".pdf"))
                    elif m=="specific":
                        wb.Worksheets(self.sheet.get()).ExportAsFixedFormat(0,os.path.join(outf,os.path.splitext(f)[0]+".pdf"))
                    else:
                        wb.ExportAsFixedFormat(0,os.path.join(outf,os.path.splitext(f)[0]+".pdf"))
                    ok+=1
                except Exception:
                    pass
                wb.Close(False)
                self.pb["value"]=i
                self.lbl.config(text=f"{i}/{len(files)} processed")
                self.root.update_idletasks()
        finally:
            excel.Quit()
        messagebox.showinfo("Done",f"Converted {ok} of {len(files)} files.")

root=tk.Tk()
App(root)
root.mainloop()
