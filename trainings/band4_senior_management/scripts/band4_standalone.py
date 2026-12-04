# Band 4+ (Senior Management) - Standalone Automation
# Replicates TrainingPhisheduser_Automation steps 1-10 exactly:
#   1. Pick User Base file, then Source file (GUI dialogs)
#   2. Read both as text; Source header is on row 22 (header=21)
#   3. Sort Source by newest Training Start Date first
#   4. Build email + employee-id lookups (latest record per person)
#   5. Match each user by Employee Email -> Global ID -> Local ID
#   6. Not found / Terminated / active -> fill the three columns
#   7. Append Transcript Status, Training Start Date, Transcript Completed Date
#   8. Pick output folder; save Final_Merged.xlsx
#   9. Optionally split the output zone-wise
#  10. Print "Done" and the match stats

import os
import pandas as pd
from tkinter import Tk, filedialog, messagebox

Tk().withdraw()

def norm_email(v):
    return str(v).strip().lower()

def norm_id(v):
    s=str(v).strip().replace(".0","").replace(" ","")
    return s

print("Select User Base")
user=filedialog.askopenfilename(filetypes=[("Excel","*.xlsx *.xls")])
print("Select Source")
src=filedialog.askopenfilename(filetypes=[("Excel","*.xlsx *.xls")])

user_df=pd.read_excel(user,dtype=str).fillna("")
src_df=pd.read_excel(src,header=21,dtype=str).fillna("")

user_df.columns=user_df.columns.str.strip()
src_df.columns=src_df.columns.str.strip()

src_df["Training Start Date"]=pd.to_datetime(src_df["Training Start Date"],errors="coerce")
src_df=src_df.sort_values("Training Start Date",ascending=False)

email_lookup={}
id_lookup={}
for _,r in src_df.iterrows():
    e=norm_email(r["Work Email Address"])
    i=norm_id(r["Employee ID"])
    if e and e not in email_lookup:
        email_lookup[e]=r
    if i and i not in id_lookup:
        id_lookup[i]=r

out_status=[];out_start=[];out_comp=[]
stats={"email":0,"gid":0,"lid":0,"terminated":0,"notfound":0}

for _,u in user_df.iterrows():
    rec=None
    e=norm_email(u.get("Employee Email",""))
    gid=norm_id(u.get("Global Employee ID",""))
    lid=norm_id(u.get("Local Employee ID","")) if "Local Employee ID" in user_df.columns else ""

    if e in email_lookup:
        rec=email_lookup[e]; stats["email"]+=1
    elif gid in id_lookup:
        rec=id_lookup[gid]; stats["gid"]+=1
    elif lid and lid in id_lookup:
        rec=id_lookup[lid]; stats["lid"]+=1

    if rec is None:
        txt="Learner does not have access to the content"
        out_status.append(txt); out_start.append(txt); out_comp.append(txt)
        stats["notfound"]+=1
        continue

    if str(rec["Employee Status"]).strip().lower()=="terminated":
        out_status.append("Terminated")
        out_start.append("Terminated")
        out_comp.append("Terminated")
        stats["terminated"]+=1
    else:
        out_status.append(rec["Transcript Status"])
        sd=rec["Training Start Date"]
        cd=pd.to_datetime(rec["Transcript Completed Date"],errors="coerce")
        out_start.append("" if pd.isna(sd) else sd.strftime("%Y-%m-%d"))
        out_comp.append("" if pd.isna(cd) else cd.strftime("%Y-%m-%d"))

user_df["Transcript Status"]=out_status
user_df["Training Start Date"]=out_start
user_df["Transcript Completed Date"]=out_comp

outdir=filedialog.askdirectory(title="Select Output Folder")
merged=os.path.join(outdir,"Final_Merged.xlsx")
user_df.to_excel(merged,index=False)

ans=input("Split zone wise? (Y/N): ").strip().upper()
if ans=="Y":
    for zone,df in user_df.groupby("Zone",dropna=False):
        name=str(zone).strip() or "Unknown"
        bad='<>:"/\\|?*'
        for c in bad:
            name=name.replace(c,"_")
        df.to_excel(os.path.join(outdir,f"{name}.xlsx"),index=False)

print("Done")
print(stats)
