from pathlib import Path
from datetime import timedelta
from email.message import EmailMessage
from email import policy
from openpyxl import load_workbook
from docx import Document
import argparse

def records(w,s):
    rows=list(w[s].values); return [dict(zip(rows[1],r)) for r in rows[2:] if r[0]]
def date(x): return x.strftime('%d/%m/%Y')
def put(p,t):
    if p.runs:
        p.runs[0].text=t
        for r in p.runs[1:]: r.text=''
    else: p.add_run(t)
def cell(c,t): put(c.paragraphs[0],str(t))
def generate(root, workbook, templates):
    w=load_workbook(workbook,data_only=True); meetings=records(w,'Master_Tracker'); actions=records(w,'Action_Tracker'); committees={r['Committee_Name']:r for r in records(w,'Committee_Register')}
    for m in meetings:
        mid=m['Meeting_ID']; name=m['Committee_Name']; c=committees[name]; chair=c['Chair']; coord=c['Coordinator']; done=m['Meeting_Status']=='Completed'; day=date(m['Meeting_Date']); time=m['Meeting_Time'].strftime('%H:%M'); aa=[a for a in actions if a['Meeting_ID']==mid]; a=aa[0] if aa else None
        if len(aa)>1: raise ValueError('Template requires extension for multiple actions: '+mid)
        folder=root/mid; emails=folder/'emails'; emails.mkdir(parents=True,exist_ok=True)
        topic=a['Action_Description'] if a else 'Committee priorities and progress'; topic=topic.split(' – ')[0]; nextmeet='Not recorded in this demonstration'
        for kind in (['Agenda','Minutes'] if done else ['Agenda']):
            d=Document(templates/f'Template_{kind}.docx'); put(d.paragraphs[0],f'OPERATIONAL DOCUMENTATION / {mid}'); put(d.paragraphs[2],name); put(d.paragraphs[4],f'{chair}; committee members (simulated)'); put(d.paragraphs[5],'Apologies: not recorded'); put(d.paragraphs[8],nextmeet)
            status=m['Agenda_Status'] if kind=='Agenda' else m['Minutes_Status']; vals=[[mid,'1.0' if status=='Approved' else '0.1'],[day,time],['To be confirmed / not recorded',chair],[m['Meeting_Type'],status]]
            for row,v in zip(d.tables[0].rows,vals): cell(row.cells[1],v[0]);cell(row.cells[3],v[1])
            if kind=='Agenda':
                rows=[['Welcome and apologies',chair,'5','—'],['Previous minutes and actions',coord,'10','If available'],[topic,chair,'20','Not supplied'],['Committee updates',chair,'15','Not supplied'],['Any other business',chair,'5','—'],['Next meeting and close',chair,'5','—']]
            else:
                rows=[['Welcome and apologies noted','—','—','—'],['Previous minutes and actions reviewed (simulated)','—','—','—'],[a['Action_Description'] if a else 'Committee priorities discussed (simulated)',a['Action_Owner'] if a else '—',date(a['Due_Date']) if a else '—',a['Action_ID'] if a else '—'],['Committee updates noted (simulated)','—','—','—'],['No additional actions recorded','—','—','—'],['Meeting closed; next date not recorded','—','—','—']]
            for row,v in zip(d.tables[1].rows[1:],rows):
                for cc,t in zip(row.cells[1:],v): cell(cc,t)
            for sec in d.sections:
                for p in sec.footer.paragraphs:
                    for r in p.runs:
                        if 'Template_' in r.text:r.text=r.text.replace('Template_'+kind,mid)
            d.save(folder/f'{mid}_{kind}.docx')
        def mail(label,subject,body):
            msg=EmailMessage(policy=policy.SMTP);msg['Subject']=f'{mid} | {subject}';msg['X-Unsent']='1';msg.set_content(f'Simulated communication — not sent.\n\nDear colleagues,\n\n{body}\n\nKind regards,\n{coord}');(emails/f'{mid}_{label}.eml').write_bytes(msg.as_bytes())
        mail('Meeting_Invitation','Meeting invitation',f'{name} is scheduled for {day} at {time}. Location to be confirmed. Please confirm availability.')
        mail('Papers_Request','Request for meeting papers',f'Please submit papers for {name} by {date(m["Pack_Issue_Deadline"])} for the meeting on {day}.')
        if done:
            mail('Agenda_Circulation','Agenda circulation',f'Please review the approved agenda for {day}: {mid}_Agenda.docx. Attachment not included in this demonstration.')
            mail('Minutes_Circulation','Draft minutes for review',f'Historical draft-stage communication for the meeting on {day}. Please review the draft minutes and return comments before approval. The repository contains the final approved version only.')
            if a: mail('Action_Reminder','Action reminder',f'Historical reminder before completion: {a["Action_ID"]} — {a["Action_Description"]}. Owner: {a["Action_Owner"]}. Due: {date(a["Due_Date"])}. Please confirm progress.')
    return len(meetings)
if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--workbook',type=Path,default=Path('Governance_Tracker.xlsx'));p.add_argument('--templates',type=Path,default=Path('templates'));p.add_argument('--output',type=Path,default=Path('generated-working-documents'));args=p.parse_args();print(generate(args.output,args.workbook,args.templates),'meetings generated')
