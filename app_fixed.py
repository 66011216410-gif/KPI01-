import io
import re
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

PAGE_TITLE='ฐานข้อมูลจำนวนผลงานระดับบัณฑิตศึกษาที่ตีพิมพ์ในระดับนานาชาติ Scopus และ Web of Science Q1, Q2'
st.set_page_config(page_title=PAGE_TITLE, page_icon='📊', layout='wide')
LEVEL=['ระดับ','ระดับการศึกษา','degree']; BASE=['ฐานข้อมูล','ฐานข้อมูล ']; Q_USED=['Q ที่ใช้ในการนับ']; Q_TIER=['ผลงานที่ตีพิมพ์ Q1-Q2','ผลงานที่ตีพิมพ์ Q1 Q2']; PUB_TITLE=['ผลงานตีพิมพ์ที่ผ่านเกณฑ์ตามประกาศมหามหาสารคาม','ชื่อผลงานที่ตีพิมพ์','ชื่อผลงาน','ชื่อบทความ','ชื่อเรื่อง','ชื่อสิ่งพิมพ์','publication title','article title','title']; DOI_COL=['doi','digital object identifier']; GROUP=['กลุ่มสาขา']; FACULTY=['คณะ','faculty']; PROGRAM_TOTAL=['สาขารวม','สาขา รวม','program total']; PROGRAM=['สาขา','สาขาวิชา','หลักสูตร','program','major']; SYSTEM=['ระบบ']; STUDENT=['รหัสนิสิต','รหัสนักศึกษา','รหัส','student id']

def clean(v): return '' if pd.isna(v) else str(v).strip()
def norm_col(v): return re.sub(r'\s+','',clean(v)).lower()
def find_col(df,aliases):
    cols={norm_col(c):c for c in df.columns}
    for a in aliases:
        if norm_col(a) in cols:return cols[norm_col(a)]
    for c in df.columns:
        if any(norm_col(a) in norm_col(c) for a in aliases):return c
    return None
def norm_level(v):
    s=clean(v).lower().replace(' ','')
    if any(x in s for x in ['ปริญญาเอก','ป.เอก','phd','ph.d','doctoral']):return 'ปริญญาเอก'
    if any(x in s for x in ['ปริญญาโท','ป.โท','master']):return 'ปริญญาโท'
    return ''
def level_from_sheet(name):
    s=clean(name).lower().replace(' ','')
    if any(x in s for x in ['เอก','ปริญญาเอก','phd','doctoral']):return 'ปริญญาเอก'
    if any(x in s for x in ['โท','ปริญญาโท','master']):return 'ปริญญาโท'
    return ''
def norm_q(v, context=''):
    # ตรวจชื่อฐานข้อมูลในคอลัมน์ฐานข้อมูล และตรวจ Q1/Q2 ทั้งในช่องเดียวกันหรือคอลัมน์อื่นของแถวเดียวกัน
    s=clean(v).upper()
    ctx=clean(context).upper()
    database=r'(?:SCOPUS|WEB\s*OF\s*SCIENCE|WOS|ISI\s*WEB\s*OF\s*SCIENCE|WEB\s*OF\s*SCIENCE\s*CORE\s*COLLECTION)'
    # ค้นหาชื่อฐานข้อมูลจากทั้งช่องฐานข้อมูลและทุกคอลัมน์ในแถว
    combined=s+' '+ctx
    if not re.search(database,combined):
        return ''
    # รองรับฐานข้อมูลและ Q1/Q2 ที่อยู่คนละคอลัมน์ รวมถึงชื่อเต็ม/ตัวย่อของ WoS
    matches=re.findall(r'(?<![A-Z0-9])Q\s*([12])(?![0-9])',combined)
    if not matches:return ''
    return 'Q'+matches[0]
def norm_system(v):
    s=re.sub(r'\s+','',clean(v)).lower()
    if s.startswith('ระบบ'):s=s[4:]
    if any(x in s for x in ['นอกเวลาราชการ','นอกเวลา','parttime','part-time']):return 'นอกเวลา'
    if any(x in s for x in ['ในเวลาราชการ','ในเวลา','fulltime','full-time']):return 'ในเวลา'
    return ''
def prepare_sheet(df,sheet_name,file_name=''):
    out=df.copy();out.columns=[clean(c) for c in out.columns]
    level_col=find_col(out,LEVEL);base_col=find_col(out,BASE);q_used_col=find_col(out,Q_USED);q_tier_col=find_col(out,Q_TIER);title_col=find_col(out,PUB_TITLE);doi_col=find_col(out,DOI_COL);group_col=find_col(out,GROUP);faculty_col=find_col(out,FACULTY);program_total_col=find_col(out,PROGRAM_TOTAL);program_col=find_col(out,PROGRAM);system_col=find_col(out,SYSTEM);student_col=find_col(out,STUDENT)
    required=[]
    if not base_col:required.append('ฐานข้อมูล')
    if not group_col:required.append('กลุ่มสาขา')
    if not system_col:required.append('ระบบ')
    if required:raise ValueError(f"Sheet '{sheet_name}' ไม่พบคอลัมน์: {', '.join(required)}")
    forced=level_from_sheet(file_name) or level_from_sheet(sheet_name)
    level=pd.Series(forced,index=out.index) if forced else (out[level_col].map(norm_level) if level_col else pd.Series('',index=out.index))
    group=out[group_col].map(clean).replace('',pd.NA).ffill().fillna('')
    if faculty_col:
        raw=out[faculty_col].map(clean).replace('',pd.NA);vals=[];lg=None;lf=''
        for g,f in zip(group,raw):
            g=clean(g)
            if g!=lg:lg,lf=g,''
            if pd.notna(f) and clean(f):lf=clean(f)
            vals.append(lf)
        faculty=pd.Series(vals,index=out.index)
    else:faculty=pd.Series('',index=out.index)
    source=out[program_total_col] if program_total_col else (out[program_col] if program_col else None)
    if source is not None:
        raw=source.map(clean).replace('',pd.NA);vals=[];lg=None;lf=None;lp=''
        for g,f,p in zip(group,faculty,raw):
            g,f=clean(g),clean(f)
            if g!=lg or f!=lf:lg,lf,lp=g,f,''
            if pd.notna(p) and clean(p):lp=clean(p)
            vals.append(lp)
        program=pd.Series(vals,index=out.index)
    else:program=pd.Series('',index=out.index)
    faculty_group={};program_group={}
    for g,f,p in zip(group,faculty,program):
        g,f,p=clean(g),clean(f),clean(p)
        if g and f and f not in faculty_group:faculty_group[f]=g
        if g and p and p not in program_group:program_group[p]=g
    canonical=[]
    for g,f,p in zip(group,faculty,program):
        g,f,p=clean(g),clean(f),clean(p)
        if f and f in faculty_group:g=faculty_group[f]
        elif p and p in program_group:g=program_group[p]
        canonical.append(g)
    out['__ระดับ']=level;out['__กลุ่ม']=canonical;out['__คณะ']=faculty.map(clean);out['__สาขา']=program.map(clean)
    # แยกประเภทฐานข้อมูลจากคอลัมน์ฐานข้อมูล และอ่าน Q1/Q2 จากข้อความฐานข้อมูล
    # หากช่องฐานข้อมูลไม่มี Q ให้ใช้คอลัมน์ผลงาน Q1-Q2 เป็นแหล่งสำรอง
    def database_type(v):
        z=re.sub(r'\s+',' ',clean(v)).upper()
        if re.search(r'WEB\s*OF\s*SCIENCE|\bWOS\b|ISI\s*WEB',z): return 'WOS'
        if 'SCOPUS' in z: return 'SCOPUS'
        return ''
    def extract_quartile(db_value, q_value=''):
        db_kind=database_type(db_value)
        if not db_kind:
            return ''
        text=(clean(db_value)+' '+clean(q_value)).upper()
        m=re.search(r'(?<![A-Z0-9])Q\s*([1-2])(?![0-9])',text)
        return 'Q'+m.group(1) if m else ''
    out['__ฐานข้อมูลประเภท']=out[base_col].map(database_type)
    q_source=out[q_tier_col] if q_tier_col else pd.Series('',index=out.index)
    out['__Q']=[extract_quartile(db,qv) for db,qv in zip(out[base_col],q_source)]
    out['__ระบบ']=out[system_col].map(norm_system);out['__รหัส']=out[student_col].map(clean) if student_col else '';out['__ลำดับ']=range(len(out))
    # สร้างรหัสผลงานเพื่อป้องกันการนับรายการเดียวซ้ำข้ามแถว/ชีต/ไฟล์
    def key_text(v):return re.sub(r'\s+',' ',clean(v)).strip().casefold()
    if doi_col:
        doi=out[doi_col].map(key_text).str.replace(r'^https?://(dx\.)?doi\.org/','',regex=True).str.replace(r'^doi\s*:\s*','',regex=True).str.strip()
    else:doi=pd.Series('',index=out.index)
    if title_col:title=out[title_col].map(key_text)
    else:title=pd.Series('',index=out.index)
    # ใช้ DOI ก่อน ตามด้วยชื่อผลงาน; หากไม่มีทั้งคู่ใช้ข้อมูลแถวนั้นเป็น fallback
    row_cols=[c for c in out.columns if not str(c).startswith('__')]
    fallback=out[row_cols].fillna('').astype(str).apply(lambda row:'|'.join(key_text(v) for v in row),axis=1)
    out['__ผลงาน_key']=['doi:'+d if d else ('title:'+t if t else 'row:'+f) for d,t,f in zip(doi,title,fallback)]
    return out[out['__ระดับ'].isin(['ปริญญาโท','ปริญญาเอก'])].copy()
@st.cache_data(show_spinner=False)
def read_excel(file_bytes,file_name=''):
    # อ่านด้วย openpyxl เพื่อขยายค่าใน merged cells ก่อนแปลงเป็นตาราง
    wb=load_workbook(io.BytesIO(file_bytes),read_only=False,data_only=True)
    frames=[];used=[];raw_sheets={};errors=[]
    for ws in wb.worksheets:
        name=ws.title
        try:
            # ทำสำเนาค่าทุกช่อง และเติมค่าของเซลล์มุมซ้ายบนลงในช่องที่ถูกรวม (merged)
            values=[list(row) for row in ws.iter_rows(values_only=True)]
            for merged in ws.merged_cells.ranges:
                min_col,min_row,max_col,max_row=merged.bounds
                value=values[min_row-1][min_col-1]
                for rr in range(min_row-1,max_row):
                    for cc in range(min_col-1,max_col):
                        values[rr][cc]=value
            raw_df=pd.DataFrame(values)
            if raw_df.empty:continue
            header_idx=None;headers=None
            # ตรวจหัวตารางได้ทั้งหัวตารางปกติและหัวตารางหลายชั้น/คอลัมน์ซ้อน
            for idx in range(min(20,len(raw_df))):
                candidates=[]
                for cc in range(raw_df.shape[1]):
                    parts=[]
                    # รวมชื่อหัวตารางย้อนหลังได้ไม่เกิน 3 แถว เช่น ฐานข้อมูล > Web of Science > Q1
                    for rr in range(max(0,idx-2),idx+1):
                        val=clean(raw_df.iat[rr,cc])
                        # ข้ามข้อความชื่อรายงาน/ชื่อชีตที่ถูก merge คร่อมหัวตาราง ซึ่งทำให้ชื่อคอลัมน์ยาวและเพี้ยน
                        if len(val) > 80:
                            continue
                        if val and (not parts or val!=parts[-1]):
                            parts.append(val)
                    candidates.append(' | '.join(parts))
                probe=pd.DataFrame(columns=candidates)
                if find_col(probe,BASE) and find_col(probe,GROUP) and find_col(probe,SYSTEM):
                    header_idx=idx;headers=candidates
                    break
            if header_idx is None:
                errors.append(f"Sheet '{name}' ไม่พบหัวตาราง (รวมถึงหัวตารางแบบ merged/หลายชั้น) ที่มีคอลัมน์ ฐานข้อมูล, กลุ่มสาขา และ ระบบ")
                continue
            # ตั้งชื่อคอลัมน์ให้ไม่ซ้ำ แม้ไฟล์มีชื่อหัวคอลัมน์ซ้ำจากการ merge
            unique_headers=[];seen={}
            for i,h in enumerate(headers):
                h=clean(h)
                if not h or h.lower().startswith('unnamed:'):h=f'คอลัมน์_{i+1}'
                seen[h]=seen.get(h,0)+1
                unique_headers.append(h if seen[h]==1 else f'{h}_{seen[h]}')
            df=raw_df.iloc[header_idx+1:].copy()
            df.columns=unique_headers
            df=df.loc[:,[c for c in df.columns if c and not str(c).startswith('คอลัมน์_')]]
            p=prepare_sheet(df,name,file_name)
            if not p.empty:
                frames.append(p);used.append(name);raw_sheets[name]=df.copy()
            else:
                errors.append(f"Sheet '{name}' ไม่มีแถวข้อมูลระดับปริญญาโท/ปริญญาเอกที่ใช้งานได้")
        except ValueError as e:
            errors.append(str(e))
    wb.close()
    if not frames:
        raise ValueError('ไม่พบ Sheet ข้อมูลปริญญาโท/ปริญญาเอกที่ใช้งานได้'+(f": {'; '.join(errors[:5])}" if errors else ''))
    return used,pd.concat(frames,ignore_index=True),raw_sheets
def count_system(df,kind):
    x=df[df['__ระบบ']==kind]
    if x.empty:return 0
    ids=x['__รหัส'].map(clean)
    return int(ids[ids!=''].nunique()+int((ids=='').sum()))
def metrics(df):
    inn=count_system(df,'ในเวลา');out=count_system(df,'นอกเวลา');a=inn+out
    # คำนวณจากคอลัมน์ต้นฉบับโดยตรง ไม่พึ่ง __Q_นับ หรือผล deduplicate
    # เพราะต้องนับนิสิตแยกตามฐานข้อมูลและ quartile
    base_col=find_col(df,BASE)
    q_col=find_col(df,Q_TIER)
    if base_col:
        base_values=df[base_col].map(clean)
    else:
        base_values=pd.Series('',index=df.index)
    if q_col:
        q_values=df[q_col].map(clean)
    else:
        q_values=pd.Series('',index=df.index)
    def db_type(v):
        z=re.sub(r'\\s+',' ',clean(v)).upper()
        if re.search(r'WEB\\s*OF\\s*SCIENCE|\\bWOS\\b|ISI\\s*WEB',z): return 'WOS'
        if 'SCOPUS' in z: return 'SCOPUS'
        return ''
    db_series=base_values.map(db_type)
    def quartile(db,q):
        # ต้องพบ Q1/Q2 จากคอลัมน์ฐานข้อมูลหรือคอลัมน์ผลงาน Q1-Q2
        value=(clean(db)+' '+clean(q)).upper()
        m=re.search(r'(?<![A-Z0-9])Q\\s*([12])(?![0-9])',value)
        return 'Q'+m.group(1) if m else ''
    q_series=pd.Series([quartile(db,q) for db,q in zip(base_values,q_values)],index=df.index)
    ids=df['__รหัส'].map(clean) if '__รหัส' in df.columns else pd.Series('',index=df.index)
    def n(db,q):
        people=ids[db_series.eq(db)&q_series.eq(q)]
        return int(people[people.ne('')].nunique())
    sq1,sq2,wq1,wq2=n('SCOPUS','Q1'),n('SCOPUS','Q2'),n('WOS','Q1'),n('WOS','Q2')
    total=sq1+sq2+wq1+wq2
    pct=lambda x: round(x*100/a,2) if a else 0
    return inn,out,a,sq1,pct(sq1),sq2,pct(sq2),wq1,pct(wq1),wq2,pct(wq2),total,pct(total)
ORDER_TREE=[('กลุ่มมนุษยศาสตร์และสังคมศาสตร์',[('การเมืองการปกครอง',['รัฐศาสตร์']),('การท่องเที่ยวและการโรงแรม',['การจัดการการท่องเที่ยวและการโรงแรม']),('การบัญชีและการจัดการ',['การจัดการสมัยใหม่','การจัดการสมาร์ตซิตี้และนวัตกรรมดิจิทัล','การบัญชี','บริหารธุรกิจและนวัตกรรมดิจิทัล']),('ดุริยางคศิลป์',['ดุริยางคศิลป์']),('มนุษยศาสตร์และสังคมศาสตร์',['การสอนภาษาอังกฤษ','ภาษาไทย','ศาสนาและภูมิปัญญาเพื่อการพัฒนา']),('ศิลปกรรมศาสตร์และวัฒนธรรมศาสตร์',['การวิจัยและสร้างสรรค์ศิลปกรรมศาสตร์','วัฒนธรรมศาสตร์']),('ศึกษาศาสตร์',['เทคโนโลยีและสื่อสารการศึกษา','การบริหารและพัฒนาการศึกษา','วิจัยและประเมินผลการศึกษา','วิทยาศาสตร์การออกกำลังกายและการกีฬา','หลักสูตรและการสอน'])]),('กลุ่มวิทยาศาสตร์และเทคโนโลยี',[('เทคโนโลยี',['เกษตรศาสตร์','เทคโนโลยีการอาหาร']),('วิจัยวลัยรุกขเวช',['ความหลากหลายทางชีวภาพ']),('วิทยาการสารสนเทศ',['เทคโนโลยีสารสนเทศ','วิทยาการคอมพิวเตอร์','สื่อนฤมิต']),('วิทยาศาสตร์',['บรรพชีวินวิทยา','ฟิสิกส์']),('วิศวกรรมศาสตร์',['วิศวกรรมเครื่องกล','วิศวกรรมโยธา','วิศวกรรมไฟฟ้าและคอมพิวเตอร์']),('สิ่งแวดล้อมและทรัพยากรศาสตร์',['การจัดการสิ่งแวดล้อมอย่างยั่งยืน'])]),('กลุ่มวิทยาศาสตร์สุขภาพ',[('เภสัชศาสตร์',['เภสัชศาสตร์']),('แพทยศาสตร์',['วิทยาศาสตร์สุขภาพ']),('สาธารณสุขศาสตร์',['เทคโนโลยีทางสุขภาพและความปลอดภัย','สาธารณสุขศาสตรดุษฎีบัณฑิต'])])]
def hierarchy(data):
    cols=['ลำดับ','กลุ่ม/คณะ/สาขา','ระบบในเวลาราชการ','ระบบนอกเวลาราชการ','จำนวนผู้สำเร็จการศึกษา (A)','SCOPUS Q1 จำนวน','SCOPUS Q1 ร้อยละ','SCOPUS Q2 จำนวน','SCOPUS Q2 ร้อยละ','Web of Science Q1 จำนวน','Web of Science Q1 ร้อยละ','Web of Science Q2 จำนวน','Web of Science Q2 ร้อยละ','รวมผลงาน Q1-Q2','ร้อยละรวม Q1-Q2'];rows=[];seen_g=set();seen_f=set();seen_p=set();n=1
    def add_group(g):
        nonlocal n
        if not g or g in seen_g:return
        m=data['__กลุ่ม'].map(clean).eq(g)
        if m.any():seen_g.add(g);rows.append([n,g,*metrics(data[m])]);n+=1
    def add_faculty(g,f):
        nonlocal n
        key=(g,f);m=data['__กลุ่ม'].map(clean).eq(g)&data['__คณะ'].map(clean).eq(f)
        if f and key not in seen_f and m.any():seen_f.add(key);rows.append([n,'    '+f,*metrics(data[m])]);n+=1
    def add_program(g,f,p):
        nonlocal n
        key=(g,f,p);m=data['__กลุ่ม'].map(clean).eq(g)&data['__คณะ'].map(clean).eq(f)&data['__สาขา'].map(clean).eq(p)
        if p and key not in seen_p and m.any():seen_p.add(key);rows.append([n,'        '+p,*metrics(data[m])]);n+=1
    def programs_for_faculty(g,f,preferred):
        mask=data['__กลุ่ม'].map(clean).eq(g)&data['__คณะ'].map(clean).eq(f)&data['__สาขา'].map(clean).ne('');actual=[];seen=set()
        for p in data.loc[mask,'__สาขา'].map(clean):
            if p and p not in seen:seen.add(p);actual.append(p)
        ordered=[p for p in preferred if p in seen];ordered.extend(p for p in actual if p not in ordered);return ordered
    for g,fs in ORDER_TREE:
        add_group(g)
        for f,ps in fs:
            add_faculty(g,f)
            for p in programs_for_faculty(g,f,ps):add_program(g,f,p)
    for _,r in data.sort_values('__ลำดับ').iterrows():
        g,f=clean(r['__กลุ่ม']),clean(r['__คณะ']);add_group(g)
        if g and f:
            add_faculty(g,f)
            for p in programs_for_faculty(g,f,[]):add_program(g,f,p)
    rows.append(['','รวมทั้งหมด',*metrics(data)]);return pd.DataFrame(rows,columns=cols)
def q_summary(data):
    def vals(level):
        q_col=data.get('__Q_นับ',data['__Q'])
        x=data[(data['__ระดับ']==level)&q_col.isin(['Q1','Q2'])].drop_duplicates('__ผลงาน_key')
        q1=int((x['__Q']=='Q1').sum());q2=int((x['__Q']=='Q2').sum());return q1,q2,q1+q2
    m,d=vals('ปริญญาโท'),vals('ปริญญาเอก');return pd.DataFrame([['ระดับปริญญาโท',*m],['ระดับปริญญาเอก',*d],['รวม',m[0]+d[0],m[1]+d[1],m[2]+d[2]]],columns=['','Scopus/WoS Q1','Scopus/WoS Q2','รวม'])
def safe_sheet_name(name,used):
    base='ข้อมูล_'+clean(name)[:25];base=re.sub(r'[\\/*?:\[\]]','_',base) or 'ข้อมูล';candidate=base;i=2
    while candidate in used:candidate=f'{base[:28-len(str(i))]}_{i}';i+=1
    used.add(candidate);return candidate
def make_excel(data,raw_sheets):
    bio=io.BytesIO()
    with pd.ExcelWriter(bio,engine='openpyxl') as w:
        for level in ['ปริญญาโท','ปริญญาเอก']:hierarchy(data[data['__ระดับ']==level]).to_excel(w,sheet_name=level,index=False,startrow=3)
        q_summary(data).to_excel(w,sheet_name='สรุป Scopus-WoS Q1-Q2',index=False)
        # รวมข้อมูลดิบจากทุกชีต/ทุกไฟล์ไว้ใน Sheet เดียว
        if raw_sheets:
            details=[]
            for name,raw in raw_sheets.items():
                detail=raw.copy()
                detail.columns=[clean(c) for c in detail.columns]
                # ป้องกันไฟล์ต้นทางมีคอลัมน์ชื่อ "แหล่งข้อมูล" อยู่แล้ว
                if 'แหล่งข้อมูล' in detail.columns:
                    detail=detail.rename(columns={'แหล่งข้อมูล':'แหล่งข้อมูลเดิม'})
                detail.insert(0,'แหล่งข้อมูล',name)
                base_col=find_col(detail,BASE)
                if base_col:
                    # ใช้ค่าจากคอลัมน์ฐานข้อมูลเดิมเท่านั้น และคงค่าต้นฉบับไว้ไม่เปลี่ยน
                    detail['Q ที่ใช้ในการนับ']=detail[base_col].map(lambda v: norm_q(v))
                else:
                    detail['Q ที่ใช้ในการนับ']=''
                detail['สถานะการนับ Q1-Q2']=detail['Q ที่ใช้ในการนับ'].map(
                    lambda q: f'นับเป็น {q}' if q in ('Q1','Q2') else 'ไม่นับ'
                )
                details.append(detail)
            combined_detail=pd.concat(details,ignore_index=True,sort=False)
            # ตัดแถวข้อมูลที่ซ้ำกันข้ามชีต/ไฟล์ โดยไม่ใช้ชื่อแหล่งข้อมูลเป็นเงื่อนไข
            compare_cols=[c for c in combined_detail.columns if c!='แหล่งข้อมูล']
            before_dedup=len(combined_detail)
            combined_detail=combined_detail.drop_duplicates(subset=compare_cols,keep='first').reset_index(drop=True)
            combined_detail.to_excel(w,sheet_name='ข้อมูล',index=False)
    bio.seek(0);wb=load_workbook(bio);thin=Side(style='thin',color='000000')
    for ws in wb.worksheets:
        if ws.title in ['ปริญญาโท','ปริญญาเอก']:
            ws.insert_rows(1,3)
            # ลบแถวหัวตารางเดิมและเว้นแถว เพื่อให้ข้อมูลเริ่มที่แถว 4
            ws.delete_rows(4,3)
            ws.delete_rows(4,1)
            ws.merge_cells('A1:O1')
            ws['A1']=PAGE_TITLE+' ระดับ'+ws.title
            ws['A1'].font=Font(bold=True,color='FFFFFF',size=16)
            ws['A1'].fill=PatternFill('solid',fgColor='2F5D20')
            ws['A1'].alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
            ws.row_dimensions[1].height=36
            # หัวตารางหลายชั้น 15 คอลัมน์
            ws.merge_cells('A2:A3'); ws.merge_cells('B2:B3')
            ws.merge_cells('C2:D2'); ws.merge_cells('E2:E3')
            ws.merge_cells('F2:G2'); ws.merge_cells('H2:I2')
            ws.merge_cells('J2:K2'); ws.merge_cells('L2:M2')
            ws.merge_cells('N2:O2')
            labels={ 'A2':'ลำดับ','B2':'กลุ่ม/คณะ/สาขา','C2':'ระบบ','E2':'จำนวนผู้สำเร็จการศึกษา (A)',
                'F2':'จำนวนผลงานตีพิมพ์ในวารสารระดับนานาชาติ SCOPUS Q1',
                'H2':'จำนวนผลงานตีพิมพ์ในวารสารระดับนานาชาติ SCOPUS Q2',
                'J2':'จำนวนผลงานตีพิมพ์ในวารสารระดับนานาชาติ Web of Science Q1',
                'L2':'จำนวนผลงานตีพิมพ์ในวารสารระดับนานาชาติ Web of Science Q2',
                'N2':'รวมจำนวนผลงานตีพิมพ์ในวารสารระดับนานาชาติ Q1-Q2'}
            for cell,value in labels.items(): ws[cell]=value
            ws['C3']='ระบบในเวลาราชการ';ws['D3']='ระบบนอกเวลาราชการ'
            for c in ['F','H','J','L']: ws[f'{c}3']='จำนวน';ws[f'{chr(ord(c)+1)}3']='ร้อยละ'
            ws['N3']='จำนวน';ws['O3']='ร้อยละ'
            # ยืนยันหัวคอลัมน์ I3 ให้แสดงร้อยละของ SCOPUS Q2
            ws['I3']='ร้อยละ'
            all_border=Border(left=thin,right=thin,top=thin,bottom=thin)
            for row in range(2,4):
                for c in range(1,16):
                    cell=ws.cell(row,c)
                    cell.fill=PatternFill('solid',fgColor='2F5D20' if row==2 else '568B3B')
                    cell.font=Font(bold=True,color='FFFFFF')
                    cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
                    cell.border=all_border
            ws.row_dimensions[2].height=72;ws.row_dimensions[3].height=42
            ws.freeze_panes='A4'
            ws.column_dimensions['A'].width=9;ws.column_dimensions['B'].width=42
            for col in range(3,16):ws.column_dimensions[chr(64+col)].width=18
            for row in range(4,ws.max_row+1):
                label=str(ws.cell(row,2).value or '')
                if label.startswith('        '):ws.cell(row,2).value=label.strip();indent=2;fill='FFFFFF'
                elif label.startswith('    '):ws.cell(row,2).value=label.strip();indent=1;fill='E2F0D9'
                elif label=='รวมทั้งหมด':fill='FCE4D6';indent=0
                else:fill='FCE4D6';indent=0
                for c in range(1,16):ws.cell(row,c).fill=PatternFill('solid',fgColor=fill);ws.cell(row,c).border=all_border
                ws.cell(row,2).alignment=Alignment(horizontal='left',vertical='center',indent=indent)
        elif ws.title=='สรุป Scopus-WoS Q1-Q2':
            ws.freeze_panes='A2'
            all_border=Border(left=thin,right=thin,top=thin,bottom=thin)
            for cell in ws[1]:
                cell.fill=PatternFill('solid',fgColor='2F5D20');cell.font=Font(bold=True,color='FFFFFF')
                cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True);cell.border=all_border
            for row in ws.iter_rows(min_row=2,max_row=ws.max_row,min_col=1,max_col=4):
                for cell in row:
                    cell.border=all_border;cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
                    if cell.row==ws.max_row:cell.fill=PatternFill('solid',fgColor='FCE4D6');cell.font=Font(bold=True)
                    elif cell.column==1:cell.fill=PatternFill('solid',fgColor='E2F0D9')
            ws.row_dimensions[1].height=30
            ws.column_dimensions['A'].width=24;ws.column_dimensions['B'].width=16;ws.column_dimensions['C'].width=16;ws.column_dimensions['D'].width=14
    out=io.BytesIO();wb.save(out);out.seek(0);return out

st.title(PAGE_TITLE)
st.caption('ระบบจัดทำสถิติผลงานระดับบัณฑิตศึกษา Scopus Q1-Q2 แยกปริญญาโทและปริญญาเอก')

# เลือกไฟล์ให้ครบก่อน แล้วจึงกดปุ่มเพื่อเริ่มประมวลผล
with st.form('upload_and_run_form'):
    files = st.file_uploader(
        'อัปโหลดไฟล์ Excel (เลือกได้หลายไฟล์)',
        type=['xlsx', 'xls'],
        accept_multiple_files=True
    )
    run_clicked = st.form_submit_button(
        'รันประมวลผลสถิติ',
        type='primary',
        use_container_width=True
    )

if run_clicked:
    if not files:
        st.warning('กรุณาอัปโหลดไฟล์ Excel อย่างน้อยหนึ่งไฟล์ก่อนกดรัน')
    else:
        try:
            all_frames = []
            all_raw = {}
            file_errors = []
            file_success = []
            for uploaded in files:
                try:
                    used, data_part, raw = read_excel(uploaded.getvalue(), uploaded.name)
                    all_frames.append(data_part)
                    file_success.append(f"{uploaded.name}: {', '.join(used)}")
                    # ตั้งชื่อ Sheet ให้แยกกัน แม้หลายไฟล์จะมีชื่อ Sheet ซ้ำกัน
                    for sheet_name, raw_df in raw.items():
                        key = f"{uploaded.name}_{sheet_name}"
                        all_raw[key] = raw_df.copy()
                except Exception as e:
                    file_errors.append(f"{uploaded.name}: {e}")

            for msg in file_errors:
                st.warning(f"ข้ามไฟล์ที่อ่านไม่ได้ — {msg}")

            if not all_frames:
                st.error('ไม่พบไฟล์ที่มีข้อมูลปริญญาโท/ปริญญาเอกที่ใช้งานได้ กรุณาตรวจสอบไฟล์ที่อัปโหลด')
            else:
                data = pd.concat(all_frames, ignore_index=True)
                # รองรับผลลัพธ์จาก cache/ไฟล์เก่าที่อาจยังไม่มีคอลัมน์รหัสผลงาน
                if '__ผลงาน_key' not in data.columns or data['__ผลงาน_key'].isna().any():
                    def _key_text(v):
                        return re.sub(r'\s+', ' ', clean(v)).strip().casefold()
                    _doi_col = find_col(data, DOI_COL)
                    _title_col = find_col(data, PUB_TITLE)
                    _doi = data[_doi_col].map(_key_text).str.replace(r'^https?://(dx\.)?doi\.org/', '', regex=True).str.replace(r'^doi\s*:\s*', '', regex=True).str.strip() if _doi_col else pd.Series('', index=data.index)
                    _title = data[_title_col].map(_key_text) if _title_col else pd.Series('', index=data.index)
                    _source_cols = [c for c in data.columns if not str(c).startswith('__')]
                    _fallback = data[_source_cols].fillna('').astype(str).apply(lambda row: '|'.join(_key_text(v) for v in row), axis=1)
                    _generated = pd.Series(['doi:' + d if d else ('title:' + t if t else 'row:' + f) for d, t, f in zip(_doi, _title, _fallback)], index=data.index)
                    if '__ผลงาน_key' not in data.columns:
                        data['__ผลงาน_key'] = _generated
                    else:
                        _missing_key = data['__ผลงาน_key'].isna() | data['__ผลงาน_key'].astype(str).str.strip().eq('')
                        data.loc[_missing_key, '__ผลงาน_key'] = _generated.loc[_missing_key]
                # ป้องกันผลงานซ้ำภายในฐานข้อมูลเดียวกัน แต่ไม่ตัดรายการของอีกฐานข้อมูลทิ้ง
                # เพื่อให้ผลงานที่อยู่ทั้ง SCOPUS และ Web of Science ถูกนับในทั้งสองหมวดได้
                data['__Q_นับ'] = data['__Q']
                qmask = data['__Q'].isin(['Q1','Q2'])
                _dedup_key = data['__ฐานข้อมูลประเภท'].fillna('').astype(str) + '|' + data['__ผลงาน_key'].fillna('').astype(str)
                duplicate_q = qmask & _dedup_key.loc[qmask].duplicated(keep='first').reindex(data.index, fill_value=False)
                data.loc[duplicate_q, '__Q_นับ'] = ''
                st.info(f"พบผลงาน Scopus และ Web of Science Q1-Q2 ที่ไม่ซ้ำภายในแต่ละฐานข้อมูล {int((qmask & ~duplicate_q).sum()):,} รายการ จากข้อมูลที่เข้าเกณฑ์ {int(qmask.sum()):,} แถว")
                _wos_rows = data['__ฐานข้อมูลประเภท'].eq('WOS')
                _scopus_rows = data['__ฐานข้อมูลประเภท'].eq('SCOPUS')
                _wos_q1_ids=data.loc[_wos_rows & data['__Q_นับ'].eq('Q1'),'__รหัส'].map(clean)
                _wos_q2_ids=data.loc[_wos_rows & data['__Q_นับ'].eq('Q2'),'__รหัส'].map(clean)
                st.caption(f"ตรวจพบ Web of Science: {int(_wos_rows.sum()):,} แถว | Q1 {int(_wos_q1_ids[_wos_q1_ids.ne('')].nunique()):,} คน | Q2 {int(_wos_q2_ids[_wos_q2_ids.ne('')].nunique()):,} คน")
                st.caption(f"ยอดรวมที่คำนวณจากคอลัมน์ต้นฉบับ: SCOPUS Q1 {metrics(data)[3]:,} + Q2 {metrics(data)[5]:,} + Web of Science Q1 {metrics(data)[7]:,} + Q2 {metrics(data)[9]:,} = {metrics(data)[11]:,} คน")
                st.caption(f"ตรวจพบ Scopus: {int(_scopus_rows.sum()):,} แถว (Q1/Q2: {int((_scopus_rows & data['__Q'].isin(['Q1','Q2'])).sum()):,})")
                st.success(f'อ่านข้อมูลสำเร็จ {len(file_success)} จาก {len(files)} ไฟล์')
                with st.expander('รายละเอียดไฟล์ที่อ่านสำเร็จ'):
                    for msg in file_success:
                        st.write('• ' + msg)
                st.caption(f'รวมข้อมูลทั้งหมด {len(data):,} แถว')
                for level in ['ปริญญาโท', 'ปริญญาเอก']:
                    st.subheader(level)
                    st.dataframe(
                        hierarchy(data[data['__ระดับ'] == level]),
                        use_container_width=True,
                        hide_index=True
                    )
                st.subheader('สรุป Scopus Q1-Q2')
                st.dataframe(q_summary(data), use_container_width=True, hide_index=True)
                st.download_button(
                    'ดาวน์โหลด Excel สถิติผลงานตีพิมพ์',
                    data=make_excel(data, all_raw).getvalue(),
                    file_name='สถิติผลงานตีพิมพ์.xlsx',
                    mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                )
        except Exception as e:
            st.error(f'ไม่สามารถประมวลผลไฟล์ได้: {e}')
else:
    st.info('เลือกไฟล์ Excel ให้ครบก่อน จากนั้นกด “รันประมวลผลสถิติ” เพื่อสร้างตาราง')
