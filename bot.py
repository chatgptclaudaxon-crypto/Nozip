import gzip, sys, os, json, time, urllib.request, urllib.error, sqlite3, threading, io, re, unicodedata, uuid, zipfile
from difflib import SequenceMatcher
from datetime import datetime, timezone
from pathlib import Path
import fitz
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

TOKEN = os.getenv("BOT_TOKEN", "")
CHAT_ID = int(os.getenv("ALLOWED_CHAT_ID", "0"))
BASE = "https://api.telegram.org/bot" + TOKEN + "/"
DATA = Path(os.getenv("RAILWAY_VOLUME_MOUNT_PATH", "/data"))
DB = DATA / "literature.sqlite3"
BLOCKED = (".zip",".rar",".xls",".xlsx",".xlsm",".xlsb",".xlt",".xltx",".xltm",".xlam",".xla")
LIMIT = 20 * 1024 * 1024
MAX_PAGES = 5
MANIFEST_LIMIT = 1024 * 1024
MANIFEST_RAW_LIMIT = 16 * 1024 * 1024
MANIFEST_SUFFIX = ".literature.json.gz"

def api(method, **data):
    req = urllib.request.Request(BASE + method, json.dumps(data).encode(), {"Content-Type":"application/json"})
    with urllib.request.urlopen(req, timeout=65) as res:
        return json.load(res)["result"]

def download(file_id, size=0):
    if size and size > LIMIT:
        raise ValueError("20 MB limit")
    info = api("getFile", file_id=file_id)
    with urllib.request.urlopen("https://api.telegram.org/file/bot"+TOKEN+"/"+info["file_path"], timeout=65) as res:
        raw = res.read(LIMIT+1)
    if len(raw)>LIMIT:
        raise ValueError("20 MB limit")
    return raw

def reply(uid, text):
    api("sendMessage",chat_id=uid,text=text)

def send_document(uid, raw):
    boundary = uuid.uuid4().hex
    body = (f"--{boundary}\r\nContent-Disposition: form-data; name=\"chat_id\"\r\n\r\n{uid}\r\n"
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"document\"; filename=\"Adabiyotlar_tekshiruv.xlsx\"\r\n"
            "Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n").encode() + raw + f"\r\n--{boundary}--\r\n".encode()
    req = urllib.request.Request(BASE+"sendDocument",body,{"Content-Type":"multipart/form-data; boundary="+boundary})
    with urllib.request.urlopen(req, timeout=90) as res:
        json.load(res)

def conn():
    c=sqlite3.connect(DB, timeout=20)
    c.row_factory=sqlite3.Row
    return c

def init_db():
    DATA.mkdir(parents=True,exist_ok=True)
    with conn() as c:
        c.execute("PRAGMA journal_mode=WAL")
        c.execute("""CREATE TABLE IF NOT EXISTS pdfs(
            message_id INTEGER PRIMARY KEY, thread_id INTEGER, file_id TEXT, unique_id TEXT,
            name TEXT, size INTEGER, sent INTEGER, status TEXT DEFAULT 'queued', text TEXT DEFAULT '',
            method TEXT DEFAULT '')""")
        c.execute("""CREATE TABLE IF NOT EXISTS reports(
            user_id INTEGER, message_id INTEGER, file_id TEXT, size INTEGER,
            status TEXT DEFAULT 'queued', PRIMARY KEY(user_id,message_id))""")

    with conn() as c:
        c.execute("""CREATE TABLE IF NOT EXISTS history_jobs(
            user_id INTEGER, message_id INTEGER, payload TEXT,
            status TEXT DEFAULT 'queued', PRIMARY KEY(user_id,message_id))""")

def enqueue_pdf(msg):
    d=msg.get("document",{})
    with conn() as c:
        c.execute("INSERT OR IGNORE INTO pdfs(message_id,thread_id,file_id,unique_id,name,size,sent) VALUES(?,?,?,?,?,?,?)",
                  (msg["message_id"],msg.get("message_thread_id"),d["file_id"],d.get("file_unique_id",""),d.get("file_name","PDF"),d.get("file_size",0),msg.get("date",0)))

def pdf_text(raw):
    pages=[]; methods=set()
    with fitz.open(stream=raw,filetype="pdf") as pdf:
        if pdf.needs_pass:
            return "", "Parol bilan himoyalangan", "unreadable"
        for idx in range(min(len(pdf),MAX_PAGES)):
            page=pdf[idx]
            txt=page.get_text()
            if len(re.findall(r"\w",txt))<80:
                try:
                    ocr=page.get_text(textpage=page.get_textpage_ocr(language="uzb+rus+eng",dpi=150,full=True))
                    if len(ocr)>len(txt): txt=ocr; methods.add("OCR")
                except Exception:
                    methods.add("OCR muvaffaqiyatsiz")
            if txt.strip(): pages.append(txt[:12000]); methods.add("Matn")
    text="\n".join(pages)
    return text, ", ".join(sorted(methods)) or "Matn yo‘q", "indexed" if len(re.findall(r"\w",text))>=40 else "unreadable"

def process_pdf(row):
    status="unreadable"; txt=""; method=""
    try:
        if row["size"]>LIMIT: method="20 MB dan katta"
        else: txt,method,status=pdf_text(download(row["file_id"],row["size"]))
    except Exception as exc:
        method="PDF yuklash/o‘qish xatosi: "+type(exc).__name__
    with conn() as c:
        c.execute("UPDATE pdfs SET status=?,text=?,method=? WHERE message_id=?",(status,txt,method,row["message_id"]))
    print("PDF index:",status,flush=True)

CYR={
    "а":"a","б":"b","в":"v","г":"g","д":"d","е":"e","ё":"yo","ж":"j","з":"z","и":"i","й":"y","к":"k","л":"l","м":"m","н":"n","о":"o","п":"p","р":"r","с":"s","т":"t","у":"u","ф":"f","х":"x","ц":"ts","ч":"ch","ш":"sh","щ":"shch","ъ":"","ы":"y","ь":"","э":"e","ю":"yu","я":"ya","ў":"o","қ":"q","ғ":"g","ҳ":"h"
}
def norm(value):
    s=unicodedata.normalize("NFKC",str(value or "")).lower()
    s="".join(CYR.get(ch,ch) for ch in s)
    s=re.sub(r"['’‘ʻʼ`]", "", s)
    return " ".join(re.findall(r"[a-z0-9]+",s))

def surname_tokens(value):
    result=[]
    for part in re.split(r"[,;\n]",str(value or "")):
        words=norm(part).split()
        words=[w for w in words if len(w)>2 and not w.isdigit()]
        if words: result.append(words[0])
    return list(dict.fromkeys(result))

def title_score(title, text):
    q=norm(title); t=norm(text)
    if not q or not t: return 0
    if " "+q+" " in " "+t+" ": return 1
    words=q.split(); hay=t.split()
    if not hay: return 0
    # Only compare local windows containing at least one substantive title word.
    anchors={w for w in words if len(w)>=4}
    n=len(words); best=0
    for i,w in enumerate(hay):
        if w not in anchors: continue
        for start in range(max(0,i-n+1),i+1):
            for k in (max(1,n-1),n,n+1):
                win=" ".join(hay[start:start+k])
                best=max(best,SequenceMatcher(None,q,win,autojunk=False).ratio())
        if best>=.99: break
    return best

def judge(lit, rows):
    author=surname_tokens(lit["author"])
    year=re.search(r"\b(?:19|20)\d{2}\b",str(lit["year"] or ""))
    year=year.group() if year else ""
    best=None
    for row in rows:
        name_score=title_score(lit["title"],row["name"])
        content_score=title_score(lit["title"],row["text"])
        if max(name_score,content_score)<.72: continue
        words=set(norm(row["text"]).split())
        matched=[a for a in author if a in words]
        year_ok=bool(year and year in words)
        verified=(row["status"]=="indexed" and content_score>=.92 and bool(author) and len(matched)==len(author) and year_ok)
        rank=(int(verified), .8*content_score + .2*name_score + .25*len(matched)/max(1,len(author))+.12*year_ok)
        if best is None or rank>best[0]:
            best=(rank,row,verified,content_score,matched,year_ok,name_score)
    if not best: return None
    _,row,verified,score,matched,year_ok,fn=best
    evidence=f"Matndagi nom: {score:.0%}; muallif: {len(matched)}/{len(author)}; yil: {'topildi' if year_ok else 'tasdiqlanmadi'}; {row['method']}"
    if row["status"]!="indexed": evidence="PDF matni tekshirilmadi; "+row["method"]
    if fn>=.72 and score<.72: evidence="Fayl nomi o‘xshash; "+evidence
    return ("To‘liq mos" if verified else "Qisman mos / tekshirilsin",row,evidence)

def safe_cell(c,value):
    c.value=str(value)
    c.data_type="s"

def make_report(raw,rows,chat):
    # Prevent unusually large decompressed XLSX inputs.
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        if sum(i.file_size for i in z.infolist())>100*1024*1024: raise ValueError("Workbook too large")
    wb=openpyxl.load_workbook(io.BytesIO(raw), keep_links=False)
    count={"green":0,"yellow":0,"red":0}; matched_files=set(); found_sheet=False
    unavailable=sum(r["status"]!="indexed" for r in rows)
    for sheet in wb:
        header=None
        for rid in range(1,min(sheet.max_row,30)+1):
            cells={norm(c.value):c.column for c in sheet[rid] if c.value is not None}
            tc=cells.get("adabiyot nomi"); ac=cells.get("muallif lar") or cells.get("mualliflar") or cells.get("muallif")
            yc=cells.get("nashr yili")
            if tc and ac and yc: header=(rid,tc,ac,yc);break
        if not header: continue
        found_sheet=True
        hdr,tc,ac,yc=header
        start=sheet.max_column+1
        for i,label in enumerate(("PDF holati","PDF fayli","Telegram havolasi","Moslik dalili"),start):
            c=sheet.cell(hdr,i,label);c.font=Font(bold=True,color="FFFFFF");c.fill=PatternFill("solid",fgColor="315B72");c.alignment=Alignment(wrap_text=True)
        for r in range(hdr+1,sheet.max_row+1):
            title=sheet.cell(r,tc).value;author=sheet.cell(r,ac).value;year=sheet.cell(r,yc).value
            if not isinstance(title,str) or not title.strip() or not (author or year): continue
            result=judge({"title":title,"author":author,"year":year},rows)
            if result:
                status,pdf,evidence=result
                color="green" if status=="To‘liq mos" else "yellow"
                if color=="green": matched_files.add(pdf["unique_id"] or str(pdf["message_id"]))
                safe_cell(sheet.cell(r,start+1),pdf["name"])
                username=chat.get("username")
                cid=str(chat["id"])
                link=f"https://t.me/{username}/{pdf['message_id']}" if username else (f"https://t.me/c/{cid[4:]}/{pdf['message_id']}" if cid.startswith("-100") else "")
                if link:
                    c=sheet.cell(r,start+2,"Xabarni ochish");c.hyperlink=link;c.style="Hyperlink"
                safe_cell(sheet.cell(r,start+3),evidence)
            else:
                status="Indeksda topilmadi" if rows else "Indeks hali bo‘sh"
                color="red" if rows else "yellow"
                safe_cell(sheet.cell(r,start+3),f"Indeks: {len(rows)} PDF; {unavailable} ta matni tasdiqlanmagan. Eski tarix avtomatik qamralmagan.")
            c=sheet.cell(r,start,status);c.fill=PatternFill("solid",fgColor={"green":"C6EFCE","yellow":"FFEB9C","red":"FFC7CE"}[color]);c.alignment=Alignment(wrap_text=True)
            sheet.cell(r,start+3).alignment=Alignment(wrap_text=True)
            count[color]+=1
        for i,w in enumerate((30,46,23,72),start):
            sheet.column_dimensions[openpyxl.utils.get_column_letter(i)].width=w
    if not found_sheet or not sum(count.values()): raise ValueError("Jadval sarlavhalari yoki adabiyotlar topilmadi")
    output=io.BytesIO();wb.save(output)
    return output.getvalue(),count,len(matched_files)

def permitted(uid):
    configured=os.getenv("REPORT_USER_ID","").strip()
    if configured: return str(uid)==configured
    return api("getChatMember",chat_id=CHAT_ID,user_id=uid).get("status")=="creator"

def read_manifest(raw):
    if len(raw)>MANIFEST_LIMIT:
        raise ValueError("Manifest too large")
    with gzip.GzipFile(fileobj=io.BytesIO(raw)) as f:
        decoded=f.read(MANIFEST_RAW_LIMIT+1)
    if len(decoded)>MANIFEST_RAW_LIMIT: raise ValueError("Manifest decompressed limit")
    data=json.loads(decoded)
    if data.get("format")!="nozip-history-v1" or int(data["chat_id"])!=CHAT_ID:
        raise ValueError("Incorrect group or format")
    entries=data["pdfs"]
    if not isinstance(entries,list) or not 1<=len(entries)<=500:
        raise ValueError("Invalid entry count")
    seen=set()
    for x in entries:
        mid=x["id"]
        if type(mid)!=int or not 0<mid<2147483648 or mid in seen:
            raise ValueError("Invalid or duplicate message ID")
        seen.add(mid)
        name=x["name"]
        evidence=x["text"]
        if not isinstance(name,str) or not name.lower().endswith(".pdf") or len(name)>300:
            raise ValueError("Invalid PDF name")
        if not isinstance(evidence,str) or len(evidence)>61000:
            raise ValueError("Invalid text")
        if type(x.get("size",0))!=int or x.get("size",0)<0:
            raise ValueError("Invalid size")
        if type(x.get("sent",0))!=int or x.get("sent",0)<0:
            raise ValueError("Invalid date")
    return entries

def import_manifest(raw):
    entries=read_manifest(raw)
    counts={"indexed":0,"unreadable":0,"existing":0}
    with conn() as c:
        for x in entries:
            old=c.execute("SELECT * FROM pdfs WHERE message_id=?",(x["id"],)).fetchone()
            evidence=x["text"].strip()
            status="indexed" if len(re.findall(r"\w",evidence))>=40 else "unreadable"
            if old and norm(old["name"])!=norm(x["name"]):
                raise ValueError("Existing message name differs")
            if old and (old["status"]=="indexed" or status!="indexed"):
                counts["existing"]+=1
                continue
            method="Offline PDF titul/matn importi" if status=="indexed" else "Offline eksport: matn tasdiqlanmagan"
            if old:
                # Preserve Telegram identifiers acquired by the live bot.
                c.execute("UPDATE pdfs SET status=?,text=?,method=? WHERE message_id=?",
                          (status,evidence,method,x["id"]))
            else:
                c.execute("""INSERT INTO pdfs(message_id,file_id,unique_id,name,size,sent,status,text,method)
                    VALUES(?,?,?,?,?,?,?,?,?)""",(x["id"],"","",x["name"],x.get("size",0),x.get("sent",0),status,evidence,method))
            counts[status]+=1
    return counts

def prepare_history(export_path):
    # Telegram Desktop: Export chat history -> JSON and Files.
    # This mode uses only local files, no bot token, network or Railway.
    export_path=Path(export_path).resolve()
    root=export_path.parent
    export=json.loads(export_path.read_text(encoding="utf-8-sig"))
    if not isinstance(export.get("messages"),list):
        raise ValueError("Export one group, not all Telegram account data")
    if export.get("type") not in ("private_supergroup","public_supergroup","private_channel","public_channel"):
        raise ValueError("Expected a supergroup export")
    cid=int(export["id"])
    cid=cid if cid<0 else int("-100"+str(cid))
    entries=[]
    seen=set()
    for msg in export["messages"]:
        name=str(msg.get("file_name") or Path(str(msg.get("file",""))).name)
        if not name.lower().endswith(".pdf"):
            continue
        mid=int(msg["id"])
        if mid in seen: continue
        seen.add(mid)
        path=(root/str(msg.get("file",""))).resolve()
        evidence=""
        size=int(msg.get("file_size") or 0)
        if path.is_relative_to(root) and path.is_file():
            size=path.stat().st_size
            try:
                with fitz.open(path) as pdf:
                    if not pdf.needs_pass:
                        pages=[]
                        for idx in range(min(len(pdf),MAX_PAGES)):
                            page=pdf[idx]
                            txt=page.get_text()
                            if len(re.findall(r"\w",txt))<80:
                                try:
                                    ocr=page.get_text(textpage=page.get_textpage_ocr(language="uzb+rus+eng",dpi=150,full=True))
                                    if len(ocr)>len(txt): txt=ocr
                                except Exception: pass
                            if txt.strip(): pages.append(txt[:12000])
                        evidence="\n".join(pages)
            except Exception: pass
        entries.append({"id":mid,"name":name,"text":evidence,"size":size,"sent":int(msg.get("date_unixtime") or 0)})
    if not entries:
        raise ValueError("No PDF entries in group export")
    batch=[];part=0
    def encode(items):
        return gzip.compress(json.dumps({"format":"nozip-history-v1","chat_id":cid,"pdfs":items},ensure_ascii=False,separators=(",",":")).encode("utf-8"),mtime=0)
    def emit(items):
        nonlocal part
        part+=1
        raw=encode(items)
        if len(raw)>MANIFEST_LIMIT: raise ValueError("Manifest part too large")
        out=root/f"history-{part:03d}{MANIFEST_SUFFIX}"
        out.write_bytes(raw)
        print(out.name,len(items),"PDF records",len(raw),"bytes")
    for item in entries:
        candidate=batch+[item]
        if batch and (len(candidate)>200 or len(encode(candidate))>MANIFEST_LIMIT):
            emit(batch);batch=[]
        batch.append(item)
    if batch: emit(batch)
    print("Prepared",len(entries),"PDF records; PDFs were not uploaded.")

def worker(chat):
    while True:
        try:
            with conn() as c:
                row=c.execute("SELECT * FROM pdfs WHERE status='queued' ORDER BY message_id LIMIT 1").fetchone()
                job=c.execute("SELECT * FROM reports WHERE status='queued' ORDER BY message_id LIMIT 1").fetchone()
            if row:
                process_pdf(row); continue
            if job:
                uid=job["user_id"]
                try:
                    if not permitted(uid): raise PermissionError()
                    with conn() as c: rows=c.execute("SELECT * FROM pdfs ORDER BY message_id").fetchall()
                    raw,counts,unique_count=make_report(download(job["file_id"],job["size"]),rows,chat)
                    send_document(uid,raw)
                    reply(uid,f"Tekshiruv yakunlandi: {sum(counts.values())} qator. To‘liq mos: {counts['green']}; qisman/noaniq: {counts['yellow']}; indeksda topilmadi: {counts['red']}. To‘liq mos noyob PDF: {unique_count}. Indeks: {len(rows)} PDF xabari. Natija faqat indekslangan xabarlarni qamraydi.")
                    state="done"
                except Exception as exc:
                    state="failed"
                    print("Report failed:",type(exc).__name__,flush=True)
                    try: reply(uid,"Hisobot tayyorlanmadi. .xlsx faylida Adabiyot nomi, Muallif(lar) va Nashr yili ustunlari borligini hamda fayl hajmi 20 MB dan kichikligini tekshiring.")
                    except Exception: pass
                with conn() as c: c.execute("UPDATE reports SET status=? WHERE user_id=? AND message_id=?",(state,uid,job["message_id"]))
                continue
        except Exception as exc:
            print("Literature worker error:",type(exc).__name__,flush=True)
        time.sleep(2)

def list_unreadable(uid):
    with conn() as c:
        rows=c.execute("SELECT message_id,name,size,method FROM pdfs WHERE status='unreadable' ORDER BY message_id").fetchall()
    if not rows:
        reply(uid,"Matni tasdiqlanmagan PDF yo‘q.");return
    header=f"Matni tasdiqlanmagan PDF: {len(rows)} ta."
    body=header
    cid=str(CHAT_ID)
    for i,r in enumerate(rows,1):
        link=f"\nhttps://t.me/c/{cid[4:]}/{r['message_id']}" if cid.startswith("-100") else ""
        size=f" ({r['size']/1048576:.1f} MB)" if r["size"] else ""
        line=f"\n\n{i}. {r['name']}{size}\n{r['method']}{link}"
        if len(body)+len(line)>3500:
            reply(uid,body);body="Davomi:"+line
        else:
            body+=line
    if body: reply(uid,body)

def private_message(msg):
    uid=msg["chat"]["id"]
    if not permitted(uid):
        if msg.get("text","").startswith("/start"):
            reply(uid,f"Hisobotga kirish cheklangan. Telegram ID: {uid}. Mas’ul shaxs REPORT_USER_ID ni sozlashi kerak.")
        return
    doc=msg.get("document",{})
    if msg.get("text","").startswith("/start"):
        reply(uid,"Adabiyotlar nazorati. .xlsx ro‘yxatini yuboring: bot guruhda indekslangan PDF fayllarni solishtirib, rangli Excel hisobotini qaytaradi. /stats — indeks holati. /unreadable — matni tasdiqlanmagan PDFlar. Eski PDF: bir martalik offline indeks fayli orqali import qilinadi.")
    elif msg.get("text","").startswith("/history"):
        reply(uid,"Tarix importi offline rejimda. Railway PDF yuklamaydi. Tayyor .literature.json.gz indeks faylini yuboring.")
    elif doc.get("file_name","").lower().endswith(MANIFEST_SUFFIX):
        size=doc.get("file_size",0)
        if not 0<size<=MANIFEST_LIMIT:
            reply(uid,"Tarix indeksi hajmi 1 MB dan oshmasligi kerak.");return
        try:
            raw=download(doc["file_id"],size)
            counts=import_manifest(raw)
            reply(uid,f"Offline tarix importi: {sum(counts.values())}; o‘qilgan: {counts['indexed']}; matni tasdiqlanmagan: {counts['unreadable']}; oldin mavjud: {counts['existing']}. PDF fayllar Railway orqali yuklanmadi.")
            print("Offline manifest imported",len(raw),"bytes",json.dumps(counts),flush=True)
        except Exception as exc:
            print("Offline manifest rejected:",type(exc).__name__,flush=True)
            reply(uid,"Tarix indeksi qabul qilinmadi. Guruh va formatni tekshiring.")
    elif msg.get("text","").split(maxsplit=1)[0:1] == ["/unreadable"]:
        list_unreadable(uid)
    elif msg.get("text","").startswith("/stats"):
        with conn() as c: counts=dict(c.execute("SELECT status, COUNT(*) FROM pdfs GROUP BY status").fetchall())
        reply(uid,f"PDF indeks: {sum(counts.values())}; o‘qilgan: {counts.get('indexed',0)}; navbatda: {counts.get('queued',0)}; o‘qilmagan: {counts.get('unreadable',0)}. Faqat bot ko‘rgan PDF fayllar.")
    elif doc.get("file_name","").lower().endswith(".xlsx"):
        if doc.get("file_size",0)>LIMIT: reply(uid,"Excel hajmi 20 MB dan oshmasligi kerak.");return
        with conn() as c:
            c.execute("INSERT OR IGNORE INTO reports(user_id,message_id,file_id,size) VALUES(?,?,?,?)",(uid,msg["message_id"],doc["file_id"],doc.get("file_size",0)))
        reply(uid,"Excel qabul qilindi. Indeksdagi PDF fayllar bilan solishtiraman.")
    elif doc:
        reply(uid,"Adabiyotlar ro‘yxatini .xlsx formatida yuboring. PDF fayllar guruhdan indekslanadi.")

def main():
    if not TOKEN or not CHAT_ID: raise SystemExit("Bot configuration missing")
    me=api("getMe")
    expected=os.getenv("EXPECTED_BOT_USERNAME","").lstrip("@")
    if expected and me["username"].lower()!=expected.lower(): raise SystemExit("Unexpected bot identity")
    chat=api("getChat",chat_id=CHAT_ID)
    title=os.getenv("EXPECTED_CHAT_TITLE")
    if title and chat.get("title")!=title: raise SystemExit("Unexpected chat title")
    member=api("getChatMember",chat_id=CHAT_ID,user_id=me["id"])
    if member["status"]!="creator" and not member.get("can_delete_messages"): raise SystemExit("Bot needs delete messages permission")
    init_db()
    threading.Thread(target=worker,args=(chat,),daemon=True).start()
    print("Moderator and literature index ready",flush=True)
    offset=0;last_health=0
    while True:
        try:
            updates=api("getUpdates",offset=offset,timeout=45,allowed_updates=["message","edited_message"])
            if not last_health or time.monotonic()-last_health>=300:
                print("Telegram polling healthy",flush=True);last_health=time.monotonic()
            for update in updates:
                msg=update.get("message") or update.get("edited_message") or {}
                doc=msg.get("document") or {}
                cid=msg.get("chat",{}).get("id")
                if cid==CHAT_ID:
                    archive=doc.get("file_name","").lower().endswith(BLOCKED)
                    topic_edit="forum_topic_edited" in msg
                    membership_notice="new_chat_members" in msg or "left_chat_member" in msg
                    if archive or topic_edit or membership_notice:
                        try:
                            api("deleteMessage",chat_id=CHAT_ID,message_id=msg["message_id"])
                            print("Topic edit notice deleted" if topic_edit else "Membership notice deleted" if membership_notice else "Blocked file deleted",flush=True)
                        except urllib.error.HTTPError as e: print("Delete failed:",e.code,flush=True)
                    elif doc and (doc.get("file_name","").lower().endswith(".pdf") or doc.get("mime_type")=="application/pdf"):
                        enqueue_pdf(msg)
                elif msg.get("chat",{}).get("type")=="private":
                    try: private_message(msg)
                    except Exception as exc: print("Private handler error:",type(exc).__name__,flush=True)
                offset=update["update_id"]+1
        except urllib.error.HTTPError as e:
            print("Telegram polling HTTP error:",e.code,flush=True);last_health=0
            time.sleep(10 if e.code in (409,429) else 5)
        except Exception as e:
            print("Polling error:",type(e).__name__,flush=True);last_health=0;time.sleep(5)

if __name__=="__main__":
    if len(sys.argv)==3 and sys.argv[1]=="--prepare-history":
        prepare_history(sys.argv[2])
    else:
        main()
