import os, re, sys, csv, time, threading, queue, subprocess, importlib.util, traceback, urllib.parse
from pathlib import Path
from io import BytesIO
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

SHEET = "Supplier's Listing"
LINK_COL = 17       # Q
PHOTO_COL = 1       # A
EMU_PER_PIXEL = 9525

def ensure(pkg, mod=None):
    if importlib.util.find_spec(mod or pkg) is None:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--user", pkg])

def clean(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()

def absolute(page_url, u):
    if not u: return ""
    u = u.strip()
    if u.startswith("//"): u = "https:" + u
    return urllib.parse.urljoin(page_url, u)

def collect_image_candidates(page):
    # Prioritize explicit social/product metadata, then structured product image, then gallery images.
    vals = page.evaluate("""() => {
      const out=[];
      const add=(u,kind)=>{if(u) out.push({u:String(u).trim(),kind});};
      for (const sel of [
        'meta[property="og:image"]','meta[property="og:image:secure_url"]',
        'meta[name="twitter:image"]','meta[itemprop="image"]'
      ]) document.querySelectorAll(sel).forEach(e=>add(e.content,'meta'));
      document.querySelectorAll('script[type="application/ld+json"]').forEach(s=>{
        try {
          const walk=x=>{
            if(Array.isArray(x)) return x.forEach(walk);
            if(x&&typeof x==='object'){
              let t=x['@type']; if((t==='Product'||(Array.isArray(t)&&t.includes('Product')))&&x.image){
                const a=x.image; (Array.isArray(a)?a:[a]).forEach(v=>add(typeof v==='string'?v:(v&&v.url),'jsonld'));
              }
              Object.values(x).forEach(walk);
            }
          }; walk(JSON.parse(s.textContent||'{}'));
        } catch(e){}
      });
      const imgs=[...document.images].map(i=>{
        let ss=(i.getAttribute('srcset')||i.getAttribute('data-srcset')||'').split(',')
          .map(x=>x.trim().split(/\\\\s+/)).filter(x=>x[0]);
        ss.sort((a,b)=>parseInt((b[b.length-1]||'').replace(/\\\\D/g,''))-parseInt((a[a.length-1]||'').replace(/\\\\D/g,'')));
        return {u:(ss.length?ss[0][0]:'')||i.getAttribute('data-zoom-image')||
          i.getAttribute('data-large-image')||i.getAttribute('data-original')||
          i.getAttribute('data-src')||i.getAttribute('data-lazy-src')||i.currentSrc||i.src,
          alt:i.alt||'', cls:String(i.className||''), w:i.naturalWidth||i.width||0,h:i.naturalHeight||i.height||0};
      });
      imgs.sort((a,b)=>(b.w*b.h)-(a.w*a.h));
      imgs.forEach(i=>{if(!/logo|icon|sprite|payment|flag|banner/i.test(i.alt+' '+i.cls)) add(i.u,'img');});
      return out;
    }""")
    out=[]; seen=set()
    for x in vals:
        u=absolute(page.url,x.get("u",""))
        if not u or u in seen: continue
        seen.add(u)
        if u.startswith(("data:","blob:")): continue
        if re.search(r"\.(?:svg|gif)(?:[?#]|$)",u,re.I): continue
        out.append((u,x.get("kind","")))
    return out

def download_candidate(context, page, url):
    headers={"Referer":page.url,"Accept":"image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8"}
    try:
        r=context.request.get(url,headers=headers,timeout=35000)
        b=r.body()
        if r.ok and len(b)>1200:
            ct=r.headers.get("content-type","").lower()
            if ct.startswith("image/") or b[:3]==b'\xff\xd8\xff' or b[:4]==b'\x89PNG' or b[:4]==b'RIFF':
                return b
    except: pass
    # Fallback through the loaded page's browser session.
    try:
        import base64
        v=page.evaluate("""async u=>{
          try{const r=await fetch(u,{credentials:'include',mode:'cors'});if(!r.ok)return null;
          const b=await r.blob();const x=await new Promise((ok,no)=>{const f=new FileReader();f.onload=()=>ok(f.result.split(',')[1]);f.onerror=no;f.readAsDataURL(b)});return x;
          }catch(e){return null}
        }""",url)
        if v:
            b=base64.b64decode(v)
            if len(b)>1200:return b
    except: pass
    return None

def cell_pixels(ws, row, col):
    letter=__import__("openpyxl").utils.get_column_letter(col)
    width=ws.column_dimensions[letter].width
    if width is None: width=8.43
    # Excel column width -> approximate pixels
    px=int(width*7+5)
    h=ws.row_dimensions[row].height
    if h is None: h=15
    return max(20,px), max(20,int(h*96/72))

def insert_centered_image(ws, row, data, XLImage, AnchorMarker, OneCellAnchor, XDRPositiveSize2D, Side, Border):
    from PIL import Image as PIL
    im=PIL.open(BytesIO(data))
    im.load()
    # Convert unsupported formats to PNG/JPEG bytes that Excel can embed.
    if im.mode not in ("RGB","RGBA"):
        im=im.convert("RGB")
        buf=BytesIO(); im.save(buf,format="PNG"); data=buf.getvalue()
    stream=BytesIO(data)
    pic=XLImage(stream)
    cw,ch=cell_pixels(ws,row,PHOTO_COL)
    margin=10
    maxw=max(10,cw-2*margin); maxh=max(10,ch-2*margin)
    scale=min(maxw/pic.width,maxh/pic.height,1.0)
    pic.width=max(1,pic.width*scale); pic.height=max(1,pic.height*scale)
    xoff=int(max(0,(cw-pic.width)/2)*EMU_PER_PIXEL)
    yoff=int(max(0,(ch-pic.height)/2)*EMU_PER_PIXEL)
    anchor=OneCellAnchor()
    anchor._from=AnchorMarker(col=PHOTO_COL-1,colOff=xoff,row=row-1,rowOff=yoff)
    anchor.ext=XDRPositiveSize2D(cx=int(pic.width*EMU_PER_PIXEL),cy=int(pic.height*EMU_PER_PIXEL))
    pic.anchor=anchor
    ws.add_image(pic)
    side=Side(style="thin",color="B7B7B7")
    ws.cell(row,PHOTO_COL).border=Border(left=side,right=side,top=side,bottom=side)
    return stream, im.size

def run_workbook(filepath, progress):
    ensure("openpyxl")
    ensure("pillow","PIL")
    ensure("playwright")
    import openpyxl
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.styles import Border, Side
    from playwright.sync_api import sync_playwright

    wb=openpyxl.load_workbook(filepath)
    if SHEET not in wb.sheetnames:
        raise RuntimeError(f"Worksheet '{SHEET}' not found. Available sheets: {', '.join(wb.sheetnames)}")
    ws=wb[SHEET]
    rows=[(r,clean(ws.cell(r,LINK_COL).value)) for r in range(2,ws.max_row+1) if clean(ws.cell(r,LINK_COL).value)]
    if not rows: raise RuntimeError("No links found in column Q.")
    out=Path(filepath).with_name(Path(filepath).stem+"_PHOTOS_COMPLETED.xlsx")
    logp=Path(filepath).with_name(Path(filepath).stem+"_photo_lookup_log.csv")
    streams=[]; logs=[]; success=0; failed=0; skipped=0
    progress(f"{len(rows)} links found in column Q. Launching Chrome…")
    with sync_playwright() as p:
        browser=p.chromium.launch(channel="chrome",headless=False)
        context=browser.new_context(ignore_https_errors=True)
        page=context.new_page()
        page.set_viewport_size({"width":1440,"height":950})
        for i,(r,url) in enumerate(rows,1):
            progress(f"{i}/{len(rows)} — opening row {r}")
            status="FAILED"; used=""; dims=""
            try:
                if not url.lower().startswith(("http://","https://")):
                    raise ValueError("Column Q value is not a valid http(s) URL")
                page.goto(url,wait_until="domcontentloaded",timeout=60000)
                try: page.wait_for_load_state("networkidle",timeout=7000)
                except: pass
                page.wait_for_timeout(500)
                candidates=collect_image_candidates(page)
                # If first image is a tiny icon or placeholder, try subsequent gallery candidates.
                for image_url,kind in candidates[:20]:
                    data=download_candidate(context,page,image_url)
                    if not data: continue
                    try:
                        from PIL import Image as PIL
                        test=PIL.open(BytesIO(data)); test.load()
                        if test.width<100 or test.height<100: continue
                        stream,size=insert_centered_image(ws,r,data,XLImage,AnchorMarker,OneCellAnchor,XDRPositiveSize2D,Side,Border)
                        streams.append(stream); used=image_url; dims=f"{size[0]}x{size[1]}"
                        status="PHOTO INSERTED";success+=1;break
                    except Exception: continue
                if status!="PHOTO INSERTED":
                    failed+=1
                    status="NO VALID PRODUCT IMAGE FOUND"
            except Exception as e:
                failed+=1;status="ERROR: "+str(e)[:180]
            logs.append([r,url,status,used,dims])
        browser.close()
    wb.save(out)
    with open(logp,"w",newline="",encoding="utf-8-sig") as f:
        w=csv.writer(f);w.writerow(["Excel row","Source URL (column Q)","Result","Image URL used","Original image dimensions"]);w.writerows(logs)
    return out,logp,len(rows),success,failed

class App:
    def __init__(self,root):
        self.root=root;root.title("CRV Photo Processor")
        root.geometry("740x350");root.resizable(False,False)
        f=ttk.Frame(root,padding=20);f.pack(fill="both",expand=True)
        ttk.Label(f,text="CRV Photo Processor",font=("Segoe UI",16,"bold")).pack(anchor="w")
        ttk.Label(f,text="Reads product links from column Q, opens each page, downloads the product photo and inserts it in column A, centred inside the existing cell with a subtle border.",wraplength=690).pack(anchor="w",pady=(8,16))
        row=ttk.Frame(f);row.pack(fill="x");self.file=tk.StringVar()
        ttk.Entry(row,textvariable=self.file).pack(side="left",fill="x",expand=True)
        ttk.Button(row,text="Browse…",command=self.browse).pack(side="left",padx=8)
        self.bar=ttk.Progressbar(f,mode="indeterminate");self.bar.pack(fill="x",pady=(20,8))
        self.status=tk.StringVar(value="Select CRV_ROGUE.xlsx to begin.")
        ttk.Label(f,textvariable=self.status,wraplength=690).pack(anchor="w")
        ttk.Label(f,text="Row heights and column widths are never changed. The original workbook is not overwritten. A CSV audit log is also created.",wraplength=690).pack(anchor="w",pady=12)
        self.btn=ttk.Button(f,text="Start photo extraction",command=self.start);self.btn.pack(anchor="e",pady=8)
        self.q=queue.Queue();root.after(250,self.poll)
    def browse(self):
        x=filedialog.askopenfilename(filetypes=[("Excel workbook","*.xlsx;*.xlsm")])
        if x:self.file.set(x)
    def start(self):
        p=Path(self.file.get().strip().strip('"'))
        if not p.exists():messagebox.showwarning("Select workbook","Choose your CRV Excel file.");return
        self.btn.config(state="disabled");self.bar.start(12)
        threading.Thread(target=self.worker,args=(p,),daemon=True).start()
    def worker(self,p):
        try:self.q.put(("done",run_workbook(p,lambda s:self.q.put(("status",s)))))
        except Exception as e:self.q.put(("error",str(e)+"\n\n"+traceback.format_exc()))
    def poll(self):
        try:
            while True:
                k,v=self.q.get_nowait()
                if k=="status":self.status.set(v)
                elif k=="done":
                    self.bar.stop();self.btn.config(state="normal")
                    out,log,n,ok,bad=v
                    self.status.set(f"Finished: {ok} photos inserted; {bad} links need review.")
                    messagebox.showinfo("Completed",f"Links processed: {n}\nPhotos inserted: {ok}\nFailed/needs review: {bad}\n\nWorkbook:\n{out}\n\nAudit log:\n{log}")
                else:
                    self.bar.stop();self.btn.config(state="normal");messagebox.showerror("Failed",v)
        except queue.Empty:pass
        self.root.after(250,self.poll)

if __name__=="__main__":
    root=tk.Tk();App(root);root.mainloop()
