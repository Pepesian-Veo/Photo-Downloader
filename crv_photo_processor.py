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

def column_number(value):
    value = clean(value).upper()
    if value.isdigit(): return int(value)
    if not re.fullmatch(r"[A-Z]{1,3}", value):
        raise ValueError(f"Invalid Excel column: {value}")
    n = 0
    for ch in value: n = n * 26 + ord(ch) - 64
    return n

def click_supplier_search(page):
    # Open a likely search control without clicking arbitrary icon buttons.
    selectors = [
        'button[aria-label*="search" i]', 'a[aria-label*="search" i]',
        '[title*="search" i]', '[data-search-toggle]',
        'button.header__icon--search', 'summary.header__icon--search',
        '.search-modal__toggle', '.site-header__search-toggle',
        'button[class*="search" i]', 'a[class*="search" i]'
    ]
    for sel in selectors:
        try:
            loc=page.locator(sel).first
            if loc.count() and loc.is_visible():
                loc.click(timeout=3000)
                page.wait_for_timeout(250)
                return True
        except: pass
    return False

def _visible_search_field(page):
    selectors = [
        'form[role="search"] input:not([type="hidden"])',
        'input[type="search"]:visible', 'input[name="q"]:visible',
        'input[name="query"]:visible', 'input[placeholder*="search" i]:visible',
        'input[aria-label*="search" i]:visible',
        'form[action*="search" i] input:not([type="hidden"]):visible'
    ]
    for sel in selectors:
        try:
            loc=page.locator(sel).first
            if loc.count() and loc.is_visible() and loc.is_enabled(): return loc
        except: pass
    return None

def _is_search_or_nonproduct_url(url):
    try:
        u=urllib.parse.urlparse(url)
        path=u.path.lower().rstrip('/')
        query=u.query.lower()
        if any(x in path for x in ('/search','/collections','/category','/categories','/shop','/catalog','/pages/')):
            return True
        if any(x in query for x in ('q=','query=','search=','s=')):
            return True
        return False
    except Exception:
        return True

def _extract_search_results(page, sku):
    # Only collect links inside product-like cards. Never score a URL/query string
    # as a match: the SKU in the search URL is not proof of a product match.
    data=page.evaluate(r'''(sku) => {
      const norm=s=>(s||'').replace(/\s+/g,' ').trim();
      const selectors=[
        '[class*="product-card" i]','[class*="product-item" i]','[class*="grid__item" i]',
        'li.product','article.product','[data-product-id]','[data-product-handle]'
      ];
      const found=[]; const seen=new Set();
      for(const sel of selectors){
        document.querySelectorAll(sel).forEach(card=>{
          const text=norm(card.innerText||'');
          // Product-card membership is the signal; the product page must independently verify the SKU.
          card.querySelectorAll('a[href]').forEach(a=>{
            const href=a.href;
            if(!href || seen.has(href)) return;
            seen.add(href); found.push({href,text,anchor:norm(a.innerText||a.getAttribute('aria-label')||'')});
          });
        });
      }
      return found;
    }''', sku)
    scored=[]; seen=set()
    pattern=re.compile(r'(?<![A-Za-z0-9])'+re.escape(sku)+r'(?![A-Za-z0-9])',re.I)
    for item in data:
        href=item.get('href','')
        if not href.startswith(('http://','https://')) or _is_search_or_nonproduct_url(href): continue
        # Never use the SKU in the URL/query as verification; page verification follows.
        if href not in seen: seen.add(href); scored.append(href)
    return scored

def search_supplier_sku(page, base_url, sku):
    # Use the visible supplier search UI. A search results page is never itself
    # accepted as a product page.
    page.goto(base_url, wait_until="domcontentloaded", timeout=60000)
    try: page.wait_for_load_state("networkidle", timeout=4000)
    except: pass
    click_supplier_search(page)
    field=_visible_search_field(page)
    if field is None:
        raise RuntimeError("Could not identify a visible supplier search field. This supplier may need a saved search profile.")
    form=field.locator("xpath=ancestor::form[1]")
    field.fill(sku,timeout=10000)
    submitted=False
    try:
        submit=form.locator('button[type="submit"],input[type="submit"],button:not([type]),button[aria-label*="search" i]').first
        if submit.count() and submit.is_visible():
            submit.click(timeout=7000); submitted=True
    except: pass
    if not submitted:
        try: field.press("Enter",timeout=5000); submitted=True
        except: pass
    if not submitted: raise RuntimeError("Search form could not be submitted.")
    try: page.wait_for_load_state("domcontentloaded",timeout=15000)
    except: pass
    try: page.wait_for_timeout(1200)
    except: pass
    # Do not let the search-results URL itself become a candidate.
    if _is_search_or_nonproduct_url(page.url):
        urls=_extract_search_results(page,sku)
    else:
        urls=[page.url] if page.url.startswith(('http://','https://')) else []
    return urls,True

def page_contains_sku(page, sku):
    # Strict product-page verification: SKU must appear in product-specific
    # structured data or a clearly labelled SKU/MPN/GTIN field. No generic
    # page-text fallback (which can match search terms/recommendations).
    try:
        identifiers=page.evaluate(r'''() => {
          const out=[]; const add=v=>{if(v!==undefined&&v!==null&&String(v).trim())out.push(String(v).trim());};
          document.querySelectorAll('script[type="application/ld+json"]').forEach(s=>{
            try{const walk=x=>{if(Array.isArray(x))return x.forEach(walk);if(x&&typeof x==='object'){
              const t=x['@type']; if(t==='Product'||(Array.isArray(t)&&t.includes('Product'))){
                add(x.sku);add(x.mpn);add(x.gtin);add(x.gtin8);add(x.gtin12);add(x.gtin13);add(x.gtin14);
              } Object.values(x).forEach(walk);
            }};walk(JSON.parse(s.textContent||'{}'));}catch(e){}
          });
          for(const sel of ['[itemprop="sku"]','[itemprop="mpn"]','[data-sku]','[data-product-sku]','.sku','.product-sku','[class*="variant-sku" i]']){
            document.querySelectorAll(sel).forEach(e=>{add(e.getAttribute('content'));add(e.getAttribute('data-sku'));add(e.getAttribute('data-product-sku'));add(e.innerText);});
          }
          // Labelled product identifier text only; avoid scanning the whole page.
          const nodes=[...document.querySelectorAll('main label,main dt,main th,main [class*="sku" i],main [id*="sku" i]')];
          nodes.forEach(e=>{const t=(e.innerText||'').trim(); if(/\b(sku|mpn|ean|gtin|code)\b/i.test(t)) add(t);});
          return out;
        }''')
        for value in identifiers:
            # Accept exact identifier value or a clearly labelled identifier line.
            if re.fullmatch(re.escape(sku),clean(value),re.I): return True
            if re.search(r'\b(?:sku|mpn|ean|gtin|code)\b\s*[:#-]?\s*'+re.escape(sku)+r'(?![A-Za-z0-9])',clean(value),re.I): return True
    except: pass
    return False

def collect_verified_product_images(page):
    # SKU mode deliberately excludes og:image/twitter:image: those often point
    # to the same site-wide social/stock image on every page.
    vals=page.evaluate(r'''() => {
      const out=[]; const add=(u,k)=>{if(u)out.push({u:String(u).trim(),kind:k});};
      document.querySelectorAll('script[type="application/ld+json"]').forEach(s=>{
        try{const walk=x=>{if(Array.isArray(x))return x.forEach(walk);if(x&&typeof x==='object'){
          const t=x['@type']; if(t==='Product'||(Array.isArray(t)&&t.includes('Product'))){
            const a=x.image; (Array.isArray(a)?a:[a]).forEach(v=>add(typeof v==='string'?v:(v&&v.url),'product-jsonld'));
          } Object.values(x).forEach(walk);
        }};walk(JSON.parse(s.textContent||'{}'));}catch(e){}
      });
      const selectors=['main [class*="product" i] img','main [class*="gallery" i] img','main [class*="media" i] img',
        'main [data-zoom-image]','main [data-large-image]','main img[itemprop="image"]'];
      const seen=new Set();
      selectors.forEach(sel=>document.querySelectorAll(sel).forEach(i=>{
        const u=i.getAttribute('data-zoom-image')||i.getAttribute('data-large-image')||i.getAttribute('data-src')||i.getAttribute('data-original')||i.currentSrc||i.src;
        const alt=(i.alt||'')+' '+(i.className||'');
        if(!u||/logo|icon|sprite|payment|flag|banner|placeholder/i.test(alt))return;
        if(!seen.has(u)){seen.add(u);add(u,'product-gallery');}
      }));
      return out;
    }''')
    out=[]; seen=set()
    for x in vals:
        u=absolute(page.url,x.get('u',''))
        if not u or u in seen or u.startswith(('data:','blob:')): continue
        if re.search(r'\.(?:svg|gif)(?:[?#]|$)',u,re.I): continue
        if re.search(r'logo|banner|placeholder',u,re.I): continue
        seen.add(u);out.append((u,x.get('kind','')))
    return out

def run_workbook(filepath, progress, mode, supplier_url, sheet_name, sku_col, link_col, photo_col):
    ensure("openpyxl")
    ensure("pillow","PIL")
    ensure("playwright")
    import openpyxl
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.styles import Border, Side
    from playwright.sync_api import sync_playwright

    sku_col_n=column_number(sku_col); link_col_n=column_number(link_col); photo_col_n=column_number(photo_col)
    wb=openpyxl.load_workbook(filepath)
    if sheet_name not in wb.sheetnames:
        raise RuntimeError(f"Worksheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}")
    ws=wb[sheet_name]
    if mode == "supplier":
        if not supplier_url.lower().startswith(("http://","https://")):
            raise RuntimeError("Enter a valid supplier website URL beginning with http:// or https://")
        rows=[(r,clean(ws.cell(r,sku_col_n).value)) for r in range(2,ws.max_row+1) if clean(ws.cell(r,sku_col_n).value)]
        source_label=f"Supplier search: {supplier_url} (SKU column {sku_col})"
    else:
        rows=[(r,clean(ws.cell(r,link_col_n).value)) for r in range(2,ws.max_row+1) if clean(ws.cell(r,link_col_n).value)]
        source_label=f"Product URL (column {link_col})"
    if not rows: raise RuntimeError("No populated product identifiers were found in the selected column.")
    out=Path(filepath).with_name(Path(filepath).stem+"_PHOTOS_COMPLETED.xlsx")
    logp=Path(filepath).with_name(Path(filepath).stem+"_photo_lookup_log.csv")
    streams=[]; logs=[]; success=0; failed=0; used_product_image_urls=set()
    progress(f"{len(rows)} rows found. Launching Chrome…")
    with sync_playwright() as p:
        browser=p.chromium.launch(channel="chrome",headless=False)
        context=browser.new_context(ignore_https_errors=True)
        page=context.new_page(); page.set_viewport_size({"width":1440,"height":950})
        for i,(r,identifier) in enumerate(rows,1):
            progress(f"{i}/{len(rows)} — processing row {r}: {identifier}")
            status="FAILED"; used=""; dims=""; product_url=""
            try:
                if mode == "supplier":
                    product_urls, clicked = search_supplier_sku(page,supplier_url,identifier)
                    if not product_urls:
                        raise RuntimeError("No product result link found for this SKU")
                    matched_page=None
                    for candidate_url in product_urls[:5]:
                        try:
                            page.goto(candidate_url,wait_until="domcontentloaded",timeout=45000)
                            try: page.wait_for_load_state("networkidle",timeout=4000)
                            except: pass
                            if not _is_search_or_nonproduct_url(page.url) and page_contains_sku(page,identifier):
                                matched_page=page.url; product_url=page.url; break
                        except: continue
                    if not matched_page:
                        raise RuntimeError("Search results did not provide a product page with an exact, verifiable SKU")
                else:
                    if not identifier.lower().startswith(("http://","https://")):
                        raise ValueError(f"Column {link_col} value is not a valid http(s) URL")
                    page.goto(identifier,wait_until="domcontentloaded",timeout=60000)
                    try: page.wait_for_load_state("networkidle",timeout=7000)
                    except: pass
                    product_url=page.url
                page.wait_for_timeout(500)
                candidates=collect_verified_product_images(page) if mode == "supplier" else collect_image_candidates(page)
                for image_url,kind in candidates[:20]:
                    if mode == "supplier" and image_url in used_product_image_urls:
                        continue
                    data=download_candidate(context,page,image_url)
                    if not data: continue
                    try:
                        from PIL import Image as PIL
                        test=PIL.open(BytesIO(data)); test.load()
                        if test.width<100 or test.height<100: continue
                        # insert_centered_image uses PHOTO_COL; set the selected target for this run.
                        global PHOTO_COL
                        PHOTO_COL=photo_col_n
                        stream,size=insert_centered_image(ws,r,data,XLImage,AnchorMarker,OneCellAnchor,XDRPositiveSize2D,Side,Border)
                        streams.append(stream); used=image_url; dims=f"{size[0]}x{size[1]}"
                        if mode == "supplier": used_product_image_urls.add(image_url)
                        status="PHOTO INSERTED";success+=1;break
                    except Exception: continue
                if status!="PHOTO INSERTED":
                    failed+=1;status="NO VALID PRODUCT IMAGE FOUND"
            except Exception as e:
                failed+=1;status="ERROR: "+str(e)[:180]
            logs.append([r,identifier,status,product_url,used,dims])
        browser.close()
    wb.save(out)
    with open(logp,"w",newline="",encoding="utf-8-sig") as f:
        w=csv.writer(f);w.writerow(["Excel row",source_label,"Result","Matched product URL","Image URL used","Original image dimensions"]);w.writerows(logs)
    return out,logp,len(rows),success,failed

class App:
    def __init__(self,root):
        self.root=root;root.title("CRV Photo Processor")
        root.geometry("800x650");root.resizable(False,False)
        f=ttk.Frame(root,padding=20);f.pack(fill="both",expand=True)
        ttk.Label(f,text="CRV Photo Processor",font=("Segoe UI",17,"bold")).pack(anchor="w")
        ttk.Label(f,text="Retrieve product photos using individual product URLs or by searching a supplier website with SKU/EAN codes.",wraplength=750).pack(anchor="w",pady=(6,14))
        self.mode=tk.StringVar(value="supplier")
        modes=ttk.LabelFrame(f,text="Retrieval method",padding=10);modes.pack(fill="x",pady=4)
        ttk.Radiobutton(modes,text="Supplier website + SKU/EAN",variable=self.mode,value="supplier",command=self.update_mode).pack(anchor="w")
        ttk.Radiobutton(modes,text="Individual product URLs",variable=self.mode,value="url",command=self.update_mode).pack(anchor="w")
        self.supplier_frame=ttk.LabelFrame(f,text="Supplier search settings",padding=10);self.supplier_frame.pack(fill="x",pady=5)
        self.supplier_url=tk.StringVar(value="https://barocosmetics.com/")
        self.sku_col=tk.StringVar(value="B")
        self.add_field(self.supplier_frame,"Supplier website URL",self.supplier_url,0)
        self.add_field(self.supplier_frame,"SKU / EAN column",self.sku_col,1)
        self.url_frame=ttk.LabelFrame(f,text="Individual URL settings",padding=10);self.url_frame.pack(fill="x",pady=5)
        self.link_col=tk.StringVar(value="Q")
        self.add_field(self.url_frame,"Product URL column",self.link_col,0)
        common=ttk.LabelFrame(f,text="Excel settings",padding=10);common.pack(fill="x",pady=5)
        self.sheet=tk.StringVar(value="Supplier's Listing")
        self.photo_col=tk.StringVar(value="A")
        self.add_field(common,"Worksheet name",self.sheet,0)
        self.add_field(common,"Photo destination column",self.photo_col,1)
        row=ttk.Frame(f);row.pack(fill="x",pady=(8,4));self.file=tk.StringVar()
        ttk.Entry(row,textvariable=self.file).pack(side="left",fill="x",expand=True)
        ttk.Button(row,text="Browse Excel…",command=self.browse).pack(side="left",padx=8)
        self.bar=ttk.Progressbar(f,mode="indeterminate");self.bar.pack(fill="x",pady=(12,7))
        self.status=tk.StringVar(value="Select an Excel workbook. Barò Cosmetics is prefilled as an example supplier.")
        ttk.Label(f,textvariable=self.status,wraplength=750).pack(anchor="w")
        ttk.Label(f,text="The original workbook is never overwritten. Existing row heights and column widths are preserved. A CSV audit log is created beside the output workbook.",wraplength=750).pack(anchor="w",pady=10)
        self.btn=ttk.Button(f,text="Start photo extraction",command=self.start);self.btn.pack(anchor="e",pady=5)
        self.q=queue.Queue();root.after(250,self.poll);self.update_mode()
    def add_field(self,parent,label,var,row):
        line=ttk.Frame(parent);line.pack(fill="x",pady=3)
        ttk.Label(line,text=label,width=25).pack(side="left")
        ttk.Entry(line,textvariable=var).pack(side="left",fill="x",expand=True)
    def update_mode(self):
        if self.mode.get()=="supplier":
            self.supplier_frame.pack(fill="x",pady=5);self.url_frame.pack_forget()
        else:
            self.url_frame.pack(fill="x",pady=5);self.supplier_frame.pack_forget()
    def browse(self):
        x=filedialog.askopenfilename(filetypes=[("Excel workbook","*.xlsx;*.xlsm")])
        if x:self.file.set(x)
    def start(self):
        p=Path(self.file.get().strip().strip('"'))
        if not p.exists():messagebox.showwarning("Select workbook","Choose your CRV Excel file.");return
        try:
            column_number(self.photo_col.get())
            if self.mode.get()=="supplier":column_number(self.sku_col.get())
            else:column_number(self.link_col.get())
        except Exception as e:messagebox.showwarning("Check columns",str(e));return
        self.btn.config(state="disabled");self.bar.start(12)
        args=(p,self.mode.get(),self.supplier_url.get().strip(),self.sheet.get().strip(),self.sku_col.get().strip(),self.link_col.get().strip(),self.photo_col.get().strip())
        threading.Thread(target=self.worker,args=args,daemon=True).start()
    def worker(self,p,mode,url,sheet,sku_col,link_col,photo_col):
        try:self.q.put(("done",run_workbook(p,lambda s:self.q.put(("status",s)),mode,url,sheet,sku_col,link_col,photo_col)))
        except Exception as e:self.q.put(("error",str(e)+"\n\n"+traceback.format_exc()))
    def poll(self):
        try:
            while True:
                k,v=self.q.get_nowait()
                if k=="status":self.status.set(v)
                elif k=="done":
                    self.bar.stop();self.btn.config(state="normal")
                    out,log,n,ok,bad=v
                    self.status.set(f"Finished: {ok} photos inserted; {bad} rows need review.")
                    messagebox.showinfo("Completed",f"Rows processed: {n}\nPhotos inserted: {ok}\nFailed/needs review: {bad}\n\nWorkbook:\n{out}\n\nAudit log:\n{log}")
                else:
                    self.bar.stop();self.btn.config(state="normal");messagebox.showerror("Failed",v)
        except queue.Empty:pass
        self.root.after(250,self.poll)

if __name__=="__main__":
    root=tk.Tk();App(root);root.mainloop()
