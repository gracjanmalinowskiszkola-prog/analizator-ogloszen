import io, json, re
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urlparse, urljoin
import requests, pandas as pd, streamlit as st
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

PORTALS=("otodom.pl","olx.pl","morizon.pl","gratka.pl","nieruchomosci-online.pl","domiporta.pl","adresowo.pl","gethome.pl","rynekpierwotny.pl")
HEADERS={"User-Agent":"Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124 Safari/537.36","Accept-Language":"pl-PL,pl;q=0.9"}
def valid_url(url):
    p=urlparse(url.strip())
    if p.scheme not in ("http","https") or not p.hostname or p.username or p.password or p.port not in (None,80,443): raise ValueError("Nieprawidłowy link.")
    h=p.hostname.lower().rstrip(".")
    if not any(h==d or h.endswith("."+d) for d in PORTALS): raise ValueError("Nieobsługiwany portal ogłoszeniowy.")
    return url.strip()
def fetch(url):
    url=valid_url(url); s=requests.Session()
    for _ in range(6):
        r=s.get(url,headers=HEADERS,timeout=(8,20),allow_redirects=False,stream=True)
        if r.is_redirect or r.is_permanent_redirect:
            nxt=r.headers.get("Location"); r.close()
            if not nxt: raise ValueError("Nieprawidłowe przekierowanie.")
            url=valid_url(urljoin(url,nxt)); continue
        if r.status_code in (401,403,429): r.close(); raise ValueError(f"Portal blokuje automatyczny dostęp (HTTP {r.status_code}).")
        r.raise_for_status(); chunks=[]; total=0
        for c in r.iter_content(65536):
            total+=len(c)
            if total>8*1024*1024: r.close(); raise ValueError("Strona przekracza limit 8 MB.")
            chunks.append(c)
        enc=r.encoding or "utf-8"; r.close()
        return BeautifulSoup(b"".join(chunks).decode(enc,errors="replace"),"html.parser")
    raise ValueError("Za dużo przekierowań.")
def norm(x): return re.sub(r"[^a-z0-9]","",str(x).lower())
def number(x):
    if isinstance(x,dict):
        for k in ("value","amount","raw","number"):
            if k in x: return number(x[k])
    if isinstance(x,(int,float)): return float(x)
    if x is None: return None
    m=re.search(r"\d[\d\s]*(?:[,.]\d+)?",str(x).replace("\u00a0"," "))
    if not m:return None
    v=m.group().replace(" ","")
    if "," in v and "." in v: v=v.replace(".","").replace(",",".") if v.rfind(",")>v.rfind(".") else v.replace(",","")
    elif "," in v:v=v.replace(",",".")
    try:return float(v)
    except:return None
def analyse(i,url):
    row={"Nr":i,"Cena":None,"Cena za m²":None,"Powierzchnia":None,"Dzielnica":"","Adres":"","Miasto":"","Tytuł":"","Status":"Błąd","Informacja":"","Link":url}
    try:
        soup=fetch(url); row["Link"]=url
        objs=[]
        for tag in soup.find_all("script"):
            typ=(tag.get("type") or "").lower(); body=tag.string or tag.get_text()
            if "json" in typ and body:
                try:
                    root=json.loads(body)
                    def walk(o):
                        if isinstance(o,dict):
                            objs.append(o)
                            for v in o.values(): walk(v)
                        elif isinstance(o,list):
                            for v in o: walk(v)
                    walk(root)
                except: pass
        def getnum(keys):
            for o in objs:
                for k,v in o.items():
                    if norm(k) in keys:
                        n=number(v)
                        if n and n>0:return n
            return None
        def gettext(keys):
            for o in objs:
                for k,v in o.items():
                    if norm(k) in keys and isinstance(v,(str,int,float)) and str(v).strip():return str(v).strip()
                    if norm(k) in keys and isinstance(v,dict):
                        for kk in ("name","value","label"):
                            if v.get(kk):return str(v[kk])
            return ""
        def meta(*names):
            for t in soup.find_all("meta"):
                if (t.get("property") or t.get("name") or t.get("itemprop") or "").lower() in names and t.get("content"):return t["content"]
            return ""
        row["Tytuł"]=meta("og:title","twitter:title") or (soup.title.get_text(" ",strip=True) if soup.title else "")
        row["Cena"]=getnum({"price","pricevalue","priceamount"}) or number(meta("product:price:amount","og:price:amount"))
        row["Powierzchnia"]=getnum({"floorsize","area","areainsquaremeters","areasqm","aream2","usablearea","surface"}) or number(meta("floorsize","area"))
        row["Dzielnica"]=gettext({"district","districtname","subdistrict","neighbourhood","neighborhood"})
        row["Adres"]=gettext({"streetaddress","streetname","street"})
        row["Miasto"]=gettext({"addresslocality","city","cityname","locality"})
        text=soup.get_text(" ",strip=True)
        if row["Cena"] is None: 
            m=re.search(r"(?:cena)\s*[:\-]?\s*([\d\s]+)\s*(?:zł|PLN)",text,re.I); row["Cena"]=number(m.group(1)) if m else None
        if row["Powierzchnia"] is None:
            m=re.search(r"(?:powierzchnia|metraż)\s*[:\-]?\s*([\d,.]+)\s*m",text,re.I); row["Powierzchnia"]=number(m.group(1)) if m else None
        if row["Cena"] and row["Powierzchnia"]:row["Cena za m²"]=row["Cena"]/row["Powierzchnia"]
        missing=[x for x,v in (("ceny",row["Cena"]),("powierzchni",row["Powierzchnia"]),("dzielnicy",row["Dzielnica"]),("adresu",row["Adres"])) if not v]
        row["Status"]="Częściowe dane" if missing else "OK"; row["Informacja"]="Brak: "+", ".join(missing) if missing else "Odczytano podstawowe pola"
    except Exception as e:row["Informacja"]=str(e)
    return row
def export(rows):
    df=pd.DataFrame(rows); b=io.BytesIO()
    with pd.ExcelWriter(b,engine="openpyxl") as w:
        df.to_excel(w,index=False,sheet_name="Ogłoszenia"); sh=w.sheets["Ogłoszenia"]; sh.freeze_panes="A2"; sh.auto_filter.ref=sh.dimensions
        for c in sh[1]:c.fill=PatternFill("solid",fgColor="1F4E78");c.font=Font(color="FFFFFF",bold=True)
        for col,width in {"A":7,"B":17,"C":18,"D":15,"E":20,"F":28,"G":18,"H":40,"I":20,"J":45,"K":55}.items():sh.column_dimensions[col].width=width
        for row in sh.iter_rows(min_row=2):
            for c in row:c.alignment=Alignment(vertical="top",wrap_text=True)
            if row[-1].value:row[-1].hyperlink=str(row[-1].value);row[-1].style="Hyperlink"
        if sh.max_row>1:
            t=Table(displayName="TabelaOgloszen",ref=sh.dimensions);t.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True);sh.add_table(t)
    return b.getvalue()
st.set_page_config(page_title="Analizator ogłoszeń",page_icon="🏠",layout="wide")
st.title("🏠 Analizator ogłoszeń nieruchomości")
st.write("Wklej maksymalnie 20 linków — każdy w osobnym wierszu. Wyniki pojawią się w jednej tabeli.")
with st.form("links"):
    raw=st.text_area("Linki do ogłoszeń",height=230,placeholder="https://www.otodom.pl/...\nhttps://www.otodom.pl/...")
    go=st.form_submit_button("Analizuj ogłoszenia",type="primary",use_container_width=True)
if go:
    urls=[re.sub(r"^\s*(?:\d+[.)]|[-*•])\s*","",x.strip()) for x in raw.splitlines() if x.strip()]
    if not urls:st.error("Wklej przynajmniej jeden link.")
    elif len(urls)>20:st.error("Limit to 20 linków.")
    else:
        prog=st.progress(0); rows=[None]*len(urls)
        with ThreadPoolExecutor(max_workers=5) as pool:
            jobs={pool.submit(analyse,i+1,u):i for i,u in enumerate(urls)}
            for n,f in enumerate(as_completed(jobs),1):
                rows[jobs[f]]=f.result();prog.progress(n/len(urls),text=f"Przeanalizowano {n}/{len(urls)}")
        st.session_state["rows"]=rows;prog.empty()
rows=st.session_state.get("rows",[])
if rows:
    st.subheader("Wyniki analizy")
    a,b,c=st.columns(3);a.metric("Pełne odczyty",sum(x["Status"]=="OK" for x in rows));b.metric("Częściowe",sum(x["Status"]=="Częściowe dane" for x in rows));c.metric("Błędy",sum(x["Status"]=="Błąd" for x in rows))
    df=pd.DataFrame(rows);st.dataframe(df,use_container_width=True,hide_index=True,height=min(720,42*(len(df)+1)),column_config={"Cena":st.column_config.NumberColumn(format="%d zł"),"Cena za m²":st.column_config.NumberColumn(format="%.2f zł"),"Powierzchnia":st.column_config.NumberColumn(format="%.2f m²"),"Link":st.column_config.LinkColumn(display_text="Otwórz")})
    x,y=st.columns(2);x.download_button("Pobierz Excel (.xlsx)",export(rows),"analiza_ogloszen.xlsx",use_container_width=True);y.download_button("Pobierz CSV",df.to_csv(index=False).encode("utf-8-sig"),"analiza_ogloszen.csv",use_container_width=True)
st.caption("Obsługiwane portale: Otodom, OLX, Morizon, Gratka, Nieruchomosci-online, Domiporta, Adresowo, GetHome i RynekPierwotny. Portale mogą blokować automatyczny odczyt lub ukrywać część danych. Brakujących danych program nie zgaduje.")
