"""Build mutual-funds/holdings.json from a monthly all-AMC holdings workbook.

Usage:
    python tools/build_holdings.py November_2026_All_AMC_Scheme_Holdings.xlsx "30 November 2026"

The workbook needs a "Schemes" sheet (scheme_id, AMC, scheme_name, sheet, holdings_count)
and a "Holdings" sheet (scheme_id, instrument, industry_or_rating, market_value_as_reported,
weight_percent). Each screener fund in funds.json is matched to a scheme by AMC and a
normalised name; only exact token matches (or near-exact ones) are kept.
"""
import pandas as pd, json, re, sys, os
from rapidfuzz import fuzz, process

# fund-name prefix -> holdings AMC
P=[("Aditya Birla SL","Aditya Birla Sun Life"),("ICICI Pru","ICICI Prudential"),("Kotak","Kotak Mahindra"),("SBI","SBI"),("HDFC","HDFC"),("Nippon India","Nippon India"),("HSBC","HSBC"),("Mirae Asset","Mirae Asset"),("Motilal Oswal","Motilal Oswal"),("DSP","DSP"),("Axis","Axis"),("UTI","UTI"),("Bandhan","Bandhan"),("Edelweiss","Edelweiss"),("Tata","Tata"),("Groww","Groww"),("Invesco","Invesco"),("Baroda BNP","Baroda BNP Paribas"),("LIC","LIC"),("Sundaram","Sundaram"),("Quant","quant"),("Franklin","Franklin Templeton"),("Templeton","Franklin Templeton"),("Union","Union"),("Canara Rob","Canara Robeco"),("Mahindra Manulife","Mahindra Manulife"),("Bajaj Finserv","Bajaj Finserv"),("Bank of India","Bank of India"),("PGIM India","PGIM India"),("WOC","WhiteOak Capital"),("ITI","ITI"),("JioBlackRock","Jio BlackRock"),("Navi","Navi"),("JM","JM Financial"),("Quantum","Quantum"),("Samco","Samco"),("360 ONE","360 ONE"),("Shriram","Shriram"),("The Wealth","The Wealth Company"),("TRUSTMF","Trust"),("Angel One","Angel One"),("Zerodha","Zerodha"),("Helios","Helios"),("Taurus","Taurus"),("Parag Parikh","PPFAS _Parag Parikh_"),("Abakkus","Abakkus"),("Choice","Choice"),("NJ","NJ"),("Capitalmind","Capitalmind"),("AlphaGrep","AlphaGrep"),("Old Bridge","Old Bridge"),("Unifi","Unifi"),("Carnelian","Carnelian"),("ASK","ASK"),("Lakshya","Lakshya"),("Monarch","Monarch"),("BHARAT 22","ICICI Prudential"),("CPSE","Nippon India"),("Bharat Bond","Edelweiss"),("BHARAT Bond","Edelweiss")]
AMCWORDS=r"aditya birla sun life|aditya birla sl|absl|icici prudential|icici pru|kotak mahindra|kotak|nippon india|mirae asset|motilal oswal|baroda bnp paribas|baroda bnp|franklin templeton|franklin india|franklin|canara robeco|canara rob|mahindra manulife|bajaj finserv|bank of india|pgim india|whiteoak capital|woc|jio ?blackrock|jm financial|parag parikh|ppfas|the wealth company|trust ?mf|angel one|old bridge|360 one"
ABBR={"opp":"opportunities","opps":"opportunities","oppor":"opportunities","adv":"advantage","bal":"balanced","eq":"equity","infra":"infrastructure","tech":"technology","govt":"government","sec":"securities","st":"short term","dur":"duration","mid cap":"midcap","small cap":"smallcap","large cap":"largecap","flexi cap":"flexicap","multi cap":"multicap","psu":"psu","&":" and ","fof":"fof","idx":"index","mnc":"mnc","cons":"consumption","mfg":"manufacturing","pharma":"pharma","hlthcare":"healthcare","svc":"services","serv":"services","alloc":"allocation","yr":"year","yrs":"years"}
STOP={"fund","scheme","plan","the","an","of","limited","ltd","reg","g","growth","regular","option"}
def clean(s):
    s=str(s)
    if "IN_MF" in s: s=re.sub(r"(?<=[a-z])(?=[A-Z])"," ",s)
    s=re.sub(r"^\d+_","",s)
    s=re.sub(r"IN_MF_MONTHLY_PORTFOLIO_\w+?_2026_","",s); s=re.sub(r"_\d{6,}$|_\d{1,2}$","",s)
    s=re.sub(r"_nov_2026_\w+$","",s,flags=re.I)
    s=re.sub(r"monthly[_ ]?(fortnightly )?portfolio statement of\s*","",s,flags=re.I)
    s=re.sub(r"IN_MF_\w*?_2026_|IN_MF_Portfolio_Monthly_Fortnightly_","",s)
    s=re.sub(r"Monthly\s*Portfolio\s*-?|^Monthly\s+","",s,flags=re.I)
    s=re.sub(r"-?\s*(30 November 2026|Nov 30_? 2026|Nov-26)\s*$","",s,flags=re.I)
    s=re.sub(r"(?i)\bfofs?\b|(?<=etf)fof\b"," fof ",s); s=re.sub(r"(?i)\bbees\b","bees",s); s=re.sub(r"(?i)\betfs\b","etf",s); s=re.sub(r"(?i)\bipo\b","ipo",s)
    s=re.sub(r"[A-Za-z]+Fund\b",lambda m:re.sub(r"(?<=[a-z])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])"," ",m.group(0)),s)
    s=s.replace("_"," ")
    if "-" in s and " " not in s.strip(): s=s.replace("-"," ")
    s=re.sub(r"\(.*?\)|\(.*$","",s)
    s=re.split(r"\s+[-–]\s+(?=(an?|open|relatively|scheme|investing|this|equity linked)\b)",s,maxsplit=1,flags=re.I)[0]
    return s.strip(" -")
REPL=[(r"fund of funds?|fofs","fof"),(r"exchange traded fund","etf"),(r"\bfund\s+(?=\d{4})",""),
 (r"mid ?cap","midcap"),(r"small ?cap","smallcap"),(r"large ?cap","largecap"),(r"flexi ?cap","flexicap"),(r"multi ?cap","multicap"),(r"micro ?cap","microcap"),
 (r"largemidcap","large midcap"),(r"&"," and "),(r"off[- ]shore","offshore"),(r"tax saver","taxsaver"),(r"nifty ?(\d)",r"nifty \1"),(r"(\D)(\d{2,3})\b",r"\1 \2"),
 (r"midcap ?(\d)",r"midcap \1"),(r"smallcap ?(\d)",r"smallcap \1"),(r"ibx ?(\d)",r"ibx \1"),(r"children'?’?s","children"),(r"\bbees\b","bees")]
AB={"corp":"corporate","fin":"financial","serv":"services","service":"services","lt":"long term","sr":"series","pvt":"private","sav":"savings","mod":"moderate","prog":"progressive",
 "res":"resources","eco":"economic","eq":"equity","opp":"opportunities","opps":"opportunities","advt":"advantage","adv":"advantage","qlty":"quality","cri":"crisil","ind":"index",
 "sept":"sep","september":"sep","december":"dec","april":"apr","july":"jul","june":"jun","cycl":"cyclical","infra":"infrastructure","edel":"","edelweiss":"","union":"",
 "tata":"","sbi":"","hdfc":"","uti":"","dsp":"","axis":"","navi":"","lic":"","mf":"","groww":"","bandhan":"","invesco":"","india":"","sundaram":"","tech":"technology","govt":"government","auto":"automotive","automobile":"automotive",
 "cons":"conservative","consump":"consumption","bal":"balanced","alloc":"allocation","yr":"year","years":"year","bonds":"bond","etfs":"etf","technologies":"technology","debt":"debt","savings":"savings","mfg":"manufacturing","multiasset":"multi asset","alphagrep":"","whiteoak":"","woc":"","samco":"","shriram":"","quantum":"","navi":"","zerodha":"","helios":"","taurus":"","nj":"","abakkus":"","capitalmind":"","unifi":"","carnelian":"","trustmf":"","kotak":"","nippon":"","mirae":"","asset":"asset","motilal":"","oswal":"","franklin":"","templeton":"","canara":"","robeco":"","pgim":"","itl":"","iti":"","jm":"","bajaj":"","finserv":"","angel":"","baroda":"","bnp":"","paribas":"","mahindra":"","manulife":"","aditya":"","birla":"","sl":"","sun":"","icici":"","pru":"","prudential":"","jio":"","blackrock":"","jioblackrock":"","parag":"","parikh":"","ppfas":"","360":"","hsbc":"","capital":"","pf":"","bbp":"","intl":"international","dyf":"dividend yield","indx":"index","march":"mar","february":"feb","january":"jan","august":"aug","october":"oct","november":"nov","sec":"securities"}
STOP={"fund","scheme","plan","the","an","of","limited","ltd","reg","g","growth","regular","option","series","and","erstwhile","formerly","known","as"}
def norm(s):
    s=clean(s)
    s=re.sub(r"-\s*(compulsory lock in|no lock in|super inst|pf&trust|pf|reg savings plan)\b","",s,flags=re.I)
    s=re.sub(r"(?i)(fmp)-sr \d+",r"\1",s)
    s=re.sub(r"\b(\d{2})\s*(?::|\.|-)\s*(?=\d{2}\b)",r"\1 ",s); s=re.sub(r"\b([1-9]0)([1-9]0)\b",lambda m:m.group(1)+" "+m.group(2) if int(m.group(1))+int(m.group(2))==100 else m.group(0),s)
    s=re.sub(r"^(\w+)\s+-\s+",r"\1 ",s).lower().replace("-"," ")
    s=re.sub(r"\b(\d+)s\b",r"\1",s)
    s=re.sub(AMCWORDS,"",s)
    for a,b in REPL: s=re.sub(a,b,s)
    s=re.sub(r"[^a-z0-9 ]"," ",s)
    w=" ".join(AB.get(x,x) for x in s.split()).split()
    t=set(x for x in w if x not in STOP and not (len(x)==1 and not x.isdigit()))
    if "fof" in t: t.discard("etf")
    return " ".join(sorted(t))

def main(xlsx, as_of):
    root=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    S=pd.read_excel(xlsx,"Schemes",dtype=str); H=pd.read_excel(xlsx,"Holdings",dtype=str)
    d=json.load(open(os.path.join(root,"mutual-funds","funds.json")))
    import numpy as np
    gen=S.scheme_name.str.contains("registration no|mutual fund -|equity portfolio",case=False,regex=True)
    S["nm"]=np.where(gen,S.AMC+" "+S.sheet.fillna(""),S.scheme_name)
    S["key"]=S.nm.map(norm)
    S=S[S.holdings_count.astype(int)>0]
    # Second key from the sheet name when it reads like a scheme name (e.g. Invesco's "Short Term")
    alt=S[S.sheet.fillna("").str.contains(r"[a-z] [A-Za-z]",regex=True)].copy()
    alt["nm"]=alt.AMC+" "+alt.sheet; alt["key"]=alt.nm.map(norm)
    S=pd.concat([S,alt[alt.key!=""]]).assign(hc=lambda x:x.holdings_count.astype(int)).sort_values("hc",ascending=False)
    byamc={a:g for a,g in S.groupby("AMC")}
    DISTINCT=set("defence it pharma realty energy bank metal nbfc insurance auto automotive fmcg media psu private healthcare liquid overnight ultra short long medium dynamic gold silver conservative aggressive balanced hybrid equity debt next sensex midcap smallcap largecap flexicap multicap value contra quality momentum alpha volatility growth arbitrage savings investment progressive moderate retirement children elss taxsaver gilt sdl corporate credit floater consumption infrastructure technology services financial manufacturing esg digital hfc".split())
    res=[]
    for f in d["funds"]:
        n=f["name"]; amc=next((b for a,b in sorted(P,key=lambda x:-len(x[0])) if n.lower().startswith(a.lower())),None)
        k=norm(n)
        if amc not in byamc: res.append((n,None,None,0));continue
        g=byamc[amc]
        ex=g[g.key==k]
        if len(ex): res.append((n,ex.scheme_id.iloc[0],ex.scheme_name.iloc[0],100));continue
        flags=lambda t:(("etf" in t.split()),("index" in t.split()),("fof" in t.split() or "fund of fund" in t),tuple(sorted(re.findall(r"\d+",t))))
        cands=[(sid,kk) for sid,kk in zip(g.scheme_id,g.key) if flags(kk)==flags(k)]
        if not cands: res.append((n,None,None,0));continue
        m=process.extractOne(k,dict(cands),scorer=fuzz.token_sort_ratio)
        kk=dict(cands)[m[2]]; ok=kk.replace(" ","")==k.replace(" ","") or (m[1]>=92 and len(set(k.split())^set(kk.split()))<=1 and not (set(k.split())^set(kk.split()))&DISTINCT)
        res.append((n,m[2] if ok else None,g[g.scheme_id==m[2]].nm.iloc[0],100 if kk==k else (m[1] if ok else -m[1])))
    match={n:sid for n,sid,_,_ in res if sid}
    H["w"]=pd.to_numeric(H.weight_percent,errors="coerce")
    H["mv"]=pd.to_numeric(H.market_value_as_reported,errors="coerce")
    H["sec"]=H.industry_or_rating.fillna("").str.replace(r"[#*^$]+","",regex=True).str.strip().str.replace(r"\s+"," ",regex=True)
    H.loc[H.sec.isin(["","-","nan","NA","N.A.","N/A"]),"sec"]="Unclassified"
    # Debt ratings: drop the agency and SO/CE tags so "CRISIL - AAA" and "CARE AAA(SO)" both read "AAA"
    rx=r"^(?:\[?(?:CRISIL|CARE|ICRA|IND|FITCH|BRICKWORK|BWR|ACUITE|INFOMERICS|INDIA RATINGS)\]?)\s*[-:]?\s*(A1\+|AAA|AA\+|AA-|AA|A\+|A-|A|BBB\+|BBB-|BBB|BB\+|BB|D)\s*(?:\((?:SO|CE)\))?\s*$"
    r=H.sec.str.upper().str.extract(rx)[0]
    H.loc[r.notna(),"sec"]=r[r.notna()]
    H.loc[H.sec.str.upper().isin(["SOV","SOVEREIGN","GOI SOV"]),"sec"]="Sovereign"
    canon=H.sec.groupby(H.sec.str.lower()).agg(lambda x:x.value_counts().index[0])
    H["sec"]=H.sec.str.lower().map(canon)
    H["inst"]=H.instrument.fillna("").str.strip().str.replace(r"\s+"," ",regex=True).str.rstrip("^*#$ ").str.rstrip(".")
    out={}
    for sid,g in H[H.scheme_id.isin(set(match.values()))].groupby("scheme_id"):
        g=g.copy(); tot=g.w.sum(skipna=True)
        if not (50<=tot<=110) or g.w.isna().mean()>.2:
            m=g.mv.where(g.mv>0); 
            if m.sum()>0: g["w"]=g.mv/m.sum()*100
        g=g[g.w>0].groupby(["inst","sec"],as_index=False).w.sum().sort_values("w",ascending=False)
        if g.empty: continue
        sec=g.groupby("sec").w.sum().sort_values(ascending=False)
        top=sec.head(8); rest=sec.iloc[8:].sum()
        sl=[[k,round(v,2)] for k,v in top.items()]+([["Others",round(rest,2)]] if rest>0.05 else [])
        out[sid]={"n":int(len(g)),"t":[[r.inst,r.sec,round(r.w,2)] for r in g.head(15).itertuples()],"s":sl,"top10":min(100.0,round(g.w.head(10).sum(),1))}
    hold={n:out[sid] for n,sid in match.items() if sid in out}
    json.dump({"asOf":as_of,"funds":hold},open(os.path.join(root,"mutual-funds","holdings.json"),"w"),ensure_ascii=False,separators=(",",":"))
    print(f"Matched {len(match)} of {len(d['funds'])} funds; wrote holdings for {len(hold)}.")

if __name__=="__main__":
    if len(sys.argv)<3: sys.exit(__doc__)
    main(sys.argv[1],sys.argv[2])
