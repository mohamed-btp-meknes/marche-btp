import streamlit as st, requests, re, unicodedata, io
from bs4 import BeautifulSoup
from datetime import datetime
import pandas as pd

MOTS=["amenagement","construction","batiment","rehabilitation","renovation","extension","gros oeuvre","cloture"]
REGIONS={
"Toutes les regions":[],
"Tanger-Tetouan-Al Hoceima":["tanger","tetouan","al hoceima","hoceima","larache","chefchaouen","ouazzane","mdiq","fnideq","asilah","ksar el kebir"],
"Oriental":["oujda","nador","berkane","taourirt","jerada","figuig","driouch","guercif"],
"Fes-Meknes":["fes","meknes","taza","ifrane","sefrou","boulemane","el hajeb","moulay yaacoub","taounate"],
"Rabat-Sale-Kenitra":["rabat","sale","kenitra","temara","khemisset","sidi kacem","sidi slimane"],
"Beni Mellal-Khenifra":["beni mellal","khenifra","khouribga","azilal","fquih ben salah"],
"Casablanca-Settat":["casablanca","mohammedia","settat","el jadida","berrechid","benslimane","nouaceur","mediouna","sidi bennour"],
"Marrakech-Safi":["marrakech","safi","essaouira","el kelaa","rehamna","chichaoua","al haouz","youssoufia"],
"Draa-Tafilalet":["errachidia","ouarzazate","midelt","tinghir","zagora"],
"Souss-Massa":["agadir","inezgane","taroudant","tiznit","tata","chtouka"],
"Guelmim-Oued Noun":["guelmim","tan-tan","sidi ifni","assa"],
"Laayoune-Sakia El Hamra":["laayoune","boujdour","tarfaya","smara"],
"Dakhla-Oued Ed-Dahab":["dakhla","aousserd"]}

def sans_accent(t):
    t=unicodedata.normalize("NFD",str(t).lower())
    return "".join(c for c in t if unicodedata.category(c)!="Mn")
def montant(t):
    c=re.sub(r"[^0-9,.]","",str(t)).replace(",",".")
    try: return float(c)
    except: return 999999999
def jours(t):
    m=re.search(r"(\d{2}/\d{2}/\d{4})",str(t))
    if not m: return 999
    try: return (datetime.strptime(m.group(1),"%d/%m/%Y").date()-datetime.today().date()).days
    except: return 999
def caution(url,h):
    try:
        r=requests.get(url,headers=h,timeout=20)
        s=list(BeautifulSoup(r.text,"html.parser").stripped_strings)
        texte=" ".join(s)
        m=re.search(r"[Cc]aution[^0-9]{0,40}([\d][\d\s.,]*\s*(?:DH|Dhs|MAD)?)",texte)
        if m: return m.group(1).strip()
    except: pass
    return "-"

st.set_page_config(page_title="Marche BTP",layout="wide")
st.title("🏗️ Marches BTP")
region=st.selectbox("Region",list(REGIONS.keys()),index=1)
max_est=st.number_input("Estimation max (DH)",value=5000000,step=500000)
ville=st.text_input("Ville (khalli khawi = kolchi)")
mot=st.text_input("Mot-cle (khalli khawi = BTP)")
pages=st.slider("Pages",5,30,30)

if st.button("🔍 9elleb",type="primary"):
    mots=[sans_accent(m.strip()) for m in mot.split(",") if m.strip()] if mot.strip() else MOTS
    villes=REGIONS[region]; v=sans_accent(ville.strip())
    res=[]; vus=set(); h={"User-Agent":"Mozilla/5.0"}
    barre=st.progress(0); statut=st.empty()
    for page in range(1,pages+1):
        statut.write(f"Page {page}/{pages} ... l9ina {len(res)}")
        barre.progress(page/pages)
        try:
            r=requests.get(f"https://marchefacile.ma/appels-offres/categorie/travaux?page={page}",headers=h,timeout=30)
            soup=BeautifulSoup(r.text,"html.parser")
        except: continue
        for art in soup.find_all("article"):
            a=art.find("a",href=True)
            if not a or a["href"] in vus: continue
            vus.add(a["href"]); s=list(art.stripped_strings)
            if len(s)<4: continue
            objet,acheteur=s[2],s[3]
            texte=sans_accent(objet+" "+acheteur)
            if not any(m in sans_accent(objet) for m in mots): continue
            if villes and not any(x in texte for x in villes): continue
            if v and v not in texte: continue
            date=estimation=""
            for i,x in enumerate(s):
                if "Date limite" in x and i+1<len(s): date=s[i+1]
                if "Estimation" in x and i+1<len(s): estimation=s[i+1]
            if montant(estimation)>max_est: continue
            res.append([s[0],objet,acheteur,date,estimation,a["href"],"-"])
    for i,r in enumerate(res):
        statut.write(f"Caution {i+1}/{len(res)} ...")
        r[6]=caution(r[5],h)
    res.sort(key=lambda r:montant(r[4]))
    statut.write(f"✅ Salina : {len(res)} marche")
    if res:
        df=pd.DataFrame([{"Reference":r[0],"Objet":r[1],"Acheteur":r[2],"Date limite":r[3],"B9a (jours)":jours(r[3]),"Estimation":r[4],"Caution":r[6],"Lien":r[5]} for r in res])
        st.dataframe(df,column_config={"Lien":st.column_config.LinkColumn("Lien",display_text="Ouvrir")},hide_index=True)
        out=io.BytesIO()
        with pd.ExcelWriter(out,engine="openpyxl") as w: df.to_excel(w,index=False)
        st.download_button("⬇️ Excel",out.getvalue(),"marches_btp.xlsx")
    else:
        st.warning("Ma l9ina walo, beddel les filtres")
