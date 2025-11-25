# main.py — Cobros Backend PRO
from fastapi import FastAPI, HTTPException, Depends, Header
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
import pandas as pd
from datetime import datetime
import uuid, time, os, re, requests
from typing import Dict, List
from bs4 import BeautifulSoup



# ============================================================
#                     CONFIGURACIÓN
# ============================================================
EXCEL_PATH = "Plantilla_Basedatos.xlsx"
SHEET_NAME = "Base tel"

app = FastAPI(title="Cobros - Buscador Web + Excel")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)



# ============================================================
#            SESIONES, HISTORIAL Y PIN DE ASESORES
# ============================================================
SESSIONS: Dict[str, dict] = {}
HISTORY: List[dict] = []

PIN_MAP = {
 "482911":"asesor01","179034":"asesor02","305218":"asesor03","660401":"asesor04","993120":"asesor05",
 "127845":"asesor06","774532":"asesor07","508217":"asesor08","246901":"asesor09","831605":"asesor10",
 "412709":"asesor11","580333":"asesor12","999002":"asesor13","351776":"asesor14","613490":"asesor15"
}



# ============================================================
#                CARGA DE BASE DE DATOS EXCEL
# ============================================================
def load_data():
    if not os.path.exists(EXCEL_PATH):
        return pd.DataFrame()

    df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME, dtype=str).fillna("")
    df.columns = [c.strip() for c in df.columns]

    df["search_text"] = (
        df.get("NOMBRE_CLIENTE","") + " " +
        df.get("DPI","") + " " +
        df.get("NIT","") + " " +
        df.get("EMAIL","") + " " +
        df.get("Tel_1","") + " " +
        df.get("Tel_2","") + " " +
        df.get("Tel_3","")
    ).str.lower()

    return df


DF = load_data()



# ============================================================
#                       MODELOS
# ============================================================
class LoginIn(BaseModel):
    pin: str



# ============================================================
#            MIDDLEWARE DE AUTORIZACIÓN (TOKEN)
# ============================================================
def get_current_user(x_api_key: str = Header(None)):
    if not x_api_key or x_api_key not in SESSIONS:
        raise HTTPException(status_code=401, detail="No autorizado")
    return SESSIONS[x_api_key]



# ============================================================
#        BUSCADOR WEB — DuckDuckGo LITE (100% funcional)
# ============================================================
PHONE_RE = re.compile(r'(\+?502[-\s]?\d{4}[-\s]?\d{4}|\d{8})')
EMAIL_RE = re.compile(r'[\w\.-]+@[\w\.-]+\.\w+')


def external_search(query: str, limit=12):
    if not query:
        return {"links": [], "phones": [], "emails": []}

    try:
        headers = {"User-Agent": "Mozilla/5.0"}

        # 🟣 DuckDuckGo LITE — Ideal para Render.com
        url = f"https://lite.duckduckgo.com/lite/?q={requests.utils.requote_uri(query)}"

        r = requests.get(url, headers=headers, timeout=10)
        soup = BeautifulSoup(r.text, "html.parser")

        links = []
        phones = set()
        emails = set()

        for a in soup.find_all("a", href=True):
            href = a.get("href")

            if href.startswith("http"):
                links.append(href)

                # Intentamos extraer contenido real
                try:
                    sub = requests.get(href, headers=headers, timeout=5)
                    text = sub.text

                    for e in EMAIL_RE.findall(text):
                        emails.add(e)

                    for p in PHONE_RE.findall(text):
                        phones.add(p)

                except:
                    pass

        return {
            "query": query,
            "links": links[:limit],
            "phones": list(phones),
            "emails": list(emails),
        }

    except Exception as e:
        return {"error": str(e)}



# ============================================================
#                         ENDPOINTS
# ============================================================

@app.get("/")
def root():
    return {"status": "ok", "rows_loaded": len(DF)}



# ----------------------------- LOGIN ------------------------
@app.post("/login")
def login(payload: LoginIn):
    pin = payload.pin.strip()

    if pin not in PIN_MAP:
        raise HTTPException(status_code=401, detail="PIN inválido")

    asesor = PIN_MAP[pin]
    token = str(uuid.uuid4())

    SESSIONS[token] = {"asesor": asesor, "created": time.time()}

    return {"token": token, "asesor": asesor}



# ---------------------- BUSCAR ------------------------------
@app.get("/buscar")
def buscar(
    nombre: str = "",
    dpi: str = "",
    nit: str = "",
    valor: str = "",
    user=Depends(get_current_user)
):
    global DF

    q_nombre = nombre.strip()
    q_dpi = dpi.strip()
    q_nit = nit.strip()
    q_valor = valor.strip().lower()

    # ============ BUSQUEDA INTERNA (Excel) ==============
    if q_nombre and q_dpi and q_nit:
        mask = (
            DF["NOMBRE_CLIENTE"].str.lower() == q_nombre.lower()
        ) & (DF["DPI"].str.strip() == q_dpi) & (DF["NIT"].str.strip() == q_nit)

        matches = DF[mask]

    else:
        query = " ".join([q_nombre, q_dpi, q_nit]).strip().lower()
        if q_valor:
            query = q_valor

        matches = DF[DF["search_text"].str.contains(query, na=False)] if query else pd.DataFrame()

    internal_results = []

    for _, row in matches.iterrows():
        phones = [
            str(row[c]).strip()
            for c in ["Tel_1", "Tel_2", "Tel_3", "Tel_4", "Tel_5"]
            if str(row[c]).strip()
        ]

        internal_results.append({
            "ID": row.get("ID", ""),
            "Nombre": row.get("NOMBRE_CLIENTE", ""),
            "DPI": row.get("DPI", ""),
            "NIT": row.get("NIT", ""),
            "FechaNacimiento": row.get("fecha_nacimiento", ""),
            "Email": row.get("EMAIL", ""),
            "TelBase": phones
        })

    # Guardar historial
    HISTORY.append({
        "asesor": user["asesor"],
        "timestamp": time.time(),
        "fecha": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "nombre": q_nombre,
        "dpi": q_dpi,
        "nit": q_nit,
        "valor": q_valor,
        "internal_found": len(internal_results) > 0
    })

    # ============ BUSQUEDA EXTERNA (WEB) ===============
    external = external_search(q_nombre or q_dpi or q_nit or q_valor)

    return {"internal": internal_results, "external": external}



# ---------------------- VER BASE ------------------------
@app.get("/numeros/full")
def get_numeros_full(limit: int = 50, user=Depends(get_current_user)):
    return {
        "status": "ok",
        "rows": DF.head(limit).to_dict(orient="records"),
        "total_rows": len(DF),
        "limit_used": limit
    }



# ---------------------- HISTORIAL -----------------------
@app.get("/history")
def history(user=Depends(get_current_user)):
    user_hist = [h for h in HISTORY if h["asesor"] == user["asesor"]]
    return {"history": user_hist[-200:]}



# ---------------------- RECARGAR EXCEL ------------------
@app.get("/reload")
def reload_data(user=Depends(get_current_user)):
    global DF
    DF = load_data()
    return {"status": "ok", "rows_loaded": len(DF)}



# ---------------------- EXPORTAR ------------------------
@app.get("/export")
def export_latest(user=Depends(get_current_user)):
    user_hist = [h for h in HISTORY if h["asesor"] == user["asesor"]]

    if not user_hist:
        raise HTTPException(status_code=404, detail="No hay historial")

    last = user_hist[-1]
    nombre, dpi, nit = last["nombre"], last["dpi"], last["nit"]

    query = " ".join([nombre, dpi, nit]).strip().lower()

    matches = DF[DF["search_text"].str.contains(query, na=False)] if query else pd.DataFrame()

    rows = []

    for _, row in matches.iterrows():
        phones = [
            str(row[c]).strip()
            for c in ["Tel_1", "Tel_2", "Tel_3", "Tel_4", "Tel_5"]
            if str(row[c]).strip()
        ]

        rows.append({
            "ID": row.get("ID", ""),
            "Nombre": row.get("NOMBRE_CLIENTE", ""),
            "DPI": row.get("DPI", ""),
            "NIT": row.get("NIT", ""),
            "Email": row.get("EMAIL", ""),
            "FechaNacimiento": row.get("fecha_nacimiento", ""),
            "TelBase": ";".join(phones)
        })

    df_out = pd.DataFrame(rows)
    return {"csv": df_out.to_csv(index=False)}
    
