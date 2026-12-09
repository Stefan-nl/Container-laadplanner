import re
import hmac
import io
import html
from pathlib import Path
import pandas as pd
import streamlit as st
import plotly.graph_objects as go
from pypdf import PdfReader

st.set_page_config(page_title="Container Laadplanner", layout="wide")


def controleer_wachtwoord() -> bool:
    """Toon de app pas nadat het gedeelde wachtwoord correct is ingevoerd."""
    if st.session_state.get("ingelogd", False):
        return True

    st.title("🔒 Container Laadplanner")
    st.write("Voer het wachtwoord in om de laadplanner te openen.")
    with st.form("login_form", clear_on_submit=False):
        ingevoerd = st.text_input("Wachtwoord", type="password")
        aanmelden = st.form_submit_button("Aanmelden", type="primary")

    if aanmelden:
        verwacht = st.secrets.get("APP_PASSWORD", "")
        if verwacht and hmac.compare_digest(ingevoerd, verwacht):
            st.session_state["ingelogd"] = True
            st.rerun()
        else:
            st.error("Het wachtwoord is niet juist.")
    return False


if not controleer_wachtwoord():
    st.stop()

CONTAINERS = {
    "20ft Standaard": {"L": 590, "B": 235, "H": 239, "max_gewicht": 28200},
    "40ft Standaard": {"L": 1203, "B": 235, "H": 239, "max_gewicht": 26700},
    "40ft High Cube": {"L": 1203, "B": 235, "H": 269, "max_gewicht": 26500},
    "Vrachtwagen (13,6m Oplegger)": {"L": 1360, "B": 245, "H": 270, "max_gewicht": 24000},
    "Bakwagen (7,2m)": {"L": 720, "B": 245, "H": 240, "max_gewicht": 10000},
}

KLEUREN = {
    "IBC": "#3B82F6",
    "Pallet 4 drums": "#10B981",
    "Pallet 6 drums": "#059669",
    "Pallet 34 cans": "#F59E0B",
    "Pallet 51 cans": "#D97706",
    "Overige pallet": "#8B5CF6",
}

def bepaal_ladingtype(product_tekst: str) -> str:
    tekst = re.sub(r"\s+", " ", str(product_tekst).strip().lower())

    # Ondersteunt zowel Excel-notatie (4 x 200 kg) als AYPA-notatie
    # (4 d200l voor drums en 32 c25kg voor cans).
    match = re.match(r"^(\d+)\s*(?:x|d|c)\s*", tekst)
    if match:
        aantal = int(match.group(1))
        is_drum = bool(re.match(r"^\d+\s*d", tekst)) or any(x in tekst for x in ["drum", "d200l", "d220l"])
        is_can = bool(re.match(r"^\d+\s*c", tekst)) or any(x in tekst for x in ["can", "pail", "c20", "c25"])
        if aantal == 1 and ("1000" in tekst or "ibc" in tekst):
            return "IBC"
        # De letter uit de AYPA-eenheid is leidend. Daardoor wordt
        # '6 c25kg' als cans herkend en niet als pallet met 6 drums.
        if is_can:
            return "Pallet 51 cans" if 48 <= aantal <= 51 else "Pallet 34 cans"
        if is_drum:
            return "Pallet 4 drums" if aantal <= 4 else "Pallet 6 drums"
        if aantal in [4, 6]:
            return "Pallet 4 drums" if aantal == 4 else "Pallet 6 drums"
        if 30 <= aantal <= 34:
            return "Pallet 34 cans"
        if 48 <= aantal <= 51:
            return "Pallet 51 cans"
        if aantal == 1:
            return "IBC"
    return "Overige pallet"


def parse_afmetingen(dim_tekst: str):
    match = re.search(r"(\d+(?:[.,]\d+)?)\s*x\s*(\d+(?:[.,]\d+)?)\s*x\s*(\d+(?:[.,]\d+)?)", str(dim_tekst).lower())
    if not match:
        return None
    l = float(match.group(1).replace(",", "."))
    b = float(match.group(2).replace(",", "."))
    h = float(match.group(3).replace(",", "."))
    if max(l, b, h) > 500:
        l, b, h = l / 10, b / 10, h / 10
    return l, b, h

def lees_excel(uploaded_file):
    raw = pd.read_excel(uploaded_file, sheet_name=0, header=None)
    def norm(v):
        t = "" if pd.isna(v) else str(v).strip().lower()
        return re.sub(r"\s+", " ", t)
    koprij, kolommen = None, {}
    for rij in range(min(len(raw), 20)):
        gevonden = {}
        for kolom, tekst in enumerate(norm(v) for v in raw.iloc[rij].tolist()):
            compact = tekst.replace(" ", "")
            if "pallet" in tekst and ("nr" in tekst or "number" in tekst):
                gevonden["pallet"] = kolom
            elif compact in ["products", "product", "productomschrijving"]:
                gevonden["product"] = kolom
            elif "productie" in tekst and ("datum" in tekst or "date" in tekst):
                gevonden["productiedatum"] = kolom
            elif "batch" in tekst:
                gevonden["batchnummer"] = kolom
            elif "dimension" in tekst or "afmeting" in tekst:
                gevonden["dimension"] = kolom
            elif "gross" in tekst or "bruto" in tekst:
                gevonden["gross"] = kolom
            elif "netto" in tekst or compact.startswith("netweight") or compact.startswith("nettweight"):
                gevonden["net"] = kolom
            elif compact in ["hscode", "hscodes", "goederencode", "commoditycode"] or "hs code" in tekst:
                gevonden["hs_code"] = kolom
        if all(k in gevonden for k in ["pallet", "product", "dimension", "gross"]):
            koprij, kolommen = rij, gevonden; break
    if koprij is None:
        raise ValueError("Geen geldige kopregel gevonden met Pallet nr., Products, Dimension en Gross weights.")
    order_nr, klant = "Onbekend", "Onbekend"
    for rij in range(koprij):
        for kolom, tekst in enumerate(norm(v) for v in raw.iloc[rij].tolist()):
            if "order number" in tekst or "ordernummer" in tekst:
                for rr in range(rij+1, koprij):
                    if pd.notna(raw.iloc[rr,kolom]): order_nr=str(raw.iloc[rr,kolom]).strip(); break
            if "customer" in tekst or "klant" in tekst:
                for rr in range(rij+1,koprij):
                    if pd.notna(raw.iloc[rr,kolom]): klant=str(raw.iloc[rr,kolom]).strip(); break
    def num(v):
        if pd.isna(v): return 0.0
        t=str(v).strip().replace(" ","")
        t=t.replace(".","").replace(",",".") if "," in t and "." in t else t.replace(",",".")
        try: return float(t)
        except ValueError: return 0.0
    items=[]
    for idx in range(koprij+1,len(raw)):
        pn=raw.iloc[idx,kolommen["pallet"]]; prod=raw.iloc[idx,kolommen["product"]]; dim=raw.iloc[idx,kolommen["dimension"]]
        if pd.isna(pn) or pd.isna(prod) or pd.isna(dim): continue
        afm=parse_afmetingen(dim)
        if not afm: continue
        gross = num(raw.iloc[idx, kolommen["gross"]])
        net = num(raw.iloc[idx, kolommen["net"]]) if "net" in kolommen else 0.0
        productiedatum = raw.iloc[idx, kolommen["productiedatum"]] if "productiedatum" in kolommen else ""
        batchnummer = raw.iloc[idx, kolommen["batchnummer"]] if "batchnummer" in kolommen else ""
        hs_code = raw.iloc[idx, kolommen["hs_code"]] if "hs_code" in kolommen else ""
        l, b, h = afm
        items.append({
            "pallet_nr": str(pn).strip(), "product": str(prod).strip(),
            "type": bepaal_ladingtype(prod), "L": l, "B": b, "H": h,
            "gewicht": gross, "bruto_gewicht": gross, "netto_gewicht": net,
            "productiedatum": "" if pd.isna(productiedatum) else str(productiedatum).strip(),
            "batchnummer": "" if pd.isna(batchnummer) else str(batchnummer).strip(),
            "hs_code": "" if pd.isna(hs_code) else str(hs_code).strip(),
        })
    return order_nr, klant, pd.DataFrame(items)

def mag_op_elkaar(onder: dict, boven: dict, max_h: float, speling_h: float) -> bool:
    if onder["H"] + boven["H"] + speling_h > max_h:
        return False
    t_onder, t_boven = onder["type"], boven["type"]
    past_grondvlak = ((boven["L"] <= onder["L"] and boven["B"] <= onder["B"]) or
                       (boven["B"] <= onder["L"] and boven["L"] <= onder["B"]))
    if t_boven == "Overige pallet":
        return past_grondvlak and boven["gewicht"] <= onder["gewicht"]
    if t_onder == "IBC":
        return t_boven in ["IBC", "Pallet 4 drums", "Pallet 6 drums", "Pallet 34 cans"]
    if t_onder == "Pallet 51 cans":
        return t_boven == "Pallet 34 cans"
    if t_onder == "Pallet 4 drums":
        return t_boven in ["Pallet 4 drums", "Pallet 34 cans"]
    if t_onder == "Pallet 6 drums":
        return t_boven in ["Pallet 6 drums", "Pallet 34 cans"]
    return False

def bouw_stapels(df: pd.DataFrame, max_h: float, speling_h: float,
                   niet_stapelen: bool = False, max_dubbele_stapels=None):
    records = df.to_dict("records")
    prio = {"IBC": 1, "Pallet 51 cans": 2, "Pallet 4 drums": 3,
            "Pallet 6 drums": 4, "Pallet 34 cans": 5, "Overige pallet": 6}
    records.sort(key=lambda r: (prio.get(r["type"], 9), -r["gewicht"]))
    doel = 0 if niet_stapelen else (len(records) // 2 if max_dubbele_stapels is None
                                    else max(0, min(int(max_dubbele_stapels), len(records) // 2)))
    gebruikt, paren = set(), []
    for i, onder in enumerate(records):
        if len(paren) >= doel:
            break
        if i in gebruikt:
            continue
        kandidaten = [j for j, boven in enumerate(records)
                      if j != i and j not in gebruikt
                      and bool(onder.get("stapelbaar", True))
                      and bool(boven.get("stapelbaar", True))
                      and mag_op_elkaar(onder, boven, max_h, speling_h)]
        # Voorkeursvolgorde is gebaseerd op de praktische laadwijze:
        # IBC onder + drums/cans boven krijgt voorrang boven IBC + IBC.
        # Zo worden gemengde orders niet opgesplitst in dubbele IBC's en
        # dubbele drumspallets terwijl 1-op-1 IBC/drum-combinaties mogelijk zijn.
        if onder["type"] == "IBC":
            voorkeur_boven = {
                "Pallet 4 drums": 0,
                "Pallet 6 drums": 0,
                "Pallet 34 cans": 1,
                "Pallet 51 cans": 1,
                "Overige pallet": 2,
                "IBC": 3,
            }
            kandidaten.sort(key=lambda j: (
                voorkeur_boven.get(records[j]["type"], 9),
                records[j]["gewicht"]
            ))
        else:
            kandidaten.sort(key=lambda j: (
                0 if records[j]["type"] in ["Pallet 34 cans", "Overige pallet"] else 1,
                records[j]["gewicht"]
            ))
        if kandidaten:
            j = kandidaten[0]
            gebruikt.update((i, j))
            paren.append((onder, records[j]))
    combinaties = paren + [(r, None) for i, r in enumerate(records) if i not in gebruikt]
    return [{
        "onder": o, "boven": b,
        "L": max(o["L"], b["L"]) if b else o["L"],
        "B": max(o["B"], b["B"]) if b else o["B"],
        "H": o["H"] + (b["H"] if b else 0),
        "gewicht": o["gewicht"] + (b["gewicht"] if b else 0),
        "label": f"{o['pallet_nr']} + {b['pallet_nr']}" if b else str(o["pallet_nr"]),
        "is_dubbel_ibc": bool(b and o["type"] == "IBC" and b["type"] == "IBC"),
        "is_dubbel": b is not None,
        # Dubbele IBC's kunnen niet door de lagere vrije deuropening en mogen
        # daarom niet in de laatste positie bij de containerdeuren staan.
        "deur_onveilig": bool(b and o["type"] == "IBC" and b["type"] == "IBC"),
        # IBC met drums/cans bovenop mag wel bij de deuren: die combinatie kan
        # tijdens het laden schuin door de deuropening worden ingestoken.
        "deur_schuin_mogelijk": bool(b and o["type"] == "IBC" and b["type"] != "IBC")
    } for o, b in combinaties]

def zoek_vrije_plek(vrije_ruimtes: list, req_l: float, req_b: float, voorkeur_midden: float = None):
    best_idx = None
    best_optie = None
    best_score = float("inf")

    for idx, (rx, ry, rw, rd) in enumerate(vrije_ruimtes):
        for (l, b, gedraaid) in [(req_l, req_b, False), (req_b, req_l, True)]:
            if l <= rw and b <= rd:
                rest = (rw * rd) - (l * b)
                if voorkeur_midden is not None:
                    # Afstand van het midden van de pallet tot het midden van de container
                    afstand_midden = abs((rx + l / 2) - voorkeur_midden)
                    score = afstand_midden * 1000 + rest
                else:
                    score = rx * 1000 + rest

                if score < best_score:
                    best_score = score
                    best_idx = idx
                    best_optie = (rx, ry, l, b, gedraaid)

    if best_idx is not None:
        rx, ry, rw, rd = vrije_ruimtes.pop(best_idx)
        _, _, l, b, _ = best_optie
        if rw - l > 0:
            vrije_ruimtes.append((rx + l, ry, rw - l, rd))
        if rd - b > 0:
            vrije_ruimtes.append((rx, ry + b, l, rd - b))
        return best_optie
    return None

def zoek_drie_smalle_startpallets(stapels, cont_spec, speling_xy):
    """Zoek 2 lange smalle pallets plus 1 kleine pallet voor één start-rij.

    Praktijkpatroon: twee pallets met circa 80 cm breedte en minimaal 120 cm
    lengte, plus een pallet van circa 60 x 80 cm. De kleine pallet wordt eerst
    geplaatst met 60 cm over de containerbreedte; de lange pallets komen ernaast.
    """
    # Deze 60 + 80 + 80-start-rij is uitsluitend bedoeld voor zeecontainers.
    # Wegvoertuigen hebben in de app 245 cm binnenbreedte; daar moet keuze 0
    # juist direct vanaf het kopschot in normale rijen van twee laden.
    if cont_spec["B"] > 235:
        return None
    enkel = [x for x in stapels if not x.get("is_dubbel")]
    kleine = []
    lange = []
    for stapel in enkel:
        a, b = sorted([float(stapel["L"]), float(stapel["B"])])
        if a <= 65 + speling_xy and b <= 85 + speling_xy:
            kleine.append(stapel)
        elif a <= 85 + speling_xy and b >= 115:
            lange.append(stapel)
    if not kleine or len(lange) < 2:
        return None
    # Kies eerst de kleinste pallet en daarna de twee langste smalle pallets.
    klein = min(kleine, key=lambda x: x["L"] * x["B"])
    lang1, lang2 = sorted(lange, key=lambda x: max(x["L"], x["B"]), reverse=True)[:2]
    breedte_totaal = min(klein["L"], klein["B"]) + min(lang1["L"], lang1["B"]) + min(lang2["L"], lang2["B"]) + 3 * speling_xy
    if breedte_totaal > cont_spec["B"]:
        return None
    return klein, lang1, lang2


def zoek_compact_vrachtwagenpatroon(stapels, cont_spec, aantal_voorin):
    """Herken het praktijkpatroon 4 grote + 2 lange smalle + 1 kleine pallet.

    Dit patroon wordt alleen gebruikt bij een 13,6m oplegger en keuze 0.
    Het vult de laatste drie pallets dwars over de breedte uit en gebruikt het
    15 cm verspringende vak achter de kortere pallet in de tweede rij.
    """
    if cont_spec["L"] < 1300 or int(aantal_voorin) != 0:
        return None
    enkel = [x for x in stapels if not x.get("is_dubbel")]
    if len(enkel) != 7:
        return None
    klein = [x for x in enkel if min(x["L"], x["B"]) <= 65 and max(x["L"], x["B"]) <= 85]
    smal = [x for x in enkel if min(x["L"], x["B"]) <= 85 and max(x["L"], x["B"]) >= 115 and x not in klein]
    groot = [x for x in enkel if min(x["L"], x["B"]) >= 95 and max(x["L"], x["B"]) >= 115]
    if len(klein) != 1 or len(smal) != 2 or len(groot) != 4:
        return None
    # De langste smalle pallet gebruikt het nisje achter de kortste grote pallet.
    smal = sorted(smal, key=lambda x: max(x["L"], x["B"]), reverse=True)
    groot = sorted(groot, key=lambda x: min(x["L"], x["B"]), reverse=True)
    return groot, smal, klein[0]


def plaats_compact_vrachtwagenpatroon(nieuwe_container, patroon, cont_spec, speling_xy):
    groot, smal, klein = patroon
    cont = nieuwe_container(1)

    def voeg_toe(stapel, x, y, placed_l, placed_b):
        cont["items"].append({**stapel, "x": x, "y": y,
            "placed_L": placed_l, "placed_B": placed_b,
            "gedraaid": (placed_l != stapel["L"]),
            "truck_compact_patroon": True})
        cont["totaal_gewicht"] += stapel["gewicht"]

    # Rij 1: twee grote pallets; korte zijde in laadlengte.
    g1, g2, g3, g4 = groot
    d1, d2 = min(g1["L"], g1["B"]), min(g2["L"], g2["B"])
    w1, w2 = max(g1["L"], g1["B"]), max(g2["L"], g2["B"])
    voeg_toe(g1, 0.0, 0.0, d1, w1)
    voeg_toe(g2, 0.0, cont_spec["B"] - w2, d2, w2)
    rij2_x = max(d1, d2) + speling_xy

    # Rij 2: kortste grote pallet boven, diepere pallet eronder.
    rij2 = sorted([g3, g4], key=lambda x: min(x["L"], x["B"]))
    kort_g, diep_g = rij2[0], rij2[1]
    kort_d, kort_w = min(kort_g["L"], kort_g["B"]), max(kort_g["L"], kort_g["B"])
    diep_d, diep_w = min(diep_g["L"], diep_g["B"]), max(diep_g["L"], diep_g["B"])
    voeg_toe(kort_g, rij2_x, 0.0, kort_d, kort_w)
    voeg_toe(diep_g, rij2_x, cont_spec["B"] - diep_w, diep_d, diep_w)
    diep_einde = rij2_x + max(kort_d, diep_d) + speling_xy
    nis_einde = rij2_x + kort_d + speling_xy

    # Laatste breedterij: langste smalle pallet in de nis, daarna de andere
    # smalle pallet en de kleine pallet onder elkaar.
    lang_s, kort_s = smal
    ls_l, ls_b = max(lang_s["L"], lang_s["B"]), min(lang_s["L"], lang_s["B"])
    ks_l, ks_b = max(kort_s["L"], kort_s["B"]), min(kort_s["L"], kort_s["B"])
    kl_l, kl_b = max(klein["L"], klein["B"]), min(klein["L"], klein["B"])
    if ls_b + ks_b + kl_b > cont_spec["B"] + 0.01:
        return None
    voeg_toe(lang_s, nis_einde, 0.0, ls_l, ls_b)
    voeg_toe(kort_s, diep_einde, ls_b, ks_l, ks_b)
    voeg_toe(klein, diep_einde, ls_b + ks_b, kl_l, kl_b)
    cont["x_links"] = max(i["x"] + i["placed_L"] for i in cont["items"])
    cont["x_rechts"] = cont["x_links"]
    cont["rij_teller"] = len(cont["items"])
    return cont


def laad_containers(stapels: list, cont_spec: dict, speling_xy: float,
                     stapelverdeling="Voor en achter verdeeld",
                     aantal_voorin=1, orientatie_voorin="Breedte",
                     laatste_twee_ibc=False):

    is_oplegger = (cont_spec["L"] >= 1300)

    if is_oplegger:
        # Zet naar keuze 1 of 2 IBC's voorin; de rest wordt daarna per twee geplaatst.
        ibcs = [s for s in stapels if s["onder"]["type"] == "IBC"]
        overig = [s for s in stapels if s["onder"]["type"] != "IBC"]
        ibcs.sort(key=lambda s: -s["gewicht"])
        overig.sort(key=lambda s: -(s["L"] * s["B"]))

        aantal_voorin = max(0, min(int(aantal_voorin), 2))
        kop_pallets = ibcs[:aantal_voorin]
        resterende_ibcs = ibcs[aantal_voorin:]
        deur_ibcs = []
        if laatste_twee_ibc and len(resterende_ibcs) >= 2:
            deur_ibcs = resterende_ibcs[-2:]
            resterende_ibcs = resterende_ibcs[:-2]
        # De gereserveerde IBC's worden als laatste twee posities geladen,
        # zodat ze bij de deuren met een stalen beugel gezekerd kunnen worden.
        geordende_stapels = kop_pallets + resterende_ibcs + overig + deur_ibcs
    else:
        dubbele_ibc = [x for x in stapels if x.get("deur_onveilig")]
        overige_dubbele = [x for x in stapels if x.get("is_dubbel") and not x.get("deur_onveilig")]
        enkele = [x for x in stapels if not x.get("is_dubbel")]
        dubbele_ibc.sort(key=lambda x: -x["gewicht"])
        overige_dubbele.sort(key=lambda x: (-x["gewicht"], -(x["L"] * x["B"])))
        enkele.sort(key=lambda x: (-(x["L"] * x["B"]), -x["gewicht"]))

        # Verdeel dubbele IBC's op basis van de gekozen modus, maar zorg
        # dat er altijd enkele IBC's achter staan: nooit dubbel bij de deuren.
        if dubbele_ibc:
            if stapelverdeling == "Dubbele stapels in het midden":
                helft = len(enkele) // 2
                geordende_stapels = enkele[:helft] + dubbele_ibc + overige_dubbele + enkele[helft:]
            elif stapelverdeling == "Voor en achter verdeeld":
                kop = (len(dubbele_ibc) + 1) // 2
                midden = max(1, len(enkele) // 2)
                geordende_stapels = (dubbele_ibc[:kop] + enkele[:midden]
                                     + overige_dubbele + dubbele_ibc[kop:] + enkele[midden:])
            elif stapelverdeling == "Vanaf achterzijde uitvullen":
                # Het laatste paar vloerplaatsen blijft enkel vanwege de deurhoogte.
                reserve = min(2, len(enkele))
                geordende_stapels = (enkele[:-reserve] + dubbele_ibc
                                     + overige_dubbele + enkele[-reserve:])
            else:  # Maximaal stapelen
                geordende_stapels = dubbele_ibc + overige_dubbele + enkele
        elif stapelverdeling == "Dubbele stapels in het midden":
            helft = len(enkele) // 2
            geordende_stapels = enkele[:helft] + overige_dubbele + enkele[helft:]
        elif stapelverdeling == "Vanaf achterzijde uitvullen":
            geordende_stapels = enkele + overige_dubbele
        elif stapelverdeling == "Maximaal stapelen":
            geordende_stapels = overige_dubbele + enkele
        else:
            helft = (len(overige_dubbele) + 1) // 2
            geordende_stapels = overige_dubbele[:helft] + enkele + overige_dubbele[helft:]

    # Praktijklimiet voor standaard-IBC's: 10 vloerposities in 20ft,
    # 20 in 40ft/40ft HC. Geldt ook bij proefindeling zonder stapelen.
    standaard_ibc_order = (
        bool(stapels)
        and cont_spec["B"] == 235
        and all(s["onder"]["type"] == "IBC"
                and abs(float(s["onder"]["L"]) - 120) <= 2
                and abs(float(s["onder"]["B"]) - 100) <= 2
                for s in stapels)
    )
    ibc_vloerlimiet = (10 if cont_spec["L"] < 700 else 20) if standaard_ibc_order else None

    containers = []
    def nieuwe_container(nr):
        return {
            "nr": nr,
            "items": [],
            "totaal_gewicht": 0.0,
            "rij_teller": 0,
            "x_links": 0.0,
            "x_rechts": 0.0,
            "kop_geplaatst": 0,
            "kop_doel": max(0, min(int(aantal_voorin), 2)) if is_oplegger else 0,
            "truck_rij_x": 0.0,
            "truck_rij_aantal": 0,
            "truck_rij_diepte": 0.0,
        }

    # Specifiek praktisch vrachtwagenpatroon voor deze gemengde 7-palletzending.
    compact_patroon = zoek_compact_vrachtwagenpatroon(geordende_stapels, cont_spec, aantal_voorin)
    if compact_patroon:
        compact_cont = plaats_compact_vrachtwagenpatroon(nieuwe_container, compact_patroon, cont_spec, speling_xy)
        if compact_cont is not None:
            return [compact_cont]

    # Praktijkoptimalisatie voor smalle afwijkende pallets in zeecontainers.
    smalle_start = zoek_drie_smalle_startpallets(geordende_stapels, cont_spec, speling_xy)
    if smalle_start:
        klein, lang1, lang2 = smalle_start
        eerste = nieuwe_container(1)
        y_pos = 0.0
        rij_diepte = 0.0
        for stapel, kleine_eerst in [(klein, True), (lang1, False), (lang2, False)]:
            if kleine_eerst:
                placed_l = max(stapel["L"], stapel["B"])
                placed_b = min(stapel["L"], stapel["B"])
            else:
                placed_l = max(stapel["L"], stapel["B"])
                placed_b = min(stapel["L"], stapel["B"])
            eerste["items"].append({
                **stapel, "x": 0.0, "y": y_pos,
                "placed_L": placed_l, "placed_B": placed_b,
                "gedraaid": (placed_l != stapel["L"]),
                "start_rij_smalle_pallets": True,
            })
            y_pos += placed_b + speling_xy
            rij_diepte = max(rij_diepte, placed_l + speling_xy)
            eerste["totaal_gewicht"] += stapel["gewicht"]
        eerste["x_links"] = rij_diepte
        eerste["x_rechts"] = rij_diepte
        eerste["rij_teller"] = 2
        containers.append(eerste)
        ids = {id(klein), id(lang1), id(lang2)}
        geordende_stapels = [x for x in geordende_stapels if id(x) not in ids]

    for stapel in geordende_stapels:
        geplaatst = False
        L_met_speling = stapel["L"] + speling_xy
        B_met_speling = stapel["B"] + speling_xy
        langste = max(L_met_speling, B_met_speling)
        kortste = min(L_met_speling, B_met_speling)

        for cont in containers:
            if ibc_vloerlimiet is not None and len(cont["items"]) >= ibc_vloerlimiet:
                continue
            if cont["totaal_gewicht"] + stapel["gewicht"] > cont_spec["max_gewicht"]:
                continue

            # Instelbare koppositie voor oplegger: 1 of 2 pallets, in lengte of breedte.
            if is_oplegger and cont["kop_geplaatst"] < cont["kop_doel"]:
                x_pos = cont["x_links"]
                if orientatie_voorin == "Breedte":
                    p_l, p_b = kortste, langste
                else:
                    p_l, p_b = langste, kortste
                if p_b <= cont_spec["B"] and x_pos + p_l <= cont_spec["L"]:
                    y_pos = (cont_spec["B"] - (p_b - speling_xy)) / 2
                    gedraaid = (p_l != L_met_speling)
                    cont["items"].append({
                        **stapel,
                        "x": x_pos,
                        "y": y_pos,
                        "placed_L": p_l - speling_xy,
                        "placed_B": p_b - speling_xy,
                        "gedraaid": gedraaid
                    })
                    cont["x_links"] += p_l
                    cont["x_rechts"] = cont["x_links"]
                    cont["kop_geplaatst"] += 1
                    cont["truck_rij_x"] = cont["x_links"]
                    cont["totaal_gewicht"] += stapel["gewicht"]
                    geplaatst = True
                    break

                          # Na de koppositie: vrachtwagen in rechte rijen, steeds twee
            # pallets naast elkaar met dezelfde oriëntatie.
            if is_oplegger:
                # Vrachtwagen in echte, uitgelijnde rijen van maximaal twee.
                # De tweede pallet begint op precies dezelfde X als de eerste;
                # pas na twee pallets schuift de volgende rij op met de diepste pallet.
                orientaties = [(kortste, langste), (langste, kortste)]
                for p_l, p_b in orientaties:
                    if p_b > cont_spec["B"]:
                        continue
                    rij_x = cont["truck_rij_x"]
                    rij_aantal = cont["truck_rij_aantal"]
                    if rij_aantal == 0:
                        y_pos = 0.0
                    else:
                        y_pos = cont_spec["B"] - (p_b - speling_xy)
                        # Tweede pallet mag de eerste niet overlappen.
                        eerste_breedte = cont["items"][-1]["placed_B"] if cont["items"] else 0.0
                        if eerste_breedte + (p_b - speling_xy) > cont_spec["B"]:
                            continue
                    if rij_x + (p_l - speling_xy) > cont_spec["L"]:
                        continue
                    cont["items"].append({**stapel, "x": rij_x, "y": y_pos,
                        "placed_L": p_l - speling_xy, "placed_B": p_b - speling_xy,
                        "gedraaid": (p_l != L_met_speling), "truck_rechte_rij": True})
                    cont["truck_rij_diepte"] = max(cont["truck_rij_diepte"], p_l)
                    cont["truck_rij_aantal"] += 1
                    if cont["truck_rij_aantal"] == 2:
                        cont["truck_rij_x"] += cont["truck_rij_diepte"]
                        cont["truck_rij_aantal"] = 0
                        cont["truck_rij_diepte"] = 0.0
                    cont["x_links"] = cont["truck_rij_x"]
                    cont["x_rechts"] = cont["truck_rij_x"]
                    cont["rij_teller"] += 1
                    cont["totaal_gewicht"] += stapel["gewicht"]
                    geplaatst = True
                    break
                if geplaatst:
                    break
            else:
                # Zeecontainer houdt het bestaande om-en-om-patroon.
                if langste + kortste <= cont_spec["B"]:
                    voorkeur_links = (cont["rij_teller"] % 2 == 0)
                    kanten_volgorde = [True, False] if voorkeur_links else [False, True]
                    for is_linker_kant in kanten_volgorde:
                        rij_nr = cont["rij_teller"] // 2
                        if rij_nr % 2 == 0:
                            norm_l, norm_b = ((langste, kortste) if is_linker_kant else (kortste, langste))
                        else:
                            norm_l, norm_b = ((kortste, langste) if is_linker_kant else (langste, kortste))
                        x_pos = cont["x_links"] if is_linker_kant else cont["x_rechts"]
                        for (p_l, p_b) in [(norm_l, norm_b), (kortste, langste)]:
                            y_pos = 0.0 if is_linker_kant else cont_spec["B"] - (p_b - speling_xy)
                            eind_x = x_pos + (p_l - speling_xy)
                            deurzone = 120.0 if stapel.get("deur_onveilig") else 0.0
                            if eind_x <= cont_spec["L"] - deurzone:
                                cont["items"].append({**stapel, "x": x_pos, "y": y_pos,
                                    "placed_L": p_l - speling_xy, "placed_B": p_b - speling_xy,
                                    "gedraaid": (p_l != L_met_speling)})
                                if is_linker_kant: cont["x_links"] += p_l
                                else: cont["x_rechts"] += p_l
                                cont["rij_teller"] += 1
                                cont["totaal_gewicht"] += stapel["gewicht"]
                                geplaatst = True
                                break
                        if geplaatst: break
                    if geplaatst: break
        if not geplaatst:
            nieuw_cont = nieuwe_container(len(containers) + 1)
            if is_oplegger:
                if nieuw_cont["kop_doel"] == 0:
                    # Geen gecentreerde koppositie: dit is direct de eerste
                    # pallet van rij 1, links tegen het kopschot.
                    p_l, p_b = kortste, langste
                    y_pos = 0.0
                else:
                    if orientatie_voorin == "Breedte":
                        p_l, p_b = kortste, langste
                    else:
                        p_l, p_b = langste, kortste
                    y_pos = (cont_spec["B"] - (p_b - speling_xy)) / 2
                gedraaid = (p_l != L_met_speling)
                nieuw_cont["items"].append({
                    **stapel,
                    "x": 0.0,
                    "y": y_pos,
                    "placed_L": p_l - speling_xy,
                    "placed_B": p_b - speling_xy,
                    "gedraaid": gedraaid
                })
                nieuw_cont["x_links"] = p_l
                nieuw_cont["x_rechts"] = p_l
                if nieuw_cont["kop_doel"] > 0:
                    nieuw_cont["kop_geplaatst"] = 1
                    nieuw_cont["truck_rij_x"] = p_l
                    nieuw_cont["truck_rij_aantal"] = 0
                else:
                    # Keuze 0: deze eerste pallet is de eerste positie van rij 1.
                    nieuw_cont["kop_geplaatst"] = 0
                    nieuw_cont["truck_rij_x"] = 0.0
                    nieuw_cont["truck_rij_aantal"] = 1
                    nieuw_cont["truck_rij_diepte"] = p_l
                    nieuw_cont["x_links"] = 0.0
                    nieuw_cont["x_rechts"] = 0.0
                nieuw_cont["totaal_gewicht"] = stapel["gewicht"]
                containers.append(nieuw_cont)
            elif langste + kortste <= cont_spec["B"] and langste <= cont_spec["L"]:
                p_l, p_b = langste, kortste
                gedraaid = (p_l != L_met_speling)
                nieuw_cont["items"].append({
                    **stapel,
                    "x": 0.0,
                    "y": 0.0,
                    "placed_L": p_l - speling_xy,
                    "placed_B": p_b - speling_xy,
                    "gedraaid": gedraaid
                })
                nieuw_cont["x_links"] = p_l
                nieuw_cont["rij_teller"] = 1
                nieuw_cont["totaal_gewicht"] = stapel["gewicht"]
                containers.append(nieuw_cont)
            else:
                st.error(f"Stapel {stapel['label']} past niet in het om-en-om-patroon!")

    return containers



def controleer_overlap(cont):
    overlaps = []
    items = cont.get("items", [])
    for i, a in enumerate(items):
        for b in items[i + 1:]:
            overlap_x = a["x"] < b["x"] + b["placed_L"] and b["x"] < a["x"] + a["placed_L"]
            overlap_y = a["y"] < b["y"] + b["placed_B"] and b["y"] < a["y"] + a["placed_B"]
            if overlap_x and overlap_y:
                overlaps.append(f"{a['label']} ↔ {b['label']}")
    return overlaps


def teken_container(cont: dict, cont_spec: dict):
    fig = go.Figure()

    fig.add_shape(
        type="rect",
        x0=0, y0=0, x1=cont_spec["L"], y1=cont_spec["B"],
        line=dict(color="#1E293B", width=3),
        fillcolor="#F8FAFC"
    )

    for item in cont["items"]:
        x0, y0 = item["x"], item["y"]
        x1, y1 = x0 + item["placed_L"], y0 + item["placed_B"]
        kleur = KLEUREN.get(item["onder"]["type"], "#64748B")

        fig.add_shape(
            type="rect",
            x0=x0, y0=y0, x1=x1, y1=y1,
            line=dict(color="#FFFFFF", width=1.5),
            fillcolor=kleur,
            opacity=0.88
        )

        tekst = f"#{item['onder']['pallet_nr']}"
        if item["boven"]:
            tekst += f"<br>+#{item['boven']['pallet_nr']}"

        fig.add_annotation(
            x=(x0 + x1) / 2,
            y=(y0 + y1) / 2,
            text=tekst,
            showarrow=False,
            font=dict(color="white", size=11, family="Arial Black"),
        )

        hover_tekst = (
            f"<b>{item['label']}</b><br>"
            f"Positie: ({x0:.0f}, {y0:.0f}) cm<br>"
            f"Afmeting: {item['placed_L']:.0f} x {item['placed_B']:.0f} x {item['H']:.0f} cm<br>"
            f"Gewicht: {item['gewicht']:.1f} kg<br>"
            f"Onder: {item['onder']['product']}<br>"
            + (f"Boven: {item['boven']['product']}" if item["boven"] else "Enkel gestapeld")
        )

        fig.add_trace(go.Scatter(
            x=[(x0 + x1) / 2],
            y=[(y0 + y1) / 2],
            mode="markers",
            marker=dict(size=20, opacity=0),
            hoverinfo="text",
            hovertext=hover_tekst,

            showlegend=False
        ))

    fig.update_layout(
        title=f"Container {cont['nr']} — Bovenaanzicht (Deuren rechts)",
        xaxis=dict(range=[-20, cont_spec["L"] + 20], title="Lengte (cm)", showgrid=False),
        yaxis=dict(range=[-20, cont_spec["B"] + 20], title="Breedte (cm)", scaleanchor="x", scaleratio=1, showgrid=False),
        height=340,
        margin=dict(l=20, r=20, t=45, b=20),
        plot_bgcolor="white"
    )
    return fig

def maak_excel_export(containers: list, order_nr: str, klant: str) -> bytes:
    rijen = []
    for cont in containers:
        for item in cont["items"]:
            rijen.append({
                "Container": f"Container {cont['nr']}",
                "Positie X (cm)": item["x"],
                "Positie Y (cm)": item["y"],
                "Stapel": item["label"],
                "Pallet Onder": item["onder"]["pallet_nr"],
                "Product Onder": item["onder"]["product"],
                "Pallet Boven": item["boven"]["pallet_nr"] if item["boven"] else "-",
                "Product Boven": item["boven"]["product"] if item["boven"] else "-",
                "Totale Hoogte (cm)": item["H"],
                "Totaal Bruto Gewicht Stapel (kg)": item["gewicht"],
                "Bruto Onder (kg)": item["onder"].get("bruto_gewicht", item["onder"]["gewicht"]),
                "Netto Onder (kg)": item["onder"].get("netto_gewicht", 0),
                "Bruto Boven (kg)": item["boven"].get("bruto_gewicht", item["boven"]["gewicht"]) if item["boven"] else 0,
                "Netto Boven (kg)": item["boven"].get("netto_gewicht", 0) if item["boven"] else 0,
                "Productiedatum Onder": item["onder"].get("productiedatum", ""),
                "Batchnummer Onder": item["onder"].get("batchnummer", ""),
                "Productiedatum Boven": item["boven"].get("productiedatum", "") if item["boven"] else "",
                "Batchnummer Boven": item["boven"].get("batchnummer", "") if item["boven"] else "",
                "HS-code Onder": item["onder"].get("hs_code", ""),
                "HS-code Boven": item["boven"].get("hs_code", "") if item["boven"] else "",
            })
    export_df = pd.DataFrame(rijen)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        export_df.to_excel(writer, index=False, sheet_name="Laadplan")
    return output.getvalue()

def normale_pallet_tabel(records):
    kolommen = ["pallet_nr", "product", "L", "B", "H", "bruto_gewicht", "netto_gewicht",
               "type", "stapelbaar", "productiedatum", "batchnummer", "hs_code"]
    df = pd.DataFrame(records)
    for kolom in kolommen:
        if kolom not in df.columns:
            if kolom in ["L", "B", "H", "bruto_gewicht", "netto_gewicht"]:
                df[kolom] = 0.0
            elif kolom == "stapelbaar":
                df[kolom] = True
            else:
                df[kolom] = ""
    if not df.empty:
        df["pallet_nr"] = df["pallet_nr"].astype(str)
        for kolom in ["L", "B", "H", "bruto_gewicht", "netto_gewicht"]:
            df[kolom] = pd.to_numeric(df[kolom], errors="coerce").fillna(0.0)
        df["gewicht"] = df["bruto_gewicht"]
        df["type"] = df.apply(lambda r: r["type"] if str(r["type"]).strip() else bepaal_ladingtype(r["product"]), axis=1)
    return df


def parse_emailtekst(tekst):
    records, fouten, nummer = [], [], 1
    patroon = re.compile(
        r"^\s*(\d+)\s*x?\s+([0-9]+(?:[.,][0-9]+)?)\s*[x×]\s*"
        r"([0-9]+(?:[.,][0-9]+)?)\s*[x×]\s*([0-9]+(?:[.,][0-9]+)?)\s*"
        r"(?:cm\.?)?\s*[\s|,;:-]*([0-9]+(?:[.,][0-9]+)?)\s*(?:kg\.?)?\s*(.*)$",
        re.IGNORECASE,
    )
    for regelnr, originele_regel in enumerate(tekst.splitlines(), 1):
        regel = originele_regel.strip()
        if not regel or regel.lower().startswith("aantal |"):
            continue
        match = patroon.match(regel.replace("|", " "))
        if not match:
            fouten.append(f"Regel {regelnr}: onvoldoende informatie of onbekend formaat: {regel}")
            continue
        aantal = int(match.group(1))
        l, b, h, gewicht = [float(match.group(i).replace(",", ".")) for i in range(2, 6)]
        omschrijving = match.group(6).strip() or "Geplakte e-mailregel"
        for _ in range(aantal):
            records.append({"pallet_nr": str(nummer), "product": omschrijving, "L": l, "B": b, "H": h,
                            "bruto_gewicht": gewicht, "netto_gewicht": 0.0,
                            "type": bepaal_ladingtype(omschrijving), "stapelbaar": True})
            nummer += 1
    return normale_pallet_tabel(records), fouten


def parse_packinglist_pdf(uploaded_pdf):
    reader = PdfReader(uploaded_pdf)
    if not reader.pages:
        raise ValueError("De PDF bevat geen pagina's.")
    tekst = reader.pages[0].extract_text() or ""
    compact = re.sub(r"\s+", " ", tekst).strip()

    order_match = re.search(r"Order\s*No\.?:\s*([^\s]+)", compact, re.I)
    klant_match = re.search(r"Customer\s+(.+?)\s+Inv\.\s*No\.?:", compact, re.I)
    order_nr = order_match.group(1).strip() if order_match else "Onbekend"
    klant = klant_match.group(1).strip() if klant_match else "Onbekend"

    # AYPA Packing List: iedere nieuwe pallet begint met het transporttype,
    # gevolgd door palletnr, L, B, H en bruto. Alles tot de volgende pallet
    # hoort bij de inhoud van die pallet, inclusief vervolgartikelen.
    start_pat = re.compile(
        r"\b(20FT|40FT|40HC)\s+(\d{1,3})\s+(\d{2,4})\s+(\d{2,4})\s+"
        r"(\d{2,4})\s+(\d{2,6})\s+",
        re.I,
    )
    matches = list(start_pat.finditer(compact))
    records = []
    for i, match in enumerate(matches):
        einde = matches[i + 1].start() if i + 1 < len(matches) else len(compact)
        inhoud = compact[match.end():einde]
        # Stop bij de totalen; die horen niet bij pallet 20.
        inhoud = re.split(r"\bTOTALS\b", inhoud, maxsplit=1, flags=re.I)[0].strip()
        transport, nr, l, b, h, bruto = match.groups()

        # Een pallet kan meerdere artikelregels/HS-codes bevatten.
        hs_codes = re.findall(r"\b\d{8}\b", inhoud)
        unieke_hs = list(dict.fromkeys(hs_codes))
        producttekst = re.sub(r"\b\d{8}\b", "", inhoud)
        producttekst = re.sub(r"\s+", " ", producttekst).strip(" -:;")
        records.append({
            "pallet_nr": nr,
            "product": producttekst or "PDF palletregel",
            "L": float(l), "B": float(b), "H": float(h),
            "bruto_gewicht": float(bruto), "netto_gewicht": 0.0,
            "type": bepaal_ladingtype(producttekst), "stapelbaar": True,
            "hs_code": ", ".join(unieke_hs),
        })

    if not records:
        raise ValueError(
            "Geen palletregels gevonden op pagina 1. Dit PDF-formulier wordt nog niet herkend; "
            "gebruik tijdelijk de handmatige invoer of plak de maten en gewichten."
        )

    som = sum(r["bruto_gewicht"] for r in records)
    totaal_match = re.search(r"Total\s+gross\s+weight\s+(\d+(?:[.,]\d+)?)", compact, re.I)
    if not totaal_match:
        totaal_match = re.search(r"(?:20FT|40FT)\s+gross\s+weight\s+(\d+(?:[.,]\d+)?)", compact, re.I)
    pdf_totaal = float(totaal_match.group(1).replace(",", ".")) if totaal_match else None
    transporttype = matches[0].group(1).upper() if matches else ""
    return order_nr, klant, normale_pallet_tabel(records), pdf_totaal, transporttype, tekst

def valideer_editor_tabel(editor_df):
    fouten = []
    df = normale_pallet_tabel(editor_df.to_dict("records"))
    for idx, rij in df.iterrows():
        nr = rij["pallet_nr"] or str(idx+1)
        if min(rij["L"], rij["B"], rij["H"]) <= 0: fouten.append(f"Pallet {nr}: afmetingen ontbreken of zijn 0.")
        if rij["bruto_gewicht"] <= 0: fouten.append(f"Pallet {nr}: brutogewicht ontbreekt of is 0.")
    return df, fouten

def maak_verkoop_export(df_pallets, order_nr, klant, gekozen_container):
    details = df_pallets.copy()
    details.insert(0, "Klant", klant); details.insert(0, "Order", order_nr)
    details["Voertuig / container"] = gekozen_container
    details = details.rename(columns={"pallet_nr":"Palletnummer","product":"Product","L":"Lengte cm","B":"Breedte cm","H":"Hoogte cm","bruto_gewicht":"Bruto kg","netto_gewicht":"Netto kg","productiedatum":"Productiedatum","batchnummer":"Batchnummer","hs_code":"HS-code"})
    cols=["Order","Klant","Voertuig / container","Palletnummer","Product","Lengte cm","Breedte cm","Hoogte cm","Bruto kg","Netto kg","Productiedatum","Batchnummer","HS-code"]
    details=details[[c for c in cols if c in details.columns]]
    temp=df_pallets.copy(); temp["HS-code"]=temp["hs_code"].fillna("").astype(str).str.strip().replace("","NIET INGEVULD")
    hs=temp.groupby("HS-code").agg(Aantal_pallets=("pallet_nr","count"),Pallets=("pallet_nr",lambda x:", ".join(map(str,x))),Bruto_kg=("bruto_gewicht","sum"),Netto_kg=("netto_gewicht","sum")).reset_index()
    output=io.BytesIO()
    with pd.ExcelWriter(output,engine="openpyxl") as writer:
        details.to_excel(writer,index=False,sheet_name="Verkoop Export")
        hs.to_excel(writer,index=False,sheet_name="HS-code overzicht")
    return output.getvalue()

def maak_printvriendelijke_tekening(containers, cont_spec, order_nr, klant, containertype, stapelverdeling):
    def esc(waarde): return html.escape(str(waarde))
    legenda = "".join(f'<span class="legend"><i style="background:{kleur}"></i>{esc(naam)}</span>' for naam, kleur in KLEUREN.items())
    paginas = []
    for cont in containers:
        view_w, view_h, marge_x, marge_y = 1200, 330, 70, 55
        schaal = min((view_w-2*marge_x)/cont_spec["L"], (view_h-2*marge_y)/cont_spec["B"])
        bak_w, bak_h = cont_spec["L"]*schaal, cont_spec["B"]*schaal
        svg_items, rijen = [], []
        for item in cont["items"]:
            x, y = marge_x+item["x"]*schaal, marge_y+item["y"]*schaal
            w, h = item["placed_L"]*schaal, item["placed_B"]*schaal
            kleur_onder = KLEUREN.get(item["onder"]["type"], "#64748B")
            label = "#"+esc(item["onder"]["pallet_nr"])+((" + #"+esc(item["boven"]["pallet_nr"])) if item["boven"] else "")
            boven_markering = ""
            if item["boven"]:
                kleur_boven = KLEUREN.get(item["boven"]["type"], "#64748B")
                inset = min(7, w / 6, h / 6)
                boven_markering = f'<rect x="{x+inset:.1f}" y="{y+inset:.1f}" width="{max(0,w-2*inset):.1f}" height="{max(0,h-2*inset):.1f}" fill="none" stroke="{kleur_boven}" stroke-width="6"/>'
            svg_items.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" fill="{kleur_onder}" stroke="#111827" stroke-width="1.5"/>{boven_markering}<text x="{x+w/2:.1f}" y="{y+h/2:.1f}" text-anchor="middle" dominant-baseline="middle" class="pallet-label">{label}</text>')
        for item in sorted(cont["items"], key=lambda z:(z["x"],z["y"])):
            boven_nr = item["boven"]["pallet_nr"] if item["boven"] else "-"
            soort_onder = item["onder"]["type"]
            kleur_onder = KLEUREN.get(soort_onder, "#64748B")
            if item["boven"]:
                soort_boven = item["boven"]["type"]
                kleur_boven = KLEUREN.get(soort_boven, "#64748B")
                boven_cel = f'<span class="color-dot" style="background:{kleur_boven}"></span>{esc(soort_boven)} - #{esc(boven_nr)}'
            else:
                boven_cel = "-"
            rijen.append(f'<tr><td><span class="color-dot" style="background:{kleur_onder}"></span>{esc(soort_onder)} - #{esc(item["onder"]["pallet_nr"])}</td><td>{boven_cel}</td><td>{item["x"]:.0f} / {item["y"]:.0f}</td><td>{item["placed_L"]:.0f} x {item["placed_B"]:.0f} x {item["H"]:.0f}</td><td>{item["gewicht"]:,.0f}</td></tr>')
        akkoord_vak = ""
        if "Vrachtwagen" in containertype:
            _, druk_voor, _ = bereken_asbelading(cont, cont_spec)
            if druk_voor > 12000:
                overschrijding = druk_voor - 12000
                akkoord_vak = f'''<div class="driver-approval"><div class="approval-title">AKKOORD CHAUFFEUR - KINGPINDRUK TE HOOG</div><div>Berekende kingpindruk: <b>{druk_voor:,.0f} kg</b> | Toelaatbaar: <b>12.000 kg</b> | Overschrijding: <b>{overschrijding:,.0f} kg</b></div><div class="approval-text">De chauffeur heeft de laadindeling en berekende overschrijding gezien en verklaart akkoord te gaan met deze belading.</div><div class="signature-row"><span>Naam chauffeur: __________________________</span><span>Datum: ______________</span></div><div class="signature-box">Handtekening chauffeur:</div></div>'''
        paginas.append(f'''<section class="page"><header><div><h1>Laadtekening - Container {cont["nr"]}</h1><p><b>Order:</b> {esc(order_nr)} &nbsp; <b>Klant:</b> {esc(klant)}</p></div><div class="meta"><b>{esc(containertype)}</b><br>{cont_spec["L"]} x {cont_spec["B"]} x {cont_spec["H"]} cm<br>Totaal bruto: {cont["totaal_gewicht"]:,.0f} kg<br>Nominaal maximum: {cont_spec.get("nominaal_max_gewicht", cont_spec["max_gewicht"]):,.0f} kg</div></header><div class="method"><b>Stapelmethode:</b> {esc(stapelverdeling)} | Bovenaanzicht | kopwand naar deuren</div><svg viewBox="0 0 {view_w} {view_h}"><text x="{marge_x}" y="30" class="direction">KOPWAND</text><text x="{marge_x+bak_w}" y="30" text-anchor="end" class="direction">DEUREN &gt;</text><rect x="{marge_x}" y="{marge_y}" width="{bak_w:.1f}" height="{bak_h:.1f}" fill="#fff" stroke="#111827" stroke-width="4"/>{''.join(svg_items)}</svg><div class="legend-row">{legenda}</div><div class="color-help">Vulkleur = onderste pallet. Gekleurde binnenrand = bovenste pallet.</div><table><thead><tr><th>Onderste pallet</th><th>Bovenste pallet</th><th>Positie X/Y cm</th><th>L x B x H cm</th><th>Gewicht kg</th></tr></thead><tbody>{''.join(rijen)}</tbody></table>{akkoord_vak}<footer>Printadvies: liggend A4, schaal 100%, achtergrondafbeeldingen inschakelen.</footer></section>''')
    document=f'''<!doctype html><html lang="nl"><head><meta charset="utf-8"><title>Laadtekening {esc(order_nr)}</title><style>@page {{ size:A4 landscape; margin:9mm; }} * {{ box-sizing:border-box; }} body {{ margin:0; font-family:Arial,sans-serif; color:#111827; background:#e5e7eb; }} .page {{ width:277mm; min-height:190mm; margin:8mm auto; padding:8mm; background:white; page-break-after:always; }} .page:last-child {{ page-break-after:auto; }} header {{ display:flex; justify-content:space-between; border-bottom:2px solid #111827; padding-bottom:4mm; }} h1 {{ margin:0 0 2mm; font-size:20pt; }} p {{ margin:0; font-size:10pt; }} .meta {{ text-align:right; font-size:10pt; line-height:1.45; }} .method {{ margin:3mm 0 1mm; font-size:9pt; }} svg {{ display:block; width:100%; height:72mm; }} .pallet-label {{ fill:white; font-size:15px; font-weight:700; paint-order:stroke; stroke:#111827; stroke-width:2px; }} .direction {{ font-size:16px; font-weight:bold; }} .legend-row {{ display:flex; flex-wrap:wrap; gap:4mm; margin:1mm 0 3mm; font-size:8pt; }} .color-help {{ font-size:8pt; margin:-1mm 0 2mm; font-weight:bold; }} .driver-approval {{ margin-top:4mm; border:3px solid #b91c1c; padding:4mm; min-height:43mm; background:#fff7f7; page-break-inside:avoid; }} .approval-title {{ color:#b91c1c; font-size:13pt; font-weight:bold; margin-bottom:2mm; }} .approval-text {{ margin:2mm 0; font-size:8.5pt; }} .signature-row {{ display:flex; justify-content:space-between; margin-top:3mm; font-size:9pt; }} .signature-box {{ margin-top:3mm; border:1.5px solid #111827; height:18mm; padding:2mm; font-size:8pt; }} .legend i,.color-dot {{ display:inline-block; width:4mm; height:4mm; margin-right:1.5mm; border:1px solid #111827; vertical-align:middle; }} table {{ width:100%; border-collapse:collapse; font-size:7.5pt; }} th,td {{ border:1px solid #9ca3af; padding:1.2mm 1.5mm; text-align:left; }} th {{ background:#e5e7eb; }} footer {{ margin-top:2mm; font-size:7pt; color:#4b5563; }} @media print {{ body {{ background:white; }} .page {{ margin:0; padding:4mm; width:auto; min-height:auto; }} }}</style></head><body>{''.join(paginas)}</body></html>'''
    return document.encode("utf-8")

def bereken_asbelading(cont: dict, cont_spec: dict):
    # Standaard maten 13,6m oplegger (in cm vanaf kopschot)
    kingpin_x = 160.0   # Kingpin zit ca. 1,60 m achter het kopschot
    assen_x = 1150.0    # Midden van het tridem-assenstel zit ca. 11,50 m achter het kopschot
    wielbasis = assen_x - kingpin_x

    totaal_gew = cont["totaal_gewicht"]
    if totaal_gew <= 0:
        return 0.0, 0.0, 0.0

    # Bereken het zwaartepunt (Center of Gravity) in de lengterichting
    moment = sum((item["x"] + item["placed_L"] / 2) * item["gewicht"] for item in cont["items"])
    zwaartepunt_x = moment / totaal_gew

    # Hefboomwet: verdeling tussen kingpin (voor) en assenstel (achter)
    druk_achter = totaal_gew * ((zwaartepunt_x - kingpin_x) / wielbasis)
    druk_voor = totaal_gew - druk_achter

    return zwaartepunt_x, max(0.0, druk_voor), max(0.0, druk_achter)

def verplaats_ibc_op_palletnummer(containers, toewijzingen, max_h, speling_h):
    """Wijs bovenste IBC's toe aan onderste IBC's op palletnummer."""
    import copy
    nieuw = copy.deepcopy(containers)
    if len(nieuw) != 1:
        raise ValueError("Alleen beschikbaar bij één container.")
    items = nieuw[0]["items"]
    onder = {str(i["onder"]["pallet_nr"]): i for i in items}
    boven = {str(i["boven"]["pallet_nr"]): i["boven"] for i in items if i.get("boven")}
    standaard = {str(i["boven"]["pallet_nr"]): str(i["onder"]["pallet_nr"])
                for i in items if i.get("boven")}
    standaard.update({str(k):str(v) for k,v in toewijzingen.items()})
    if set(standaard) != set(boven):
        raise ValueError("Een bovenste IBC ontbreekt of is dubbel opgegeven.")
    if len(set(standaard.values())) != len(standaard):
        raise ValueError("Er mogen geen twee bovenste IBC's op één onderpallet staan.")
    if any(target not in onder for target in standaard.values()):
        raise ValueError("Een geselecteerd onderpallet bestaat niet.")
    for item in items:
        item["boven"] = None
        item["H"] = item["onder"]["H"]
        item["gewicht"] = item["onder"]["gewicht"]
        item["label"] = str(item["onder"]["pallet_nr"])
        item["is_dubbel"] = item["is_dubbel_ibc"] = item["deur_onveilig"] = False
    for boven_nr, onder_nr in standaard.items():
        item = onder[onder_nr]
        bp = boven[boven_nr]
        if item["H"] + bp["H"] + speling_h > max_h:
            raise ValueError(f"IBC #{boven_nr} op #{onder_nr} is te hoog.")
        item["boven"] = bp
        item["H"] += bp["H"]
        item["gewicht"] += bp["gewicht"]
        item["label"] = f"{onder_nr} + {boven_nr}"
        item["is_dubbel"] = item["is_dubbel_ibc"] = item["deur_onveilig"] = True
    nieuw[0]["totaal_gewicht"] = sum(i["gewicht"] for i in items)
    return nieuw


def verplaats_boven_ibcs(containers, gekozen_posities, max_h, speling_h):
    """Verdeel bovenste IBC's opnieuw over bestaande vloerplaatsen.

    Alleen voor één container met uniforme IBC's. De vloerposities blijven
    gelijk; alleen bovenste IBC's en hun gewicht/hoogte verhuizen.
    """
    import copy
    nieuw = copy.deepcopy(containers)
    if len(nieuw) != 1:
        raise ValueError("Handmatige IBC-verdeling werkt alleen bij één container.")
    items = nieuw[0]["items"]
    posities = sorted(range(len(items)), key=lambda i: (items[i]["x"], items[i]["y"]))
    boven = [items[i]["boven"] for i in posities if items[i].get("boven")]
    if len(gekozen_posities) != len(boven):
        raise ValueError(f"Selecteer precies {len(boven)} vloerposities voor dubbele IBC's.")
    if len(set(gekozen_posities)) != len(gekozen_posities):
        raise ValueError("Een vloerpositie mag maar één keer gekozen worden.")
    for i in posities:
        item = items[i]
        item["boven"] = None
        item["H"] = item["onder"]["H"]
        item["gewicht"] = item["onder"]["gewicht"]
        item["label"] = str(item["onder"]["pallet_nr"])
        item["is_dubbel"] = False
        item["is_dubbel_ibc"] = False
        item["deur_onveilig"] = False
    # Dubbele IBC's mogen niet in de laatste rij bij de deuren.
    laatste_x = max(items[i]["x"] for i in posities)
    verboden = {plek for plek, i in enumerate(posities, 1)
                if items[i]["x"] == laatste_x}
    if any(plek in verboden for plek in gekozen_posities):
        raise ValueError("Dubbele IBC's mogen niet in de laatste rij bij de deuren staan vanwege de bovenbalk. Kies posities verder naar binnen.")
    for plek, bovenpallet in zip(sorted(gekozen_posities), boven):
        if plek < 1 or plek > len(posities):
            raise ValueError("Ongeldige vloerpositie.")
        item = items[posities[plek-1]]
        if item["onder"]["H"] + bovenpallet["H"] + speling_h > max_h:
            raise ValueError(f"Dubbele stapel op vloerpositie {plek} is te hoog.")
        item["boven"] = bovenpallet
        item["H"] += bovenpallet["H"]
        item["gewicht"] += bovenpallet["gewicht"]
        item["label"] = f"{item['onder']['pallet_nr']} + {bovenpallet['pallet_nr']}"
        item["is_dubbel"] = True
        item["is_dubbel_ibc"] = True
        item["deur_onveilig"] = True
    nieuw[0]["totaal_gewicht"] = sum(i["gewicht"] for i in items)
    return nieuw


def bereken_plan_voor_type(df_pallets, containernaam, speling_xy, speling_h,
                           niet_stapelen, stapelverdeling, gewicht_tolerantie_pct=100.0,
                           aantal_voorin=1, orientatie_voorin="Breedte",
                           laatste_twee_ibc=False):

    basis_specificatie = CONTAINERS[containernaam]
    specificatie = dict(basis_specificatie)
    specificatie["nominaal_max_gewicht"] = basis_specificatie["max_gewicht"]
    specificatie["gewicht_tolerantie_pct"] = gewicht_tolerantie_pct
    specificatie["max_gewicht"] = basis_specificatie["max_gewicht"] * (gewicht_tolerantie_pct / 100.0)
    losse = bouw_stapels(df_pallets, specificatie["H"], speling_h, niet_stapelen=True)
    proef = laad_containers(losse, specificatie, speling_xy, stapelverdeling,
                            aantal_voorin, orientatie_voorin, laatste_twee_ibc)
    vloer_capaciteit = len(proef[0]["items"]) if proef else 0
    if (containernaam in ["20ft Standaard", "40ft Standaard", "40ft High Cube"]
            and not df_pallets.empty
            and all(r["type"] == "IBC" and abs(float(r["L"]) - 120) <= 2
                    and abs(float(r["B"]) - 100) <= 2
                    for r in df_pallets.to_dict("records"))):
        vloer_capaciteit = min(vloer_capaciteit, 10 if containernaam == "20ft Standaard" else 20)
    if niet_stapelen:
        benodigd_dubbel = 0
    elif stapelverdeling == "Maximaal stapelen":
        benodigd_dubbel = None
    else:
        benodigd_dubbel = max(0, len(df_pallets) - vloer_capaciteit)
    stapels = bouw_stapels(df_pallets, specificatie["H"], speling_h,
                           niet_stapelen, benodigd_dubbel)
    containers = laad_containers(stapels, specificatie, speling_xy, stapelverdeling,
                                  aantal_voorin, orientatie_voorin, laatste_twee_ibc)
    alles_geplaatst = sum(len(c["items"]) for c in containers) == len(stapels)
    gewicht_ok = all(c["totaal_gewicht"] <= specificatie["max_gewicht"] for c in containers)
    return {"naam": containernaam, "spec": specificatie, "stapels": stapels,
            "containers": containers, "vloer_capaciteit": vloer_capaciteit,
            "benodigd_dubbel": benodigd_dubbel,
            "past_in_een": alles_geplaatst and gewicht_ok and len(containers) == 1}

def maak_praktijktest_download(order_nr, klant, gekozen_container, containers, df_pallets,
                                plan_gevolgd, wijziging_nodig, reden, tijd_bespaard, opmerkingen):
    rij = pd.DataFrame([{
        "Datum": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M"),
        "Order": order_nr,
        "Klant": klant,
        "Voertuig": gekozen_container,
        "Aantal pallets": len(df_pallets),
        "Aantal containers": len(containers),
        "Plan gevolgd": plan_gevolgd,
        "Handmatige wijziging nodig": wijziging_nodig,
        "Reden wijziging": reden,
        "Geschatte tijd bespaard (min)": tijd_bespaard,
        "Opmerkingen": opmerkingen,
    }])
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        rij.to_excel(writer, index=False, sheet_name="Praktijktest")
    return output.getvalue()

st.title("📦 Container Laadplanner")
st.caption("Build 2026-12-09 · stapelverdeling na berekening")
weergavemodus = st.radio("Weergavemodus", ["Expeditie", "Verkoop / Export"], horizontal=True, label_visibility="collapsed")
if weergavemodus == "Expeditie":
    st.write("Upload een paklijst om de fysieke laadindeling, stapeling en gewichtsverdeling te beoordelen.")
else:
    st.write("Bekijk hetzelfde laadplan met productiedata, batchnummers en HS-codes voor Verkoop / Export.")


with st.sidebar:
    logo_pad = Path(__file__).with_name("atece_logo.png")
    if logo_pad.exists():
        st.image(str(logo_pad), use_container_width=True)
    st.header("⚙️ Instellingen")
    keuze_methode = st.radio(
        "Keuze laadruimte",
        ["Automatisch: kleinste passende zeecontainer", "Handmatig kiezen"],
        index=0,
        help="Automatisch probeert 20ft, 40ft en 40ft High Cube. Vrachtwagens kies je handmatig."
    )
    gekozen_container = st.selectbox("Type Container", list(CONTAINERS.keys()), index=0,
        disabled=(keuze_methode == "Automatisch: kleinste passende zeecontainer"))
    cont_spec = CONTAINERS[gekozen_container]
    vrachtwagen_geselecteerd = (keuze_methode == "Handmatig kiezen" and "Vrachtwagen" in gekozen_container)
    aantal_voorin = st.radio(
        "Aantal pallets/IBC's voorin vrachtwagen",
        [0, 1, 2], horizontal=True, index=1,
        disabled=not vrachtwagen_geselecteerd,
        help="Kies 0 om alle pallets direct vanaf het kopschot per twee naast elkaar te plaatsen. Kies 1 of 2 voor een gecentreerde koppositie."
    )
    orientatie_voorin = st.radio(
        "Oriëntatie eerste pallet(s)",
        ["Breedte", "Lengte"], horizontal=True, index=0,
        disabled=(not vrachtwagen_geselecteerd or aantal_voorin == 0),
        help="Alleen van toepassing bij 1 of 2 gecentreerde pallets voorin. Bij 0 start de tweerijige belading direct aan het kopschot."
    )
    laatste_twee_ibc = st.checkbox(
        "Laatste 2 plekken met IBC's vullen",
        value=False,
        disabled=not vrachtwagen_geselecteerd,
        help="Reserveert twee losse IBC's voor de laatste twee vloerposities bij de deuren, zodat deze met een stalen beugel gezekerd kunnen worden."
    )
    if keuze_methode == "Handmatig kiezen":
        st.info(f"**Afmetingen:** {cont_spec['L']} x {cont_spec['B']} x {cont_spec['H']} cm\n\n**Max. gewicht:** {cont_spec['max_gewicht']:,} kg")
    else:
        st.info("De app kiest automatisch de kleinste passende zeecontainer: 20ft, 40ft of 40ft High Cube.")

    speling_xy = st.number_input("Speling rondom pallets (cm)", min_value=0.0, max_value=20.0, value=0.0, step=0.5,
        help="Gebruik 0 cm wanneer containers strak worden geladen.")
    speling_h = st.number_input("Vrije ruimte boven stapel (cm)", min_value=0.0, max_value=30.0, value=5.0, step=1.0)
    gewicht_tolerantie_pct = st.slider(
        "Rekentolerantie brutogewicht (%)",
        min_value=100, max_value=110, value=104, step=1,
        help="Alleen voor de planningsberekening. Kies tot 110%. Bijvoorbeeld: 104% staat maximaal 4% boven het nominale gewicht toe omdat de paklijstgewichten schattingen kunnen zijn. Controleer altijd de werkelijk toegestane containerpayload en vervoersdocumenten."
    )
    niet_stapelen = st.checkbox("Niet stapelen (alles op vloer plaatsen)", value=False)
    stapelverdeling = st.selectbox(
        "Verdeling dubbele stapels",
        [
            "Voor en achter verdeeld",
            "Dubbele stapels in het midden",
            "Vanaf achterzijde uitvullen",
            "Maximaal stapelen",
        ],
        index=0,
        disabled=niet_stapelen,
        help="Bepaalt waar de dubbele stapels in een zeecontainer worden geplaatst."
    )
    st.markdown(
        "<div style='text-align:center; font-size:10px; color:#94a3b8; margin-top:10px;'>Powered by SvV :-)</div>",
        unsafe_allow_html=True,
    )


def reset_zending():
    """Wis alleen de actieve zending; de aanmelding en appinstellingen blijven behouden."""
    sleutels = [
        "invoer_df", "invoer_order", "invoer_klant", "invoer_meldingen",
        "pdf_totaal", "plan_actief", "bevestigde_df", "bevestigde_order",
        "bevestigde_klant", "controle_editor", "emailtekst", "email_order",
        "email_klant", "hand_order", "hand_klant",
    ]
    for sleutel in sleutels:
        st.session_state.pop(sleutel, None)
    # Een nieuwe sleutel dwingt Streamlit om de file uploader leeg te maken.
    st.session_state["upload_nonce"] = st.session_state.get("upload_nonce", 0) + 1


st.divider()
st.subheader("Invoer")
invoerwijze = st.radio(
    "Invoerwijze",
    ["Excel-paklijst uploaden", "Packing-list-PDF uploaden", "Maten en gewichten plakken", "Handmatig invoeren"],
    horizontal=True,
)

if "upload_nonce" not in st.session_state:
    st.session_state.upload_nonce = 0
if "invoer_df" not in st.session_state:
    st.session_state.invoer_df = pd.DataFrame()
    st.session_state.invoer_order = "Onbekend"
    st.session_state.invoer_klant = "Onbekend"
    st.session_state.invoer_meldingen = []
    st.session_state.pdf_totaal = None

if invoerwijze == "Excel-paklijst uploaden":
    bestand = st.file_uploader("Upload paklijst", type=["xlsx", "xls", "ods"], key=f"excel_upload_{st.session_state.upload_nonce}")
    excel_col1, excel_col2 = st.columns([1, 1])
    excel_inlezen = excel_col1.button("Excel inlezen", type="primary", disabled=(bestand is None), use_container_width=True)
    excel_reset = excel_col2.button("🔄 Reset zending", use_container_width=True, key="reset_excel")
    if excel_reset:
        reset_zending()
        st.rerun()
    if bestand is not None and excel_inlezen:
        order, klantnaam, tabel = lees_excel(bestand)
        st.session_state.invoer_order, st.session_state.invoer_klant = order, klantnaam
        st.session_state.invoer_df = normale_pallet_tabel(tabel.to_dict("records"))
        st.session_state.invoer_meldingen = []
        st.session_state.pdf_totaal = None
        st.session_state.plan_actief = False
elif invoerwijze == "Packing-list-PDF uploaden":
    bestand = st.file_uploader("Upload Packing List als PDF", type=["pdf"], key=f"pdf_upload_{st.session_state.upload_nonce}")
    st.caption("Alleen pagina 1 wordt gebruikt voor palletmaten en brutogewichten. Controleer de herkende tabel altijd vóór berekening.")
    pdf_col1, pdf_col2 = st.columns([1, 1])
    pdf_inlezen = pdf_col1.button("PDF inlezen", type="primary", disabled=(bestand is None), use_container_width=True)
    pdf_reset = pdf_col2.button("🔄 Reset zending", use_container_width=True, key="reset_pdf")
    if pdf_reset:
        reset_zending()
        st.rerun()
    if bestand is not None and pdf_inlezen:
        try:
            order, klantnaam, tabel, pdf_totaal, transporttype, _ = parse_packinglist_pdf(bestand)
            st.session_state.invoer_order, st.session_state.invoer_klant = order, klantnaam
            st.session_state.invoer_df = tabel
            st.session_state.invoer_meldingen = ([f"Transporttype in PDF: {transporttype}"] if transporttype else [])
            st.session_state.pdf_totaal = pdf_totaal
            st.session_state.plan_actief = False
        except ValueError as fout:
            st.session_state.invoer_df = pd.DataFrame()
            st.session_state.invoer_meldingen = [str(fout)]
            st.session_state.pdf_totaal = None
elif invoerwijze == "Maten en gewichten plakken":
    voorbeeld = "1x 120x80x150cm 534kg pantone waaier + producten\n3x 120x115x112cm 856kg WB9120"
    emailtekst = st.text_area("Plak maten en gewichten uit Outlook", height=180, placeholder=voorbeeld)
    e1, e2 = st.columns(2)
    order_in = e1.text_input("Ordernummer", value=st.session_state.invoer_order if st.session_state.invoer_order != "Onbekend" else "")
    klant_in = e2.text_input("Klant", value=st.session_state.invoer_klant if st.session_state.invoer_klant != "Onbekend" else "")
    tekst_col1, tekst_col2 = st.columns([1, 1])
    tekst_inlezen = tekst_col1.button("Tekst inlezen", type="primary", use_container_width=True)
    tekst_reset = tekst_col2.button("🔄 Reset zending", use_container_width=True, key="reset_tekst")
    if tekst_reset:
        reset_zending()
        st.rerun()
    if tekst_inlezen:
        tabel, fouten = parse_emailtekst(emailtekst)
        st.session_state.invoer_order = order_in.strip() or "Onbekend"
        st.session_state.invoer_klant = klant_in.strip() or "Onbekend"
        st.session_state.invoer_df = tabel
        st.session_state.invoer_meldingen = fouten
        st.session_state.pdf_totaal = None
        st.session_state.plan_actief = False
else:
    h1, h2 = st.columns(2)
    order_in = h1.text_input("Ordernummer", value=st.session_state.invoer_order if st.session_state.invoer_order != "Onbekend" else "")
    klant_in = h2.text_input("Klant", value=st.session_state.invoer_klant if st.session_state.invoer_klant != "Onbekend" else "")
    hand_col1, hand_col2 = st.columns([1, 1])
    lege_tabel = hand_col1.button("Lege invoertabel maken", disabled=not st.session_state.invoer_df.empty, use_container_width=True)
    hand_reset = hand_col2.button("🔄 Reset zending", use_container_width=True, key="reset_handmatig")
    if hand_reset:
        reset_zending()
        st.rerun()
    if lege_tabel:
        st.session_state.invoer_df = normale_pallet_tabel([{"pallet_nr":"1", "stapelbaar":True}])
        st.session_state.plan_actief = False
    st.session_state.invoer_order = order_in.strip() or "Onbekend"
    st.session_state.invoer_klant = klant_in.strip() or "Onbekend"

for melding in st.session_state.invoer_meldingen:
    st.error(melding)

bron_gereed = False
if not st.session_state.invoer_df.empty:
    som_bruto = float(st.session_state.invoer_df["bruto_gewicht"].sum())
    st.success(f"{len(st.session_state.invoer_df)} pallet(s) gevonden, totaal bruto {som_bruto:,.0f} kg.")
    if st.session_state.pdf_totaal is not None:
        verschil = som_bruto - st.session_state.pdf_totaal
        if abs(verschil) > 1:
            st.warning(f"Palletregels tellen op tot {som_bruto:,.0f} kg, maar de PDF vermeldt {st.session_state.pdf_totaal:,.0f} kg. Verschil: {verschil:,.0f} kg.")
        else:
            st.success(f"Controle totaal PDF geslaagd: {st.session_state.pdf_totaal:,.0f} kg.")
    st.caption("Controleer en corrigeer de tabel. De laadberekening start pas na Maak laadplan.")
    editor_cols = ["pallet_nr","product","L","B","H","bruto_gewicht","netto_gewicht","type","stapelbaar","productiedatum","batchnummer","hs_code"]
    bewerkt = st.data_editor(
        st.session_state.invoer_df[editor_cols],
        use_container_width=True, num_rows="dynamic", hide_index=True,
        column_config={
            "pallet_nr": "Pallet", "product": "Omschrijving", "L": "L cm", "B": "B cm", "H": "H cm",
            "bruto_gewicht": "Bruto kg", "netto_gewicht": "Netto kg",
            "type": st.column_config.SelectboxColumn("Type", options=list(KLEUREN.keys())),
            "stapelbaar": st.column_config.CheckboxColumn("Stapelbaar"),
            "productiedatum": "Productiedatum", "batchnummer": "Batchnummer", "hs_code": "HS-code",
        }, key="controle_editor"
    )
    if st.button("Maak laadplan", type="primary", use_container_width=True):
        gecontroleerd, invoerfouten = valideer_editor_tabel(bewerkt)
        if invoerfouten:
            for fout in invoerfouten: st.error(fout)
        else:
            st.session_state.bevestigde_df = gecontroleerd
            st.session_state.bevestigde_order = st.session_state.invoer_order
            st.session_state.bevestigde_klant = st.session_state.invoer_klant
            st.session_state.plan_actief = True
            st.rerun()

bron_gereed = st.session_state.get("plan_actief", False) and "bevestigde_df" in st.session_state
if bron_gereed:
    try:
        order_nr = st.session_state.bevestigde_order
        klant = st.session_state.bevestigde_klant
        df_pallets = normale_pallet_tabel(st.session_state.bevestigde_df.to_dict("records"))

        if df_pallets.empty:
            st.warning("Geen geldige pallets gevonden in dit Excel-bestand. Controleer of de kolommen kloppen.")
        else:
            st.subheader(f"Order: {order_nr} | Klant: {klant}")

            if keuze_methode == "Automatisch: kleinste passende zeecontainer":
                namen = ["20ft Standaard", "40ft Standaard", "40ft High Cube"]
                resultaten = [bereken_plan_voor_type(df_pallets, naam, speling_xy, speling_h,
                                                     niet_stapelen, stapelverdeling,
                                                     gewicht_tolerantie_pct,
                                                     1, "Breedte", False) for naam in namen]
                resultaat = next((r for r in resultaten if r["past_in_een"]), None)
                if resultaat is None:
                    resultaat = min(resultaten, key=lambda r: (len(r["containers"]), namen.index(r["naam"])))
                    st.warning("Geen standaard zeecontainer houdt alles in één laadruimte binnen de ingestelde payload. De beste beschikbare optie wordt getoond.")
                gekozen_container = resultaat["naam"]
                st.success(f"Automatisch gekozen: {gekozen_container}.")
            else:
                resultaat = bereken_plan_voor_type(df_pallets, gekozen_container, speling_xy,
                                                   speling_h, niet_stapelen, stapelverdeling,
                                                   gewicht_tolerantie_pct,
                                                   aantal_voorin, orientatie_voorin,
                                                   laatste_twee_ibc)
            cont_spec = resultaat["spec"]
            st.caption(f"Actuele stapelverdeling: **{stapelverdeling}**. Wijzig de keuze links om het bestaande laadplan direct opnieuw te berekenen.")
            if "Vrachtwagen" in gekozen_container:
                if aantal_voorin == 0:
                    stapelverdeling_print = f"{stapelverdeling}; alles vanaf kopschot per twee naast elkaar"
                else:
                    stapelverdeling_print = f"{stapelverdeling}; {aantal_voorin} voorin in {orientatie_voorin.lower()}"
                if laatste_twee_ibc:
                    stapelverdeling_print += "; laatste 2 posities IBC voor stalen beugel"
            else:
                stapelverdeling_print = stapelverdeling
            stapels = resultaat["stapels"]
            containers = resultaat["containers"]
            vloer_capaciteit = resultaat["vloer_capaciteit"]
            benodigd_dubbel = resultaat["benodigd_dubbel"]

            # Handmatige IBC-verplaatsingen op basis van echte palletnummers.
            # De keuze wordt na elke rerun opnieuw op het automatische basisplan toegepast.
            ibc_beschikbaar = (
                len(containers) == 1
                and any(i.get("boven") is not None for i in containers[0]["items"])
                and all(i["onder"]["type"] == "IBC" for i in containers[0]["items"])
                and all(i["boven"] is None or i["boven"]["type"] == "IBC"
                        for i in containers[0]["items"])
            )
            ibc_plan_sleutel = f"{order_nr}|{gekozen_container}|{stapelverdeling}|{len(df_pallets)}"
            if st.session_state.get("ibc_plan_sleutel") != ibc_plan_sleutel:
                st.session_state.ibc_plan_sleutel = ibc_plan_sleutel
                st.session_state.ibc_verplaatsingen = {}
            if ibc_beschikbaar and st.session_state.get("ibc_verplaatsingen"):
                try:
                    containers = verplaats_ibc_op_palletnummer(
                        containers, st.session_state.ibc_verplaatsingen,
                        cont_spec["H"], speling_h)
                except ValueError as fout:
                    st.error(f"Handmatige IBC-indeling niet toegepast: {fout}")

            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Benodigde Containers", f"{len(containers)}x {gekozen_container}")
            col2.metric("Totaal Aantal Pallets", len(df_pallets))
            col3.metric("Aantal Vloerposities (Stapels)", len(stapels))
            col4.metric("Totaal Brutogewicht", f"{df_pallets['gewicht'].sum():,.0f} kg")

            waarschuwingen = []
            smalle_start_aantal = sum(
                1 for container in containers for item in container["items"]
                if item.get("start_rij_smalle_pallets")
            )
            if smalle_start_aantal == 3:
                waarschuwingen.append(
                    "Zeecontaineroptimalisatie: drie smalle afwijkende pallets zijn als start-rij geplaatst, kleine pallet eerst en daarna twee lange pallets ernaast."
                )
            compact_vrachtwagen = any(
                item.get("truck_compact_patroon")
                for container in containers for item in container["items"]
            )
            if compact_vrachtwagen:
                waarschuwingen.append(
                    "Vrachtwagen compact uitgevuld: de langste smalle pallet gebruikt het nisje achter de kortere pallet; de andere smalle en kleine pallet vullen de breedte uit."
                )
            afwijkende = df_pallets[df_pallets["type"] == "Overige pallet"]
            zonder_bruto = df_pallets[df_pallets["bruto_gewicht"] <= 0]
            dubbele_stapels = sum(1 for stapel in stapels if stapel.get("boven") is not None)
            kritieke_stapels = [stapel for stapel in stapels if cont_spec["H"] - stapel["H"] <= speling_h + 5]
            totaal_bruto = float(df_pallets["bruto_gewicht"].sum())
            totaal_netto = float(df_pallets["netto_gewicht"].sum())

            if len(afwijkende):
                nummers = ", ".join(afwijkende["pallet_nr"].astype(str).tolist())
                waarschuwingen.append(f"{len(afwijkende)} afwijkende pallet(s): {nummers}. Controleer stapelbaarheid handmatig.")
            if len(zonder_bruto):
                nummers = ", ".join(zonder_bruto["pallet_nr"].astype(str).tolist())
                waarschuwingen.append(f"Brutogewicht ontbreekt of is 0 bij pallet(s): {nummers}.")
            if kritieke_stapels:
                labels = ", ".join(stapel["label"] for stapel in kritieke_stapels)
                waarschuwingen.append(f"Stapel(s) dicht bij de maximale hoogte: {labels}.")
            if dubbele_stapels:
                waarschuwingen.append(f"Het plan bevat {dubbele_stapels} dubbele stapel(s). Controleer stabiliteit en bovenbelasting.")
            gemengde_ibc_stapels = sum(
                1 for stapel in stapels
                if stapel.get("boven") is not None
                and stapel["onder"]["type"] == "IBC"
                and stapel["boven"]["type"] in ["Pallet 4 drums", "Pallet 6 drums", "Pallet 34 cans", "Pallet 51 cans"]
            )
            if gemengde_ibc_stapels:
                waarschuwingen.append(
                    f"{gemengde_ibc_stapels} IBC-stapel(s) hebben drums/cans bovenop volgens de voorkeursregel."
                )
            dubbele_ibc_aantal = sum(1 for stapel in stapels if stapel.get("deur_onveilig"))
            if dubbele_ibc_aantal:
                waarschuwingen.append(
                    f"{dubbele_ibc_aantal} dubbele IBC-stapel(s) zijn tegen de kopwand/midden geplaatst en niet bij de deuren."
                )
            nominaal_max = cont_spec.get("nominaal_max_gewicht", cont_spec["max_gewicht"])
            plan_max = cont_spec["max_gewicht"]
            boven_planmax = [c for c in containers if c["totaal_gewicht"] > plan_max]
            boven_nominaal = [c for c in containers if nominaal_max < c["totaal_gewicht"] <= plan_max]
            if boven_planmax:
                waarschuwingen.append("LET OP: minimaal één laadruimte overschrijdt zelfs de ingestelde rekentolerantie.")
            elif boven_nominaal:
                hoogste_pct = max(c["totaal_gewicht"] / nominaal_max * 100 for c in boven_nominaal)
                waarschuwingen.append(
                    f"Brutogewicht is {hoogste_pct:.1f}% van het nominale maximum. Het plan gebruikt de ingestelde "
                    f"rekentolerantie van {gewicht_tolerantie_pct}%. Controleer de werkelijk toegestane payload en weegdocumenten."
                )
            elif containers:
                kleinste_marge = min(nominaal_max - c["totaal_gewicht"] for c in containers)
                if kleinste_marge < 1000:
                    waarschuwingen.append(f"Beperkte nominale gewichtsmarge: minimaal {kleinste_marge:,.0f} kg resterend.")

            if waarschuwingen:
                st.warning("**Controlepunten vóór laden**\n\n" + "\n".join(f"- {w}" for w in waarschuwingen))
            else:
                st.success("Geen automatische waarschuwingen gevonden. Praktische controle door Expeditie blijft nodig.")
            st.caption(f"Gewichtsbron: brutogewicht uit de paklijst. Totaal bruto {totaal_bruto:,.0f} kg; totaal netto {totaal_netto:,.0f} kg.")

            excel_bytes = maak_excel_export(containers, order_nr, klant)
            print_bytes = maak_printvriendelijke_tekening(containers, cont_spec, order_nr, klant, gekozen_container, stapelverdeling_print)
            verkoop_bytes = maak_verkoop_export(df_pallets, order_nr, klant, gekozen_container)
            if weergavemodus == "Verkoop / Export":
                st.subheader("Verkoop- en exportgegevens per pallet")
                verkoop_cols = ["pallet_nr","product","L","B","H","bruto_gewicht","netto_gewicht","productiedatum","batchnummer","hs_code"]
                vt = df_pallets[verkoop_cols].copy()
                vt.columns = ["Pallet","Product","L","B","H","Bruto kg","Netto kg","Productiedatum","Batchnummer","HS-code"]
                st.dataframe(vt, use_container_width=True, hide_index=True)
                hs_temp=df_pallets.copy(); hs_temp["HS-code"]=hs_temp["hs_code"].fillna("").astype(str).str.strip().replace("","NIET INGEVULD")
                hs_overzicht=hs_temp.groupby("HS-code").agg(Aantal_pallets=("pallet_nr","count"),Pallets=("pallet_nr",lambda x:", ".join(map(str,x))),Bruto_kg=("bruto_gewicht","sum"),Netto_kg=("netto_gewicht","sum")).reset_index()
                st.subheader("Overzicht per HS-code")
                st.dataframe(hs_overzicht,use_container_width=True,hide_index=True)
                ontbrekend=int((hs_temp["HS-code"]=="NIET INGEVULD").sum())
                if ontbrekend: st.warning(f"Bij {ontbrekend} pallet(s) ontbreekt de HS-code.")
                st.download_button("📊 Download Verkoop/Export Excel", verkoop_bytes, file_name=f"Verkoop_Export_{str(order_nr).replace('/', '-')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            download_col1, download_col2 = st.columns(2)
            with download_col1:
                st.download_button(label="📥 Download Laadplan als Excel", data=excel_bytes, file_name=f"Laadplan_{order_nr}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            with download_col2:
                st.download_button(label="🖨️ Download printvriendelijke laadtekening", data=print_bytes, file_name=f"Laadtekening_{order_nr}.html", mime="text/html")

            if weergavemodus == "Expeditie":
                with st.expander("📝 Praktijktest registreren (proefperiode 10-20 zendingen)"):
                    st.write("Leg per echte zending kort vast of het laadplan bruikbaar was. Download daarna het testrecord voor de evaluatie.")
                    f1, f2 = st.columns(2)
                    plan_gevolgd = f1.selectbox("Is het plan gevolgd?", ["Ja, volledig", "Gedeeltelijk", "Nee"])
                    wijziging_nodig = f2.selectbox("Handmatige wijziging nodig?", ["Nee", "Ja"])
                    reden = st.selectbox("Belangrijkste reden", ["Geen wijziging", "Praktischer vastzetten", "Stapel niet uitvoerbaar", "Afmetingen klopten niet", "Gewicht klopte niet", "Andere reden"])
                    tijd_bespaard = st.number_input("Geschatte tijd bespaard (minuten)", min_value=-60, max_value=240, value=0, step=5)
                    opmerkingen = st.text_area("Korte toelichting", placeholder="Wat moest anders en waarom?")
                    test_bytes = maak_praktijktest_download(order_nr, klant, gekozen_container, containers, df_pallets,
                        plan_gevolgd, wijziging_nodig, reden, tijd_bespaard, opmerkingen)
                    st.download_button("Download praktijktestrecord", test_bytes,
                        file_name=f"Praktijktest_{str(order_nr).replace('/', '-')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            st.divider()

            st.write("**Legenda ladingtypes (onderste pallet):**")
            leg_cols = st.columns(len(KLEUREN))
            for idx, (naam, kleur) in enumerate(KLEUREN.items()):
                leg_cols[idx].markdown(
                    f"<div style='background-color:{kleur};color:white;padding:6px;border-radius:4px;text-align:center;font-size:12px;'>{naam}</div>",
                    unsafe_allow_html=True
                )

            st.divider()

            if ibc_beschikbaar:
                with st.expander("📍 IBC's handmatig verplaatsen op palletnummer", expanded=True):
                    st.caption("Kies het nummer van de BOVENSTE IBC en daarna het nummer van de ONDERSTE IBC waarop hij moet komen. De nummers komen overeen met de laadtekening. De tekening en downloads worden na toepassen opnieuw berekend.")
                    basis_boven = sorted(
                        [str(i["boven"]["pallet_nr"]) for i in resultaat["containers"][0]["items"] if i.get("boven")],
                        key=lambda x: int(x) if x.isdigit() else x)
                    bodem_nummers = sorted(
                        [str(i["onder"]["pallet_nr"]) for i in resultaat["containers"][0]["items"]],
                        key=lambda x: int(x) if x.isdigit() else x)
                    c_boven, c_onder, c_actie = st.columns([2, 2, 1])
                    gekozen_boven = c_boven.selectbox("Bovenste IBC verplaatsen", basis_boven,
                        format_func=lambda x: f"IBC #{x}", key="ibc_boven_keuze")
                    gekozen_onder = c_onder.selectbox("Zet bovenop", bodem_nummers,
                        format_func=lambda x: f"IBC #{x}", key="ibc_onder_keuze")
                    if c_actie.button("Verplaatsen", type="primary", use_container_width=True):
                        nieuwe = dict(st.session_state.get("ibc_verplaatsingen", {}))
                        nieuwe[gekozen_boven] = gekozen_onder
                        try:
                            verplaats_ibc_op_palletnummer(resultaat["containers"], nieuwe,
                                cont_spec["H"], speling_h)
                        except ValueError as fout:
                            st.error(str(fout))
                        else:
                            st.session_state.ibc_verplaatsingen = nieuwe
                            st.rerun()
                    if st.session_state.get("ibc_verplaatsingen"):
                        st.write("**Aangepaste stapels:** " + ", ".join(
                            f"#{b} op #{o}" for b,o in st.session_state.ibc_verplaatsingen.items()))
                        if st.button("Herstel automatische IBC-verdeling"):
                            st.session_state.ibc_verplaatsingen = {}
                            st.rerun()
                    st.caption("Handmatige uitzonderingen bij de deuren vereisen controle van deuropening, laadvolgorde en sjorogen.")

            for cont in containers:
                overlap_paren = controleer_overlap(cont)
                if overlap_paren:
                    st.error("Interne plaatsingsfout: overlappende pallets gedetecteerd: " + ", ".join(overlap_paren))
                nominaal_max = cont_spec.get("nominaal_max_gewicht", cont_spec["max_gewicht"])
                benut_pct = (cont["totaal_gewicht"] / nominaal_max) * 100
                info_col, waarschuwing_col = st.columns([3, 2], vertical_alignment="center")
                with info_col:
                    st.subheader(f"Container {cont['nr']} — {cont['totaal_gewicht']:,.0f} / {nominaal_max:,.0f} kg nominaal ({benut_pct:.1f}%)")
                    st.progress(min(benut_pct / max(gewicht_tolerantie_pct, 1), 1.0))
                with waarschuwing_col:
                    if benut_pct > gewicht_tolerantie_pct:
                        st.error(
                            f"### ⛔ GEWICHT TE HOOG\n"
                            f"**{benut_pct:.1f}% van nominaal**\n\n"
                            f"Dit is hoger dan de ingestelde rekentolerantie van **{gewicht_tolerantie_pct}%**."
                        )
                    elif benut_pct > 100:
                        overschrijding_kg = cont["totaal_gewicht"] - nominaal_max
                        st.warning(
                            f"### ⚠️ GEWICHTSOVERSCHRIJDING\n"
                            f"**{benut_pct:.1f}% van nominaal**\n\n"
                            f"Overschrijding: **{overschrijding_kg:,.0f} kg**. "
                            f"Geaccepteerd voor planning binnen de ingestelde tolerantie van **{gewicht_tolerantie_pct}%**.\n\n"
                            f"Controleer de werkelijk toegestane payload en weegdocumenten."
                        )
                    elif benut_pct >= 95:
                        resterend_kg = nominaal_max - cont["totaal_gewicht"]
                        st.info(
                            f"### ℹ️ BEPERKTE GEWICHTSMARGE\n"
                            f"**{benut_pct:.1f}% van nominaal**\n\n"
                            f"Resterende nominale marge: **{resterend_kg:,.0f} kg**."
                        )
                    else:
                        st.success(
                            f"### ✅ GEWICHT BINNEN LIMIET\n"
                            f"**{benut_pct:.1f}% van nominaal**"
                        )

                fig = teken_container(cont, cont_spec)
                st.plotly_chart(fig, use_container_width=True)

                if "Vrachtwagen" in gekozen_container:
                    zp_x, druk_voor, druk_achter = bereken_asbelading(cont, cont_spec)
                    c1, c2, c3 = st.columns(3)
                    c1.metric("Zwaartepunt (vanaf voor)", f"{zp_x / 100:.2f} m", help="Ideaal tussen 5,50 m en 7,50 m")
                    c2.metric("Druk Voor (Kingpin)", f"{druk_voor:,.0f} kg", delta="OK" if druk_voor <= 12000 else "Te zwaar (>12t)", delta_color="normal" if druk_voor <= 12000 else "inverse")
                    c3.metric("Druk Achter (Tridem-as)", f"{druk_achter:,.0f} kg", delta="OK" if druk_achter <= 24000 else "Te zwaar (>24t)", delta_color="normal" if druk_achter <= 24000 else "inverse")
                    if druk_voor > 12000:
                        st.error(f"Kingpindruk is {druk_voor:,.0f} kg, dus {druk_voor - 12000:,.0f} kg boven 12.000 kg. De printvriendelijke laadtekening bevat daarom een verplicht akkoordvak voor de chauffeur.")

                with st.expander(f"Bekijk paklijst van Container {cont['nr']}"):
                    tabel_data = [{
                        "Positie (X, Y)": f"{i['x']:.0f}, {i['y']:.0f} cm",
                        "Stapel": i["label"],
                        "Onder": i["onder"]["product"],
                        "Boven": i["boven"]["product"] if i["boven"] else "-",
                        "Hoogte (cm)": i["H"],
                        "Gewicht (kg)": i["gewicht"]
                    } for i in cont["items"]]
                    st.dataframe(pd.DataFrame(tabel_data), use_container_width=True)

    except Exception as e:
        st.error(f"Er ging iets mis bij het verwerken van het bestand: {e}")
else:
    st.info("Kies een invoerwijze, controleer de herkende palletregels en klik op Maak laadplan.")

