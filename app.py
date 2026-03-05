# -*- coding: utf-8 -*-
import io, math
from typing import List, Dict, Tuple
import streamlit as st
import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.units import mm
from reportlab.lib import colors

st.set_page_config(page_title="Flat‑Pack Layer Agent", layout="wide")

# ---------- utils ----------
def round5(x: float) -> int:
    import math
    return int(math.ceil(x / 5.0) * 5)

def load_items_from_excel(uploaded_file) -> List[Dict]:
    df = pd.read_excel(uploaded_file, engine="openpyxl")
    lower = {c.lower().strip(): c for c in df.columns}
    def pick(name):
        for k, v in lower.items():
            if k == name.lower():
                return v
        raise ValueError(f"Missing column: {name}")
    df = df[[pick("Part Name"), pick("Qty"), pick("L"), pick("W"), pick("T")]]
    df.columns = ["name", "qty", "L", "W", "T"]
    items = []
    for _, r in df.iterrows():
        for _ in range(int(r["qty"])):
            items.append({"name":str(r["name"]),"L":float(r["L"]),"W":float(r["W"]),"T":float(r["T"])})
    return items

def compute_internal_plan(items: List[Dict], side_clear: float, fb_clear: float) -> Tuple[float, float, Dict]:
    largest = max(items, key=lambda d: d["L"]*d["W"])  # Option B
    bin_L = largest["L"] + 2*side_clear
    bin_W = largest["W"] + 2*fb_clear
    return bin_L, bin_W, largest

def pack_layers(items: List[Dict], bin_L: float, bin_W: float, isolate_n: int = 0):
    by_area = sorted(items, key=lambda d: d["L"]*d["W"], reverse=True)
    isolated = by_area[:max(0, isolate_n)]
    rem = [it for it in items if it not in isolated]
    layers = []
    for it in isolated:
        layers.append([{**it, "x":0, "y":0, "rot":False}])
    def pack_one_layer(things):
        shelves=[]; placed=[]; remaining=[]
        for it in things:
            placed_flag=False
            cands=[(it["L"],it["W"],False),(it["W"],it["L"],True)]
            cands.sort(key=lambda t:-max(t[0],t[1]))
            for (l,w,rot) in cands:
                if l>bin_L or w>bin_W: continue
                best=-1; best_space=10**12
                for idx,sh in enumerate(shelves):
                    if w<=sh['h'] and sh['x_next']+l<=bin_L:
                        space=bin_L-(sh['x_next']+l)
                        if space<best_space: best_space=space; best=idx
                if best!=-1:
                    sh=shelves[best]
                    placed.append({"name":it['name'],"L":l,"W":w,"T":it['T'],"x":sh['x_next'],"y":sh['y'],"rot":rot})
                    sh['x_next']+=l
                    placed_flag=True
                    break
            if placed_flag: continue
            chosen=None
            for (l,w,rot) in cands:
                if l<=bin_L and w<=bin_W: chosen=(l,w,rot); break
            if chosen is None: remaining.append(it); continue
            l,w,rot=chosen
            used=sum(sh['h'] for sh in shelves)
            if used + w <= bin_W:
                y=used
                shelves.append({"h":w, "y":y, "x_next":0})
                placed.append({"name":it['name'],"L":l,"W":w,"T":it['T'],"x":0,"y":y,"rot":rot})
            else:
                remaining.append(it)
        return placed, remaining
    remaining = sorted(rem, key=lambda d: d["L"]*d["W"], reverse=True)
    while remaining:
        pl, remaining = pack_one_layer(remaining)
        if pl: layers.append(pl)
        else: break
    return layers

def to_layer_dataframe(layers):
    rows=[]
    for i,lyr in enumerate(layers, start=1):
        for p in lyr:
            rows.append({"Layer":i,"Part Name":p['name'],"L (mm)":int(p['L']),"W (mm)":int(p['W']),"T (mm)":int(p['T']),"X (mm)":int(p['x']),"Y (mm)":int(p['y']),"Rotated":"Yes" if p['rot'] else "No"})
    return pd.DataFrame(rows, columns=["Layer","Part Name","L (mm)","W (mm)","T (mm)","X (mm)","Y (mm)","Rotated"])

def draw_views_pdf(c, x, y, bin_L, bin_W, H, scale):
    plan_w = bin_L*scale; plan_h = bin_W*scale
    c.setStrokeColor(colors.black)
    c.rect(x, y-plan_h, plan_w, plan_h, stroke=1, fill=0)
    c.setFont("Helvetica",9); c.drawString(x, y-plan_h-10, "Top View (Plan)")
    front_w = bin_L*scale; front_h = H*scale
    c.rect(x, y-plan_h-30-front_h, front_w, front_h, stroke=1, fill=0)
    c.drawString(x, y-plan_h-30-front_h-10, "Front View (L × H)")
    side_w = bin_W*scale; side_h = H*scale
    c.rect(x+plan_w+20, y-plan_h-30-side_h, side_w, side_h, stroke=1, fill=0)
    c.drawString(x+plan_w+20, y-plan_h-30-side_h-10, "Side View (W × H)")
    c.setFont("Helvetica",8)
    c.drawRightString(x+plan_w, y-plan_h-2, f"L={int(bin_L)} mm")
    c.drawString(x+2, y-plan_h/2, f"W={int(bin_W)} mm")
    c.drawString(x-2, y-plan_h-30-front_h/2, f"H={int(H)} mm")

def build_pdf(layers, bin_L, bin_W, carton_L, carton_W, carton_H, material_cbm, packed_cbm, product, note):
    W,H = A4
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.setFont("Helvetica-Bold",16)
    c.drawRightString(W-15*mm, H-12*mm, product)
    c.setFont("Helvetica",10)
    c.drawRightString(W-15*mm, H-18*mm, note or "")
    c.setFont("Helvetica-Bold",13)
    c.drawString(15*mm, H-20*mm, "Flat-Pack Layer Report")
    c.setFont("Helvetica",10)
    c.drawString(15*mm, H-28*mm, f"Box (external): {carton_L} × {carton_W} × {carton_H} mm (L×W×H)")
    c.drawString(15*mm, H-34*mm, f"Material CBM: {material_cbm:.6f} m³")
    c.drawString(15*mm, H-40*mm, f"Packed CBM: {packed_cbm:.6f} m³")
    # views
    max_plan_w = 140*mm
    scale = min(max_plan_w/bin_L, 60*mm/bin_W)
    draw_views_pdf(c, 15*mm, H-55*mm, bin_L, bin_W, carton_H, scale)
    # layer-1 details under views
    c.setFont("Helvetica-Bold",11)
    c.drawString(15*mm, 35*mm, "Layer 1 (Bottom) – Panel Details")
    c.setFont("Helvetica",9)
    y = 30*mm
    if layers:
        for p in layers[0]:
            c.drawString(15*mm, y, f"- {p['name']}: {int(p['L'])} × {int(p['W'])} × {int(p['T'])} mm (Rotated: {'Yes' if p['rot'] else 'No'})"); y -= 5*mm
            if y < 15*mm:
                c.showPage(); y = H - 20*mm
    c.showPage()
    # layer pages
    c.setFont("Helvetica-Bold",12); c.drawString(15*mm, H-15*mm, "Layer-wise Details")
    c.setFont("Helvetica",10)
    yy = H-25*mm
    for i, lyr in enumerate(layers, start=1):
        c.setFont("Helvetica-Bold",11); c.drawString(15*mm, yy, f"Layer {i}"); yy -= 6*mm
        c.setFont("Helvetica",9)
        for p in lyr:
            c.drawString(15*mm, yy, f"  • {p['name']}: {int(p['L'])} × {int(p['W'])} × {int(p['T'])} mm  |  X={int(p['x'])}, Y={int(p['y'])}, Rotated={'Yes' if p['rot'] else 'No'}"); yy -= 5*mm
            if yy < 20*mm:
                c.showPage(); yy = H - 20*mm
    c.save(); buf.seek(0)
    return buf.read()

# ---------- UI ----------
st.title("📦 Flat‑Pack Layer Agent (No‑install Website)")
st.caption("Upload Excel → Layer text + Excel/CSV + PDF with box views. Product name & note shown on top‑right of PDF.")

with st.sidebar:
    st.subheader("Settings")
    product = st.text_input("Product name", value="PRODUCT-001")
    note = st.text_input("Note (under product name)", value="Revision A | Generated on app")
    side_clear = st.number_input("Side clearance (mm)", 0, 100, 10)
    fb_clear = st.number_input("Front/Back clearance (mm)", 0, 100, 10)
    foam_bottom = st.number_input("Foam bottom (mm)", 0, 50, 10)
    foam_top = st.number_input("Foam top (mm)", 0, 50, 10)
    isolate = st.number_input("Isolate N largest panels", 0, 10, 0)

uploaded = st.file_uploader("Upload panels Excel (.xlsx) with columns: Part Name | Qty | L | W | T", type=["xlsx"])

if uploaded:
    try:
        items = load_items_from_excel(uploaded)
        bin_L, bin_W, largest = compute_internal_plan(items, side_clear, fb_clear)
        layers = pack_layers(items, bin_L, bin_W, isolate_n=isolate)
        layer_heights = [max(p["T"] for p in lyr) for lyr in layers] if layers else [0]
        height_layers = sum(layer_heights)
        internal_H = height_layers + foam_bottom + foam_top
        carton_L = round5(bin_L); carton_W = round5(bin_W); carton_H = round5(internal_H)
        material_cbm = sum(i["L"]*i["W"]*i["T"] for i in items)/1e9
        packed_cbm = (carton_L*carton_W*carton_H)/1e9

        st.subheader("Layer‑wise details (text)")
        st.write(f"**Internal plan**: {int(bin_L)} × {int(bin_W)} mm  (largest: **{largest['name']} {int(largest['L'])} × {int(largest['W'])}**) ")
        st.write(f"**Layer heights**: {layer_heights} → Sum={height_layers} mm; Foam={foam_bottom}+{foam_top} → **Internal H={int(internal_H)} mm**")
        for i, lyr in enumerate(layers, start=1):
            st.markdown(f"**Layer {i}** (Max T={int(max(p['T'] for p in lyr))} mm)")
            for p in lyr:
                st.write(f"- {p['name']}: {int(p['L'])} × {int(p['W'])} × {int(p['T'])} mm | X={int(p['x'])}, Y={int(p['y'])}, Rotated={'Yes' if p['rot'] else 'No'}")

        st.subheader("Download layer details (Excel / CSV)")
        df_layers = to_layer_dataframe(layers)
        xbuf = io.BytesIO()
        with pd.ExcelWriter(xbuf, engine="openpyxl") as xw:
            df_layers.to_excel(xw, index=False, sheet_name="Layers")
        xbuf.seek(0)
        st.download_button("⬇️ layer_details.xlsx", xbuf.getvalue(), file_name="layer_details.xlsx")
        st.download_button("⬇️ layer_details.csv", df_layers.to_csv(index=False).encode("utf-8"), file_name="layer_details.csv")

        st.subheader("Download PDF (with Top/Front/Side views)")
        pdf_bytes = build_pdf(layers, bin_L, bin_W, carton_L, carton_W, carton_H, material_cbm, packed_cbm, product, note)
        st.download_button("🧾 layerwise_report.pdf", pdf_bytes, file_name="layerwise_report.pdf")

        st.subheader("Box & CBM")
        st.write(f"**Carton (external)**: {carton_L} × {carton_W} × {carton_H} mm (L×W×H)")
        st.write(f"**Material CBM**: {material_cbm:.6f} m³  |  **Packed CBM**: {packed_cbm:.6f} m³")

    except Exception as e:
        st.error(f"Error: {e}")
else:
    st.info("Upload Excel to begin. Columns required: Part Name | Qty | L | W | T (mm)")
