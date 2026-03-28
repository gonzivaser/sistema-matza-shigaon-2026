import os
import threading
from datetime import datetime

import pandas as pd
from flask import Flask, jsonify, render_template, request

app = Flask(__name__)
app.json.ensure_ascii = False

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
EXCEL_PATH = os.path.join(DATA_DIR, "Pedidos.xlsx")
ESTADO_PATH = os.path.join(DATA_DIR, "estado_pedidos.xlsx")

_lock = threading.Lock()

HORARIO_LABELS = [
    ("Sáb 14/03 14:10-15:50", "14/03", "14:10"),
    ("Sáb 14/03 18:00-19:30", "14/03", "18:00"),
    ("Dom 15/03 15:00-17:00", "15/03", "15:00"),
    ("Sáb 21/03 14:10-15:50", "21/03", "14:10"),
    ("Sáb 21/03 18:00-19:30", "21/03", "18:00"),
    ("Dom 22/03 14:00-16:00", "22/03", "14:00"),
    ("Sáb 28/03 14:10-15:50", "28/03", "14:10"),
    ("Sáb 28/03 18:00-19:30", "28/03", "18:00"),
    ("Dom 29/03 14:00-16:00", "29/03", "14:00"),
]


def _find_col(columns, *keywords):
    """Find a column whose name contains all given keywords (case-insensitive)."""
    for col in columns:
        low = col.lower()
        if all(k.lower() in low for k in keywords):
            return col
    return None


def _load_orders():
    df = pd.read_excel(EXCEL_PATH, sheet_name="Respuestas_Pedidos_Tally")
    cols = df.columns.tolist()

    rename = {}
    rename[_find_col(cols, "Submission ID")] = "id"
    rename[_find_col(cols, "Submitted at")] = "fecha"
    rename[_find_col(cols, "Nombre y apellido")] = "nombre"
    rename[_find_col(cols, "Correo electr")] = "email"
    rename[_find_col(cols, "mero de tel")] = "telefono"
    rename[_find_col(cols, "socio/a de Cissab")] = "socio"
    rename[_find_col(cols, "Cantidad", "Matz", "Chocolate")] = "cant_chocolate"
    rename[_find_col(cols, "Cantidad", "Harina")] = "cant_harina"
    c_matza = _find_col(cols, "Cantidad", "Cajas de Matz")
    if c_matza and "Harina" not in c_matza and "Chocolate" not in c_matza:
        rename[c_matza] = "cant_matza"
    rename[_find_col(cols, "Gasto total compra")] = "gasto_total"
    rename[_find_col(cols, "Lugar donde retiro")] = "lugar_retiro"
    rename[_find_col(cols, "direcci")] = "direccion"
    rename[_find_col(cols, "Janij que retira")] = "janij_retira"
    rename[_find_col(cols, "Untitled long answer")] = "quien_recibe"
    rename[_find_col(cols, "todo de pago")] = "metodo_pago"
    rename[_find_col(cols, "comprobante")] = "comprobante"
    rename[_find_col(cols, "mero de socio")] = "numero_socio"
    rename[_find_col(cols, "janij que te vendi")] = "janij_vendio"

    rename = {k: v for k, v in rename.items() if k is not None}

    horario_cols_ordered = []
    for label, date_part, time_part in HORARIO_LABELS:
        found = _find_col(cols, date_part, time_part)
        horario_cols_ordered.append((found, label))

    df = df.rename(columns=rename)

    keep = list(rename.values())
    keep = [c for c in keep if c in df.columns]
    df = df[keep].copy()

    for col in ["cant_matza", "cant_harina", "cant_chocolate"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)

    if "gasto_total" in df.columns:
        df["gasto_total"] = pd.to_numeric(df["gasto_total"], errors="coerce").fillna(0).astype(int)

    if "telefono" in df.columns:
        df["telefono"] = df["telefono"].astype(str).str.replace(r"\.0$", "", regex=True)

    if "fecha" in df.columns:
        df["fecha"] = pd.to_datetime(df["fecha"], errors="coerce").dt.strftime("%d/%m/%Y %H:%M")

    if "numero_socio" in df.columns:
        df["numero_socio"] = df["numero_socio"].apply(
            lambda x: str(int(x)) if pd.notna(x) and x != "" else ""
        )

    orig_df = pd.read_excel(EXCEL_PATH, sheet_name="Respuestas_Pedidos_Tally")

    def _get_dias_entrega(row_idx):
        if row_idx >= len(orig_df):
            return ["", "", ""]
        orig_row = orig_df.iloc[row_idx]
        selected = []
        for orig_col, label in horario_cols_ordered:
            if orig_col is None:
                continue
            val = orig_row[orig_col]
            if pd.notna(val) and val == 1.0:
                selected.append(label)
        while len(selected) < 3:
            selected.append("")
        return selected[:3]

    dias = [_get_dias_entrega(i) for i in range(len(df))]
    df["dia_entrega_1"] = [d[0] for d in dias]
    df["dia_entrega_2"] = [d[1] for d in dias]
    df["dia_entrega_3"] = [d[2] for d in dias]

    estado_df = _load_estado()
    if estado_df is not None and "id" in estado_df.columns:
        df = df.merge(estado_df[["id", "entregado"]], on="id", how="left")
        df["entregado"] = df["entregado"].fillna(False)
    else:
        df["entregado"] = False

    df = df.fillna("")

    return df


def _load_estado():
    if os.path.exists(ESTADO_PATH):
        return pd.read_excel(ESTADO_PATH)
    return None


def _save_estado(id_val, entregado):
    with _lock:
        if os.path.exists(ESTADO_PATH):
            df = pd.read_excel(ESTADO_PATH)
        else:
            df = pd.DataFrame(columns=["id", "entregado", "fecha_entrega"])

        if id_val in df["id"].values:
            df.loc[df["id"] == id_val, "entregado"] = entregado
            df.loc[df["id"] == id_val, "fecha_entrega"] = (
                datetime.now().strftime("%d/%m/%Y %H:%M") if entregado else ""
            )
        else:
            new_row = pd.DataFrame(
                [
                    {
                        "id": id_val,
                        "entregado": entregado,
                        "fecha_entrega": datetime.now().strftime("%d/%m/%Y %H:%M")
                        if entregado
                        else "",
                    }
                ]
            )
            df = pd.concat([df, new_row], ignore_index=True)

        df.to_excel(ESTADO_PATH, index=False)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/pedidos")
def get_pedidos():
    df = _load_orders()
    search = request.args.get("search", "").strip().lower()
    filtro = request.args.get("filtro", "todos")

    if search:
        mask = pd.Series([False] * len(df), index=df.index)
        for col in ["nombre", "telefono", "email", "id", "janij_retira", "direccion", "quien_recibe"]:
            if col in df.columns:
                mask = mask | df[col].astype(str).str.lower().str.contains(search, na=False)
        df = df[mask]

    if filtro == "pendientes":
        df = df[df["entregado"] == False]
    elif filtro == "entregados":
        df = df[df["entregado"] == True]

    total = len(df)
    records = df.to_dict(orient="records")

    return jsonify({"pedidos": records, "total": total})


@app.route("/api/pedidos/<pedido_id>/entregar", methods=["POST"])
def marcar_entregado(pedido_id):
    _save_estado(pedido_id, True)
    return jsonify({"ok": True})


@app.route("/api/pedidos/<pedido_id>/desmarcar", methods=["POST"])
def desmarcar_entregado(pedido_id):
    _save_estado(pedido_id, False)
    return jsonify({"ok": True})


@app.route("/api/estadisticas")
def estadisticas():
    df = _load_orders()
    total_pedidos = len(df)
    entregados = int(df["entregado"].sum())
    pendientes = total_pedidos - entregados

    total_matza = int(df["cant_matza"].sum()) if "cant_matza" in df.columns else 0
    total_harina = int(df["cant_harina"].sum()) if "cant_harina" in df.columns else 0
    total_chocolate = int(df["cant_chocolate"].sum()) if "cant_chocolate" in df.columns else 0
    total_recaudado = int(df["gasto_total"].sum()) if "gasto_total" in df.columns else 0

    return jsonify(
        {
            "total_pedidos": total_pedidos,
            "entregados": entregados,
            "pendientes": pendientes,
            "total_matza": total_matza,
            "total_harina": total_harina,
            "total_chocolate": total_chocolate,
            "total_recaudado": total_recaudado,
        }
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
