import os
import json
from flask import Flask, render_template, request, jsonify
import pandas as pd

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
os.makedirs('uploads', exist_ok=True)

UPLOAD_PATH = os.path.join('uploads', 'cobranzas.xlsx')


def parse_excel(path):
    try:
        xl     = pd.ExcelFile(path)
        sheets = xl.sheet_names

        # ── 1. DESPACHOS DATA ────────────────────────────────────────────────
        if 'Base' in sheets:
            df = pd.read_excel(path, sheet_name='Base', header=2)
            df = df[df['N°OP'].notna() & (df['N°OP'].astype(str).str.strip() != '')].copy()
        elif 'Datos' in sheets:
            df = pd.read_excel(path, sheet_name='Datos', header=1)
            df = df[df['N°OP'].notna() & (df['N°OP'].astype(str) != 'Total')].copy()
            df['Pcio Anticipo']  = None
            df['Total Anticipo'] = None
        else:
            return {'ok': False, 'error': 'El archivo debe tener una hoja llamada "Base" o "Datos".'}

        # ── 2. COBROS ────────────────────────────────────────────────────────
        # Control Cobranza raw layout (0-indexed rows):
        # 0: title, 1: totals helper, 2: section names, 3: column headers
        # 4+: data  |  cols 1-4 = Banco  |  cols 6-8 = Quanta
        cobros_list    = []
        cobros_cliente = {}
        total_banco    = 0.0
        total_quanta   = 0.0

        if 'Control Cobranza' in sheets:
            raw = pd.read_excel(path, sheet_name='Control Cobranza', header=None)
            for i in range(4, len(raw)):
                row = raw.iloc[i]

                # Banco block
                fecha_b   = row.iloc[1] if len(row) > 1 else None
                cliente_b = row.iloc[2] if len(row) > 2 else None
                banco_b   = row.iloc[3] if len(row) > 3 else None
                monto_b   = row.iloc[4] if len(row) > 4 else None
                is_real_date_b = pd.notna(fecha_b) and not isinstance(fecha_b, str)
                if is_real_date_b and pd.notna(monto_b):
                    try:
                        m = float(monto_b)
                        if m > 0:
                            fstr = pd.to_datetime(fecha_b).strftime('%d/%m/%Y')
                            cl   = str(cliente_b).strip() if pd.notna(cliente_b) else ''
                            cobros_list.append({'fecha': fstr, 'cliente': cl, 'banco': str(banco_b or ''), 'monto': m, 'tipo': 'Banco'})
                            total_banco += m
                            cobros_cliente[cl] = cobros_cliente.get(cl, 0) + m
                    except Exception:
                        pass

                # Quanta block
                fecha_q   = row.iloc[6] if len(row) > 6 else None
                cliente_q = row.iloc[7] if len(row) > 7 else None
                monto_q   = row.iloc[8] if len(row) > 8 else None
                if pd.notna(monto_q):
                    try:
                        m = float(monto_q)
                        if m > 0:
                            fstr = pd.to_datetime(fecha_q).strftime('%d/%m/%Y') if (pd.notna(fecha_q) and not isinstance(fecha_q, str)) else (str(fecha_q) if pd.notna(fecha_q) else '—')
                            cl   = str(cliente_q).strip() if pd.notna(cliente_q) else ''
                            cobros_list.append({'fecha': fstr, 'cliente': cl, 'banco': 'Quanta', 'monto': m, 'tipo': 'Quanta'})
                            total_quanta += m
                            cobros_cliente[cl] = cobros_cliente.get(cl, 0) + m
                    except Exception:
                        pass

        # ── 3. HELPERS ────────────────────────────────────────────────────────
        CLIENTES = ['GROWERS UNION', 'QUANTA CORP', 'UNIFRUTTI', 'FICOTREL']

        def cajas_18(sub):
            c18  = sub[sub['Envase'] == '1- 18 KG']['Cant. Envases'].sum() if 'Envase' in sub.columns else 0
            c15  = sub[sub['Envase'] == '2- 15 KG']['Cant. Envases'].sum() if 'Envase' in sub.columns else 0
            c400 = sub[sub['Envase'] == '3- 400 KG']['Cant. Envases'].sum() if 'Envase' in sub.columns else 0
            return float(c18 * 1 + c15 * 15 / 18 + c400 * 400 / 18)

        FOB_COL = 'Total FOB'
        ANT_COL = 'Total Anticipo'

        # ── 4. KPIs ───────────────────────────────────────────────────────────
        fob_total      = float(df[FOB_COL].sum())       if FOB_COL in df.columns else 0.0
        anticipo_total = float(df[ANT_COL].sum())       if ANT_COL in df.columns else 0.0
        total_cobrado  = total_banco + total_quanta
        n_despachos    = len(df)
        n_consolidado  = int((df['Estado'] == 'Consolidado').sum()) if 'Estado' in df.columns else 0
        n_pendiente    = int((df['Estado'] == 'Pendiente').sum())   if 'Estado' in df.columns else 0
        total_cajas    = round(cajas_18(df))

        # ── 5. POR CLIENTE ────────────────────────────────────────────────────
        clientes_data = []
        for cl in CLIENTES:
            sub = df[df['Cliente'] == cl] if 'Cliente' in df.columns else pd.DataFrame()
            fob = float(sub[FOB_COL].sum()) if FOB_COL in sub.columns else 0.0
            ant = float(sub[ANT_COL].sum()) if ANT_COL in sub.columns else 0.0
            cob = cobros_cliente.get(cl, 0.0)
            clientes_data.append({
                'cliente':     cl,
                'fob':         fob,
                'anticipo':    ant,
                'cobrado':     cob,
                'pct_cobrado': round((cob / ant * 100) if ant > 0 else 0.0, 1),
                'saldo':       ant - cob,
                'despachos':   len(sub),
                'cajas_18':    round(cajas_18(sub)),
            })

        # ── 6. POR PAÍS ───────────────────────────────────────────────────────
        paises_data = []
        if 'Pais' in df.columns:
            for pais in df['Pais'].dropna().unique():
                sub = df[df['Pais'] == pais]
                paises_data.append({
                    'pais':      str(pais),
                    'despachos': len(sub),
                    'cajas_18':  round(cajas_18(sub)),
                    'fob':       float(sub[FOB_COL].sum()) if FOB_COL in sub.columns else 0.0,
                })
            paises_data.sort(key=lambda x: x['fob'], reverse=True)

        # ── 7. DOCUMENTACIÓN ──────────────────────────────────────────────────
        doc_data = []
        for col in ['FITO', 'CO', 'PL', 'BL', 'ISF', 'Fact']:
            if col in df.columns:
                ok = int((df[col] == 'OK').sum())
                doc_data.append({'doc': col, 'ok': ok, 'pendiente': n_despachos - ok})

        # ── 8. TABLA DESPACHOS ────────────────────────────────────────────────
        keep = ['Despa', 'N°OP', 'Cliente', 'Envase', 'Cant. Envases', 'Consignee',
                'Pais', 'Estado', 'Total FOB', 'Total Anticipo', 'Doc. enviada',
                'Fecha salida', 'Buque  ', 'FITO', 'CO', 'PL', 'BL', 'ISF', 'Fact']
        df_tbl = df[[c for c in keep if c in df.columns]].copy()
        if 'Fecha salida' in df_tbl.columns:
            df_tbl['Fecha salida'] = pd.to_datetime(df_tbl['Fecha salida'], errors='coerce').dt.strftime('%d/%m/%Y')
        despachos_list = []
        for rec in df_tbl.to_dict('records'):
            despachos_list.append({k: (None if (v is not None and str(v) in ['nan', 'NaT', 'None']) else v) for k, v in rec.items()})

        # ── 9. QUANTA ─────────────────────────────────────────────────────────
        quanta_df = df[df['Cliente'] == 'QUANTA CORP'].copy() if 'Cliente' in df.columns else pd.DataFrame()
        quanta_consignees = []
        if 'Consignee' in quanta_df.columns:
            for consignee in quanta_df['Consignee'].dropna().unique():
                sub = quanta_df[quanta_df['Consignee'] == consignee]
                env = sub.groupby('Envase')['Cant. Envases'].sum().round(0).astype(int).to_dict() if 'Envase' in sub.columns else {}
                quanta_consignees.append({
                    'consignee': str(consignee),
                    'despachos': len(sub),
                    'cajas_18':  round(cajas_18(sub)),
                    'fob':       float(sub[FOB_COL].sum()) if FOB_COL in sub.columns else 0.0,
                    'anticipo':  float(sub[ANT_COL].sum()) if ANT_COL in sub.columns else 0.0,
                    'envases':   env,
                })

        return {
            'ok': True,
            'kpis': {
                'fob_total':      fob_total,
                'anticipo_total': anticipo_total,
                'total_cobrado':  total_cobrado,
                'total_banco':    total_banco,
                'total_quanta':   total_quanta,
                'pct_cobrado':    round(total_cobrado / anticipo_total * 100, 1) if anticipo_total else 0.0,
                'n_despachos':    n_despachos,
                'n_consolidado':  n_consolidado,
                'n_pendiente':    n_pendiente,
                'total_cajas':    total_cajas,
            },
            'clientes':  clientes_data,
            'paises':    paises_data,
            'doc':       doc_data,
            'despachos': despachos_list,
            'cobros':    cobros_list,
            'quanta': {
                'consignees': quanta_consignees,
                'cobrado':    cobros_cliente.get('QUANTA CORP', 0.0),
            },
        }

    except Exception as e:
        import traceback
        return {'ok': False, 'error': str(e), 'trace': traceback.format_exc()}


@app.route('/')
def index():
    data = None
    if os.path.exists(UPLOAD_PATH):
        data = parse_excel(UPLOAD_PATH)
    return render_template('index.html', data=json.dumps(data) if data else 'null')


@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': 'No se recibió archivo'}), 400
    f = request.files['file']
    if not f.filename.lower().endswith('.xlsx'):
        return jsonify({'ok': False, 'error': 'Solo se aceptan archivos .xlsx'}), 400
    f.save(UPLOAD_PATH)
    return jsonify(parse_excel(UPLOAD_PATH))


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
