"""
processor.py
Soporta tres formatos:
  - TXT ancho fijo  (Columbia Visa, Galicia Visa, Hipotecario Visa)
  - CSV delimitado  (Columbia Master)
  - XLSX            (Columbia CBU)  ← pendiente hasta recibir el archivo

Lógica común:
  STOCK ANTIGUO = Lead ID ya existía en el historial
  ALTAS         = Lead ID nuevo este período
  TOTAL         = STOCK + ALTAS
  %             = TOTAL código / TOTAL GENERAL * 100
"""

from collections import defaultdict


# ── Tablas de códigos por banco/subtipo ───────────────────────────────────────

CODES_VISA = {
    "000": "ACEPTADOS",
    "151": "NRO.TARJETA/TOKEN INEXISTENTE",
    "153": "TARJETA/TOKEN RESTRINGIDA",
    "155": "TARJ/TOKEN NO OPERATIVO TEMPO",
    "160": "DEB.AUTOMATICO TARJETA INHABI",
    "179": "CUENTA SIN DISPONIBLE",
    "180": "NRO. DE TARJETA INCORRECTO",
    "191": "BAJA DE DEB. AUT. SOLICITADA",
    "199": "TARJETA NO OPERATIVA POR LA E",
}
CODES_VISA_ORDER = ["000","179","180","151","153","155","160","191","199"]

CODES_MASTER = {
    "0":  "Transacción aceptada",
    "1":  "Comercio no existe o tarjeta no habilitada",
    "3":  "Dígito verificación inválido",
    "4":  "Tarjeta inexistente",
    "7":  "Baja anticipada de tarjeta",
    "8":  "Emisor imposible de autorizar",
    "9":  "Tarjeta en boletín",
    "11": "Emisor imposible de autorizar",
    "13": "Falta importe de débito",
    "14": "Importe del débito inválido",
    "15": "Adhesión dada de baja",
    "16": "Emisor reservado",
    "17": "Cuota referencia ya fue ingresada",
    "27": "Socio con autorización inhibida",
    "45": "Adhesión dada de baja",
    "50": "Causa de rechazo en boletín",
    "51": "Autorización rechazada sin fondos",
    "52": "Supera límites de compra",
    "55": "Emisor tarjeta restringida",
    "61": "Socio dado de baja en maestro",
    "62": "Tarjeta vencida",
    "63": "Cantidad de cuotas inválida",
    "64": "Tarjeta privada en comercio no autorizado",
    "65": "Tarjeta no vigente",
    "66": "Tarjeta inexistente",
    "72": "Cuota inicial inválida",
    "73": "Frecuencia de debitación inválida",
    "75": "Número de referencia inválido",
    "81": "Comercio no autorizado en dólares",
    "83": "Entidad pagadora inexistente",
    "85": "Stop Debit",
    "86": "Autorización inexistente o rechazada",
    "87": "Importe supera tope / débito acotado",
    "88": "Autorización rechazada socio en mora",
    "89": "Autorización rechazada socio Líder",
    "90": "Imp. cupón crédito supera suma últ. deb.",
    "91": "Adhesión inexistente para cupón crédito",
    "92": "Socio internacional para cupón crédito",
}
CODES_MASTER_ORDER = [
    "0","1","3","4","7","8","9","11","13","14","15","16","17",
    "27","45","50","51","52","55","61","62","63","64","65","66",
    "72","73","75","81","83","85","86","87","88","89","90","91","92",
]

# Columbia CBU — códigos extraídos del archivo real (cbu.xlsx)
CODES_CBU_COLUMBIA = {
    "0":  "Cobrado",
    "2":  "Cuenta Cerrada o Suspendida",
    "3":  "Falta de Fondos",
}
CODES_CBU_ORDER = ["0", "2", "3"]

CODES_GALICIA_CBU  = {}
CODES_GALICIA_CBU_ORDER = []


# ── Clase principal ───────────────────────────────────────────────────────────

class BankProcessor:

    CODE_TABLES = {
        ("Banco Columbia",    "Visa"):   (CODES_VISA,            CODES_VISA_ORDER),
        ("Banco Columbia",    "Master"): (CODES_MASTER,          CODES_MASTER_ORDER),
        ("Banco Columbia",    "CBU"):    (CODES_CBU_COLUMBIA,    CODES_CBU_ORDER),
        ("Banco Galicia",     "Visa"):   (CODES_VISA,            CODES_VISA_ORDER),
        ("Banco Galicia",     "CBU"):    (CODES_GALICIA_CBU,     CODES_GALICIA_CBU_ORDER),
        ("Banco Hipotecario", "Visa"):   (CODES_VISA,            CODES_VISA_ORDER),
    }

    def __init__(self, bank, subtype, config, history, period):
        self.bank     = bank
        self.subtype  = subtype
        self.config   = config
        self.history  = history
        self.period   = period
        self.hist_key = f"{bank}|{subtype}"
        if self.hist_key not in self.history:
            self.history[self.hist_key] = []

    def process(self, filepath):
        fmt = self.config.get("format", "txt_fixed")
        if fmt == "txt_fixed":
            return self._process_txt(filepath)
        elif fmt == "csv":
            return self._process_csv(filepath)
        elif fmt == "xlsx":
            return self._process_xlsx(filepath)
        else:
            raise ValueError(f"Formato desconocido: {fmt}")

    # ── TXT ancho fijo ────────────────────────────────────────────────────────

    def _process_txt(self, filepath):
        cfg           = self.config
        encoding      = cfg.get("encoding", "latin-1")
        lead_start    = cfg.get("lead_id_start", 79)
        lead_end      = cfg.get("lead_id_end",   92)
        code_start    = cfg.get("code_start",    129)
        code_end      = cfg.get("code_end",      132)
        prefix        = cfg.get("record_prefix", "1")

        records = []
        with open(filepath, "r", encoding=encoding, errors="replace") as f:
            for line in f:
                if not line.startswith(prefix) or len(line) < code_end:
                    continue
                lead_id = line[lead_start:lead_end].strip()
                code    = line[code_start:code_end].strip()
                records.append((lead_id, code))

        return self._build_result(records)

    # ── CSV delimitado ────────────────────────────────────────────────────────

    def _process_csv(self, filepath):
        cfg          = self.config
        encoding     = cfg.get("encoding",     "latin-1")
        delimiter    = cfg.get("delimiter",    ";")
        lead_col     = cfg.get("lead_id_col",  4)   # índice base 0
        code_col     = cfg.get("code_col",     9)
        row_type_col = cfg.get("row_type_col", 1)   # columna que indica tipo de fila
        row_type_val = cfg.get("row_type_val", "2") # valor que identifica fila de datos

        records = []
        with open(filepath, "r", encoding=encoding, errors="replace") as f:
            for line in f:
                parts = line.strip().split(delimiter)
                # Filtrar solo filas de datos
                if row_type_col is not None:
                    if len(parts) <= row_type_col:
                        continue
                    if parts[row_type_col].strip() != str(row_type_val):
                        continue
                if len(parts) <= max(lead_col, code_col):
                    continue

                lead_id = parts[lead_col].strip()
                code    = parts[code_col].strip()

                # Limpiar código: quitar ceros a la izquierda para normalizar
                # Ej: "04" → "4", "00" → "0", "16" → "16"
                try:
                    code = str(int(code))
                except ValueError:
                    pass

                records.append((lead_id, code))

        return self._build_result(records)

    # ── XLSX ──────────────────────────────────────────────────────────────────

    def _process_xlsx(self, filepath):
        try:
            import openpyxl
        except ImportError:
            raise ImportError("openpyxl requerido para leer XLSX")

        cfg          = self.config
        lead_col     = cfg.get("lead_id_col",  4)   # índice base 0
        code_col     = cfg.get("code_col",     9)
        dedup_col    = cfg.get("dedup_col",    None) # columna para deduplicar (ej: DOCUMENTO)
        accepted_code = cfg.get("accepted_code", "0") # código que representa aceptado
        skip_rows    = cfg.get("skip_rows",    1)    # filas de encabezado a saltear
        sheet_index  = cfg.get("sheet_index",  0)

        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.worksheets[sheet_index]

        raw_records = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i < skip_rows:
                continue
            if row is None or len(row) <= max(lead_col, code_col):
                continue
            lead_id = str(row[lead_col]).strip() if row[lead_col] is not None else ""
            code    = str(row[code_col]).strip().lstrip("\xa0") if row[code_col] is not None else ""
            if not lead_id or not code:
                continue
            # Saltar filas de encabezado repetidas dentro del archivo
            try:
                int(lead_id)
            except (ValueError, TypeError):
                continue
            try:
                code = str(int(float(code)))
            except (ValueError, TypeError):
                pass
            dedup_key = None
            if dedup_col is not None and len(row) > dedup_col and row[dedup_col] is not None:
                dedup_key = str(row[dedup_col]).strip()
            raw_records.append((lead_id, code, dedup_key))

        wb.close()

        # ── Deduplicación por dedup_col ───────────────────────────────────────
        # Si un documento aparece varias veces:
        #   - Si alguna fila es aceptada → conservar solo esa (la primera aceptada).
        #   - Si todas son rechazadas    → conservar solo la primera.
        if dedup_col is not None:
            seen = {}   # dedup_key → (lead_id, code)
            for lead_id, code, dedup_key in raw_records:
                if dedup_key is None:
                    continue
                if dedup_key not in seen:
                    seen[dedup_key] = (lead_id, code)
                else:
                    _, existing_code = seen[dedup_key]
                    # Si la nueva fila es aceptada y la existente no, reemplazar
                    if code == accepted_code and existing_code != accepted_code:
                        seen[dedup_key] = (lead_id, code)
            records = [(lead_id, code) for lead_id, code in seen.values()]
        else:
            records = [(lead_id, code) for lead_id, code, _ in raw_records]

        return self._build_result(records)

    # ── Lógica común ─────────────────────────────────────────────────────────

    def _build_result(self, records):
        code_table, code_order = self.CODE_TABLES.get(
            (self.bank, self.subtype), ({}, [])
        )

        hist_set = set(self.history[self.hist_key])
        nuevos   = []
        stats    = defaultdict(lambda: {"stock": 0, "altas": 0})

        for lead_id, code in records:
            if lead_id in hist_set:
                stats[code]["stock"] += 1
            else:
                stats[code]["altas"] += 1
                hist_set.add(lead_id)
                nuevos.append(lead_id)

        self.history[self.hist_key].extend(nuevos)

        # Ordenar códigos
        all_codes = set(stats.keys())
        ordered   = [c for c in code_order if c in all_codes]
        ordered  += sorted(all_codes - set(code_order),
                           key=lambda x: int(x) if x.isdigit() else 9999)

        total_presentados = sum(s["stock"] + s["altas"] for s in stats.values())

        result_rows = []
        for codigo in ordered:
            s     = stats[codigo]
            total = s["stock"] + s["altas"]
            pct   = (total / total_presentados * 100) if total_presentados else 0.0
            name  = code_table.get(codigo, f"Código {codigo}")
            result_rows.append({
                "codigo":      codigo,
                "descripcion": name,
                "stock":       s["stock"],
                "altas":       s["altas"],
                "total":       total,
                "porcentaje":  round(pct, 2),
            })

        totals = {
            "stock":      sum(r["stock"] for r in result_rows),
            "altas":      sum(r["altas"] for r in result_rows),
            "total":      total_presentados,
            "porcentaje": 100.0,
        }

        return {
            "rows":            result_rows,
            "totals":          totals,
            "nuevos_lead_ids": nuevos,
            "period":          self.period,
            "bank":            self.bank,
            "subtype":         self.subtype,
        }
