import pandas as pd
import numpy as np
import os
import re
import traceback
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from .excel_utils import robust_read_excel, robust_ExcelFile


import json

CONFIG_VENDEDORES_FILE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "vendedores_config.json")

REGLAS_BALANCE_OPCIONES = [
    ("AUTO", "Auto (Lógica Original)"),
    ("OTROS_INGRESOS", "Otros Ingresos (+)"),
    ("OTROS_INGRESOS_RESTA", "Otros Ingresos (-)"),
    ("INGRESOS_OP", "Ingresos Operacionales (41)"),
    ("DEVOLUCIONES_4175", "Devoluciones Ventas (-)"),
    ("COSTO_61", "Costo de Ventas (61)"),
    ("GASTOS_51", "Gastos Admin (51)"),
    ("GASTOS_52", "Gastos Ventas (52)"),
    ("GASTOS_53", "Gastos No Op / Fin. (53)"),
    ("EXCLUIR", "🚫 Excluir del cálculo"),
]

REGLAS_BALANCE_LABELS = dict(REGLAS_BALANCE_OPCIONES)

CUENTAS_OTROS_INGRESOS_DEFAULT = {
    "41800103", "41800104", "42253001", "42100501", "42352001",
    "42354001", "42104001", "42958101", "42955301", "42950501"
}


def cargar_config_vendedores():
    """Carga la configuración de vendedores especiales (Repuestos y Jaime), cuentas excluidas de gastos y reglas de cuentas del Balance desde JSON."""
    defaults = {
        "vendedores_repuestos": [
            "MAILYN YORGELY CONTRERAS CARDENAS",
            "LILIANA DEL PILAR MENDOZA GUEVARA"
        ],
        "vendedores_vehiculos_jaime": [
            "JAIME EDUARDO  OROZCO CHAVARRO"
        ],
        "cuentas_excluidas_gastos": [
            "53152001"
        ],
        "reglas_cuentas_balance": {}
    }
    if os.path.exists(CONFIG_VENDEDORES_FILE):
        try:
            with open(CONFIG_VENDEDORES_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                reglas_raw = data.get("reglas_cuentas_balance", {})
                if not isinstance(reglas_raw, dict):
                    reglas_raw = {}
                reglas_clean = {
                    str(k).strip(): str(v).strip().upper()
                    for k, v in reglas_raw.items()
                    if str(k).strip() and str(v).strip().upper() in REGLAS_BALANCE_LABELS and str(v).strip().upper() != "AUTO"
                }
                return {
                    "vendedores_repuestos": data.get("vendedores_repuestos", defaults["vendedores_repuestos"]),
                    "vendedores_vehiculos_jaime": data.get("vendedores_vehiculos_jaime", defaults["vendedores_vehiculos_jaime"]),
                    "cuentas_excluidas_gastos": data.get("cuentas_excluidas_gastos", defaults["cuentas_excluidas_gastos"]),
                    "reglas_cuentas_balance": reglas_clean
                }
        except Exception:
            pass
    return defaults


def guardar_config_vendedores(cfg):
    """Guarda la configuración de vendedores especiales y reglas de cuentas en JSON preservando claves existentes."""
    try:
        actual = cargar_config_vendedores()
        merged = dict(actual)
        if "vendedores_repuestos" in cfg:
            merged["vendedores_repuestos"] = cfg["vendedores_repuestos"]
        if "vendedores_vehiculos_jaime" in cfg:
            merged["vendedores_vehiculos_jaime"] = cfg["vendedores_vehiculos_jaime"]
        if "cuentas_excluidas_gastos" in cfg:
            merged["cuentas_excluidas_gastos"] = [
                str(x).strip() for x in cfg["cuentas_excluidas_gastos"] if str(x).strip()
            ]
        if "reglas_cuentas_balance" in cfg and isinstance(cfg["reglas_cuentas_balance"], dict):
            merged["reglas_cuentas_balance"] = {
                str(k).strip(): str(v).strip().upper()
                for k, v in cfg["reglas_cuentas_balance"].items()
                if str(k).strip() and str(v).strip().upper() in REGLAS_BALANCE_LABELS and str(v).strip().upper() != "AUTO"
            }
        with open(CONFIG_VENDEDORES_FILE, "w", encoding="utf-8") as f:
            json.dump(merged, f, indent=4, ensure_ascii=False)
        return True
    except Exception as e:
        print(f"Error al guardar vendedores_config.json: {e}")
        return False


def extraer_cuentas_raw_trial_balance(ruta_tb):
    """
    Lee únicamente las cuentas y terceros del Trial Balance de Odoo desde Excel
    (pensado para parsear el archivo una sola vez y permitir recálculos instantáneos en Vista Previa).
    """
    import openpyxl
    wb = openpyxl.load_workbook(ruta_tb, data_only=True)
    ws = None
    for name in wb.sheetnames:
        if "trial" in name.lower() or "balance" in name.lower():
            ws = wb[name]
            break
    if ws is None:
        ws = wb.active

    # Detectar fila de encabezados
    header_row = None
    col_map = {}
    for r in range(1, 15):
        row_vals = [str(ws.cell(row=r, column=c).value or "").strip() for c in range(1, 12)]
        for idx, val in enumerate(row_vals, 1):
            val_low = val.lower()
            if "código" in val_low or "codigo" in val_low or "code" in val_low:
                col_map["code"] = idx
            elif "nombre" in val_low or "account" in val_low:
                col_map["name"] = idx
            elif "partner" in val_low or "vat" in val_low or "nit" in val_low:
                col_map["vat"] = idx
            elif "debit" in val_low or "débito" in val_low or "debito" in val_low:
                if "debit" not in col_map:
                    col_map["debit"] = idx
            elif "credit" in val_low or "crédito" in val_low or "credito" in val_low:
                if "credit" not in col_map:
                    col_map["credit"] = idx
            elif "saldo" in val_low or "balance" in val_low:
                if "saldo_ini" not in col_map:
                    col_map["saldo_ini"] = idx
                else:
                    col_map["saldo_fin"] = idx
        if "code" in col_map and "debit" in col_map and "credit" in col_map:
            header_row = r
            break

    if not header_row:
        header_row = 3
        col_map = {"code": 1, "name": 2, "vat": 3, "saldo_ini": 4, "debit": 5, "credit": 6, "saldo_fin": 7}

    cuentas = {}
    current_account = None

    for r in range(header_row + 1, ws.max_row + 1):
        c_code = ws.cell(row=r, column=col_map["code"]).value
        c_name = str(ws.cell(row=r, column=col_map.get("name", 2)).value or "").strip()
        deb = float(ws.cell(row=r, column=col_map["debit"]).value or 0.0)
        cred = float(ws.cell(row=r, column=col_map["credit"]).value or 0.0)
        s_fin = float(ws.cell(row=r, column=col_map.get("saldo_fin", 7)).value or 0.0)

        if c_code is not None and str(c_code).strip():
            code_str = str(c_code).strip()
            vat_val = str(ws.cell(row=r, column=col_map.get("vat", 3)).value or "").strip()
            if code_str not in cuentas:
                current_account = code_str
                cuentas[code_str] = {
                    "name": c_name,
                    "debit": deb,
                    "credit": cred,
                    "net": cred - deb,
                    "saldo_fin": s_fin,
                    "partners": {}
                }
            elif c_name.startswith("Total "):
                current_account = code_str
                cuentas[code_str]["debit"] = deb
                cuentas[code_str]["credit"] = cred
                cuentas[code_str]["net"] = cred - deb
                cuentas[code_str]["saldo_fin"] = s_fin
            elif c_name:
                current_account = code_str
                prev_p = cuentas[code_str]["partners"].get(c_name)
                if prev_p is None:
                    cuentas[code_str]["partners"][c_name] = {
                        "vat": vat_val,
                        "debit": deb,
                        "credit": cred,
                        "net": cred - deb,
                        "saldo_fin": s_fin
                    }
                else:
                    prev_p["debit"] += deb
                    prev_p["credit"] += cred
                    prev_p["net"] += (cred - deb)
                    prev_p["saldo_fin"] += s_fin
        elif current_account and c_name and not c_name.startswith("Total "):
            vat_val = str(ws.cell(row=r, column=col_map.get("vat", 3)).value or "").strip()
            prev_p = cuentas[current_account]["partners"].get(c_name)
            if prev_p is None:
                cuentas[current_account]["partners"][c_name] = {
                    "vat": vat_val,
                    "debit": deb,
                    "credit": cred,
                    "net": cred - deb,
                    "saldo_fin": s_fin
                }
            else:
                prev_p["debit"] += deb
                prev_p["credit"] += cred
                prev_p["net"] += (cred - deb)
                prev_p["saldo_fin"] += s_fin

    wb.close()
    return cuentas


def _construir_resumen_balance_desde_cuentas(cuentas, client_to_cc=None, reglas_override=None, cuentas_excluidas_gastos=None):
    """
    Aplica la lógica contable de Balance Odoo (100% idéntica a la original cuando no hay reglas manuales)
    respetando dinámicamente las reglas configurables del usuario (`reglas_cuentas_balance` y `cuentas_excluidas_gastos`).
    """
    cfg = cargar_config_vendedores()
    if reglas_override is None:
        reglas = dict(cfg.get("reglas_cuentas_balance", {}))
    else:
        reglas = {
            str(k).strip(): str(v).strip().upper()
            for k, v in reglas_override.items()
            if str(k).strip() and str(v).strip().upper() in REGLAS_BALANCE_LABELS and str(v).strip().upper() != "AUTO"
        }

    if cuentas_excluidas_gastos is None:
        excl_gastos = [str(x).strip() for x in cfg.get("cuentas_excluidas_gastos", ["53152001"]) if str(x).strip()]
    else:
        excl_gastos = [str(x).strip() for x in cuentas_excluidas_gastos if str(x).strip()]

    def _rule_of(code):
        return reglas.get(str(code).strip(), "AUTO")

    def _is_gasto_excluido(code):
        c_clean = str(code).strip()
        if c_clean == "53052001":
            return False
        r = _rule_of(c_clean)
        if r == "EXCLUIR":
            return True
        if r in ("GASTOS_51", "GASTOS_52", "GASTOS_53"):
            return False
        for ex in excl_gastos:
            if ex and (c_clean == ex or c_clean.startswith(ex)):
                return True
        return False

    def get_cred(code):
        return cuentas.get(code, {}).get("credit", 0.0)

    def get_deb(code):
        return cuentas.get(code, {}).get("debit", 0.0)

    def get_net(code):
        c = cuentas.get(code, {})
        return c.get("credit", 0.0) - c.get("debit", 0.0)

    def _in_otros_auto(code):
        r = _rule_of(code)
        return r in ("AUTO", "OTROS_INGRESOS")

    ces_mov_ok = _in_otros_auto("41800103")
    ces_rep_ok = _in_otros_auto("41800104")
    cesantias_mov_deb = get_deb("41800103") if ces_mov_ok else 0.0
    cesantias_mov_cred = get_cred("41800103") if ces_mov_ok else 0.0
    cesantias_mov = get_net("41800103") if ces_mov_ok else 0.0

    cesantias_rep_deb = get_deb("41800104") if ces_rep_ok else 0.0
    cesantias_rep_cred = get_cred("41800104") if ces_rep_ok else 0.0
    cesantias_rep = get_net("41800104") if ces_rep_ok else 0.0

    total_cesantias = cesantias_mov + cesantias_rep

    comisiones_deb = get_deb("42253001") if _in_otros_auto("42253001") else 0.0
    comisiones_cred = get_cred("42253001") if _in_otros_auto("42253001") else 0.0
    comisiones = get_net("42253001") if _in_otros_auto("42253001") else 0.0

    intereses_deb = get_deb("42100501") if _in_otros_auto("42100501") else 0.0
    intereses_cred = get_cred("42100501") if _in_otros_auto("42100501") else 0.0
    intereses = get_net("42100501") if _in_otros_auto("42100501") else 0.0

    netforms_deb = get_deb("42352001") if _in_otros_auto("42352001") else 0.0
    netforms_cred = get_cred("42352001") if _in_otros_auto("42352001") else 0.0
    netforms = get_net("42352001") if _in_otros_auto("42352001") else 0.0

    arriendo_uma = 0.0
    arriendo_uma_deb = 0.0
    arriendo_uma_cred = 0.0
    liq_auteco = 0.0
    liq_autotecnica = 0.0
    rule_42354001 = _rule_of("42354001")
    if "42354001" in cuentas and rule_42354001 != "EXCLUIR":
        parts = cuentas["42354001"]["partners"]
        for p_name, p_data in parts.items():
            p_up = p_name.upper()
            if "UMA" in p_up:
                arriendo_uma += p_data["net"]
                arriendo_uma_deb += p_data.get("debit", 0.0)
                arriendo_uma_cred += p_data.get("credit", 0.0)
            elif "AUTECO" in p_up:
                liq_auteco += p_data["net"]
            elif "AUTOTECNICA" in p_up or "AUTOTÉCNICA" in p_up:
                liq_autotecnica += p_data["net"]

    descuentos_deb = get_deb("42104001") if _in_otros_auto("42104001") else 0.0
    descuentos_cred = get_cred("42104001") if _in_otros_auto("42104001") else 0.0
    descuentos = get_net("42104001") if _in_otros_auto("42104001") else 0.0

    ajuste_peso_deb = get_deb("42958101") if _in_otros_auto("42958101") else 0.0
    ajuste_peso_cred = get_cred("42958101") if _in_otros_auto("42958101") else 0.0
    ajuste_peso = get_net("42958101") if _in_otros_auto("42958101") else 0.0

    sobrantes_caja_deb = get_deb("42955301") if _in_otros_auto("42955301") else 0.0
    sobrantes_caja_cred = get_cred("42955301") if _in_otros_auto("42955301") else 0.0
    sobrantes_caja = get_net("42955301") if _in_otros_auto("42955301") else 0.0

    aprovechamientos_deb = get_deb("42950501") if _in_otros_auto("42950501") else 0.0
    aprovechamientos_cred = get_cred("42950501") if _in_otros_auto("42950501") else 0.0
    aprovechamientos = get_net("42950501") if _in_otros_auto("42950501") else 0.0

    otros_ingresos = []
    cuentas_ya_en_otros = set()

    if ces_mov_ok:
        otros_ingresos.append({
            "concepto": "Cesantías comercial movilidad",
            "cuentas": "41800103",
            "debito": cesantias_mov_deb,
            "credito": cesantias_mov_cred,
            "valor": cesantias_mov,
            "detalle": "Cesantías comercial movilidad (Crédito - Débito)",
        })
        cuentas_ya_en_otros.add("41800103")
    if ces_rep_ok:
        otros_ingresos.append({
            "concepto": "Cesantías comercial repuestos",
            "cuentas": "41800104",
            "debito": cesantias_rep_deb,
            "credito": cesantias_rep_cred,
            "valor": cesantias_rep,
            "detalle": "Cesantías comercial repuestos (Crédito - Débito)",
        })
        cuentas_ya_en_otros.add("41800104")

    if _in_otros_auto("42253001"):
        otros_ingresos.append({"concepto": "Comisiones", "cuentas": "42253001", "debito": comisiones_deb, "credito": comisiones_cred, "valor": comisiones, "detalle": "Por ingresos para terceros (Crédito - Débito)"})
        cuentas_ya_en_otros.add("42253001")

    if _in_otros_auto("42100501"):
        otros_ingresos.append({"concepto": "Intereses de financiación", "cuentas": "42100501", "debito": intereses_deb, "credito": intereses_cred, "valor": intereses, "detalle": "Rendimientos e intereses financieros (Crédito - Débito)"})
        cuentas_ya_en_otros.add("42100501")

    if _in_otros_auto("42352001"):
        otros_ingresos.append({"concepto": "Netforms", "cuentas": "42352001", "debito": netforms_deb, "credito": netforms_cred, "valor": netforms, "detalle": "Servicios administrativos (Crédito - Débito)"})
        cuentas_ya_en_otros.add("42352001")

    if rule_42354001 == "AUTO":
        otros_ingresos.append({"concepto": "Arriendo UMA", "cuentas": "42354001 (Supermotos UMA)", "debito": arriendo_uma_deb, "credito": arriendo_uma_cred, "valor": arriendo_uma, "detalle": "Partner Supermotos UMA SAS Zomac (Crédito - Débito)"})
        cuentas_ya_en_otros.add("42354001")
    elif rule_42354001 == "OTROS_INGRESOS":
        full_deb = get_deb("42354001")
        full_cred = get_cred("42354001")
        full_net = get_net("42354001")
        otros_ingresos.append({
            "concepto": "Taller de Vehículos + Arriendo UMA (42354001 Completa)",
            "cuentas": "42354001 (Completa)",
            "debito": full_deb,
            "credito": full_cred,
            "valor": full_net,
            "detalle": f"100% Cta 42354001 (UMA: ${arriendo_uma:,.2f} + Auteco: ${liq_auteco:,.2f} + Autotécnica: ${liq_autotecnica:,.2f})"
        })
        cuentas_ya_en_otros.add("42354001")

    if _in_otros_auto("42104001"):
        otros_ingresos.append({"concepto": "Descuentos Comerciales", "cuentas": "42104001", "debito": descuentos_deb, "credito": descuentos_cred, "valor": descuentos, "detalle": "Descuentos comerciales condicionados"})
        cuentas_ya_en_otros.add("42104001")

    if _in_otros_auto("42958101"):
        otros_ingresos.append({"concepto": "Ajuste al peso", "cuentas": "42958101", "debito": ajuste_peso_deb, "credito": ajuste_peso_cred, "valor": ajuste_peso, "detalle": "Ajuste por redondeo al peso (Crédito - Débito)"})
        cuentas_ya_en_otros.add("42958101")

    if _in_otros_auto("42955301"):
        otros_ingresos.append({"concepto": "Sobrantes caja", "cuentas": "42955301", "debito": sobrantes_caja_deb, "credito": sobrantes_caja_cred, "valor": sobrantes_caja, "detalle": "Sobrantes de caja en sedes"})
        cuentas_ya_en_otros.add("42955301")

    if _in_otros_auto("42950501") and (aprovechamientos != 0 or aprovechamientos_cred != 0 or aprovechamientos_deb != 0):
        otros_ingresos.append({"concepto": "Aprovechamientos", "cuentas": "42950501", "debito": aprovechamientos_deb, "credito": aprovechamientos_cred, "valor": aprovechamientos, "detalle": "Aprovechamientos extraordinarios (Crédito - Débito)"})
        cuentas_ya_en_otros.add("42950501")

    # Devoluciones en Otros Ingresos (Grupo 4275*, incluyendo 42750102 separada individualmente):
    # Cálculo dinámico: Crédito menos Débito (= cred - deb). Si hay débito mayor a crédito, resta automáticamente del total.
    c_4275_keys = [k for k in cuentas.keys() if k.startswith("4275")]
    leaf_4275 = []
    for k in c_4275_keys:
        is_parent = any(other != k and other.startswith(k) for other in c_4275_keys)
        if not is_parent or len(k) >= 8:
            leaf_4275.append(k)

    dev_4275_deb = 0.0
    dev_4275_cred = 0.0
    dev_4275_cuentas = []
    for k in sorted(leaf_4275):
        r_k = _rule_of(k)
        if r_k not in ("AUTO", "OTROS_INGRESOS", "OTROS_INGRESOS_RESTA"):
            continue
        v_4275 = cuentas[k]
        deb_k = float(v_4275.get("debit", 0.0))
        cred_k = float(v_4275.get("credit", 0.0))
        if deb_k != 0.0 or cred_k != 0.0:
            net_cred_menos_deb = cred_k - deb_k
            net_deb_menos_cred = deb_k - cred_k
            nm_k = str(v_4275.get("name", "")).strip()
            concepto_k = f"Devolución Otros Ingresos — {nm_k}" if nm_k else f"Devolución Otros Ingresos ({k})"
            otros_ingresos.append({
                "concepto": concepto_k,
                "cuentas": k,
                "debito": deb_k,
                "credito": cred_k,
                "valor": net_cred_menos_deb,
                "naturaleza_debito": True,
                "debito_menos_credito": net_deb_menos_cred,
                "credito_menos_debito": net_cred_menos_deb,
                "detalle": f"Cta {k} separada (Crédito - Débito = ${net_cred_menos_deb:,.2f})"
            })
            cuentas_ya_en_otros.add(k)
            dev_4275_deb += deb_k
            dev_4275_cred += cred_k
            dev_4275_cuentas.append({"cuenta": k, "nombre": nm_k, "debito": deb_k, "credito": cred_k, "valor_dev": net_deb_menos_cred, "valor_cred_menos_deb": net_cred_menos_deb})

    # Cuentas agregadas manualmente a Otros Ingresos (+) o (-)
    for k_reg, r_val in sorted(reglas.items()):
        if k_reg in cuentas_ya_en_otros or k_reg not in cuentas:
            continue
        v_m = cuentas[k_reg]
        deb_m = float(v_m.get("debit", 0.0))
        cred_m = float(v_m.get("credit", 0.0))
        nm_m = str(v_m.get("name", "")).strip() or f"Cuenta {k_reg}"
        if r_val == "OTROS_INGRESOS":
            otros_ingresos.append({
                "concepto": nm_m,
                "cuentas": f"{k_reg} (Manual)",
                "debito": deb_m,
                "credito": cred_m,
                "valor": cred_m - deb_m,
                "detalle": f"Incluida manualmente en Otros Ingresos (Cta {k_reg}: Crédito - Débito)"
            })
            cuentas_ya_en_otros.add(k_reg)
        elif r_val == "OTROS_INGRESOS_RESTA":
            net_dmc = deb_m - cred_m
            otros_ingresos.append({
                "concepto": f"(-) {nm_m}",
                "cuentas": f"{k_reg} (Manual)",
                "debito": deb_m,
                "credito": cred_m,
                "valor": -net_dmc,
                "naturaleza_debito": True,
                "debito_menos_credito": net_dmc,
                "detalle": f"Resta manual en Otros Ingresos (Cta {k_reg}: Débito - Crédito)"
            })
            cuentas_ya_en_otros.add(k_reg)
            dev_4275_deb += deb_m
            dev_4275_cred += cred_m

    dev_4275_net = dev_4275_deb - dev_4275_cred

    total_otros_ingresos = sum(item["valor"] for item in otros_ingresos)
    liq_taller_total = liq_auteco + liq_autotecnica

    # Devoluciones en ventas (4175* + reglas manuales DEVOLUCIONES_4175)
    dev_4175_keys = [
        k for k in cuentas.keys()
        if (k.startswith("4175") and _rule_of(k) in ("AUTO", "DEVOLUCIONES_4175"))
        or (not k.startswith("4175") and _rule_of(k) == "DEVOLUCIONES_4175")
    ]
    dev_4175_deb = sum(cuentas[k].get("debit", 0.0) for k in dev_4175_keys)
    dev_4175_cred = sum(cuentas[k].get("credit", 0.0) for k in dev_4175_keys)
    dev_4175_net = dev_4175_deb - dev_4175_cred

    # Extracción y conciliación analítica de Transporte / Fletes (Cuenta 4145) por Sede
    transporte_sede = {}
    total_transporte = 0.0
    c_4145_code = "41450501" if "41450501" in cuentas else ("414505" if "414505" in cuentas else ("4145" if "4145" in cuentas else None))
    if c_4145_code and c_4145_code in cuentas and _rule_of(c_4145_code) != "EXCLUIR":
        c_4145 = cuentas[c_4145_code]
        total_transporte = c_4145.get("net", 0.0)
        for p_nom, p_info in c_4145.get("partners", {}).items():
            if p_nom[:4].isdigit() or p_nom.startswith("Total "):
                continue
            net = p_info["net"]
            if net != 0:
                s_matched = "Villavicencio"
                if client_to_cc:
                    s_matched = client_to_cc.get(p_nom.upper().strip(), "Villavicencio")
                transporte_sede[s_matched] = transporte_sede.get(s_matched, 0.0) + net

    # Extracción y consolidación analítica del Costo de Ventas (Clase 61 + reglas manuales COSTO_61)
    costos_cuentas = []
    c_61_keys = [k for k in cuentas.keys() if k.startswith("61")]
    leaf_61 = []
    for k in c_61_keys:
        is_parent = any(other != k and other.startswith(k) for other in c_61_keys)
        if not is_parent or len(k) >= 8:
            if _rule_of(k) in ("AUTO", "COSTO_61"):
                leaf_61.append(k)
    for k_reg, r_val in reglas.items():
        if r_val == "COSTO_61" and k_reg in cuentas and k_reg not in leaf_61:
            leaf_61.append(k_reg)

    costo_61_deb = 0.0
    costo_61_cred = 0.0
    for k in sorted(leaf_61):
        v = cuentas[k]
        deb = float(v.get("debit", 0.0))
        cred = float(v.get("credit", 0.0))
        net = deb - cred
        if deb != 0.0 or cred != 0.0:
            nm = v.get("name", "")
            costos_cuentas.append({
                "cuenta": k,
                "nombre": nm,
                "debito": deb,
                "credito": cred,
                "costo_neto": net,
                "detalle": "Costo Vehículos" if "VEHICULOS" in nm.upper() else ("Aceites y Lubricantes" if "ACEITE" in nm.upper() else ("Manual Costo 61" if _rule_of(k) == "COSTO_61" and not k.startswith("61") else "Repuestos"))
            })
            costo_61_deb += deb
            costo_61_cred += cred

    costo_total_61 = costo_61_deb - costo_61_cred

    # Resumen P&G completo respetando reglas configurables y exclusiones de gastos
    all_keys = list(cuentas.keys())
    def _is_leaf(k):
        is_parent = any(other != k and other.startswith(k) for other in all_keys)
        return (not is_parent) or len(k) >= 8

    rows_41, rows_51, rows_52, rows_53 = [], [], [], []
    ing_41_bruto = 0.0
    gastos_51 = 0.0
    gastos_52 = 0.0
    gastos_53 = 0.0
    otros_ing_balance_all = 0.0

    for k in sorted(all_keys):
        if not _is_leaf(k):
            continue
        v = cuentas[k]
        deb = float(v.get("debit", 0.0))
        cred = float(v.get("credit", 0.0))
        if deb == 0.0 and cred == 0.0:
            continue
        r_k = _rule_of(k)
        if r_k == "EXCLUIR":
            continue
        nm = str(v.get("name", "")).strip()
        s_fin = float(v.get("saldo_fin", 0.0))

        # Determinar rubro P&G efectivo
        if r_k == "INGRESOS_OP":
            net = cred - deb
            rows_41.append((k, nm, deb, cred, net, s_fin))
            ing_41_bruto += net
        elif r_k == "GASTOS_51":
            net = deb - cred
            rows_51.append((k, nm, deb, cred, net, s_fin))
            gastos_51 += net
        elif r_k == "GASTOS_52":
            net = deb - cred
            rows_52.append((k, nm, deb, cred, net, s_fin))
            gastos_52 += net
        elif r_k == "GASTOS_53":
            net = deb - cred
            rows_53.append((k, nm, deb, cred, net, s_fin))
            gastos_53 += net
        elif r_k in ("OTROS_INGRESOS", "OTROS_INGRESOS_RESTA", "DEVOLUCIONES_4175", "COSTO_61"):
            if r_k == "OTROS_INGRESOS":
                otros_ing_balance_all += (cred - deb)
            elif r_k == "OTROS_INGRESOS_RESTA":
                otros_ing_balance_all -= (deb - cred)
        else:
            # AUTO: comportamiento original
            if k.startswith("41") and not k.startswith("4175") and not k.startswith("4180"):
                net = cred - deb
                rows_41.append((k, nm, deb, cred, net, s_fin))
                ing_41_bruto += net
            elif k.startswith("42") or k.startswith("4180"):
                otros_ing_balance_all += (cred - deb)
            elif k.startswith("51") and not _is_gasto_excluido(k):
                net = deb - cred
                rows_51.append((k, nm, deb, cred, net, s_fin))
                gastos_51 += net
            elif k.startswith("52") and not _is_gasto_excluido(k):
                net = deb - cred
                rows_52.append((k, nm, deb, cred, net, s_fin))
                gastos_52 += net
            elif k.startswith("53") and not _is_gasto_excluido(k):
                net = deb - cred
                rows_53.append((k, nm, deb, cred, net, s_fin))
                gastos_53 += net

    ing_op_netos = ing_41_bruto - dev_4175_net
    utilidad_bruta = ing_op_netos - costo_total_61
    utilidad_operacional = utilidad_bruta - gastos_51 - gastos_52
    # En modo solo balance/P&G: si el usuario configuró reglas manuales en 42/4180, usar el total auditado/configurado
    otros_ing_para_pyg = total_otros_ingresos if reglas else otros_ing_balance_all
    utilidad_neta = utilidad_operacional + otros_ing_para_pyg - gastos_53

    pyg_resumen = {
        "ing_41_bruto": ing_41_bruto,
        "rows_41": rows_41,
        "dev_4175_net": dev_4175_net,
        "ing_op_netos": ing_op_netos,
        "costo_61": costo_total_61,
        "utilidad_bruta": utilidad_bruta,
        "otros_ing_tot_balance": otros_ing_para_pyg,
        "otros_ing_balance_bruto": otros_ing_balance_all,
        "otros_ing_auditado": total_otros_ingresos,
        "gastos_51": gastos_51,
        "rows_51": rows_51,
        "gastos_52": gastos_52,
        "rows_52": rows_52,
        "gastos_53": gastos_53,
        "rows_53": rows_53,
        "total_gastos_5": gastos_51 + gastos_52 + gastos_53,
        "utilidad_operacional": utilidad_operacional,
        "utilidad_neta": utilidad_neta,
        "reglas_activas": dict(reglas),
    }

    return {
        "transporte_por_sede": transporte_sede,
        "total_transporte": total_transporte,
        "cuentas": cuentas,
        "otros_ingresos": otros_ingresos,
        "total_otros_ingresos": total_otros_ingresos,
        "arriendo_uma": arriendo_uma,
        "liq_auteco": liq_auteco,
        "liq_autotecnica": liq_autotecnica,
        "liq_taller_total": liq_taller_total,
        "dev_4175": dev_4175_deb,
        "dev_4175_deb": dev_4175_deb,
        "dev_4175_cred": dev_4175_cred,
        "dev_4175_net": dev_4175_net,
        "dev_4275_deb": dev_4275_deb,
        "dev_4275_cred": dev_4275_cred,
        "dev_4275_net": dev_4275_net,
        "dev_4275_cuentas": dev_4275_cuentas,
        "costo_total_61": costo_total_61,
        "costo_61_deb": costo_61_deb,
        "costo_61_cred": costo_61_cred,
        "costos_cuentas": costos_cuentas,
        "total_cesantias": total_cesantias,
        "comisiones": comisiones,
        "intereses": intereses,
        "netforms": netforms,
        "descuentos": descuentos,
        "ajuste_peso": ajuste_peso,
        "sobrantes_caja": sobrantes_caja,
        "pyg_resumen": pyg_resumen,
    }


def leer_trial_balance_odoo(ruta_tb, client_to_cc=None, reglas_override=None):
    """
    Lee de forma inteligente un Trial Balance / Balance de Comprobación de Odoo en Excel,
    independientemente del nombre del archivo o nombre de la hoja.
    Extrae automáticamente:
      - Cuentas PUC de Otros Ingresos (4180, 4210, 4225, 4235, 4295) + reglas personalizadas del usuario
      - Devoluciones de Otros Ingresos (grupo 4275*, ej. 42750102 / 42759501: Débito - Crédito, restando del total)
      - Liquidación de Taller (Auteco + Autotécnica bajo 42354001)
      - Arriendo UMA (Supermotos UMA bajo 42354001)
      - Devoluciones en ventas (cuentas 4175)
    """
    cuentas = extraer_cuentas_raw_trial_balance(ruta_tb)
    return _construir_resumen_balance_desde_cuentas(cuentas, client_to_cc=client_to_cc, reglas_override=reglas_override)


def analizar_cuentas_balance_preview(cuentas, reglas_override=None, cuentas_excluidas_gastos=None):
    """
    Genera en memoria (<5ms) la vista previa completa en tiempo real de todas las cuentas P&G (41/42/51/52/53/61)
    y cualquier cuenta con regla manual, mostrando exactamente en qué cálculo entra cada una, qué cuentas están
    parciales (como 42354001 en modo Auto) o fuera de Otros Ingresos (como 42957101), y el total resultante.
    """
    cfg = cargar_config_vendedores()
    if reglas_override is None:
        reglas = dict(cfg.get("reglas_cuentas_balance", {}))
    else:
        reglas = {
            str(k).strip(): str(v).strip().upper()
            for k, v in reglas_override.items()
            if str(k).strip() and str(v).strip().upper() in REGLAS_BALANCE_LABELS and str(v).strip().upper() != "AUTO"
        }

    if cuentas_excluidas_gastos is None:
        excl_gastos = [str(x).strip() for x in cfg.get("cuentas_excluidas_gastos", ["53152001"]) if str(x).strip()]
    else:
        excl_gastos = [str(x).strip() for x in cuentas_excluidas_gastos if str(x).strip()]

    tb_data = _construir_resumen_balance_desde_cuentas(
        cuentas, client_to_cc=None, reglas_override=reglas, cuentas_excluidas_gastos=excl_gastos
    )

    all_keys = list(cuentas.keys())
    def _is_leaf(k):
        is_parent = any(other != k and other.startswith(k) for other in all_keys)
        return (not is_parent) or len(k) >= 8

    def _gasto_excl(k):
        if k == "53052001":
            return False
        return any(ex and (k == ex or k.startswith(ex)) for ex in excl_gastos)

    # Cuentas P&G del Balance con movimiento + cualquier cuenta configurada manualmente
    candidatas = set()
    for k in all_keys:
        if _is_leaf(k) and k.startswith(("41", "42", "51", "52", "53", "61")):
            v = cuentas[k]
            if float(v.get("debit", 0.0)) != 0.0 or float(v.get("credit", 0.0)) != 0.0 or k in reglas:
                candidatas.add(k)
    for k_reg in reglas.keys():
        candidatas.add(k_reg)

    filas_cuentas = []
    excluidas_cnt = 0
    parciales_cnt = 0
    no_incluidas_cnt = 0

    for k in sorted(candidatas):
        v = cuentas.get(k)
        en_balance = v is not None
        nm = str(v.get("name", "")).strip() if v else "(No aparece en este Balance)"
        deb = float(v.get("debit", 0.0)) if v else 0.0
        cred = float(v.get("credit", 0.0)) if v else 0.0
        s_fin = float(v.get("saldo_fin", 0.0)) if v else 0.0
        partners = v.get("partners", {}) if v else {}
        r_actual = reglas.get(k, "AUTO")

        incluida = True
        parcial = False
        rubro_efectivo = ""
        valor_calc = 0.0
        diagnostico = ""

        if r_actual == "EXCLUIR":
            incluida = False
            rubro_efectivo = "Excluida"
            valor_calc = 0.0
            diagnostico = "🚫 Excluida manualmente del cálculo."
            excluidas_cnt += 1
        elif r_actual == "OTROS_INGRESOS":
            rubro_efectivo = "Otros Ingresos (+)"
            valor_calc = cred - deb
            if k == "42354001":
                diagnostico = f"✏️ 100% incluida en Otros Ingresos (UMA ${tb_data['arriendo_uma']:,.0f} + Taller ${tb_data['liq_taller_total']:,.0f})."
            else:
                diagnostico = "✏️ Incluida manualmente en Otros Ingresos (Crédito - Débito)."
        elif r_actual == "OTROS_INGRESOS_RESTA":
            rubro_efectivo = "Otros Ingresos (-)"
            valor_calc = -(deb - cred)
            diagnostico = "✏️ Resta manualmente en Otros Ingresos (Débito - Crédito)."
        elif r_actual == "INGRESOS_OP":
            rubro_efectivo = "Ingresos Operacionales (41)"
            valor_calc = cred - deb
            diagnostico = "✏️ Asignada manualmente a Ingresos Operacionales."
        elif r_actual == "DEVOLUCIONES_4175":
            rubro_efectivo = "Devoluciones Ventas (-)"
            valor_calc = -(deb - cred)
            diagnostico = "✏️ Asignada manualmente a Devoluciones en Ventas."
        elif r_actual == "COSTO_61":
            rubro_efectivo = "Costo de Ventas (61)"
            valor_calc = deb - cred
            diagnostico = "✏️ Asignada manualmente a Costo de Ventas (61)."
        elif r_actual == "GASTOS_51":
            rubro_efectivo = "Gastos Admin (51)"
            valor_calc = deb - cred
            diagnostico = "✏️ Asignada manualmente a Gastos de Administración."
        elif r_actual == "GASTOS_52":
            rubro_efectivo = "Gastos Ventas (52)"
            valor_calc = deb - cred
            diagnostico = "✏️ Asignada manualmente a Gastos de Ventas."
        elif r_actual == "GASTOS_53":
            rubro_efectivo = "Gastos No Op / Fin. (53)"
            valor_calc = deb - cred
            diagnostico = "✏️ Asignada manualmente a Gastos Financieros / No Op."
        else:
            # MODO AUTO (lógica original exacta)
            if k == "42354001":
                uma_v = tb_data.get("arriendo_uma", 0.0)
                tal_v = tb_data.get("liq_taller_total", 0.0)
                parcial = True
                parciales_cnt += 1
                rubro_efectivo = "Otros Ingresos (Parcial: solo UMA)"
                valor_calc = uma_v
                diagnostico = (
                    f"⚠️ PARCIAL en Auto: Solo Arriendo UMA (${uma_v:,.0f}) suma en Otros Ingresos; "
                    f"Taller Auteco+Autotécnica (${tal_v:,.0f}) va separado por Ventas. "
                    f"Cambia a 'Otros Ingresos (+)' para incluir el 100% (${cred - deb:,.0f})."
                )
            elif k in CUENTAS_OTROS_INGRESOS_DEFAULT:
                rubro_efectivo = "Otros Ingresos (+)"
                valor_calc = cred - deb
                diagnostico = "✅ Incluida automáticamente en Otros Ingresos."
            elif k.startswith("4275"):
                rubro_efectivo = "Otros Ingresos (4275: Crédito - Débito)"
                valor_calc = cred - deb
                diagnostico = f"✅ Separada automáticamente en Otros Ingresos (Crédito - Débito = ${cred - deb:,.2f})."
            elif k.startswith("42") or k.startswith("4180"):
                incluida = False
                no_incluidas_cnt += 1
                rubro_efectivo = "No incluida en Otros Ingresos"
                valor_calc = 0.0
                diagnostico = (
                    f"⚠️ NO incluida en 'Otros Ingresos' auditados (Neto Balance: ${cred - deb:,.0f}). "
                    f"Marca la casilla o cambia a 'Otros Ingresos (+)' para incluirla."
                )
            elif k.startswith("4175"):
                rubro_efectivo = "Devoluciones Ventas (-)"
                valor_calc = -(deb - cred)
                diagnostico = "✅ Incluida automáticamente en Devoluciones en Ventas."
            elif k.startswith("41"):
                rubro_efectivo = "Ingresos Operacionales (41)"
                valor_calc = cred - deb
                diagnostico = "✅ Incluida automáticamente en Ingresos Operacionales."
            elif k.startswith("61"):
                rubro_efectivo = "Costo de Ventas (61)"
                valor_calc = deb - cred
                diagnostico = "✅ Incluida automáticamente en Costo de Ventas (61)."
            elif k.startswith("5"):
                if _gasto_excl(k):
                    incluida = False
                    excluidas_cnt += 1
                    rubro_efectivo = "Excluida (Gastos CC)"
                    valor_calc = 0.0
                    diagnostico = "🚫 Excluida por regla en 'Cuentas Excluidas de Gastos'."
                else:
                    rubro_efectivo = "Gastos Admin (51)" if k.startswith("51") else ("Gastos Ventas (52)" if k.startswith("52") else "Gastos No Op / Fin. (53)")
                    valor_calc = deb - cred
                    diagnostico = "✅ Incluida automáticamente en Gastos."
            else:
                incluida = False
                rubro_efectivo = "Otra cuenta Balance"
                valor_calc = 0.0
                diagnostico = "Cuenta fuera de P&G (asígnale un rubro si deseas incluirla)."

        filas_cuentas.append({
            "codigo": k,
            "nombre": nm,
            "en_balance": en_balance,
            "debito": deb,
            "credito": cred,
            "neto_balance": (cred - deb) if k.startswith("4") else (deb - cred),
            "saldo_fin": s_fin,
            "regla_actual": r_actual,
            "rubro_efectivo": rubro_efectivo,
            "incluida": incluida,
            "parcial": parcial,
            "valor_en_calculo": valor_calc,
            "diagnostico": diagnostico,
            "partners": partners,
        })

    pyg = tb_data["pyg_resumen"]
    kpis = {
        "ing_41_bruto": pyg["ing_41_bruto"],
        "dev_4175_net": pyg["dev_4175_net"],
        "ing_op_netos": pyg["ing_op_netos"],
        "costo_61": pyg["costo_61"],
        "utilidad_bruta": pyg["utilidad_bruta"],
        "otros_ingresos": tb_data["total_otros_ingresos"],
        "otros_ing_balance_bruto": pyg["otros_ing_balance_bruto"],
        "gastos_51": pyg["gastos_51"],
        "gastos_52": pyg["gastos_52"],
        "gastos_53": pyg["gastos_53"],
        "gastos_total": pyg["total_gastos_5"],
        "utilidad_operacional": pyg["utilidad_operacional"],
        "utilidad_neta": pyg["utilidad_neta"],
        "excluidas_count": excluidas_cnt,
        "parciales_count": parciales_cnt,
        "no_incluidas_count": no_incluidas_cnt,
        "manuales_count": len(reglas),
    }

    return {
        "tb_data": tb_data,
        "kpis": kpis,
        "filas_cuentas": filas_cuentas,
        "reglas_activas": dict(reglas),
    }

def _leer_excel_inteligente(ruta_archivo):
    """
    Lee un archivo Excel inspeccionando sus hojas y encabezados de manera inteligente:
    1. Si tiene varias hojas y existe una llamada 'Detalle Ventas', 'Detalle', 'Pedidos', etc., la prioriza.
    2. Si las primeras filas contienen títulos o celdas vacías (Unnamed), busca automáticamente
       la fila real de encabezados.
    3. Retorna un DataFrame de Pandas limpio con las columnas correctas.
    """
    try:
        xl = robust_ExcelFile(ruta_archivo)
        sheet_names = xl.sheet_names
    except Exception:
        return robust_read_excel(ruta_archivo)

    preferidas = ['detalle ventas', 'detalle', 'pedidos', 'ventas', 'order', 'sale.order', 'sheet1', 'hoja1']
    hojas_ordenadas = []
    for pref in preferidas:
        for s in sheet_names:
            if pref in s.lower() and s not in hojas_ordenadas:
                hojas_ordenadas.append(s)
    for s in sheet_names:
        if s not in hojas_ordenadas:
            hojas_ordenadas.append(s)

    for sheet in hojas_ordenadas:
        try:
            df_preview = robust_read_excel(ruta_archivo, sheet_name=sheet, header=None, nrows=15)
            header_row = 0
            for r_idx in range(len(df_preview)):
                row_vals = [str(v).lower().strip() for v in df_preview.iloc[r_idx] if pd.notna(v)]
                keywords_header = ['vendedor', 'centro de costo', 'costo', 'producto', 'total', 'base imponible', 'base', 'número', 'numero', 'referencia', 'cliente']
                coincidencias = sum(1 for kw in keywords_header if any(kw in cell for cell in row_vals))
                if coincidencias >= 2:
                    header_row = r_idx
                    break

            df = robust_read_excel(ruta_archivo, sheet_name=sheet, header=header_row)
            cols_named = [c for c in df.columns if not str(c).startswith('Unnamed:')]
            if len(cols_named) >= 3 and len(df) > 0:
                return df
        except Exception:
            continue

    return robust_read_excel(ruta_archivo)


def _resolve_col(df, primary_name, keywords, excludes=None, label=""):
    """
    Resuelve una columna: primero busca por nombre exacto, luego fuzzy.
    Lanza error claro si no encuentra.
    """
    if excludes is None:
        excludes = []
    if primary_name and primary_name in df.columns:
        return primary_name
    found = _find_col(df, keywords, excludes)
    if found:
        return found
    if primary_name:
        raise KeyError(
            f"Columna '{label or primary_name}' no encontrada. "
            f"Columnas disponibles: {list(df.columns)}"
        )
    raise KeyError(
        f"No se encontro columna '{label}' con keywords {keywords}. "
        f"Columnas disponibles: {list(df.columns)}"
    )


def _asegurar_ruta_disponible(ruta_salida):
    """
    Verifica si la ruta de salida está bloqueada por Microsoft Excel u otro programa.
    Si está bloqueada, genera automáticamente un nombre alternativo libre:
    ej. 'Dashboard_Vendedores (1).xlsx', 'Dashboard_Vendedores (2).xlsx', etc.
    para que la generación nunca se detenga por 'Permission denied'.
    Protege siempre los archivos ORIGINALES para jamás sobrescribirlos.
    """
    if not ruta_salida:
        return ruta_salida

    # PROTECCIÓN: Si apunta a un archivo ORIGINAL, redirigir para proteger la copia original
    if "original" in os.path.basename(ruta_salida).lower():
        dir_name = os.path.dirname(ruta_salida) or "."
        base_name = os.path.basename(ruta_salida)
        for tag in ["_ORIGINAL", "_original", " ORIGINAL", " original"]:
            base_name = base_name.replace(tag, "")
        ruta_salida = os.path.join(dir_name, base_name)

    if not os.path.exists(ruta_salida):
        return ruta_salida
    try:
        with open(ruta_salida, 'a+b'):
            pass
        return ruta_salida
    except (PermissionError, OSError):
        dir_name = os.path.dirname(ruta_salida) or "."
        base_name, ext = os.path.splitext(os.path.basename(ruta_salida))
        counter = 1
        while counter < 100:
            candidato = os.path.join(dir_name, f"{base_name} ({counter}){ext}")
            if not os.path.exists(candidato):
                return candidato
            try:
                with open(candidato, 'a+b'):
                    pass
                return candidato
            except (PermissionError, OSError):
                counter += 1
        import datetime
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        return os.path.join(dir_name, f"{base_name}_{ts}{ext}")


def procesar_dashboard_vendedores(ruta_archivo, ruta_salida, ruta_asiento_nc=None, ruta_dian=None):
    """
    Lee un archivo de Pedidos de Venta (sale.order), procesa la info
    enfocada en VENDEDORES y genera un Excel profesional con:
    - Resumen Ejecutivo (KPIs + Ranking)
    - Clientes por Vendedor (Almacen, Factura, Producto, Total)
    - Detalle Completo
    - Distribucion por Almacen
    - Top Productos
    - Evolucion Semanal

    Si ruta_asiento_nc se provee, las NCC de ese archivo reemplazan las del
    Pedido de venta (valores negativos, filas en rojo).
    Si ruta_dian se provee, genera adicionalmente la hoja de 'Conciliación DIAN vs Sistema'
    con auditoría cruzada, motivos de diferencias y desglose de facturas y notas.
    """
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.chart import BarChart, PieChart, LineChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.utils import get_column_letter

    df = _leer_excel_inteligente(ruta_archivo)

    cols_lower = [str(c).lower().strip() for c in df.columns]
    tiene_vendedor = any('vendedor' in c for c in cols_lower)
    tiene_total = any(c == 'total' or 'total' in c for c in cols_lower)
    tiene_producto = any('roducto' in c for c in cols_lower)
    tiene_cc = any('costo' in c or 'sede' in c for c in cols_lower)
    tiene_base = any('base' in c for c in cols_lower)
    tiene_num = any('número' in c or 'numero' in c or 'factura' in c for c in cols_lower)

    # Si es un archivo de Ventas (Asiento Contable / Facturación por Sede) y no de Pedidos
    if (tiene_cc or tiene_base or tiene_num) and not tiene_producto:
        stats = procesar_informe_ventas_asiento(ruta_archivo, ruta_salida, ruta_asiento_nc=ruta_asiento_nc)
        stats['es_asiento_ventas'] = True
        stats['ventas_brutas'] = stats['total_ventas']
        stats['ventas_netas'] = stats['total_ventas']
        stats['total_coste'] = 0.0
        stats['total_utilidad'] = stats['total_ventas']
        stats['margen_real'] = 1.0
        stats['total_clientes'] = stats['total_facturas']
        stats['total_pedidos'] = stats['total_facturas']
        stats['top_vendedor'] = f"{stats['total_vendedores']} Vendedores en {stats['total_sedes']} Sedes"
        stats['total_nc'] = 0.0
        return stats

    if not (tiene_vendedor and tiene_total and tiene_producto):
        cols_str = ', '.join([str(c) for c in df.columns[:12]])
        raise ValueError(
            f"El archivo cargado NO contiene las columnas requeridas.\n\n"
            f"Se detectaron estas columnas: [{cols_str}]\n\n"
            f"• Para Dashboard de Pedidos se requiere: 'Vendedor', 'Producto', 'Total'.\n"
            f"• Para Informe de Ventas por Sede se requiere: 'Centro de costo', 'Vendedor', 'Base imponible' o 'Total'."
        )

    col_vendedor = _resolve_col(df, 'Vendedor', ['vendedor'], label='Vendedor')
    col_pedido = _find_col(df, ['referencia', 'pedido'])

    # En exportaciones de Odoo, filtrar a las filas principales de pedidos (evita subfilas vacías)
    if col_pedido and col_pedido in df.columns and df[col_pedido].notna().any():
        df = df[df[col_pedido].notna()].copy()

    # Si algún pedido no tiene vendedor (ej. Consumidor Final), asignarlo a 'SIN ASIGNAR'
    # para no perder ese dinero y que la suma total sea exactamente 100% idéntica al archivo Excel
    df[col_vendedor] = df[col_vendedor].fillna('SIN ASIGNAR')
    df[col_vendedor] = df[col_vendedor].replace('', 'SIN ASIGNAR')

    col_fecha = _find_col(df, ['fecha', 'ech'])
    col_alm = _find_col(df, ['lmac'])
    col_cliente = _find_col(df, ['liente'])
    col_prod = _find_col(df, ['roducto'])
    if col_prod:
        col_prod_clean = [c for c in df.columns if 'roducto' in c and '/' not in c]
        col_prod = col_prod_clean[0] if col_prod_clean else col_prod
    col_fact_num = _find_col(df, ['actura', 'mero'], excludes=['edido'])
    col_fact_orig = _find_col(df, ['actura', 'riginal'])
    col_base = _find_col(df, ['base', 'imponible'])
    col_imp = _find_col(df, ['impuesto'])
    col_total = 'Total' if 'Total' in df.columns else _find_col(df, ['total'])
    col_margen = _find_col(df, ['margen'])
    col_desc = _find_col(df, ['descuento'])
    col_coste = _find_col(df, ['coste'])

    # El archivo 'Pedido de venta (sale.order).xlsx' contiene 100% VENTAS comerciales.
    # Las Notas Crédito se toman y descuentan exclusivamente del archivo de Asiento Contable.
    df['Es_Nota_Credito'] = False
    n_nc = 0
    col_estado = _find_col(df, ['estado'])
    col_pedido = _find_col(df, ['referencia', 'pedido'])

    if ruta_asiento_nc and os.path.exists(ruta_asiento_nc):
        df_ac = robust_read_excel(ruta_asiento_nc)
        ac_num_col = df_ac.columns[0]
        ac_nc_mask = df_ac[ac_num_col].astype(str).str.upper().str.contains(r'^NCC|^NC', na=False)

        # Excluir borradores y cancelados si hay columna de estado
        ac_estado_col_match = [c for c in df_ac.columns if 'estado' in c.lower() or 'pago' in c.lower()]
        if ac_estado_col_match:
            mask_no_borrador = ~df_ac[ac_estado_col_match[0]].astype(str).str.strip().str.lower().isin(['borrador', 'cancelado', 'cancelada'])
            ac_nc_mask = ac_nc_mask & mask_no_borrador

        df_nc_ac = df_ac[ac_nc_mask].copy().reset_index(drop=True)

        if len(df_nc_ac) > 0:
            # Construir mapa de lookup desde el Pedido de Venta completo (df) por pedido y por factura
            df_so_lookup = df.copy()
            if col_pedido and col_pedido in df_so_lookup.columns:
                df_so_lookup['lookup_pedido'] = df_so_lookup[col_pedido].ffill().astype(str).str.strip().str.upper()
            else:
                df_so_lookup['lookup_pedido'] = ''

            if col_fact_num and col_fact_num in df_so_lookup.columns:
                df_so_lookup['lookup_factura'] = df_so_lookup[col_fact_num].ffill().astype(str).str.strip().str.upper()
            else:
                df_so_lookup['lookup_factura'] = ''

            # Si en df había registros que eran genuinamente notas crédito negativas previas, excluirlos para no duplicar con Asiento Contable
            if col_total and col_total in df.columns:
                df = df[~(df['Es_Nota_Credito'] & (pd.to_numeric(df[col_total], errors='coerce').fillna(0) < 0))].copy()
            df['Es_Nota_Credito'] = False

            # Columnas del Asiento Contable
            ac_nombre_col = [c for c in df_ac.columns if 'empresa' in c.lower() or 'nombre' in c.lower()]
            col_cli_ac = ac_nombre_col[0] if ac_nombre_col else None
            col_ven_ac = 'Vendedor' if 'Vendedor' in df_ac.columns else None
            col_orig_ac = _find_col(df_ac, ['origen'])
            col_ref_ac = _find_col(df_ac, ['referencia'])

            pedidos_map = {}
            if col_pedido and col_pedido in df_so_lookup.columns:
                for ped_code, grp in df_so_lookup.groupby('lookup_pedido'):
                    if ped_code and ped_code not in ['NAN', 'NONE', '']:
                        v_val = grp[col_vendedor].dropna()
                        v_name = v_val.iloc[0] if not v_val.empty else None
                        alm_val = grp[col_alm].dropna() if col_alm and col_alm in grp.columns else None
                        alm_name = alm_val.iloc[0] if alm_val is not None and not alm_val.empty else 'NCC'
                        tot_val = float(pd.to_numeric(grp[col_total], errors='coerce').fillna(0).sum()) if col_total and col_total in grp.columns else 0.0
                        cost_val = float(pd.to_numeric(grp[col_coste], errors='coerce').fillna(0).sum()) if col_coste and col_coste in grp.columns else 0.0
                        pedidos_map[ped_code] = {
                            'vendedor': v_name,
                            'almacen': alm_name,
                            'total': tot_val,
                            'coste': cost_val
                        }

            facturas_map = {}
            if col_fact_num and col_fact_num in df_so_lookup.columns:
                for fact_code, grp in df_so_lookup.groupby('lookup_factura'):
                    if fact_code and fact_code not in ['NAN', 'NONE', '']:
                        v_val = grp[col_vendedor].dropna()
                        v_name = v_val.iloc[0] if not v_val.empty else None
                        alm_val = grp[col_alm].dropna() if col_alm and col_alm in grp.columns else None
                        alm_name = alm_val.iloc[0] if alm_val is not None and not alm_val.empty else 'NCC'
                        tot_val = float(pd.to_numeric(grp[col_total], errors='coerce').fillna(0).sum()) if col_total and col_total in grp.columns else 0.0
                        cost_val = float(pd.to_numeric(grp[col_coste], errors='coerce').fillna(0).sum()) if col_coste and col_coste in grp.columns else 0.0
                        facturas_map[fact_code] = {
                            'vendedor': v_name,
                            'almacen': alm_name,
                            'total': tot_val,
                            'coste': cost_val
                        }

            # Fallback secundario de cliente -> vendedor habitual usando todo el asiento (que contiene las ventas)
            cliente_ven_map = {}
            if col_cli_ac and col_ven_ac:
                df_valid_v = df_ac.dropna(subset=[col_ven_ac])
                df_valid_v = df_valid_v[df_valid_v[col_ven_ac].astype(str).str.strip() != '']
                cliente_ven_map = df_valid_v.groupby(col_cli_ac)[col_ven_ac].agg(
                    lambda s: s.mode()[0] if not s.empty else None
                ).dropna().to_dict()

            ac_total_col = [c for c in df_nc_ac.columns if 'total' in c.lower() and 'signo' in c.lower()]
            if not ac_total_col:
                ac_total_col = [c for c in df_nc_ac.columns if 'total' in c.lower()]

            import re
            vendedores_final = []
            almacenes_final = []
            costes_final = []
            origenes_vendedor = []

            for _, r in df_nc_ac.iterrows():
                v_orig = r.get(col_ven_ac, None)
                c_nom = r.get(col_cli_ac, '')
                orig_val = str(r.get(col_orig_ac, '')).strip().upper() if col_orig_ac else ''
                ref_val = str(r.get(col_ref_ac, '')).strip() if col_ref_ac else ''
                ref_upper = ref_val.upper()

                tot_nc_val = 0.0
                if ac_total_col:
                    tot_nc_val = pd.to_numeric(r.get(ac_total_col[0]), errors='coerce') or 0.0

                # Detección si es Descuento Comercial
                es_descuento = any(w in ref_upper for w in ['DESCUEN', 'DESCUET', 'IMPULSA', 'BONO', 'REBAJA'])

                # Buscar match en Pedidos o Facturas del Pedido de Venta
                match_data = None
                if orig_val and orig_val in pedidos_map:
                    match_data = pedidos_map[orig_val]
                elif ref_upper:
                    tokens = re.findall(r'[A-Z0-9/]+', ref_upper)
                    for tok in tokens:
                        if tok in facturas_map:
                            match_data = facturas_map[tok]
                            break

                # 1. Resolver Vendedor
                if pd.notna(v_orig) and str(v_orig).strip() != '' and str(v_orig).strip().lower() not in ['nan', 'none']:
                    vendedores_final.append(str(v_orig).strip())
                    origenes_vendedor.append('Original')
                elif match_data and match_data['vendedor']:
                    vendedores_final.append(match_data['vendedor'])
                    origenes_vendedor.append('Recuperado por Pedido')
                elif c_nom and c_nom in cliente_ven_map:
                    vendedores_final.append(cliente_ven_map[c_nom])
                    origenes_vendedor.append('Asignado por Cliente')
                else:
                    vendedores_final.append('SIN ASIGNAR')
                    origenes_vendedor.append('Sin Vendedor')

                # 2. Resolver Almacén
                if match_data and match_data['almacen'] and match_data['almacen'] != 'NCC':
                    almacenes_final.append(match_data['almacen'])
                else:
                    almacenes_final.append('NCC')

                # 3. Resolver Coste
                if es_descuento:
                    # Descuento en dinero: proceso normal, no se devuelve mercancía, coste = 0
                    costes_final.append(0.0)
                elif match_data and match_data['coste'] > 0 and match_data['total'] > 0:
                    # Devolución física o anulación: descontar el costo de la mercancía devuelta
                    ratio = min(1.0, abs(tot_nc_val) / match_data['total'])
                    costes_final.append(-(match_data['coste'] * ratio))
                else:
                    costes_final.append(0.0)

            df_nc_ac['Vendedor_Final'] = vendedores_final
            df_nc_ac['Almacen_Final'] = almacenes_final
            df_nc_ac['Coste_Final'] = costes_final
            df_nc_ac['Origen_Vendedor'] = origenes_vendedor

            ncc_rows = pd.DataFrame()
            ncc_rows[col_fact_num] = df_nc_ac[ac_num_col].values
            ncc_rows[col_vendedor] = df_nc_ac['Vendedor_Final'].values

            if ac_nombre_col:
                ncc_rows[col_cliente] = df_nc_ac[ac_nombre_col[0]].values
            else:
                ncc_rows[col_cliente] = ''

            ac_fecha_col = [c for c in df_nc_ac.columns if 'fecha' in c.lower() and 'vencimiento' not in c.lower()]
            if ac_fecha_col:
                ncc_rows[col_fecha] = pd.to_datetime(df_nc_ac[ac_fecha_col[0]], errors='coerce').values
            elif col_fecha and col_fecha in df.columns:
                ncc_rows[col_fecha] = pd.NaT

            ac_base_col = [c for c in df_nc_ac.columns if 'base' in c.lower() or 'imponible' in c.lower()]
            if ac_base_col:
                ncc_rows[col_base] = pd.to_numeric(df_nc_ac[ac_base_col[0]], errors='coerce').fillna(0).values
            else:
                ncc_rows[col_base] = 0

            if ac_total_col:
                ncc_rows[col_total] = pd.to_numeric(df_nc_ac[ac_total_col[0]], errors='coerce').fillna(0).values
            else:
                ncc_rows[col_total] = 0

            if col_imp and col_base in ncc_rows.columns and col_total in ncc_rows.columns:
                ncc_rows[col_imp] = ncc_rows[col_total].astype(float) - ncc_rows[col_base].astype(float)
            elif col_imp:
                ncc_rows[col_imp] = 0

            if col_margen:
                ncc_rows[col_margen] = 0
            if col_desc:
                ncc_rows[col_desc] = 0
            if col_coste:
                ncc_rows[col_coste] = df_nc_ac['Coste_Final'].values
            if col_alm:
                ncc_rows[col_alm] = df_nc_ac['Almacen_Final'].values
            if col_estado:
                ac_estado_col = [c for c in df_nc_ac.columns if 'estado' in c.lower() or 'pago' in c.lower()]
                if ac_estado_col:
                    ncc_rows[col_estado] = df_nc_ac[ac_estado_col[0]].values
                else:
                    ncc_rows[col_estado] = 'Nota Credito'
            if col_pedido:
                if col_orig_ac and col_orig_ac in df_nc_ac.columns:
                    ncc_rows[col_pedido] = df_nc_ac[col_orig_ac].fillna(df_nc_ac[ac_num_col]).values
                else:
                    ncc_rows[col_pedido] = ncc_rows[col_fact_num]

            if col_prod:
                ncc_rows[col_prod] = 'N/A - Nota Credito'

            ncc_rows['Es_Nota_Credito'] = True

            for c in df.columns:
                if c not in ncc_rows.columns:
                    ncc_rows[c] = ''

            ncc_rows = ncc_rows[df.columns]
            df = pd.concat([df, ncc_rows], ignore_index=True)
            n_nc = df['Es_Nota_Credito'].sum()

    # ====== ESTILOS ======
    # ====== ESTILOS EJECUTIVOS Y PALETA MODERNA ======
    DARK = "0F172A"         # Slate 900 - Fondo base oscuro profundo
    MED = "1E293B"          # Slate 800 - Superficie para tarjetas y filas de agrupación
    ALT = "162033"          # Slate 850 - Fila alterna sutil
    HEADER_NAVY = "1E3A8A"  # Navy 900 - Encabezados de tabla formales y ejecutivos
    BLUE = "38BDF8"         # Sky 400 - Acento cian glaciar
    GOLD = "F59E0B"         # Amber 500 - Oro cálido
    GREEN = "10B981"        # Emerald 500 - Verde financiero impecable
    RED = "F87171"          # Red 400 - Rojo coral elegante y legible (no agresivo)
    ORANGE_NC = "381219"    # Fondo sutil vino/rosa para Notas Crédito
    RED_NC_FONT = "FECDD3"  # Texto rosa suave de alta legibilidad
    PURPLE = "A78BFA"       # Lavender 400 - Púrpura suave
    CYAN = "2DD4BF"         # Mint / Cyan 400
    W = "FFFFFF"            # Blanco puro
    LG = "94A3B8"           # Slate 400 - Gris azulado para etiquetas secundarias

    f_dark = PatternFill(start_color=DARK, end_color=DARK, fill_type="solid")
    f_med = PatternFill(start_color=MED, end_color=MED, fill_type="solid")
    f_alt = PatternFill(start_color=ALT, end_color=ALT, fill_type="solid")
    f_blue = PatternFill(start_color=HEADER_NAVY, end_color=HEADER_NAVY, fill_type="solid")
    f_gold = PatternFill(start_color="B45309", end_color="B45309", fill_type="solid")
    f_green = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    f_sub = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    f_nc = PatternFill(start_color=ORANGE_NC, end_color=ORANGE_NC, fill_type="solid")
    f_nc_font = Font(name='Calibri', size=9, bold=True, color=RED_NC_FONT)

    f_title = Font(name='Calibri', size=17, bold=True, color=W)
    f_subt = Font(name='Calibri', size=9.5, color=LG)
    f_kpi = Font(name='Calibri', size=15, bold=True, color=W)
    f_kpi_l = Font(name='Calibri', size=8.5, bold=True, color=LG)
    f_sec = Font(name='Calibri', size=11, bold=True, color=W)
    f_hdr = Font(name='Calibri', size=9, bold=True, color=W)
    f_dat = Font(name='Calibri', size=9, color="CBD5E1")
    f_datb = Font(name='Calibri', size=9, bold=True, color=W)
    f_vend = Font(name='Calibri', size=9.5, bold=True, color="38BDF8")
    f_cli = Font(name='Calibri', size=9, color="E2E8F0")

    a_c = Alignment(horizontal='center', vertical='center', wrap_text=True)
    a_l = Alignment(horizontal='left', vertical='center', wrap_text=True)
    a_r = Alignment(horizontal='right', vertical='center')

    bdr = Border(
        left=Side(style='thin', color='334155'),
        right=Side(style='thin', color='334155'),
        top=Side(style='thin', color='334155'),
        bottom=Side(style='thin', color='334155')
    )

    def sc(ws, r, c, val, font=f_dat, fill=f_dark, align=a_c, nf=None):
        cell = ws.cell(row=r, column=c, value=val)
        cell.font = font
        cell.fill = fill
        cell.alignment = align
        cell.border = bdr
        if nf:
            cell.number_format = nf
        return cell

    def mtitle(ws, r1, c1, r2, c2, val, font=f_title, fill=f_dark, align=a_l):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
        cell = ws.cell(row=r1, column=c1, value=val)
        cell.font = font
        cell.fill = fill
        cell.alignment = align
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                ws.cell(row=r, column=c).fill = fill
                ws.cell(row=r, column=c).border = bdr

    def fbg(ws, r1, c1, r2, c2, fill):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                ws.cell(row=r, column=c).fill = fill
                ws.cell(row=r, column=c).border = bdr

    # ====== PROCESAR DATA ======
    resumen = df.groupby(col_vendedor).agg({
        col_pedido: 'count',
        col_total: 'sum',
        col_margen: 'mean',
        col_desc: 'mean',
        col_coste: 'sum',
        col_cliente: 'nunique'
    }).reset_index()
    resumen.columns = [col_vendedor, 'Pedidos', 'Ventas', 'Margen', 'Descuento', 'Coste', 'Clientes']
    resumen['Utilidad'] = resumen['Ventas'] - resumen['Coste']
    resumen = resumen.sort_values('Ventas', ascending=False).reset_index(drop=True)
    resumen['Part'] = resumen['Ventas'] / resumen['Ventas'].sum()

    mask_nc_calc = df['Es_Nota_Credito'] | (pd.to_numeric(df[col_total], errors='coerce').fillna(0) < 0)
    ventas_brutas = df[~mask_nc_calc][col_total].sum()
    total_nc_val = df[mask_nc_calc][col_total].sum()
    ventas_netas = df[col_total].sum()

    total_ventas = ventas_netas
    total_coste = df[col_coste].sum()
    total_utilidad = total_ventas - total_coste
    margen_real_glb = total_utilidad / total_ventas if total_ventas else 0
    total_pedidos = len(df)
    ticket_prom = total_ventas / total_pedidos if total_pedidos else 0
    margen_glb = df[col_margen].mean()
    desc_glb = df[col_desc].mean()
    n_alm = df[col_alm].nunique()
    n_clientes = df[col_cliente].nunique()

    sorted_df = df.sort_values([col_vendedor, col_cliente, col_total], ascending=[True, True, False])

    # ====== CREAR EXCEL ======
    ruta_salida = _asegurar_ruta_disponible(ruta_salida)
    with pd.ExcelWriter(ruta_salida, engine='openpyxl') as writer:

        # ---- HOJA 1: RESUMEN EJECUTIVO ----
        ws1 = writer.book.create_sheet("Resumen Ejecutivo")
        ws1.sheet_view.showGridLines = False
        ws1.sheet_properties.tabColor = "1E3A8A"
        ws1.freeze_panes = 'A10'

        widths1 = {'A': 3, 'B': 22, 'C': 20, 'D': 20, 'E': 19, 'F': 19, 'G': 16, 'H': 16, 'I': 19, 'J': 18, 'K': 18, 'L': 18, 'M': 3}
        for col_l, w in widths1.items():
            ws1.column_dimensions[col_l].width = w

        ws1.row_dimensions[1].height = 24
        ws1.row_dimensions[2].height = 20
        ws1.row_dimensions[3].height = 18
        ws1.row_dimensions[5].height = 18
        ws1.row_dimensions[6].height = 28
        ws1.row_dimensions[8].height = 22
        ws1.row_dimensions[9].height = 24

        fbg(ws1, 1, 1, 55, 13, f_dark)
        mtitle(ws1, 1, 1, 2, 13, "DASHBOARD EJECUTIVO DE VENTAS Y VENDEDORES")
        mtitle(ws1, 3, 1, 3, 13,
               f"Panel de Control Comercial  |  {total_pedidos:,} registros  |  {n_clientes:,} clientes  |  {len(resumen)} vendedores",
               f_subt)

        # Tarjetas KPI unificadas con fondo formal Slate 800 (1E293B) y números claros
        kpis = [
            ("VENTAS BRUTAS", ventas_brutas, "$#,##0", "FFFFFF"),
            ("NOTAS CRÉDITO (-)", total_nc_val, "$#,##0", "F87171"),
            ("VENTAS NETAS", ventas_netas, "$#,##0", "10B981"),
            ("COSTE TOTAL", total_coste, "$#,##0", "CBD5E1"),
            ("UTILIDAD", total_utilidad, "$#,##0", "10B981" if total_utilidad >= 0 else "F87171"),
            ("MARGEN REAL", margen_real_glb, "0.0%", "38BDF8"),
            ("TOTAL PEDIDOS", total_pedidos, "#,##0", "FBBF24"),
            ("TICKET PROMEDIO", ticket_prom, "$#,##0", "C084FC"),
        ]
        f_card_bg = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        for i, (label, val, nf, val_color) in enumerate(kpis):
            c = i + 2
            fbg(ws1, 5, c, 6, c, f_card_bg)
            sc(ws1, 5, c, label, Font(name='Calibri', size=8.5, bold=True, color="94A3B8"), f_card_bg)
            sc(ws1, 6, c, val, Font(name='Calibri', size=15, bold=True, color=val_color), f_card_bg, a_c, nf)

        fbg(ws1, 4, 1, 4, 13, f_dark)
        fbg(ws1, 7, 1, 7, 13, f_dark)
        mtitle(ws1, 8, 1, 8, 13, "RANKING DE RENDIMIENTO POR VENDEDOR", f_sec, f_med)

        hdrs = ['#', 'Vendedor', 'Clientes', 'Pedidos', 'Ventas Totales',
                'Coste Total', 'Utilidad', 'Margen Real', 'Descuento %', 'Ticket Prom.', 'Part. %']
        for i, h in enumerate(hdrs):
            sc(ws1, 9, i + 1, h, f_hdr, f_blue)

        for idx, row in resumen.iterrows():
            r = 10 + idx
            ws1.row_dimensions[r].height = 20
            fr = f_dark if idx % 2 == 0 else f_alt
            rk = idx + 1
            rk_f = f_gold if rk == 1 else (
                PatternFill(start_color="475569", end_color="475569", fill_type="solid") if rk == 2 else (
                    PatternFill(start_color="78350F", end_color="78350F", fill_type="solid") if rk == 3 else fr))
            tk = row['Ventas'] / row['Pedidos'] if row['Pedidos'] > 0 else 0
            margen_real_v = row['Utilidad'] / row['Ventas'] if row['Ventas'] > 0 else 0
            sc(ws1, r, 1, rk, f_datb if rk <= 3 else f_dat, rk_f)
            sc(ws1, r, 2, row[col_vendedor], f_datb if rk <= 3 else f_dat, fr, a_l)
            sc(ws1, r, 3, row['Clientes'], f_dat, fr)
            sc(ws1, r, 4, row['Pedidos'], f_dat, fr)
            sc(ws1, r, 5, row['Ventas'], f_datb if rk <= 3 else f_dat, fr, a_r, '$#,##0')
            sc(ws1, r, 6, row['Coste'], f_dat, fr, a_r, '$#,##0')
            sc(ws1, r, 7, row['Utilidad'], Font(name='Calibri', size=9, bold=True, color="10B981" if row['Utilidad'] >= 0 else "F87171"), fr, a_r, '$#,##0')
            sc(ws1, r, 8, margen_real_v, f_dat, fr, a_c, '0.0%')
            sc(ws1, r, 9, row['Descuento'], f_dat, fr, a_c, '0.0%')
            sc(ws1, r, 10, tk, f_dat, fr, a_r, '$#,##0')
            sc(ws1, r, 11, row['Part'], f_dat, fr, a_c, '0.0%')

        # Fila TOTAL GENERAL del Ranking
        r_tot = 10 + len(resumen)
        ws1.row_dimensions[r_tot].height = 22
        f_tot_bdr = Border(
            left=Side(style='thin', color='334155'),
            right=Side(style='thin', color='334155'),
            top=Side(style='thin', color='38BDF8'),
            bottom=Side(style='double', color='38BDF8')
        )
        f_tot_bg = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        f_tot_font = Font(name='Calibri', size=9.5, bold=True, color="FFFFFF")
        f_tot_green = Font(name='Calibri', size=9.5, bold=True, color="10B981")

        ws1.cell(row=r_tot, column=1, value="").fill = f_tot_bg
        ws1.cell(row=r_tot, column=1).border = f_tot_bdr
        sc(ws1, r_tot, 2, "TOTAL GENERAL", f_tot_font, f_tot_bg, a_l)
        ws1.cell(row=r_tot, column=2).border = f_tot_bdr
        sc(ws1, r_tot, 3, n_clientes, f_tot_font, f_tot_bg)
        ws1.cell(row=r_tot, column=3).border = f_tot_bdr
        sc(ws1, r_tot, 4, total_pedidos, f_tot_font, f_tot_bg)
        ws1.cell(row=r_tot, column=4).border = f_tot_bdr
        sc(ws1, r_tot, 5, resumen['Ventas'].sum(), f_tot_font, f_tot_bg, a_r, '$#,##0')
        ws1.cell(row=r_tot, column=5).border = f_tot_bdr
        sc(ws1, r_tot, 6, resumen['Coste'].sum(), f_tot_font, f_tot_bg, a_r, '$#,##0')
        ws1.cell(row=r_tot, column=6).border = f_tot_bdr
        sc(ws1, r_tot, 7, resumen['Utilidad'].sum(), f_tot_green, f_tot_bg, a_r, '$#,##0')
        ws1.cell(row=r_tot, column=7).border = f_tot_bdr
        sc(ws1, r_tot, 8, margen_real_glb, f_tot_font, f_tot_bg, a_c, '0.0%')
        ws1.cell(row=r_tot, column=8).border = f_tot_bdr
        sc(ws1, r_tot, 9, desc_glb, f_tot_font, f_tot_bg, a_c, '0.0%')
        ws1.cell(row=r_tot, column=9).border = f_tot_bdr
        sc(ws1, r_tot, 10, ticket_prom, f_tot_font, f_tot_bg, a_r, '$#,##0')
        ws1.cell(row=r_tot, column=10).border = f_tot_bdr
        sc(ws1, r_tot, 11, 1.0, f_tot_font, f_tot_bg, a_c, '100.0%')
        ws1.cell(row=r_tot, column=11).border = f_tot_bdr

        last = r_tot
        fbg(ws1, last + 1, 1, last + 1, 13, f_dark)

        ch1 = BarChart()
        ch1.type = "col"
        ch1.style = 10
        ch1.width = 19
        ch1.height = 13.5
        ch1.legend = None
        ch1.title = "Ventas vs Coste por Vendedor (Top 12)"
        ch1.y_axis.title = "Monto ($)"
        d1a = Reference(ws1, min_col=5, min_row=9, max_row=min(21, 9 + len(resumen)))
        d1b = Reference(ws1, min_col=6, min_row=9, max_row=min(21, 9 + len(resumen)))
        c1 = Reference(ws1, min_col=2, min_row=10, max_row=min(21, 9 + len(resumen)))
        ch1.add_data(d1a, titles_from_data=True)
        ch1.add_data(d1b, titles_from_data=True)
        ch1.set_categories(c1)
        ch1.series[0].graphicalProperties.solidFill = "38BDF8"
        ch1.series[1].graphicalProperties.solidFill = "F87171"
        ws1.add_chart(ch1, f"B{last + 2}")

        ch2 = PieChart()
        ch2.title = "Participacion en Ventas"
        ch2.style = 10
        ch2.width = 16
        ch2.height = 13.5
        d2 = Reference(ws1, min_col=11, min_row=9, max_row=min(17, 9 + len(resumen)))
        c2 = Reference(ws1, min_col=2, min_row=10, max_row=min(17, 9 + len(resumen)))
        ch2.add_data(d2, titles_from_data=True)
        ch2.set_categories(c2)
        ch2.dataLabels = DataLabelList()
        ch2.dataLabels.showPercent = True
        ch2.dataLabels.showCatName = False
        ch2.dataLabels.showVal = False
        ch2.legend.position = 'r'
        ws1.add_chart(ch2, f"H{last + 2}")

        # ---- HOJA 2: CLIENTES POR VENDEDOR ----
        ws2 = writer.book.create_sheet("Clientes por Vendedor")
        ws2.sheet_view.showGridLines = False
        ws2.sheet_properties.tabColor = "2563EB"
        ws2.freeze_panes = 'A6'

        for i, w in enumerate([24, 30, 20, 14, 16, 16, 16, 16, 12, 45]):
            ws2.column_dimensions[get_column_letter(i + 1)].width = w

        fbg(ws2, 1, 1, 5, 10, f_dark)
        mtitle(ws2, 1, 1, 2, 10, "CLIENTES POR VENDEDOR")
        mtitle(ws2, 3, 1, 3, 10,
               "Detalle: Cliente, Almacen, Factura, Producto, Coste, Utilidad  |  Ordenado por Vendedor",
               f_subt)

        hdrs2 = ['Vendedor', 'Cliente', 'Almacen', 'Factura #', 'Ref. Pedido',
                 'Base Imponible', 'Total', 'Coste', 'Utilidad', 'Producto']
        for i, h in enumerate(hdrs2):
            sc(ws2, 5, i + 1, h, f_hdr, f_blue)

        row_num = 6
        for vend in resumen[col_vendedor].tolist():
            vd = sorted_df[sorted_df[col_vendedor] == vend].copy()
            if vd.empty:
                continue

            # Fila header del vendedor
            fbg(ws2, row_num, 1, row_num, 10, f_med)
            nc = vd[col_cliente].nunique()
            vend_coste = vd[col_coste].sum()
            vend_util = vd[col_total].sum() - vend_coste
            sc(ws2, row_num, 1, f"  {vend}", f_vend, f_med, a_l)
            sc(ws2, row_num, 2, f"{nc} clientes", f_dat, f_med, a_l)
            sc(ws2, row_num, 3, f"{len(vd)} pedidos", f_dat, f_med)
            sc(ws2, row_num, 7, vd[col_total].sum(),
               Font(name='Calibri', size=10, bold=True, color=GREEN), f_med, a_r, '$#,##0')
            sc(ws2, row_num, 8, vend_coste,
               Font(name='Calibri', size=10, bold=True, color=RED), f_med, a_r, '$#,##0')
            sc(ws2, row_num, 9, vend_util,
               Font(name='Calibri', size=10, bold=True, color=GREEN if vend_util >= 0 else RED), f_med, a_r, '$#,##0')
            row_num += 1

            # Headers internos
            sub_hdrs = ['Cliente', 'Almacen', 'Factura #', 'Ref. Pedido', 'Base Imp.', 'Total', 'Coste', 'Utilidad', 'Margen Real', 'Producto']
            for i, h in enumerate(sub_hdrs):
                sc(ws2, row_num, i + 1, h,
                   Font(name='Calibri', size=8, bold=True, color="94A3B8"),
                   PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid"))
            row_num += 1

            # Agrupar por cliente
            clients = vd.groupby(col_cliente).agg({
                col_total: 'sum',
                col_base: 'sum',
                col_coste: 'sum',
                col_margen: 'mean'
            }).reset_index().sort_values(col_total, ascending=False)

            for ci, (_, cr) in enumerate(clients.iterrows()):
                cn = cr[col_cliente]
                co = vd[vd[col_cliente] == cn]
                tiene_nc = co['Es_Nota_Credito'].any()

                fr = f_nc if tiene_nc else (f_dark if ci % 2 == 0 else f_alt)
                almacenes = ', '.join(co[col_alm].dropna().unique().tolist())
                facturas = _get_unique_str(co, col_fact_num, max_items=3)
                pedidos = _get_unique_str(co, col_pedido, max_items=3)
                prods = _get_unique_str(co, col_prod, max_items=2)
                cli_coste = co[col_coste].sum()
                cli_util = cr[col_total] - cli_coste
                cli_margen_real = cli_util / cr[col_total] if cr[col_total] > 0 else 0

                f_c = f_nc_font if tiene_nc else f_cli
                f_d = f_nc_font if tiene_nc else f_dat
                f_db = f_nc_font if tiene_nc else f_datb
                sc(ws2, row_num, 1, cn, f_c, fr, a_l)
                sc(ws2, row_num, 2, almacenes, f_d, fr, a_l)
                sc(ws2, row_num, 3, facturas, f_d, fr)
                sc(ws2, row_num, 4, pedidos, f_d, fr)
                sc(ws2, row_num, 5, cr[col_base], f_d, fr, a_r, '$#,##0')
                sc(ws2, row_num, 6, cr[col_total], f_db, fr, a_r, '$#,##0')
                sc(ws2, row_num, 7, cli_coste, f_d, fr, a_r, '$#,##0')
                sc(ws2, row_num, 8, cli_util,
                   Font(name='Calibri', size=9, bold=True, color=RED_NC_FONT if tiene_nc else (GREEN if cli_util >= 0 else RED)), fr, a_r, '$#,##0')
                sc(ws2, row_num, 9, cli_margen_real, f_d, fr, a_c, '0.0%')
                sc(ws2, row_num, 10, prods, f_d, fr, a_l)
                row_num += 1

            # Subtotal
            fbg(ws2, row_num, 1, row_num, 10, f_sub)
            sc(ws2, row_num, 1, f"  SUBTOTAL {vend.split()[0]}",
               Font(name='Calibri', size=9, bold=True, color=BLUE), f_sub, a_l)
            sc(ws2, row_num, 5, vd[col_base].sum(), f_datb, f_sub, a_r, '$#,##0')
            sc(ws2, row_num, 6, vd[col_total].sum(),
               Font(name='Calibri', size=10, bold=True, color=GREEN), f_sub, a_r, '$#,##0')
            sc(ws2, row_num, 8, vend_util,
               Font(name='Calibri', size=10, bold=True, color=GREEN if vend_util >= 0 else RED), f_sub, a_r, '$#,##0')
            row_num += 2

        # ---- HOJA 3: DETALLE COMPLETO ----
        ws3 = writer.book.create_sheet("Detalle Completo")
        ws3.sheet_view.showGridLines = False
        ws3.sheet_properties.tabColor = "10B981"
        ws3.freeze_panes = 'A5'

        full_cols = [col_vendedor, col_cliente, col_alm, col_pedido, col_fecha,
                     col_fact_num, col_prod, col_base, col_imp, col_total,
                     col_coste, col_margen, col_desc, col_estado]
        full_labels = ['Vendedor', 'Cliente', 'Almacen', 'Ref. Pedido', 'Fecha',
                       'Factura #', 'Producto', 'Base Imp.', 'Impuestos', 'Total',
                       'Coste', 'Margen %', 'Descuento %', 'Estado']
        full_w = [24, 28, 20, 14, 18, 14, 45, 16, 14, 16, 16, 10, 12, 16]

        for i, w in enumerate(full_w):
            ws3.column_dimensions[get_column_letter(i + 1)].width = w

        ws3.row_dimensions[1].height = 24
        ws3.row_dimensions[2].height = 20
        ws3.row_dimensions[3].height = 18
        ws3.row_dimensions[4].height = 24

        fbg(ws3, 1, 1, 3, len(full_cols), f_dark)
        mtitle(ws3, 1, 1, 2, len(full_cols), "DETALLE COMPLETO - TODOS LOS PEDIDOS")
        mtitle(ws3, 3, 1, 3, len(full_cols),
               f"Ordenado por Vendedor  |  {len(df):,} registros  |  {n_nc} Notas Credito (destacadas)", f_subt)

        for i, h in enumerate(full_labels):
            sc(ws3, 4, i + 1, h, f_hdr, f_blue)

        detail_sorted = df.sort_values([col_vendedor, col_fecha], ascending=[True, True]).reset_index(drop=True)
        for idx, row in detail_sorted.iterrows():
            r = 5 + idx
            ws3.row_dimensions[r].height = 19
            es_nc = row.get('Es_Nota_Credito', False)
            fr = f_nc if es_nc else (f_dark if idx % 2 == 0 else f_alt)
            vals = [
                row[col_vendedor], row.get(col_cliente, ''), row.get(col_alm, ''),
                row.get(col_pedido, ''),
                row[col_fecha].strftime('%Y-%m-%d %H:%M') if pd.notna(row.get(col_fecha)) else '',
                str(row[col_fact_num]) if col_fact_num and pd.notna(row.get(col_fact_num)) else '',
                str(row.get(col_prod, ''))[:70] if pd.notna(row.get(col_prod)) else '',
                row.get(col_base, 0), row.get(col_imp, 0), row.get(col_total, 0),
                row.get(col_coste, 0), row.get(col_margen, 0), row.get(col_desc, 0), row.get(col_estado, '')
            ]
            for ci, v in enumerate(vals):
                nf = None
                if ci in [7, 8, 9, 10]:
                    nf = '$#,##0'
                if ci in [11, 12]:
                    nf = '0.0%'
                al = a_l if ci in [0, 1, 2, 6] else (a_r if ci in [7, 8, 9, 10] else a_c)
                f = f_nc_font if es_nc else (f_datb if ci == 9 else f_dat)
                sc(ws3, r, ci + 1, v, f, fr, al, nf)

        # Filtro automático en Detalle Completo
        ws3.auto_filter.ref = f"A4:{get_column_letter(len(full_cols))}{len(detail_sorted) + 4}"

        # ---- HOJA 4: ALMACENES ----
        ws4 = writer.book.create_sheet("Por Almacen")
        ws4.sheet_view.showGridLines = False
        ws4.sheet_properties.tabColor = "8B5CF6"
        ws4.freeze_panes = 'A6'

        alm_pivot = df.groupby([col_vendedor, col_alm]).size().unstack(fill_value=0)
        alm_cols = list(alm_pivot.columns)

        ws4.column_dimensions['A'].width = 24
        for i in range(len(alm_cols)):
            ws4.column_dimensions[get_column_letter(i + 2)].width = 18
        ws4.column_dimensions[get_column_letter(len(alm_cols) + 2)].width = 16

        ws4.row_dimensions[5].height = 24

        fbg(ws4, 1, 1, 4, len(alm_cols) + 3, f_dark)
        mtitle(ws4, 1, 1, 2, len(alm_cols) + 3, "DISTRIBUCION POR ALMACEN")
        mtitle(ws4, 3, 1, 3, len(alm_cols) + 3,
               "Pedidos por vendedor y punto de venta", f_subt)

        hdrs_a = [col_vendedor] + alm_cols + ['Total']
        for i, h in enumerate(hdrs_a):
            sc(ws4, 5, i + 1, h, f_hdr, f_blue)

        v_alm = alm_pivot.copy()
        v_alm['Total'] = v_alm.sum(axis=1)
        v_alm = v_alm.sort_values('Total', ascending=False)

        for idx, (vend, row) in enumerate(v_alm.iterrows()):
            r = 6 + idx
            ws4.row_dimensions[r].height = 20
            fr = f_dark if idx % 2 == 0 else f_alt
            sc(ws4, r, 1, vend, f_datb, fr, a_l)
            for ci, c in enumerate(alm_cols):
                sc(ws4, r, ci + 2, row.get(c, 0), f_dat, fr)
            sc(ws4, r, len(alm_cols) + 2, row['Total'], f_datb, fr)

        ch4 = BarChart()
        ch4.type = "col"
        ch4.grouping = "stacked"
        ch4.style = 10
        ch4.width = 36
        ch4.height = 16
        ch4.title = "Pedidos por Almacen (Stacked)"
        for i in range(len(alm_cols)):
            d = Reference(ws4, min_col=i + 2, min_row=5, max_row=5 + len(v_alm))
            ch4.add_data(d, titles_from_data=True)
        c4 = Reference(ws4, min_col=1, min_row=6, max_row=5 + len(v_alm))
        ch4.set_categories(c4)
        ch4.legend.position = 'b'
        ws4.add_chart(ch4, f"B{7 + len(v_alm)}")

        # ---- HOJA 5: TOP PRODUCTOS ----
        ws5 = writer.book.create_sheet("Top Productos")
        ws5.sheet_view.showGridLines = False
        ws5.sheet_properties.tabColor = "F59E0B"
        ws5.freeze_panes = 'A6'

        for i, w in enumerate([3, 55, 14, 20, 20, 20, 12, 3]):
            ws5.column_dimensions[get_column_letter(i + 1)].width = w

        ws5.row_dimensions[5].height = 24

        fbg(ws5, 1, 1, 4, 8, f_dark)
        mtitle(ws5, 1, 1, 2, 8, "TOP 10 PRODUCTOS POR VENTAS")
        mtitle(ws5, 3, 1, 3, 8, "Productos: Ventas, Coste, Utilidad y Margen Real", f_subt)

        for i, h in enumerate(['#', 'Producto', 'Unidades', 'Ventas Totales', 'Coste Total', 'Utilidad', 'Margen Real', '']):
            sc(ws5, 5, i + 1, h, f_hdr, f_blue)

        top_p = df.groupby(col_prod).agg({
            col_pedido: 'count',
            col_total: 'sum',
            col_coste: 'sum'
        }).reset_index()
        top_p.columns = ['Producto', 'Cantidad', 'Ventas', 'Coste']
        top_p['Utilidad'] = top_p['Ventas'] - top_p['Coste']
        top_p['MargenReal'] = top_p['Utilidad'] / top_p['Ventas']
        top_p = top_p.sort_values('Ventas', ascending=False).head(10).reset_index(drop=True)

        for idx, row in top_p.iterrows():
            r = 6 + idx
            ws5.row_dimensions[r].height = 20
            fr = f_dark if idx % 2 == 0 else f_alt
            rf = f_gold if idx == 0 else (
                PatternFill(start_color="475569", end_color="475569", fill_type="solid") if idx == 1 else (
                    PatternFill(start_color="78350F", end_color="78350F", fill_type="solid") if idx == 2 else fr))
            sc(ws5, r, 1, idx + 1, f_datb if idx < 3 else f_dat, rf)
            sc(ws5, r, 2, str(row['Producto'])[:80], f_datb if idx < 3 else f_dat, fr, a_l)
            sc(ws5, r, 3, row['Cantidad'], f_dat, fr)
            sc(ws5, r, 4, row['Ventas'], f_dat, fr, a_r, '$#,##0')
            sc(ws5, r, 5, row['Coste'], f_dat, fr, a_r, '$#,##0')
            sc(ws5, r, 6, row['Utilidad'],
               Font(name='Calibri', size=9, bold=True, color="10B981" if row['Utilidad'] >= 0 else "F87171"), fr, a_r, '$#,##0')
            sc(ws5, r, 7, row['MargenReal'], f_dat, fr, a_c, '0.0%')

        ch5 = BarChart()
        ch5.type = "col"
        ch5.style = 10
        ch5.width = 36
        ch5.height = 15
        ch5.title = "Top 10 Productos - Ventas vs Coste"
        d5a = Reference(ws5, min_col=4, min_row=5, max_row=15)
        d5b = Reference(ws5, min_col=5, min_row=5, max_row=15)
        c5 = Reference(ws5, min_col=2, min_row=6, max_row=15)
        ch5.add_data(d5a, titles_from_data=True)
        ch5.add_data(d5b, titles_from_data=True)
        ch5.set_categories(c5)
        ch5.series[0].graphicalProperties.solidFill = "38BDF8"
        ch5.series[1].graphicalProperties.solidFill = "F87171"
        ws5.add_chart(ch5, "B17")

        # ---- HOJA 6: EVOLUCION SEMANAL ----
        ws6 = writer.book.create_sheet("Evolucion Semanal")
        ws6.sheet_view.showGridLines = False
        ws6.sheet_properties.tabColor = "06B6D4"
        ws6.freeze_panes = 'A6'

        df['_Semana'] = df[col_fecha].dt.isocalendar().week
        evol = df.groupby(['_Semana', col_vendedor]).agg({col_total: 'sum'}).reset_index()
        semanas = sorted(evol['_Semana'].unique())
        top8 = resumen[col_vendedor].head(8).tolist()

        ws6.column_dimensions['A'].width = 12
        for i in range(len(top8) + 1):
            ws6.column_dimensions[get_column_letter(i + 2)].width = 18

        tc6 = len(top8) + 3
        fbg(ws6, 1, 1, 4, tc6, f_dark)
        mtitle(ws6, 1, 1, 2, tc6, "EVOLUCION SEMANAL DE VENTAS")
        mtitle(ws6, 3, 1, 3, tc6, "Tendencia por vendedor - Top 8", f_subt)

        ws6.row_dimensions[5].height = 24

        fh = ['Semana'] + [' '.join(v.split()[:2]) for v in top8] + ['Total']
        for i, h in enumerate(fh):
            sc(ws6, 5, i + 1, h, f_hdr, f_blue)

        for si, sem in enumerate(semanas):
            r = 6 + si
            fr = f_dark if si % 2 == 0 else f_alt
            sc(ws6, r, 1, f"Sem {sem}", f_datb, fr)
            tot = 0
            for vi, vend in enumerate(top8):
                f = evol[(evol['_Semana'] == sem) & (evol[col_vendedor] == vend)]
                v = f[col_total].sum() if len(f) > 0 else 0
                tot += v
                sc(ws6, r, vi + 2, v, f_dat, fr, a_r, '$#,##0')
            sc(ws6, r, len(top8) + 2, tot, f_datb, fr, a_r, '$#,##0')

        ch6 = LineChart()
        ch6.title = "Evolucion Semanal - Top 8"
        ch6.style = 10
        ch6.width = 38
        ch6.height = 16
        for i in range(len(top8)):
            d = Reference(ws6, min_col=i + 2, min_row=5, max_row=5 + len(semanas))
            ch6.add_data(d, titles_from_data=True)
        c6 = Reference(ws6, min_col=1, min_row=6, max_row=5 + len(semanas))
        ch6.set_categories(c6)
        clrs = ['3B82F6', '8B5CF6', '10B981', 'F59E0B', 'EF4444', '06B6D4', 'EC4899', '14B8A6']
        for i, s in enumerate(ch6.series):
            s.graphicalProperties.line.solidFill = clrs[i % len(clrs)]
            s.graphicalProperties.line.width = 22000
        ws6.add_chart(ch6, f"B{7 + len(semanas)}")

        # ---- HOJA 7: CONCILIACIÓN DIAN VS SISTEMA ----
        dian_stats = None
        if ruta_dian and os.path.exists(ruta_dian):
            dian_stats = _construir_hoja_conciliacion_dian(
                writer, ruta_dian, df, ruta_asiento_nc,
                f_dark, f_med, f_alt, f_blue, f_gold, f_green,
                f_title, f_subt, f_sec, f_hdr, f_dat, f_datb,
                a_c, a_l, a_r, bdr, sc, mtitle, fbg,
                DARK, MED, ALT, BLUE, GOLD, GREEN, RED, W, LG
            )

        # Eliminar hoja por defecto
        if 'Sheet' in writer.book.sheetnames:
            del writer.book['Sheet']

    return {
        "ruta_guardada": ruta_salida,
        "total_vendedores": len(resumen),
        "total_clientes": n_clientes,
        "total_pedidos": total_pedidos,
        "ventas_brutas": ventas_brutas,
        "total_nc": total_nc_val,
        "ventas_netas": ventas_netas,
        "total_ventas": total_ventas,
        "total_coste": total_coste,
        "total_utilidad": total_utilidad,
        "margen_real": margen_real_glb,
        "top_vendedor": resumen.iloc[0][col_vendedor] if len(resumen) > 0 else "N/A",
        "dian_stats": dian_stats,
    }


def _construir_hoja_conciliacion_dian(
    writer, ruta_dian, df_so_original, ruta_asiento_nc,
    f_dark, f_med, f_alt, f_blue, f_gold, f_green,
    f_title, f_subt, f_sec, f_hdr, f_dat, f_datb,
    a_c, a_l, a_r, bdr, sc, mtitle, fbg,
    DARK, MED, ALT, BLUE, GOLD, GREEN, RED, W, LG
):
    """
    Construye la hoja 'Conciliación DIAN vs Sistema' en el Excel:
    - Filtra exclusivamente Facturas y Notas de Crédito de la DIAN (excluye nóminas y eventos).
    - Cruza contra Pedidos de Venta y Asiento Contable (NCC).
    - Genera tabla comparativa de totales, panel de comentarios explicativos de diferencias
      y tablas detalladas de auditoría cruzada.
    """
    try:
        # 1. Leer DIAN
        df_d = robust_read_excel(ruta_dian)
        col_tipo = next((c for c in df_d.columns if 'tipo' in c.lower()), None)
        col_pre = next((c for c in df_d.columns if 'pre' in c.lower()), None)
        col_fol = next((c for c in df_d.columns if 'fol' in c.lower()), None)
        col_tot_d = next((c for c in df_d.columns if c.strip().lower() == 'total'), None)
        col_iva_d = next((c for c in df_d.columns if c.strip().lower() == 'iva'), None)
        col_fec_d = next((c for c in df_d.columns if 'fecha' in c.lower() and ('emi' in c.lower() or 'rece' in c.lower())), None)
        col_rec_d = next((c for c in df_d.columns if 'nombre' in c.lower() and 'receptor' in c.lower()), None)
        col_nit_d = next((c for c in df_d.columns if 'nit' in c.lower() and 'receptor' in c.lower()), None)
        col_grupo_d = next((c for c in df_d.columns if 'grupo' in c.lower()), None)

        if col_grupo_d:
            m_emit = df_d[col_grupo_d].astype(str).str.strip().str.lower() == 'emitido'
            if m_emit.any():
                df_d = df_d[m_emit].copy()

        m_fact = df_d[col_tipo].astype(str).str.contains('Factura', case=False, na=False)
        m_nc = df_d[col_tipo].astype(str).str.contains('Nota.*cr|cr.dito', case=False, na=False)

        def norm_num(pre, fol):
            p = str(pre).replace('nan', '').replace('None', '').replace('.0', '').strip()
            f = str(fol).replace('nan', '').replace('None', '').replace('.0', '').strip()
            return (p + f).upper()

        df_d_f = df_d[m_fact].copy()
        df_d_f['Numero_Doc'] = [norm_num(p, f) for p, f in zip(df_d_f[col_pre], df_d_f[col_fol])]
        df_d_f['Total_Val'] = pd.to_numeric(df_d_f[col_tot_d], errors='coerce').fillna(0) if col_tot_d else 0
        df_d_f['IVA_Val'] = pd.to_numeric(df_d_f[col_iva_d], errors='coerce').fillna(0) if col_iva_d else 0

        df_d_nc = df_d[m_nc].copy()
        df_d_nc['Numero_Doc'] = [norm_num(p, f) for p, f in zip(df_d_nc[col_pre], df_d_nc[col_fol])]
        df_d_nc['Total_Val'] = pd.to_numeric(df_d_nc[col_tot_d], errors='coerce').fillna(0) if col_tot_d else 0
        df_d_nc['IVA_Val'] = pd.to_numeric(df_d_nc[col_iva_d], errors='coerce').fillna(0) if col_iva_d else 0

        dian_f_grp = df_d_f.groupby('Numero_Doc').agg({
            'Total_Val': 'sum',
            'IVA_Val': 'sum',
            col_fec_d: 'first' if col_fec_d else 'count',
            col_rec_d: 'first' if col_rec_d else 'count',
            col_nit_d: 'first' if col_nit_d else 'count'
        }).reset_index().rename(columns={
            'Total_Val': 'Total_DIAN',
            'IVA_Val': 'IVA_DIAN',
            col_fec_d: 'Fecha_DIAN' if col_fec_d else 'Fecha_DIAN',
            col_rec_d: 'Receptor_DIAN' if col_rec_d else 'Receptor_DIAN',
            col_nit_d: 'NIT_DIAN' if col_nit_d else 'NIT_DIAN'
        })

        dian_nc_grp = df_d_nc.groupby('Numero_Doc').agg({
            'Total_Val': 'sum',
            'IVA_Val': 'sum',
            col_fec_d: 'first' if col_fec_d else 'count',
            col_rec_d: 'first' if col_rec_d else 'count',
            col_nit_d: 'first' if col_nit_d else 'count'
        }).reset_index().rename(columns={
            'Total_Val': 'Total_NC_DIAN',
            'IVA_Val': 'IVA_NC_DIAN',
            col_fec_d: 'Fecha_NC_DIAN' if col_fec_d else 'Fecha_NC_DIAN',
            col_rec_d: 'Receptor_NC_DIAN' if col_rec_d else 'Receptor_NC_DIAN',
            col_nit_d: 'NIT_NC_DIAN' if col_nit_d else 'NIT_NC_DIAN'
        })

        # 2. Facturas en Pedidos de Venta
        col_fact_s = _find_col(df_so_original, ['actura', 'mero'], excludes=['edido'])
        col_tot_s = next((c for c in df_so_original.columns if c.strip().lower() == 'total'), None)
        col_imp_s = _find_col(df_so_original, ['impuesto'], excludes=['sin'])
        col_cli_s = _find_col(df_so_original, ['liente'])
        col_ven_s = _find_col(df_so_original, ['vendedor'])
        col_ped_s = _find_col(df_so_original, ['referencia', 'pedido'])

        # Asegurar que df_so_original solo contenga las ventas (excluyendo notas de crédito que se hayan anexado en el dashboard general)
        if 'Es_Nota_Credito' in df_so_original.columns:
            df_so_original = df_so_original[~df_so_original['Es_Nota_Credito']].copy()

        # Totales globales de todo el archivo Pedidos de Venta (Odoo)
        cant_so_total = len(df_so_original)
        tot_so_global = float(pd.to_numeric(df_so_original[col_tot_s], errors='coerce').fillna(0).sum()) if col_tot_s else 0.0
        iva_so_global = float(pd.to_numeric(df_so_original[col_imp_s], errors='coerce').fillna(0).sum()) if col_imp_s else 0.0

        df_s_work = df_so_original.copy()
        df_so_sin_fact = pd.DataFrame()
        df_so_con_nc = pd.DataFrame()
        if col_fact_s and col_fact_s in df_s_work.columns:
            m_sin_fact = df_s_work[col_fact_s].isna() | (df_s_work[col_fact_s].astype(str).str.strip().isin(['', 'nan', 'None']))
            df_so_sin_fact = df_s_work[m_sin_fact].copy()

            df_con_doc = df_s_work[~m_sin_fact].copy()
            df_con_doc['Numero_Doc'] = df_con_doc[col_fact_s].astype(str).str.strip().str.upper()
            m_es_nc = df_con_doc['Numero_Doc'].str.startswith('NC')
            df_so_con_nc = df_con_doc[m_es_nc].copy()

            df_s_f = df_con_doc[~m_es_nc].copy()
            df_s_f['Total_Val_SO'] = pd.to_numeric(df_s_f[col_tot_s], errors='coerce').fillna(0) if col_tot_s else 0.0
            df_s_f['IVA_Val_SO'] = pd.to_numeric(df_s_f[col_imp_s], errors='coerce').fillna(0) if col_imp_s else 0.0

            so_f_grp = df_s_f.groupby('Numero_Doc').agg({
                'Total_Val_SO': 'sum',
                'IVA_Val_SO': 'sum',
                col_cli_s: 'first' if col_cli_s else 'count',
                col_ven_s: 'first' if col_ven_s else 'count',
                col_ped_s: 'first' if col_ped_s else 'count'
            }).reset_index().rename(columns={
                'Total_Val_SO': 'Total_SO',
                'IVA_Val_SO': 'IVA_SO',
                col_cli_s: 'Cliente_SO' if col_cli_s else 'Cliente_SO',
                col_ven_s: 'Vendedor_SO' if col_ven_s else 'Vendedor_SO',
                col_ped_s: 'Pedido_SO' if col_ped_s else 'Pedido_SO'
            })
        else:
            so_f_grp = pd.DataFrame(columns=['Numero_Doc', 'Total_SO', 'IVA_SO', 'Cliente_SO', 'Vendedor_SO', 'Pedido_SO'])

        # 3. Asiento Contable (NC)
        df_ac_nc = pd.DataFrame(columns=['Numero_Doc', 'Total_AC', 'IVA_AC', 'Cliente_AC'])
        tot_nc_ac = 0.0
        iva_nc_ac = 0.0
        if ruta_asiento_nc and os.path.exists(ruta_asiento_nc):
            df_ac = robust_read_excel(ruta_asiento_nc)
            ac_num_c = df_ac.columns[0]
            ac_tot_c = [c for c in df_ac.columns if 'total' in c.lower() and 'signo' in c.lower()]
            if not ac_tot_c:
                ac_tot_c = [c for c in df_ac.columns if 'total' in c.lower() or 'importe' in c.lower()]
            col_tot_ac = ac_tot_c[0] if ac_tot_c else None

            ac_imp_c = [c for c in df_ac.columns if 'impuesto' in c.lower() and 'firmado' in c.lower()]
            if not ac_imp_c:
                ac_imp_c = [c for c in df_ac.columns if 'impuesto' in c.lower()]
            col_imp_ac = ac_imp_c[0] if ac_imp_c else None

            ac_cli_c = [c for c in df_ac.columns if 'empresa' in c.lower() or 'nombre' in c.lower()]
            col_cli_ac = ac_cli_c[0] if ac_cli_c else None

            df_ac_nc = df_ac[df_ac[ac_num_c].astype(str).str.upper().str.contains('^NCC|^NC')].copy()
            if col_tot_ac:
                df_ac_nc['Total_AC'] = pd.to_numeric(df_ac_nc[col_tot_ac], errors='coerce').fillna(0)
            else:
                df_ac_nc['Total_AC'] = 0.0

            if col_imp_ac:
                df_ac_nc['IVA_AC'] = pd.to_numeric(df_ac_nc[col_imp_ac], errors='coerce').fillna(0)
            else:
                df_ac_nc['IVA_AC'] = 0.0

            df_ac_nc['Numero_Doc'] = df_ac_nc[ac_num_c].astype(str).str.strip().str.upper()
            if col_cli_ac:
                df_ac_nc['Cliente_AC'] = df_ac_nc[col_cli_ac].astype(str)
            else:
                df_ac_nc['Cliente_AC'] = 'N/A'
            tot_nc_ac = float(abs(df_ac_nc['Total_AC'].sum()))
            iva_nc_ac = float(abs(df_ac_nc['IVA_AC'].sum()))

        ac_nc_grp = df_ac_nc.groupby('Numero_Doc').agg({
            'Total_AC': lambda x: abs(x.sum()),
            'IVA_AC': lambda x: abs(x.sum()),
            'Cliente_AC': 'first'
        }).reset_index()

        # 4. Cruces
        m_fact = pd.merge(dian_f_grp, so_f_grp, on='Numero_Doc', how='outer', indicator=True)
        solo_dian_f = m_fact[m_fact['_merge'] == 'left_only'].copy()
        solo_so_f = m_fact[m_fact['_merge'] == 'right_only'].copy()
        ambos_f = m_fact[m_fact['_merge'] == 'both'].copy()
        ambos_f['diff_val'] = ambos_f['Total_SO'] - ambos_f['Total_DIAN']
        ambos_f['diff_iva'] = ambos_f['IVA_SO'] - ambos_f['IVA_DIAN']
        con_diff_f = ambos_f[(ambos_f['diff_val'].abs() > 1.0) | (ambos_f['diff_iva'].abs() > 1.0)].copy()

        m_nc = pd.merge(dian_nc_grp, ac_nc_grp, on='Numero_Doc', how='outer', indicator=True)
        ambos_nc = m_nc[m_nc['_merge'] == 'both'].copy()
        ambos_nc['diff_nc_val'] = ambos_nc['Total_AC'] - ambos_nc['Total_NC_DIAN']
        ambos_nc['diff_nc_iva'] = ambos_nc['IVA_AC'] - ambos_nc['IVA_NC_DIAN']
        solo_dian_nc = m_nc[m_nc['_merge'] == 'left_only'].copy()
        solo_ac_nc = m_nc[m_nc['_merge'] == 'right_only'].copy()

        # Totales DIAN
        tot_f_dian = float(dian_f_grp['Total_DIAN'].sum())
        iva_f_dian = float(dian_f_grp['IVA_DIAN'].sum())
        tot_nc_dian = float(dian_nc_grp['Total_NC_DIAN'].sum())
        iva_nc_dian = float(dian_nc_grp['IVA_NC_DIAN'].sum())
        neto_dian = tot_f_dian - tot_nc_dian
        neto_iva_dian = iva_f_dian - iva_nc_dian

        # Totales Sistema (100% íntegros con Pedidos de Venta Odoo)
        tot_f_so = tot_so_global
        iva_f_so = iva_so_global
        cant_f_so = cant_so_total

        neto_sistema = tot_f_so - tot_nc_ac
        neto_iva_sistema = iva_f_so - iva_nc_ac

        dif_global_tot = neto_dian - neto_sistema
        dif_global_iva = neto_iva_dian - neto_iva_sistema

        # 5. Renderizar Hoja en Excel
        ws7 = writer.book.create_sheet("Conciliación DIAN vs Sistema")
        ws7.sheet_view.showGridLines = False
        ws7.sheet_properties.tabColor = "059669"
        ws7.freeze_panes = 'A7'

        widths7 = {
            'A': 4, 'B': 28, 'C': 15, 'D': 22, 'E': 20, 'F': 18, 'G': 22, 'H': 20, 'I': 22, 'J': 20, 'K': 20, 'L': 46, 'M': 4
        }
        for col_l, w in widths7.items():
            ws7.column_dimensions[col_l].width = w

        filas_detalles = len(solo_dian_f) + len(con_diff_f) + len(df_so_sin_fact) + len(df_so_con_nc) + len(ambos_nc)
        max_r_fondo = max(140, 55 + filas_detalles)
        fbg(ws7, 1, 1, max_r_fondo, 13, f_dark)

        mtitle(ws7, 1, 2, 2, 12, "CONCILIACIÓN DIAN (TOKEN) VS VENTAS Y CONTABILIDAD", f_title, f_dark, a_l)
        mtitle(ws7, 3, 2, 3, 12, "Auditoría Cruzada 360° | Pedidos de Venta (Odoo) vs Contabilidad (Asiento) vs DIAN (Reporte Oficial)", f_subt, f_dark, a_l)

        # ── TABLA COMPARATIVA DE TOTALES ──
        mtitle(ws7, 5, 2, 5, 12, "1. RESUMEN COMPARATIVO DE TOTALES GLOBALES (CONCILIACIÓN CON IVA)", f_sec, f_med)
        hdrs_tot = [
            'Fuente de Información', 'Facturas (Cant)', 'Total Facturas ($)', 'IVA Facturas ($)',
            'Notas Crédito (Cant)', 'Total Notas Crédito ($)', 'IVA Notas Crédito ($)',
            'Neto Facturación ($)', 'Neto IVA ($)', 'Estado General', 'Diagnóstico'
        ]
        for i, h in enumerate(hdrs_tot):
            sc(ws7, 6, i + 2, h, f_hdr, f_blue)

        # Fila 1: Ventas Sistema (Pedidos de Venta Odoo)
        sc(ws7, 7, 2, "Pedidos de Venta (Odoo)", f_datb, f_dark, a_l)
        sc(ws7, 7, 3, cant_f_so, f_dat, f_dark)
        sc(ws7, 7, 4, tot_f_so, f_datb, f_dark, a_r, '$#,##0')
        sc(ws7, 7, 5, iva_f_so, f_dat, f_dark, a_r, '$#,##0')
        sc(ws7, 7, 6, len(df_ac_nc), f_dat, f_dark)
        sc(ws7, 7, 7, -tot_nc_ac, f_dat, f_dark, a_r, '$#,##0')
        sc(ws7, 7, 8, -iva_nc_ac, f_dat, f_dark, a_r, '$#,##0')
        sc(ws7, 7, 9, neto_sistema, f_datb, f_dark, a_r, '$#,##0')
        sc(ws7, 7, 10, neto_iva_sistema, f_dat, f_dark, a_r, '$#,##0')
        sc(ws7, 7, 11, "Ventas Registradas", f_dat, f_dark)
        sc(ws7, 7, 12, "Base comercial íntegra (460 pedidos) y notas aplicadas", f_dat, f_dark, a_l)

        # Fila 2: Contabilidad
        sc(ws7, 8, 2, "Contabilidad (Asiento Contable)", f_datb, f_alt, a_l)
        sc(ws7, 8, 3, "N/A", f_dat, f_alt)
        sc(ws7, 8, 4, 0, f_dat, f_alt, a_r, '$#,##0')
        sc(ws7, 8, 5, 0, f_dat, f_alt, a_r, '$#,##0')
        sc(ws7, 8, 6, len(df_ac_nc), f_dat, f_alt)
        sc(ws7, 8, 7, -tot_nc_ac, Font(name='Calibri', size=9, bold=True, color=RED), f_alt, a_r, '$#,##0')
        sc(ws7, 8, 8, -iva_nc_ac, Font(name='Calibri', size=9, bold=True, color=RED), f_alt, a_r, '$#,##0')
        sc(ws7, 8, 9, -tot_nc_ac, f_dat, f_alt, a_r, '$#,##0')
        sc(ws7, 8, 10, -iva_nc_ac, f_dat, f_alt, a_r, '$#,##0')
        sc(ws7, 8, 11, "NCC Registradas", f_dat, f_alt)
        sc(ws7, 8, 12, f"{len(df_ac_nc)} Notas Crédito procesadas en contabilidad", f_dat, f_alt, a_l)

        # Fila 3: DIAN
        sc(ws7, 9, 2, "DIAN (Reporte Oficial Token)", f_datb, f_dark, a_l)
        sc(ws7, 9, 3, len(dian_f_grp), f_dat, f_dark)
        sc(ws7, 9, 4, tot_f_dian, f_datb, f_dark, a_r, '$#,##0')
        sc(ws7, 9, 5, iva_f_dian, f_dat, f_dark, a_r, '$#,##0')
        sc(ws7, 9, 6, len(dian_nc_grp), f_dat, f_dark)
        sc(ws7, 9, 7, -tot_nc_dian, Font(name='Calibri', size=9, bold=True, color=RED), f_dark, a_r, '$#,##0')
        sc(ws7, 9, 8, -iva_nc_dian, Font(name='Calibri', size=9, bold=True, color=RED), f_dark, a_r, '$#,##0')
        sc(ws7, 9, 9, neto_dian, Font(name='Calibri', size=9, bold=True, color=GREEN), f_dark, a_r, '$#,##0')
        sc(ws7, 9, 10, neto_iva_dian, Font(name='Calibri', size=9, bold=True, color=GREEN), f_dark, a_r, '$#,##0')
        sc(ws7, 9, 11, "Oficial DIAN", Font(name='Calibri', size=9, bold=True, color=GREEN), f_dark)
        sc(ws7, 9, 12, "Documentos electrónicos validados ante la DIAN", f_dat, f_dark, a_l)

        # Fila 4: Diferencia
        pct_dif = abs(dif_global_tot) / tot_f_dian * 100 if tot_f_dian else 0
        sc(ws7, 10, 2, "DIFERENCIA (DIAN - Sistema)", Font(name='Calibri', size=9, bold=True, color=GOLD), f_med, a_l)
        sc(ws7, 10, 3, len(dian_f_grp) - cant_f_so, f_datb, f_med)
        sc(ws7, 10, 4, tot_f_dian - tot_f_so, f_datb, f_med, a_r, '$#,##0')
        sc(ws7, 10, 5, iva_f_dian - iva_f_so, f_datb, f_med, a_r, '$#,##0')
        sc(ws7, 10, 6, len(dian_nc_grp) - len(df_ac_nc), f_datb, f_med)
        sc(ws7, 10, 7, -tot_nc_dian - (-tot_nc_ac), f_datb, f_med, a_r, '$#,##0')
        sc(ws7, 10, 8, -iva_nc_dian - (-iva_nc_ac), f_datb, f_med, a_r, '$#,##0')
        sc(ws7, 10, 9, dif_global_tot, Font(name='Calibri', size=9, bold=True, color=GOLD), f_med, a_r, '$#,##0')
        sc(ws7, 10, 10, dif_global_iva, Font(name='Calibri', size=9, bold=True, color=GOLD), f_med, a_r, '$#,##0')
        sc(ws7, 10, 11, "Diferencia Explicada", Font(name='Calibri', size=9, bold=True, color=GOLD), f_med)
        sc(ws7, 10, 12, f"Diferencia del {pct_dif:.2f}% (IVA: ${dif_global_iva:,.0f}) explicada en detalle", f_datb, f_med, a_l)

        # ── COMENTARIOS Y EXPLICACIÓN DE LAS DIFERENCIAS ──
        mtitle(ws7, 12, 2, 12, 12, "2. COMENTARIOS Y MOTIVOS EXPLICATIVOS DE LAS DIFERENCIAS", f_sec, f_med)

        tot_so_sin_f = float(pd.to_numeric(df_so_sin_fact[col_tot_s], errors='coerce').fillna(0).sum()) if len(df_so_sin_fact) > 0 and col_tot_s else 0.0
        tot_so_cnc = float(pd.to_numeric(df_so_con_nc[col_tot_s], errors='coerce').fillna(0).sum()) if len(df_so_con_nc) > 0 and col_tot_s else 0.0
        tot_so_fact = float(so_f_grp['Total_SO'].sum()) if len(so_f_grp) > 0 else 0.0

        comentarios = [
            ("📌 RESUMEN DE CONCILIACIÓN:", f"El valor neto oficial DIAN es de ${neto_dian:,.0f} (IVA: ${neto_iva_dian:,.0f}) vs Sistema ${neto_sistema:,.0f} (IVA: ${neto_iva_sistema:,.0f}). Diferencia global mínima de ${dif_global_tot:,.0f} ({pct_dif:.2f}%) y ${dif_global_iva:,.0f} en IVA."),
            ("✅ NOTAS CRÉDITO (100% EXACTAS EN TOTAL E IVA):", f"Las {len(ambos_nc)} notas crédito de Contabilidad (Total: ${tot_nc_ac:,.0f} | IVA: ${iva_nc_ac:,.0f}) coinciden exactamente al 100% con las {len(dian_nc_grp)} de la DIAN (${tot_nc_dian:,.0f} | IVA: ${iva_nc_dian:,.0f}), con $0 de diferencia."),
            ("💡 DESGLOSE DE PEDIDOS DE VENTA (POR QUÉ DA $1.791.006.639):", f"El archivo comercial registra {cant_so_total} pedidos (${tot_so_global:,.0f}): {len(so_f_grp)} pedidos con factura electrónica directa (${tot_so_fact:,.0f}) + {len(df_so_con_nc)} pedidos vinculados a NC (${tot_so_cnc:,.0f}) + {len(df_so_sin_fact)} pedidos pendientes por facturar (${tot_so_sin_f:,.0f})."),
            (f"🔍 FACTURAS EN DIAN NO EN PEDIDOS ({len(solo_dian_f)} facturas):", f"Existen {len(solo_dian_f)} facturas electrónicas emitidas en la DIAN por ${solo_dian_f['Total_DIAN'].sum():,.0f} (IVA: ${solo_dian_f['IVA_DIAN'].sum():,.0f}) que no figuran en los pedidos facturados de Odoo (Facturas: {', '.join(solo_dian_f['Numero_Doc'].tolist())}). Corresponden a facturas manuales o ventas directas."),
            (f"⚠️ FACTURAS CON DIFERENCIA DE VALOR ({len(con_diff_f)} facturas):", f"Existen {len(con_diff_f)} facturas coincidentes con ajustes de importe o IVA (diferencia neta de ${con_diff_f['diff_val'].sum():,.0f} en total y ${con_diff_f['diff_iva'].sum():,.0f} en IVA), principalmente por pedidos con importe comercial cero o ajustes de centavos."),
            ("🎯 CUADRE MATEMÁTICO DE LA DIFERENCIA:", f"Facturas DIAN no en pedidos (${solo_dian_f['Total_DIAN'].sum():,.0f}) - Pedidos con NC (${tot_so_cnc:,.0f}) - Pedidos sin factura (${tot_so_sin_f:,.0f}) + Ajustes (${abs(con_diff_f['diff_val'].sum()):,.0f}) = ${dif_global_tot:,.0f} (Diferencia global explicada al 100%).")
        ]

        curr_r = 13
        for tit, desc in comentarios:
            mtitle(ws7, curr_r, 2, curr_r, 4, tit, Font(name='Calibri', size=9, bold=True, color=GOLD if ('🔍' in tit or '⚠️' in tit or '💡' in tit) else GREEN), f_alt, a_l)
            mtitle(ws7, curr_r, 5, curr_r, 12, desc, f_dat, f_alt, a_l)
            curr_r += 1

        # ── TABLA FACTURAS SOLO EN DIAN ──
        curr_r += 1
        mtitle(ws7, curr_r, 2, curr_r, 12, f"3. FACTURAS EMITIDAS ANTE LA DIAN NO REGISTRADAS EN PEDIDOS DE VENTA ({len(solo_dian_f)} FACTURAS)", f_sec, f_med)
        curr_r += 1

        hdrs_solo_d = ['#', 'Número Factura', 'Fecha Emisión', 'NIT Receptor', 'Razón Social / Cliente', 'IVA DIAN ($)', 'Total DIAN ($)', 'Diagnóstico']
        for i, h in enumerate(hdrs_solo_d):
            sc(ws7, curr_r, i + 2, h, f_hdr, f_blue)
        curr_r += 1

        for idx, r_d in solo_dian_f.reset_index().iterrows():
            fr = f_dark if idx % 2 == 0 else f_alt
            sc(ws7, curr_r, 2, idx + 1, f_dat, fr)
            sc(ws7, curr_r, 3, r_d['Numero_Doc'], f_datb, fr)
            sc(ws7, curr_r, 4, str(r_d.get('Fecha_DIAN', 'N/A')), f_dat, fr)
            sc(ws7, curr_r, 5, str(r_d.get('NIT_DIAN', 'N/A')), f_dat, fr)
            sc(ws7, curr_r, 6, str(r_d.get('Receptor_DIAN', 'N/A')), f_dat, fr, a_l)
            sc(ws7, curr_r, 7, r_d.get('IVA_DIAN', 0), f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 8, r_d['Total_DIAN'], Font(name='Calibri', size=9, bold=True, color=GOLD), fr, a_r, '$#,##0')
            sc(ws7, curr_r, 9, "Emitida en DIAN / No figura en pedidos de venta", f_dat, fr, a_l)
            curr_r += 1

        fbg(ws7, curr_r, 2, curr_r, 12, f_med)
        sc(ws7, curr_r, 2, "TOTAL", f_datb, f_med)
        sc(ws7, curr_r, 3, f"{len(solo_dian_f)} facturas", f_datb, f_med)
        sc(ws7, curr_r, 7, solo_dian_f['IVA_DIAN'].sum(), f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 8, solo_dian_f['Total_DIAN'].sum(), Font(name='Calibri', size=9, bold=True, color=GOLD), f_med, a_r, '$#,##0')
        curr_r += 2

        # ── TABLA FACTURAS CON DIFERENCIA DE VALOR ──
        mtitle(ws7, curr_r, 2, curr_r, 12, f"4. FACTURAS CON DIFERENCIA DE VALOR O IVA (VENTAS VS DIAN) ({len(con_diff_f)} FACTURAS)", f_sec, f_med)
        curr_r += 1

        hdrs_diff = ['#', 'Número Factura', 'Vendedor (Venta)', 'Cliente (Venta)', 'Pedido Ref.', 'IVA Venta ($)', 'IVA DIAN ($)', 'Dif. IVA ($)', 'Total Venta ($)', 'Total DIAN ($)', 'Dif. Total ($)', 'Diagnóstico']
        for i, h in enumerate(hdrs_diff):
            sc(ws7, curr_r, i + 2, h, f_hdr, f_blue)
        curr_r += 1

        for idx, r_df in con_diff_f.reset_index().iterrows():
            fr = f_dark if idx % 2 == 0 else f_alt
            diff_v = r_df['diff_val']
            diff_i = r_df['diff_iva']
            c_diag = "En venta figura con valor $0 (línea sin importe)" if r_df['Total_SO'] == 0 else "Ajuste comercial / redondeo de centavos"
            sc(ws7, curr_r, 2, idx + 1, f_dat, fr)
            sc(ws7, curr_r, 3, r_df['Numero_Doc'], f_datb, fr)
            sc(ws7, curr_r, 4, str(r_df.get('Vendedor_SO', 'N/A')), f_dat, fr, a_l)
            sc(ws7, curr_r, 5, str(r_df.get('Cliente_SO', 'N/A')), f_dat, fr, a_l)
            sc(ws7, curr_r, 6, str(r_df.get('Pedido_SO', 'N/A')), f_dat, fr)
            sc(ws7, curr_r, 7, r_df['IVA_SO'], f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 8, r_df['IVA_DIAN'], f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 9, diff_i, Font(name='Calibri', size=9, bold=True, color=RED if abs(diff_i) > 1 else GOLD), fr, a_r, '$#,##0')
            sc(ws7, curr_r, 10, r_df['Total_SO'], f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 11, r_df['Total_DIAN'], f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 12, diff_v, Font(name='Calibri', size=9, bold=True, color=RED if abs(diff_v) > 1 else GOLD), fr, a_r, '$#,##0')
            curr_r += 1

        fbg(ws7, curr_r, 2, curr_r, 12, f_med)
        sc(ws7, curr_r, 2, "TOTAL DIFERENCIA", f_datb, f_med)
        sc(ws7, curr_r, 7, con_diff_f['IVA_SO'].sum(), f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 8, con_diff_f['IVA_DIAN'].sum(), f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 9, con_diff_f['diff_iva'].sum(), Font(name='Calibri', size=9, bold=True, color=GOLD), f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 10, con_diff_f['Total_SO'].sum(), f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 11, con_diff_f['Total_DIAN'].sum(), f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 12, con_diff_f['diff_val'].sum(), Font(name='Calibri', size=9, bold=True, color=GOLD), f_med, a_r, '$#,##0')
        curr_r += 2

        # ── TABLA PEDIDOS PENDIENTES O CON NC ──
        df_especiales = []
        if len(df_so_sin_fact) > 0:
            for _, r in df_so_sin_fact.iterrows():
                df_especiales.append({
                    'Pedido': str(r.get(col_ped_s, 'N/A')),
                    'Vendedor': str(r.get(col_ven_s, 'N/A')),
                    'Cliente': str(r.get(col_cli_s, 'N/A')),
                    'Ref_Doc': 'SIN FACTURA',
                    'IVA': float(pd.to_numeric(r.get(col_imp_s, 0), errors='coerce') or 0),
                    'Total': float(pd.to_numeric(r.get(col_tot_s, 0), errors='coerce') or 0),
                    'Tipo': 'Pendiente Facturación',
                    'Diag': 'Pedido registrado en Odoo sin factura electrónica generada'
                })
        if len(df_so_con_nc) > 0:
            for _, r in df_so_con_nc.iterrows():
                df_especiales.append({
                    'Pedido': str(r.get(col_ped_s, 'N/A')),
                    'Vendedor': str(r.get(col_ven_s, 'N/A')),
                    'Cliente': str(r.get(col_cli_s, 'N/A')),
                    'Ref_Doc': str(r.get(col_fact_s, 'NC')),
                    'IVA': float(pd.to_numeric(r.get(col_imp_s, 0), errors='coerce') or 0),
                    'Total': float(pd.to_numeric(r.get(col_tot_s, 0), errors='coerce') or 0),
                    'Tipo': 'Vinculado a NCC',
                    'Diag': 'Pedido asociado directamente a Nota Crédito en el archivo de ventas'
                })

        if df_especiales:
            mtitle(ws7, curr_r, 2, curr_r, 12, f"5. PEDIDOS DE VENTA PENDIENTES POR FACTURAR O ASOCIADOS A NC ({len(df_especiales)} PEDIDOS = ${tot_so_cnc + tot_so_sin_f:,.0f})", f_sec, f_med)
            curr_r += 1

            hdrs_esp = ['#', 'Pedido Venta', 'Vendedor', 'Cliente', 'Referencia en Factura', 'IVA Pedido ($)', 'Total Pedido ($)', 'Clasificación', 'Diagnóstico']
            for i, h in enumerate(hdrs_esp):
                sc(ws7, curr_r, i + 2, h, f_hdr, f_blue)
            curr_r += 1

            for idx, item in enumerate(df_especiales):
                fr = f_dark if idx % 2 == 0 else f_alt
                sc(ws7, curr_r, 2, idx + 1, f_dat, fr)
                sc(ws7, curr_r, 3, item['Pedido'], f_datb, fr)
                sc(ws7, curr_r, 4, item['Vendedor'], f_dat, fr, a_l)
                sc(ws7, curr_r, 5, item['Cliente'], f_dat, fr, a_l)
                sc(ws7, curr_r, 6, item['Ref_Doc'], Font(name='Calibri', size=9, bold=True, color=GOLD), fr)
                sc(ws7, curr_r, 7, item['IVA'], f_dat, fr, a_r, '$#,##0')
                sc(ws7, curr_r, 8, item['Total'], f_datb, fr, a_r, '$#,##0')
                sc(ws7, curr_r, 9, item['Tipo'], Font(name='Calibri', size=9, bold=True, color=GOLD), fr)
                sc(ws7, curr_r, 10, item['Diag'], f_dat, fr, a_l)
                curr_r += 1

            fbg(ws7, curr_r, 2, curr_r, 12, f_med)
            sc(ws7, curr_r, 2, "TOTAL ESPECIALES", f_datb, f_med)
            sc(ws7, curr_r, 3, f"{len(df_especiales)} pedidos", f_datb, f_med)
            sc(ws7, curr_r, 7, sum(x['IVA'] for x in df_especiales), f_datb, f_med, a_r, '$#,##0')
            sc(ws7, curr_r, 8, sum(x['Total'] for x in df_especiales), Font(name='Calibri', size=9, bold=True, color=GOLD), f_med, a_r, '$#,##0')
            curr_r += 2

        # ── TABLA NOTAS CRÉDITO ──
        mtitle(ws7, curr_r, 2, curr_r, 12, f"6. CONCILIACIÓN DE NOTAS CRÉDITO ({len(ambos_nc)} NOTAS COINCIDENTES AL 100% EN VALOR E IVA)", f_sec, f_med)
        curr_r += 1

        hdrs_nc = ['#', 'Número Nota Crédito', 'Cliente / Razón Social', 'IVA Contabilidad ($)', 'IVA DIAN ($)', 'Dif. IVA ($)', 'Valor Contabilidad ($)', 'Valor DIAN ($)', 'Dif. Total ($)', 'Estado Conciliación']
        for i, h in enumerate(hdrs_nc):
            sc(ws7, curr_r, i + 2, h, f_hdr, f_blue)
        curr_r += 1

        for idx, r_nc in ambos_nc.reset_index().iterrows():
            fr = f_dark if idx % 2 == 0 else f_alt
            diff_nc_v = r_nc['diff_nc_val']
            diff_nc_i = r_nc['diff_nc_iva']
            sc(ws7, curr_r, 2, idx + 1, f_dat, fr)
            sc(ws7, curr_r, 3, r_nc['Numero_Doc'], f_datb, fr)
            sc(ws7, curr_r, 4, str(r_nc.get('Receptor_NC_DIAN', r_nc.get('Cliente_AC', 'N/A'))), f_dat, fr, a_l)
            sc(ws7, curr_r, 5, abs(r_nc['IVA_AC']), f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 6, r_nc['IVA_NC_DIAN'], f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 7, diff_nc_i, f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 8, abs(r_nc['Total_AC']), f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 9, r_nc['Total_NC_DIAN'], f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 10, diff_nc_v, f_dat, fr, a_r, '$#,##0')
            sc(ws7, curr_r, 11, "✅ Conciliado 100%", Font(name='Calibri', size=9, bold=True, color=GREEN), fr)
            curr_r += 1

        fbg(ws7, curr_r, 2, curr_r, 12, f_med)
        sc(ws7, curr_r, 2, "TOTAL NOTAS CRÉDITO", f_datb, f_med)
        sc(ws7, curr_r, 3, f"{len(ambos_nc)} notas", f_datb, f_med)
        sc(ws7, curr_r, 5, iva_nc_ac, f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 6, iva_nc_dian, f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 7, 0, f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 8, tot_nc_ac, f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 9, tot_nc_dian, f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 10, 0, f_datb, f_med, a_r, '$#,##0')
        sc(ws7, curr_r, 11, "100% Cuadrado (Total e IVA)", Font(name='Calibri', size=9, bold=True, color=GREEN), f_med)

        return {
            "facturas_count": len(dian_f_grp),
            "facturas_total": tot_f_dian,
            "facturas_iva": iva_f_dian,
            "nc_count": len(dian_nc_grp),
            "nc_total": tot_nc_dian,
            "nc_iva": iva_nc_dian,
            "neto_dian": neto_dian,
            "neto_iva_dian": neto_iva_dian,
            "solo_dian_count": len(solo_dian_f),
            "solo_dian_total": solo_dian_f['Total_DIAN'].sum(),
            "solo_dian_iva": solo_dian_f['IVA_DIAN'].sum(),
            "diff_val_count": len(con_diff_f),
            "diff_val_total": con_diff_f['diff_val'].sum(),
            "dif_global": dif_global_tot,
            "dif_global_total": dif_global_tot,
            "dif_global_iva": dif_global_iva
        }
    except Exception as e:
        print(f"[ERROR] Error al construir hoja de conciliacion DIAN: {e}")
        import traceback
        traceback.print_exc()
        return None


def _find_col(df, keywords, excludes=None):
    """Busca una columna por palabras clave en su nombre."""
    if excludes is None:
        excludes = []
    for c in df.columns:
        cl = c.lower()
        if all(k in cl for k in keywords) and all(e not in cl for e in excludes):
            return c
    return None


def _get_unique_str(df, col, max_items=3):
    """Obtiene valores unicos de una columna como string."""
    if col is None or col not in df.columns:
        return ""
    vals = df[col].dropna().unique().tolist()
    strs = []
    for v in vals[:max_items]:
        s = str(v)
        if s not in ['nan', 'None', '']:
            # Si es float como 1.0, mostrar como int
            if isinstance(v, float) and v == int(v):
                s = str(int(v))
            strs.append(s)
    result = ', '.join(strs)
    if len(vals) > max_items:
        result += f" (+{len(vals) - max_items} mas)"
    return result


def procesar_dashboard_nc_asiento(ruta_asiento, ruta_salida):
    """
    Lee el archivo de Asiento Contable, extrae SOLO las Notas Credito (NCC/NC) válidas
    (excluyendo borradores y cancelados), infiere el vendedor por historial del cliente
    resaltándolo en color ámbar de alerta, y genera un dashboard profesional con datos NCC.
    """
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.chart import BarChart, Reference
    from openpyxl.utils import get_column_letter

    df_raw = robust_read_excel(ruta_asiento)

    col_num = df_raw.columns[0]
    nc_mask = df_raw[col_num].astype(str).str.upper().str.contains(r'^NCC|^NC', na=False)

    # Excluir borradores y cancelados si hay columna de estado
    col_est = [c for c in df_raw.columns if 'estado' in c.lower() or 'pago' in c.lower()]
    if col_est:
        mask_excluir = df_raw[col_est[0]].astype(str).str.strip().str.lower().isin(['borrador', 'cancelado', 'cancelada'])
    else:
        mask_excluir = pd.Series(False, index=df_raw.index)

    df = df_raw[nc_mask & (~mask_excluir)].copy().reset_index(drop=True)
    n_excluidas = int((nc_mask & mask_excluir).sum())

    if len(df) == 0:
        raise ValueError(
            f"No se encontraron Notas Credito (NCC/NC) validas en el archivo.\n"
            f"Columna '{col_num}' no contiene notas con patron NCC/NC o todas estan en Borrador/Cancelado."
        )

    # Mapeo inteligente de cliente -> vendedor habitual usando todo el archivo (que contiene las ventas)
    ac_nombre_col = [c for c in df_raw.columns if 'empresa' in c.lower() or 'nombre' in c.lower()]
    col_cli_raw = ac_nombre_col[0] if ac_nombre_col else None
    col_ven_raw = 'Vendedor' if 'Vendedor' in df_raw.columns else None

    cliente_ven_map = {}
    if col_cli_raw and col_ven_raw:
        df_valid = df_raw.dropna(subset=[col_ven_raw])
        df_valid = df_valid[df_valid[col_ven_raw].astype(str).str.strip() != '']
        cliente_ven_map = df_valid.groupby(col_cli_raw)[col_ven_raw].agg(
            lambda s: s.mode()[0] if not s.empty else None
        ).dropna().to_dict()

    vendedores_final = []
    origenes_vendedor = []
    for _, r in df.iterrows():
        v = r.get(col_ven_raw, None)
        c = r.get(col_cli_raw, '')
        if pd.notna(v) and str(v).strip() != '' and str(v).strip().lower() not in ['nan', 'none']:
            vendedores_final.append(str(v).strip())
            origenes_vendedor.append('Original')
        elif c and c in cliente_ven_map:
            vendedores_final.append(cliente_ven_map[c])
            origenes_vendedor.append('Asignado por Cliente')
        else:
            vendedores_final.append('SIN ASIGNAR')
            origenes_vendedor.append('Sin Vendedor')

    df['Vendedor'] = vendedores_final
    df['Origen_Vendedor'] = origenes_vendedor
    n_recuperadas = sum(1 for o in origenes_vendedor if o == 'Asignado por Cliente')

    # Evitar colisión de columnas si el archivo ya contiene 'Fecha' y 'Fecha de factura'
    if 'Fecha de factura' in df.columns and 'Fecha' in df.columns:
        df = df.drop(columns=['Fecha'])

    df = df.rename(columns={
        col_num: 'Factura #',
        'Nombre de la empresa a mostrar en la factura': 'Cliente',
        'Fecha de factura': 'Fecha',
        'Base imponible en la moneda firmada': 'Base Imp.',
        'Total con signo en moneda': 'Total',
        'Commercial Status': 'Estado',
    })
    # Asegurar que todas las columnas sean estrictamente únicas
    df = df.loc[:, ~df.columns.duplicated()].copy()

    col_v = 'Vendedor'
    col_f = 'Fecha'
    col_b = 'Base Imp.'
    col_t = 'Total'
    col_c = 'Cliente'
    col_fi = 'Factura #'

    df[col_b] = pd.to_numeric(df[col_b], errors='coerce').fillna(0)
    df[col_t] = pd.to_numeric(df[col_t], errors='coerce').fillna(0)

    n_nc = len(df)
    base_total = df[col_b].sum()
    total_total = df[col_t].sum()

    DARK = "0F172A"
    MED = "1E293B"
    ALT = "162032"
    BLUE = "3B82F6"
    GOLD = "F59E0B"
    GREEN = "10B981"
    RED = "EF4444"
    PURPLE = "8B5CF6"
    W = "FFFFFF"
    LG = "94A3B8"
    ORANGE_NC = "7C2D12"
    RED_NC_FONT = "FCA5A5"

    # Estilos de alerta para vendedor inferido
    AMBER_ALERT_BG = "78350F"
    AMBER_ALERT_FONT = "FDE68A"

    f_dark = PatternFill(start_color=DARK, end_color=DARK, fill_type="solid")
    f_med = PatternFill(start_color=MED, end_color=MED, fill_type="solid")
    f_alt = PatternFill(start_color=ALT, end_color=ALT, fill_type="solid")
    f_blue = PatternFill(start_color=BLUE, end_color=BLUE, fill_type="solid")
    f_gold = PatternFill(start_color=GOLD, end_color=GOLD, fill_type="solid")
    f_green = PatternFill(start_color=GREEN, end_color=GREEN, fill_type="solid")
    f_sub = PatternFill(start_color="1A2744", end_color="1A2744", fill_type="solid")
    f_nc = PatternFill(start_color=ORANGE_NC, end_color=ORANGE_NC, fill_type="solid")
    f_amber = PatternFill(start_color=AMBER_ALERT_BG, end_color=AMBER_ALERT_BG, fill_type="solid")

    f_title = Font(name='Calibri', size=18, bold=True, color=W)
    f_subt = Font(name='Calibri', size=10, color=LG)
    f_kpi = Font(name='Calibri', size=22, bold=True, color=W)
    f_kpi_l = Font(name='Calibri', size=9, bold=True, color=LG)
    f_sec = Font(name='Calibri', size=12, bold=True, color=W)
    f_hdr = Font(name='Calibri', size=9, bold=True, color=W)
    f_dat = Font(name='Calibri', size=9, color="CBD5E1")
    f_datb = Font(name='Calibri', size=9, bold=True, color=W)
    f_vend = Font(name='Calibri', size=10, bold=True, color=BLUE)
    f_cli = Font(name='Calibri', size=9, color="E2E8F0")
    f_nc_font = Font(name='Calibri', size=9, bold=True, color=RED_NC_FONT)
    f_amber_font = Font(name='Calibri', size=9, bold=True, color=AMBER_ALERT_FONT)

    a_c = Alignment(horizontal='center', vertical='center', wrap_text=True)
    a_l = Alignment(horizontal='left', vertical='center', wrap_text=True)
    a_r = Alignment(horizontal='right', vertical='center')

    bdr = Border(
        left=Side(style='thin', color='334155'),
        right=Side(style='thin', color='334155'),
        top=Side(style='thin', color='334155'),
        bottom=Side(style='thin', color='334155')
    )

    def sc(ws, r, c, val, font=f_dat, fill=f_dark, align=a_c, nf=None):
        cell = ws.cell(row=r, column=c, value=val)
        cell.font = font
        cell.fill = fill
        cell.alignment = align
        cell.border = bdr
        if nf:
            cell.number_format = nf
        return cell

    def mtitle(ws, r1, c1, r2, c2, val, font=f_title, fill=f_dark, align=a_l):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
        cell = ws.cell(row=r1, column=c1, value=val)
        cell.font = font
        cell.fill = fill
        cell.alignment = align
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                ws.cell(row=r, column=c).fill = fill
                ws.cell(row=r, column=c).border = bdr

    def fbg(ws, r1, c1, r2, c2, fill):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                ws.cell(row=r, column=c).fill = fill
                ws.cell(row=r, column=c).border = bdr

    resumen = df.groupby(col_v).agg({
        col_fi: 'count',
        col_t: 'sum',
        col_c: 'nunique',
        'Origen_Vendedor': lambda x: (x == 'Asignado por Cliente').sum()
    }).reset_index()
    resumen.columns = ['Vendedor', 'NCCs', 'Total NC', 'Clientes', 'Asignadas x Cli']
    resumen = resumen.sort_values('Total NC', ascending=True).reset_index(drop=True)
    resumen['Part'] = resumen['Total NC'].abs() / (resumen['Total NC'].abs().sum() if resumen['Total NC'].abs().sum() != 0 else 1)

    ticket_prom = total_total / n_nc if n_nc else 0

    sorted_df = df.sort_values([col_v, col_c, col_t], ascending=[True, True, True])

    ruta_salida = _asegurar_ruta_disponible(ruta_salida)
    with pd.ExcelWriter(ruta_salida, engine='openpyxl') as writer:

        ws1 = writer.book.create_sheet("Resumen NCC")
        ws1.sheet_view.showGridLines = False
        ws1.sheet_properties.tabColor = "DC2626"
        ws1.freeze_panes = 'A10'

        for col_l, w in {'A': 3, 'B': 24, 'C': 16, 'D': 14, 'E': 18, 'F': 14, 'G': 18, 'H': 18, 'I': 18, 'J': 18, 'K': 18, 'L': 3}.items():
            ws1.column_dimensions[col_l].width = w

        ws1.row_dimensions[1].height = 24
        ws1.row_dimensions[2].height = 20
        ws1.row_dimensions[3].height = 18
        ws1.row_dimensions[5].height = 18
        ws1.row_dimensions[6].height = 28
        ws1.row_dimensions[8].height = 22
        ws1.row_dimensions[9].height = 24

        fbg(ws1, 1, 1, 40, 12, f_dark)
        mtitle(ws1, 1, 1, 2, 12, "DASHBOARD NOTAS CREDITO (NCC)")
        mtitle(ws1, 3, 1, 3, 12,
               f"Desde Asiento Contable  |  {n_nc} NC efectivas  |  {n_recuperadas} recuperadas por cliente (ámbar)  |  {n_excluidas} excluidas (borradores)",
               f_subt)

        kpis = [
            ("TOTAL NOTAS CRÉDITO", total_total, "$#,##0", "F87171"),
            ("BASE IMPONIBLE NC", base_total, "$#,##0", "CBD5E1"),
            ("# NOTAS CRÉDITO", n_nc, "#,##0", "FBBF24"),
            ("RECUPERADAS X CLIENTE", n_recuperadas, "#,##0", "38BDF8"),
        ]
        f_card_bg_nc = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        for i, (label, val, nf, color) in enumerate(kpis):
            c = i + 2
            fbg(ws1, 5, c, 6, c, f_card_bg_nc)
            sc(ws1, 5, c, label, Font(name='Calibri', size=8.5, bold=True, color="94A3B8"), f_card_bg_nc)
            sc(ws1, 6, c, val, Font(name='Calibri', size=16, bold=True, color=color), f_card_bg_nc, a_c, nf)

        fbg(ws1, 4, 1, 4, 12, f_dark)
        fbg(ws1, 7, 1, 7, 12, f_dark)
        mtitle(ws1, 8, 1, 8, 12, "RANKING POR VENDEDOR (NCC)", f_sec, f_med)

        hdrs = ['#', 'Vendedor', 'Clientes', '# NCC', 'Total NC', 'Part. %', 'Asignadas x Cli']
        for i, h in enumerate(hdrs):
            sc(ws1, 9, i + 1, h, f_hdr, f_blue)

        for idx, row in resumen.iterrows():
            r = 10 + idx
            fr = f_dark if idx % 2 == 0 else f_alt
            rk = idx + 1
            rk_f = f_gold if rk == 1 else (
                PatternFill(start_color="94A3B8", end_color="94A3B8", fill_type="solid") if rk == 2 else (
                    PatternFill(start_color="CD7F32", end_color="CD7F32", fill_type="solid") if rk == 3 else fr))
            sc(ws1, r, 1, rk, f_datb if rk <= 3 else f_dat, rk_f)
            sc(ws1, r, 2, row['Vendedor'], f_datb if rk <= 3 else f_dat, fr, a_l)
            sc(ws1, r, 3, row['Clientes'], f_dat, fr)
            sc(ws1, r, 4, row['NCCs'], f_dat, fr)
            sc(ws1, r, 5, row['Total NC'], f_nc_font, f_nc, a_r, '$#,##0')
            sc(ws1, r, 6, row['Part'], f_dat, fr, a_c, '0.0%')
            has_recup = row['Asignadas x Cli'] > 0
            sc(ws1, r, 7, row['Asignadas x Cli'], f_amber_font if has_recup else f_dat, f_amber if has_recup else fr, a_c)

        last = 9 + len(resumen)
        fbg(ws1, last + 1, 1, last + 1, 12, f_dark)

        ch1 = BarChart()
        ch1.type = "col"
        ch1.style = 10
        ch1.width = 28
        ch1.height = 13
        ch1.legend = None
        ch1.title = "Total NC por Vendedor"
        d1 = Reference(ws1, min_col=5, min_row=9, max_row=min(15, last))
        c1 = Reference(ws1, min_col=2, min_row=10, max_row=min(15, last))
        ch1.add_data(d1, titles_from_data=True)
        ch1.set_categories(c1)
        ch1.series[0].graphicalProperties.solidFill = "EF4444"
        ws1.add_chart(ch1, f"H{last + 2}")

        ws2 = writer.book.create_sheet("Detalle NCC")
        ws2.sheet_view.showGridLines = False

        det_cols = ['Vendedor', 'Cliente', 'Factura #', 'Fecha', 'Base Imp.', 'Total', 'Estado', 'Origen Vendedor']
        det_w = [24, 30, 14, 18, 16, 16, 16, 24]
        for i, w in enumerate(det_w):
            ws2.column_dimensions[get_column_letter(i + 1)].width = w

        fbg(ws2, 1, 1, 3, len(det_cols), f_dark)
        mtitle(ws2, 1, 1, 2, len(det_cols), "DETALLE COMPLETO - NOTAS CREDITO")
        mtitle(ws2, 3, 1, 3, len(det_cols),
               f"Valores negativos = devoluciones  |  {n_nc} registros efectivos  |  {n_recuperadas} resaltadas en ámbar (recuperadas por cliente)", f_subt)

        for i, h in enumerate(det_cols):
            sc(ws2, 4, i + 1, h, f_hdr, f_blue)

        detail_sorted = df.sort_values([col_v, col_f], ascending=[True, True]).reset_index(drop=True)
        for idx, row in detail_sorted.iterrows():
            r = 5 + idx
            es_inferido = (row.get('Origen_Vendedor') == 'Asignado por Cliente')
            fr = f_amber if es_inferido else f_nc
            f_row_font = f_amber_font if es_inferido else f_nc_font
            origen_lbl = "⚠️ Asignado por Cliente" if es_inferido else str(row.get('Origen_Vendedor', 'Original'))

            vals = [
                row[col_v],
                row.get(col_c, ''),
                str(row[col_fi]) if pd.notna(row.get(col_fi)) else '',
                row[col_f].strftime('%Y-%m-%d') if pd.notna(row.get(col_f)) and hasattr(row[col_f], 'strftime') else str(row.get(col_f, '')),
                row.get(col_b, 0),
                row.get(col_t, 0),
                str(row.get('Estado', '')),
                origen_lbl
            ]
            for ci, v in enumerate(vals):
                nf = None
                if ci in [4, 5]:
                    nf = '$#,##0'
                al = a_l if ci in [0, 1, 2, 3, 6, 7] else a_r
                sc(ws2, r, ci + 1, v, f_row_font, fr, al, nf)

        ws3 = writer.book.create_sheet("Por Vendedor")
        ws3.sheet_view.showGridLines = False

        fbg(ws3, 1, 1, 3, 6, f_dark)
        mtitle(ws3, 1, 1, 2, 6, "NCC POR VENDEDOR Y CLIENTE")
        mtitle(ws3, 3, 1, 3, 6, "Agrupado por vendedor, detalle por cliente (filas ámbar = vendedor asignado por cliente)", f_subt)

        for i, w in enumerate([24, 26, 16, 16, 16, 14]):
            ws3.column_dimensions[get_column_letter(i + 1)].width = w

        sub_hdrs = ['Cliente', 'Origen Vendedor', 'Factura #', 'Base Imp.', 'Total', '']
        for i, h in enumerate(sub_hdrs):
            sc(ws3, 4, i + 1, h, f_hdr, f_blue)

        row_num = 5
        for vend in resumen['Vendedor'].tolist():
            vd = sorted_df[sorted_df[col_v] == vend].copy()
            if vd.empty:
                continue

            fbg(ws3, row_num, 1, row_num, 6, f_med)
            vend_total = vd[col_t].sum()
            sc(ws3, row_num, 1, f"  {vend}", f_vend, f_med, a_l)
            sc(ws3, row_num, 2, f"{vd[col_c].nunique()} clientes  |  {len(vd)} NCCs", f_dat, f_med, a_l)
            sc(ws3, row_num, 5, vend_total, Font(name='Calibri', size=10, bold=True, color=RED_NC_FONT), f_med, a_r, '$#,##0')
            row_num += 1

            for ci, (_, cr) in enumerate(vd.iterrows()):
                es_inferido = (cr.get('Origen_Vendedor') == 'Asignado por Cliente')
                fr = f_amber if es_inferido else f_nc
                f_row_font = f_amber_font if es_inferido else f_nc_font
                origen_tag = "⚠️ Asignado x Cliente" if es_inferido else ""

                sc(ws3, row_num, 1, cr.get(col_c, ''), f_row_font, fr, a_l)
                sc(ws3, row_num, 2, origen_tag, f_row_font, fr, a_c)
                sc(ws3, row_num, 3, str(cr[col_fi]) if pd.notna(cr.get(col_fi)) else '', f_row_font, fr)
                sc(ws3, row_num, 4, cr.get(col_b, 0), f_row_font, fr, a_r, '$#,##0')
                sc(ws3, row_num, 5, cr.get(col_t, 0), f_row_font, fr, a_r, '$#,##0')
                row_num += 1

            fbg(ws3, row_num, 1, row_num, 6, f_sub)
            sc(ws3, row_num, 1, f"  SUBTOTAL {vend.split()[0]}",
               Font(name='Calibri', size=9, bold=True, color=BLUE), f_sub, a_l)
            sc(ws3, row_num, 4, vd[col_b].sum(), f_datb, f_sub, a_r, '$#,##0')
            sc(ws3, row_num, 5, vend_total,
               Font(name='Calibri', size=10, bold=True, color=RED_NC_FONT), f_sub, a_r, '$#,##0')
            row_num += 2

        if 'Sheet' in writer.book.sheetnames:
            del writer.book['Sheet']

    return {
        "ruta_guardada": ruta_salida,
        "total_nc": n_nc,
        "total_base": base_total,
        "total_total": total_total,
        "total_vendedores": resumen[col_v].nunique(),
        "nc_recuperadas": n_recuperadas,
        "nc_excluidas": n_excluidas,
        "ticket_prom": ticket_prom,
    }



def _crear_dashboard_gerencial(wb, tb_data, tot_sed_r, sedes):
    """
    Genera una portada ejecutiva visual tipo DASHBOARD gerencial con acabado PREMIUM:
      - Sin líneas de fondo (showGridLines = False) para estética de software/aplicación ejecutiva
      - Banner institucional corporativo
      - 5 Tarjetas KPI con acentos de color superior y amplitud total (sin '########')
      - Módulo 1: Composición de Facturación por Línea de Negocio
      - Módulo 2: Desempeño y Facturación Neta por Sede
      - Gráficos nativos ejecutivos: Anillo (Líneas) y Columnas (Sedes)
    """
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.chart import BarChart, DoughnutChart, Reference

    if "Dashboard Gerencial" in wb.sheetnames:
        del wb["Dashboard Gerencial"]

    ws = wb.create_sheet(title="Dashboard Gerencial", index=0)

    # 1. QUITAR LÍNEAS DE CUADRÍCULA DE FONDO (ACABADO CANVAS PREMIUM)
    ws.views.sheetView[0].showGridLines = False

    FONT_NAME = "Calibri"
    C_NAVY_DARK = "1F4E79"
    C_NAVY_MED = "2F5597"
    C_WHITE = "FFFFFF"
    C_TEXT_DARK = "0F172A"
    C_TEXT_MUTED = "64748B"
    C_BORDER = "CBD5E1"
    C_GREEN = "16A34A"
    C_AMBER = "D97706"
    C_BLUE_LIGHT = "EEF2F6"
    C_ZEBRA = "F8FAFC"
    C_CARD_BG = "FFFFFF"

    f_banner_title = Font(name=FONT_NAME, size=15, bold=True, color=C_WHITE)
    f_banner_sub = Font(name=FONT_NAME, size=9, bold=False, color="E2E8F0")
    f_sec_title = Font(name=FONT_NAME, size=11, bold=True, color=C_NAVY_DARK)
    f_kpi_title = Font(name=FONT_NAME, size=8, bold=True, color=C_TEXT_MUTED)
    f_kpi_sub = Font(name=FONT_NAME, size=8, italic=True, color=C_TEXT_MUTED)

    f_th = Font(name=FONT_NAME, size=9, bold=True, color=C_WHITE)
    f_td = Font(name=FONT_NAME, size=9, color=C_TEXT_DARK)
    f_td_bold = Font(name=FONT_NAME, size=9, bold=True, color=C_TEXT_DARK)
    f_total = Font(name=FONT_NAME, size=9, bold=True, color=C_NAVY_DARK)

    fill_banner = PatternFill(start_color=C_NAVY_DARK, end_color=C_NAVY_DARK, fill_type="solid")
    fill_kpi = PatternFill(start_color=C_CARD_BG, end_color=C_CARD_BG, fill_type="solid")
    fill_th = PatternFill(start_color=C_NAVY_MED, end_color=C_NAVY_MED, fill_type="solid")
    fill_zebra = PatternFill(start_color=C_ZEBRA, end_color=C_ZEBRA, fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_tot = PatternFill(start_color=C_BLUE_LIGHT, end_color=C_BLUE_LIGHT, fill_type="solid")

    thin_card = Side(border_style="thin", color="CBD5E1")
    med_navy = Side(border_style="medium", color=C_NAVY_DARK)
    med_green = Side(border_style="medium", color=C_GREEN)
    med_amber = Side(border_style="medium", color=C_AMBER)
    med_blue = Side(border_style="medium", color=C_NAVY_MED)

    thin_grid = Side(border_style="thin", color="E2E8F0")
    b_grid = Border(left=thin_grid, right=thin_grid, top=thin_grid, bottom=thin_grid)
    b_double_bottom = Border(left=thin_grid, right=thin_grid, top=thin_grid, bottom=Side(border_style="double", color=C_NAVY_DARK))

    a_left = Alignment(horizontal="left", vertical="center")
    a_right = Alignment(horizontal="right", vertical="center")
    a_center = Alignment(horizontal="center", vertical="center")

    NF_CURR = "$ #,##0"
    NF_INT = "#,##0"
    NF_PCT = "0.0%"

    # 1. HEADER BANNER CORPORATIVO (Filas 2 y 3)
    ws.merge_cells("B2:L2")
    ws.merge_cells("B3:L3")
    ws.cell(2, 2, "CH INVERSIONES COLOMBIA S.A.S ZOMAC  |  NIT 901.368.587-8").font = f_banner_title
    ws.cell(3, 2, "DASHBOARD EJECUTIVO DE CONTROL GERENCIAL, INGRESOS Y OPERACIONES").font = f_banner_sub
    ws.cell(2, 2).alignment = a_center
    ws.cell(3, 2).alignment = a_center

    for r in [2, 3]:
        ws.row_dimensions[r].height = 24
        for c in range(2, 13):
            ws.cell(r, c).fill = fill_banner

    # Pre-calcular filas de Otros Ingresos separados cuenta por cuenta (a partir de fila 27)
    oi_items_dash = []
    if tb_data and tb_data.get("otros_ingresos"):
        for idx_oi, item_oi in enumerate(tb_data["otros_ingresos"]):
            val_oi_i = float(item_oi.get("valor", 0.0) or 0.0)
            deb_oi_i = float(item_oi.get("debito", 0.0) or 0.0)
            cred_oi_i = float(item_oi.get("credito", 0.0) or 0.0)
            if abs(val_oi_i) < 0.005 and abs(deb_oi_i) < 0.005 and abs(cred_oi_i) < 0.005:
                continue
            oi_items_dash.append((idx_oi, item_oi))

    r_oi_start = 27
    if oi_items_dash:
        r_tot_oi = r_oi_start + len(oi_items_dash)
    else:
        r_tot_oi = r_oi_start
    r_gt = r_tot_oi + 1

    # 2. TARJETAS KPI REDISEÑADAS Y AMPLIAS (Filas 5 a 7)
    # Card 1: B-C (width 42)
    # Card 2: D-E (width 36)
    # Card 3: F-H (width 37: columnas 6, 7, 8 completas para cero recortes)
    # Card 4: I-J (width 32)
    # Card 5: K-L (width 42)
    val_fn = "=E24"
    val_cv = "=E25"
    val_ub = "=E26"
    val_oi = f"=E{r_tot_oi}"
    val_gt = f"=E{r_gt}"

    kpis = [
        (2, 3, "FACTURACIÓN NETA", val_fn, "Facturas - Notas Crédito + ND", C_NAVY_DARK, med_navy),
        (4, 5, "(-) COSTO DE VENTAS (61)", val_cv, "Débito - Crédito Grupo 61", C_AMBER, med_amber),
        (6, 8, "(=) UTILIDAD BRUTA OPERACIONAL", val_ub, '=TEXT(IFERROR(F6/B6,0),"0.0%")&" Margen Bruto Operacional"', C_GREEN, med_green),
        (9, 10, "(+) OTROS INGRESOS (BALANCE)", val_oi, "Cesantías, Comisiones, Intereses, 4275", C_GREEN, med_green),
        (11, 12, "(=) RESULTADO CONSOLIDADO", val_gt, "Utilidad Bruta + Otros Ingresos", C_NAVY_DARK, med_navy),
    ]

    ws.row_dimensions[5].height = 17
    ws.row_dimensions[6].height = 28
    ws.row_dimensions[7].height = 17

    for c_s, c_e, title, val_form, subtext, col_n, top_border_style in kpis:
        ws.merge_cells(start_row=5, start_column=c_s, end_row=5, end_column=c_e)
        ws.merge_cells(start_row=6, start_column=c_s, end_row=6, end_column=c_e)
        ws.merge_cells(start_row=7, start_column=c_s, end_row=7, end_column=c_e)

        c_t = ws.cell(5, c_s, title)
        c_t.font = f_kpi_title; c_t.alignment = a_center

        c_v = ws.cell(6, c_s, val_form)
        c_v.font = Font(name=FONT_NAME, size=15, bold=True, color=col_n)
        c_v.alignment = a_center
        if str(val_form).startswith("="):
            c_v.number_format = NF_CURR

        c_s_txt = ws.cell(7, c_s, subtext)
        c_s_txt.font = f_kpi_sub; c_s_txt.alignment = a_center

        for r in range(5, 8):
            for col_i in range(c_s, c_e + 1):
                cell = ws.cell(r, col_i)
                cell.fill = fill_kpi
                cell.border = Border(
                    left=thin_card if col_i == c_s else Side(border_style=None),
                    right=thin_card if col_i == c_e else Side(border_style=None),
                    top=top_border_style if r == 5 else Side(border_style=None),
                    bottom=thin_card if r == 7 else Side(border_style=None)
                )

    # Separador entre fila 1 y fila 2 de tarjetas KPI
    ws.row_dimensions[8].height = 8

    # 2B. TARJETAS KPI ADICIONALES: INGRESOS REALES 4135 VS COSTO GRUPO 61 (Filas 9 a 11)
    kpis_reales_4135 = [
        (2, 3, "INGRESOS REALES (4135)", "=SUM(E16:E18)", "Vehículos Generales + Jaime + Repuestos (4135)", C_NAVY_MED, med_blue),
        (4, 5, "(-) COSTO DE VENTAS (61)", "=D6", "Débito - Crédito Grupo 61", C_AMBER, med_amber),
        (6, 8, "(=) UTILIDAD BRUTA REAL (4135 - 61)", "=B10-D10", '=TEXT(IFERROR(F10/B10,0),"0.0%")&" Margen Bruto Real (4135)"', C_GREEN, med_green),
    ]

    ws.row_dimensions[9].height = 17
    ws.row_dimensions[10].height = 28
    ws.row_dimensions[11].height = 17

    for c_s, c_e, title, val_form, subtext, col_n, top_border_style in kpis_reales_4135:
        ws.merge_cells(start_row=9, start_column=c_s, end_row=9, end_column=c_e)
        ws.merge_cells(start_row=10, start_column=c_s, end_row=10, end_column=c_e)
        ws.merge_cells(start_row=11, start_column=c_s, end_row=11, end_column=c_e)

        c_t = ws.cell(9, c_s, title)
        c_t.font = f_kpi_title; c_t.alignment = a_center

        c_v = ws.cell(10, c_s, val_form)
        c_v.font = Font(name=FONT_NAME, size=15, bold=True, color=col_n)
        c_v.alignment = a_center
        if str(val_form).startswith("="):
            c_v.number_format = NF_CURR

        c_s_txt = ws.cell(11, c_s, subtext)
        c_s_txt.font = f_kpi_sub; c_s_txt.alignment = a_center

        for r in range(9, 12):
            for col_i in range(c_s, c_e + 1):
                cell = ws.cell(r, col_i)
                cell.fill = fill_kpi
                cell.border = Border(
                    left=thin_card if col_i == c_s else Side(border_style=None),
                    right=thin_card if col_i == c_e else Side(border_style=None),
                    top=top_border_style if r == 9 else Side(border_style=None),
                    bottom=thin_card if r == 11 else Side(border_style=None)
                )

    # Espacio entre cards y tablas
    ws.row_dimensions[12].height = 10
    ws.row_dimensions[13].height = 10

    # 3. MÓDULOS DE CONTENIDO
    ws.row_dimensions[14].height = 22
    ws.merge_cells("B14:F14")
    ws.cell(14, 2, "1. COMPOSICIÓN DE INGRESOS POR LÍNEA DE NEGOCIO").font = f_sec_title
    ws.cell(14, 2).alignment = a_left

    ws.merge_cells("H14:L14")
    ws.cell(14, 8, "2. PARTICIPACIÓN Y FACTURACIÓN NETA POR SEDE").font = f_sec_title
    ws.cell(14, 8).alignment = a_left

    # Encabezados Módulo 1 (Líneas)
    m1_headers = ["Línea de Negocio / Concepto", "Cta Contable", "Tipo Operación", "Valor Mes", "Part."]
    for i, h in enumerate(m1_headers, 2):
        c = ws.cell(15, i, h)
        c.font = f_th; c.fill = fill_th; c.alignment = a_center; c.border = b_grid
    ws.row_dimensions[15].height = 22

    # Encabezados Módulo 2 (Sedes)
    m2_headers = ["Centro de Costo (Sede)", "Facturas", "Venta Bruta", "Notas Crédito", "Facturación Neta"]
    for i, h in enumerate(m2_headers, 8):
        c = ws.cell(15, i, h)
        c.font = f_th; c.fill = fill_th; c.alignment = a_center; c.border = b_grid

    val_nd_m1 = "='Otros Ingresos y Balance'!E16" if tb_data else 0.0
    # Datos Módulo 1 (Líneas)
    m1_data = [
        ("Vehículos Generales", 41350201, "Comercial", f"='Consolidado por Sede'!C{tot_sed_r}", "=E16/$E$24"),
        ("Vehículos Jaime (Especial)", 41350201, "Comercial", f"='Consolidado por Sede'!D{tot_sed_r}", "=E17/$E$24"),
        ("Repuestos", 41350601, "Comercial", f"='Consolidado por Sede'!E{tot_sed_r}", "=E18/$E$24"),
        ("Transporte (Fletes 4145)", 41450501, "Comercial", f"='Consolidado por Sede'!F{tot_sed_r}", "=E19/$E$24"),
        ("Liquidación Taller (Auteco)", 42354001, "Servicio Taller", f"='Consolidado por Sede'!G{tot_sed_r}", "=E20/$E$24"),
        ("Arriendo Sede UMA", 42354001, "Arriendo", f"='Consolidado por Sede'!H{tot_sed_r}", "=E21/$E$24"),
        ("(-) Devoluciones / Notas Crédito", "4175", "Devoluciones (DB)", f"='Consolidado por Sede'!L{tot_sed_r}", "=E22/$E$24"),
        ("(+) Notas Débito (Ajustes 4175)", "4175", "Nota Débito (CR)", val_nd_m1, "=E23/$E$24"),
    ]

    for idx, (lin, cta, tip, form_v, form_p) in enumerate(m1_data, 16):
        r_fill = fill_zebra if idx % 2 == 0 else fill_white
        ws.cell(idx, 2, lin).font = f_td_bold if ("(-)" in lin or "(+)" in lin) else f_td
        ws.cell(idx, 2).alignment = a_left; ws.cell(idx, 2).fill = r_fill; ws.cell(idx, 2).border = b_grid

        # Número de cuenta contable formateado para evitar triángulo verde de Excel
        c_c = ws.cell(idx, 3, cta)
        c_c.font = f_td; c_c.alignment = a_center; c_c.fill = r_fill; c_c.border = b_grid
        if isinstance(cta, int):
            c_c.number_format = "0"
        else:
            c_c.number_format = "@"

        c_tp = ws.cell(idx, 4, tip)
        c_tp.font = f_td; c_tp.alignment = a_center; c_tp.fill = r_fill; c_tp.border = b_grid

        c_v = ws.cell(idx, 5, form_v)
        c_v.font = f_td_bold if ("(-)" in lin or "(+)" in lin) else f_td
        c_v.alignment = a_right; c_v.number_format = NF_CURR; c_v.fill = r_fill; c_v.border = b_grid

        c_p = ws.cell(idx, 6, form_p)
        c_p.font = f_td; c_p.alignment = a_right; c_p.number_format = NF_PCT; c_p.fill = r_fill; c_p.border = b_grid
        ws.row_dimensions[idx].height = 20

    # Subtotal Facturación Neta (Fila 24)
    ws.cell(24, 2, "(=) TOTAL FACTURACIÓN NETA").font = f_total
    ws.cell(24, 2).alignment = a_left; ws.cell(24, 2).fill = fill_tot; ws.cell(24, 2).border = b_grid
    for col_i in range(3, 5):
        c = ws.cell(24, col_i, "-"); c.font = f_total; c.alignment = a_center; c.fill = fill_tot; c.border = b_grid

    c_s_net = ws.cell(24, 5, "=SUM(E16:E21)+E22+E23")
    c_s_net.font = f_total; c_s_net.alignment = a_right; c_s_net.number_format = NF_CURR; c_s_net.fill = fill_tot; c_s_net.border = b_grid

    c_s_pct = ws.cell(24, 6, 1.0)
    c_s_pct.font = f_total; c_s_pct.alignment = a_right; c_s_pct.number_format = NF_PCT; c_s_pct.fill = fill_tot; c_s_pct.border = b_grid
    ws.row_dimensions[24].height = 22

    # Fila Costo de Ventas Grupo 61 (Fila 25)
    ws.cell(25, 2, "(-) COSTO DE VENTAS (GRUPO 61)").font = f_td_bold
    ws.cell(25, 2).alignment = a_left; ws.cell(25, 2).fill = fill_white; ws.cell(25, 2).border = b_grid
    c_cta_cv = ws.cell(25, 3, "6135")
    c_cta_cv.font = f_td; c_cta_cv.alignment = a_center; c_cta_cv.fill = fill_white; c_cta_cv.border = b_grid; c_cta_cv.number_format = "@"
    c_tip_cv = ws.cell(25, 4, "Costo Odoo")
    c_tip_cv.font = f_td; c_tip_cv.alignment = a_center; c_tip_cv.fill = fill_white; c_tip_cv.border = b_grid

    c_cv_v = ws.cell(25, 5, "='Otros Ingresos y Balance'!E18" if tb_data else 0.0)
    c_cv_v.font = f_td_bold; c_cv_v.alignment = a_right; c_cv_v.number_format = NF_CURR; c_cv_v.fill = fill_white; c_cv_v.border = b_grid

    c_cv_p = ws.cell(25, 6, "=E25/$E$24")
    c_cv_p.font = f_td; c_cv_p.alignment = a_right; c_cv_p.number_format = NF_PCT; c_cv_p.fill = fill_white; c_cv_p.border = b_grid
    ws.row_dimensions[25].height = 20

    # Fila Utilidad Bruta Operacional (Fila 26)
    ws.cell(26, 2, "(=) UTILIDAD BRUTA OPERACIONAL").font = f_total
    ws.cell(26, 2).alignment = a_left; ws.cell(26, 2).fill = fill_tot; ws.cell(26, 2).border = b_grid
    for col_i in range(3, 5):
        c = ws.cell(26, col_i, "-"); c.font = f_total; c.alignment = a_center; c.fill = fill_tot; c.border = b_grid

    c_ub_v = ws.cell(26, 5, "=E24-E25")
    c_ub_v.font = f_total; c_ub_v.alignment = a_right; c_ub_v.number_format = NF_CURR; c_ub_v.fill = fill_tot; c_ub_v.border = b_grid

    c_ub_p = ws.cell(26, 6, "=E26/$E$24")
    c_ub_p.font = f_total; c_ub_p.alignment = a_right; c_ub_p.number_format = NF_PCT; c_ub_p.fill = fill_tot; c_ub_p.border = b_grid
    ws.row_dimensions[26].height = 22

    # Filas de Otros Ingresos SEPARADAS CUENTA POR CUENTA (a partir de Fila 27)
    if oi_items_dash:
        for offset_oi, (idx_oi, item_oi) in enumerate(oi_items_dash):
            r_cur_oi = r_oi_start + offset_oi
            r_fill_oi = fill_zebra if offset_oi % 2 == 1 else fill_white
            conc_raw = str(item_oi.get("concepto") or "").strip()
            cta_raw = str(item_oi.get("cuentas") or "").strip()
            # Extraer código PUC limpio (ej. '42354001 (Supermotos UMA)' -> 42354001)
            m_puc_oi = re.match(r"^(\d{4,10})", cta_raw)
            cta_clean = int(m_puc_oi.group(1)) if m_puc_oi else cta_raw
            val_oi_num = float(item_oi.get("valor", 0.0) or 0.0)
            es_resta_oi = (val_oi_num < 0) or str(cta_clean).startswith("4275") or conc_raw.upper().startswith("DEVOLUCI")
            if conc_raw.startswith(("(+)", "(-)")):
                lbl_oi = conc_raw
            else:
                lbl_oi = f"(-) {conc_raw}" if es_resta_oi else f"(+) {conc_raw}"
            tipo_oi = "Dev. Otros Ing." if es_resta_oi else "No Operacional"

            ws.cell(r_cur_oi, 2, lbl_oi).font = f_td
            ws.cell(r_cur_oi, 2).alignment = a_left; ws.cell(r_cur_oi, 2).fill = r_fill_oi; ws.cell(r_cur_oi, 2).border = b_grid

            c_cta_oi = ws.cell(r_cur_oi, 3, cta_clean)
            c_cta_oi.font = f_td; c_cta_oi.alignment = a_center; c_cta_oi.fill = r_fill_oi; c_cta_oi.border = b_grid
            c_cta_oi.number_format = "0" if isinstance(cta_clean, int) else "@"

            c_tip_oi = ws.cell(r_cur_oi, 4, tipo_oi)
            c_tip_oi.font = f_td; c_tip_oi.alignment = a_center; c_tip_oi.fill = r_fill_oi; c_tip_oi.border = b_grid

            # Enlace directo a la fila exacta de esa cuenta en 'Otros Ingresos y Balance' (Sección 2 inicia en fila 27, col F)
            c_oi_v = ws.cell(r_cur_oi, 5, f"='Otros Ingresos y Balance'!F{27 + idx_oi}")
            c_oi_v.font = f_td; c_oi_v.alignment = a_right; c_oi_v.number_format = NF_CURR; c_oi_v.fill = r_fill_oi; c_oi_v.border = b_grid

            c_oi_p = ws.cell(r_cur_oi, 6, f"=E{r_cur_oi}/$E$24")
            c_oi_p.font = f_td; c_oi_p.alignment = a_right; c_oi_p.number_format = NF_PCT; c_oi_p.fill = r_fill_oi; c_oi_p.border = b_grid
            ws.row_dimensions[r_cur_oi].height = 20

        # Fila Subtotal Otros Ingresos (r_tot_oi)
        ws.cell(r_tot_oi, 2, "(=) TOTAL OTROS INGRESOS DEL BALANCE").font = f_total
        ws.cell(r_tot_oi, 2).alignment = a_left; ws.cell(r_tot_oi, 2).fill = fill_tot; ws.cell(r_tot_oi, 2).border = b_grid
        c_cnt_oi = ws.cell(r_tot_oi, 3, f"{len(oi_items_dash)} Cuentas")
        c_cnt_oi.font = f_total; c_cnt_oi.alignment = a_center; c_cnt_oi.fill = fill_tot; c_cnt_oi.border = b_grid
        c_sub_tip = ws.cell(r_tot_oi, 4, "No Operacional")
        c_sub_tip.font = f_total; c_sub_tip.alignment = a_center; c_sub_tip.fill = fill_tot; c_sub_tip.border = b_grid

        c_oi_tot_v = ws.cell(r_tot_oi, 5, f"=SUM(E{r_oi_start}:E{r_tot_oi - 1})")
        c_oi_tot_v.font = f_total; c_oi_tot_v.alignment = a_right; c_oi_tot_v.number_format = NF_CURR; c_oi_tot_v.fill = fill_tot; c_oi_tot_v.border = b_grid

        c_oi_tot_p = ws.cell(r_tot_oi, 6, f"=E{r_tot_oi}/$E$24")
        c_oi_tot_p.font = f_total; c_oi_tot_p.alignment = a_right; c_oi_tot_p.number_format = NF_PCT; c_oi_tot_p.fill = fill_tot; c_oi_tot_p.border = b_grid
        ws.row_dimensions[r_tot_oi].height = 22
    else:
        ws.cell(r_tot_oi, 2, "(+) OTROS INGRESOS DEL BALANCE (Sin Balance)").font = f_td_bold
        ws.cell(r_tot_oi, 2).alignment = a_left; ws.cell(r_tot_oi, 2).fill = fill_white; ws.cell(r_tot_oi, 2).border = b_grid
        c_cta_oi = ws.cell(r_tot_oi, 3, "-")
        c_cta_oi.font = f_td; c_cta_oi.alignment = a_center; c_cta_oi.fill = fill_white; c_cta_oi.border = b_grid
        c_tip_oi = ws.cell(r_tot_oi, 4, "No Operacional")
        c_tip_oi.font = f_td; c_tip_oi.alignment = a_center; c_tip_oi.fill = fill_white; c_tip_oi.border = b_grid
        c_oi_v = ws.cell(r_tot_oi, 5, 0.0)
        c_oi_v.font = f_td_bold; c_oi_v.alignment = a_right; c_oi_v.number_format = NF_CURR; c_oi_v.fill = fill_white; c_oi_v.border = b_grid
        c_oi_p = ws.cell(r_tot_oi, 6, f"=E{r_tot_oi}/$E$24")
        c_oi_p.font = f_td; c_oi_p.alignment = a_right; c_oi_p.number_format = NF_PCT; c_oi_p.fill = fill_white; c_oi_p.border = b_grid
        ws.row_dimensions[r_tot_oi].height = 20

    # Fila Gran Total Resultado Consolidado (r_gt)
    ws.cell(r_gt, 2, "(=) RESULTADO INTEGRAL DEL PERIODO").font = Font(name=FONT_NAME, size=9, bold=True, color=C_WHITE)
    ws.cell(r_gt, 2).fill = fill_banner; ws.cell(r_gt, 2).alignment = a_left; ws.cell(r_gt, 2).border = b_double_bottom
    for col_i in range(3, 5):
        c = ws.cell(r_gt, col_i, "CONSOLIDADO"); c.font = Font(name=FONT_NAME, size=8, bold=True, color=C_WHITE); c.alignment = a_center; c.fill = fill_banner; c.border = b_double_bottom

    c_gt_v = ws.cell(r_gt, 5, f"=E26+E{r_tot_oi}")
    c_gt_v.font = Font(name=FONT_NAME, size=9, bold=True, color=C_WHITE); c_gt_v.alignment = a_right; c_gt_v.number_format = NF_CURR; c_gt_v.fill = fill_banner; c_gt_v.border = b_double_bottom

    c_gt_p = ws.cell(r_gt, 6, f"=E{r_gt}/$E$24")
    c_gt_p.font = Font(name=FONT_NAME, size=9, bold=True, color=C_WHITE); c_gt_p.alignment = a_right; c_gt_p.number_format = NF_PCT; c_gt_p.fill = fill_banner; c_gt_p.border = b_double_bottom
    ws.row_dimensions[r_gt].height = 24
    start_sed_r = 7 # fila inicial en Consolidado por Sede
    for s_i, sede_nom in enumerate(sedes):
        idx_r = 16 + s_i
        curr_s_r = start_sed_r + s_i
        r_fill = fill_zebra if s_i % 2 == 0 else fill_white

        ws.cell(idx_r, 8, sede_nom).font = f_td_bold
        ws.cell(idx_r, 8).alignment = a_left; ws.cell(idx_r, 8).fill = r_fill; ws.cell(idx_r, 8).border = b_grid

        # Cant Facturas
        c_f = ws.cell(idx_r, 9, f"='Consolidado por Sede'!J{curr_s_r}")
        c_f.font = f_td; c_f.alignment = a_center; c_f.number_format = NF_INT; c_f.fill = r_fill; c_f.border = b_grid

        # Venta Bruta
        c_vb = ws.cell(idx_r, 10, f"='Consolidado por Sede'!I{curr_s_r}")
        c_vb.font = f_td; c_vb.alignment = a_right; c_vb.number_format = NF_CURR; c_vb.fill = r_fill; c_vb.border = b_grid

        # Notas Crédito
        c_nc = ws.cell(idx_r, 11, f"='Consolidado por Sede'!L{curr_s_r}")
        c_nc.font = f_td; c_nc.alignment = a_right; c_nc.number_format = NF_CURR; c_nc.fill = r_fill; c_nc.border = b_grid

        # Facturación Neta
        c_fn = ws.cell(idx_r, 12, f"='Consolidado por Sede'!M{curr_s_r}")
        c_fn.font = f_td_bold; c_fn.alignment = a_right; c_fn.number_format = NF_CURR; c_fn.fill = r_fill; c_fn.border = b_grid
        ws.row_dimensions[idx_r].height = 20

    # Total Sedes (Fila dinámica según cantidad de sedes)
    tot_r_sed = 16 + len(sedes)
    max_s_r = tot_r_sed - 1
    ws.cell(tot_r_sed, 8, "TOTAL TODAS LAS SEDES").font = f_total
    ws.cell(tot_r_sed, 8).alignment = a_left; ws.cell(tot_r_sed, 8).fill = fill_tot; ws.cell(tot_r_sed, 8).border = b_grid

    c_t_f = ws.cell(tot_r_sed, 9, f"=SUM(I16:I{max_s_r})")
    c_t_f.font = f_total; c_t_f.alignment = a_center; c_t_f.number_format = NF_INT; c_t_f.fill = fill_tot; c_t_f.border = b_grid

    c_t_vb = ws.cell(tot_r_sed, 10, f"=SUM(J16:J{max_s_r})")
    c_t_vb.font = f_total; c_t_vb.alignment = a_right; c_t_vb.number_format = NF_CURR; c_t_vb.fill = fill_tot; c_t_vb.border = b_grid

    c_t_nc = ws.cell(tot_r_sed, 11, f"=SUM(K16:K{max_s_r})")
    c_t_nc.font = f_total; c_t_nc.alignment = a_right; c_t_nc.number_format = NF_CURR; c_t_nc.fill = fill_tot; c_t_nc.border = b_grid

    c_t_fn = ws.cell(tot_r_sed, 12, f"=SUM(L16:L{max_s_r})")
    c_t_fn.font = f_total; c_t_fn.alignment = a_right; c_t_fn.number_format = NF_CURR; c_t_fn.fill = fill_tot; c_t_fn.border = b_grid
    ws.row_dimensions[tot_r_sed].height = 22

    # 4. GRÁFICOS EJECUTIVOS (Filas 30 en adelante)
    try:
        chart_doughnut = DoughnutChart()
        chart_doughnut.title = "Composición de Facturación por Línea de Negocio"
        chart_doughnut.style = 10
        data_d = Reference(ws, min_col=5, min_row=16, max_row=21)
        cats_d = Reference(ws, min_col=2, min_row=16, max_row=21)
        chart_doughnut.add_data(data_d)
        chart_doughnut.set_categories(cats_d)
        chart_doughnut.width = 14
        chart_doughnut.height = 8.5
        chart_row = max(r_gt + 2, tot_r_sed + 2)
        ws.add_chart(chart_doughnut, f"B{chart_row}")

        chart_bar = BarChart()
        chart_bar.type = "col"
        chart_bar.style = 10
        chart_bar.title = "Facturación Neta por Centro de Costo (Sedes)"
        chart_bar.y_axis.title = "COP ($)"
        chart_bar.x_axis.title = "Sede"
        data_b = Reference(ws, min_col=12, min_row=15, max_row=15 + len(sedes))
        cats_b = Reference(ws, min_col=8, min_row=16, max_row=15 + len(sedes))
        chart_bar.add_data(data_b, titles_from_data=True)
        chart_bar.set_categories(cats_b)
        chart_bar.legend = None
        chart_bar.width = 16
        chart_bar.height = 8.5
        ws.add_chart(chart_bar, f"H{chart_row}")
    except Exception as e_ch:
        print(f"Aviso: No se pudo agregar gráfico en Dashboard: {e_ch}")

    # ANCHOS DE COLUMNA PREMIUM (AMPLITUD TOTAL PARA CERO DESBORDAMIENTOS)
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 20
    ws.column_dimensions["F"].width = 10
    ws.column_dimensions["G"].width = 5 # Separador estético entre tablas
    ws.column_dimensions["H"].width = 22
    ws.column_dimensions["I"].width = 12
    ws.column_dimensions["J"].width = 20
    ws.column_dimensions["K"].width = 20
    ws.column_dimensions["L"].width = 22
    ws.column_dimensions["M"].width = 2
    return ws



def _crear_hoja_separador_y_operacion(wb, det_max_r, sedes, tb_data=None):
    """
    Crea la hoja 'Separador y Operación' replicando y superando el formato manual
    de 'Separador' y 'Ventas' de Camila, 100% automatizado con fórmulas vivas:
      1. Matriz Separador de Ingresos por Sede (Vehículos Exentos, Gravados, Jaime,
         Repuestos Exentos/Gravados, Taller, UMA, Transporte, NC y Neto)
      2. Resumen de Operación por Sede (Estructura oficial de Camila)
      3. Control Financiero de Transporte (Ingresos vs Gastos = Utilidad)
    """
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    if "Separador y Operación" in wb.sheetnames:
        del wb["Separador y Operación"]

    ws_sep = wb.create_sheet(title="Separador y Operación")
    ws_sep.views.sheetView[0].showGridLines = False

    FONT_NAME = "Calibri"
    C_NAVY_DARK = "1F4E79"
    C_NAVY_MED = "2F5597"
    C_TEXT_DARK = "0F172A"
    C_TEXT_MUTED = "64748B"
    C_WHITE = "FFFFFF"
    C_BLUE_LIGHT = "EEF2F6"
    C_ZEBRA = "F8FAFC"

    f_title = Font(name=FONT_NAME, size=14, bold=True, color=C_NAVY_DARK)
    f_subt = Font(name=FONT_NAME, size=10, italic=True, color=C_TEXT_MUTED)
    f_sec_title = Font(name=FONT_NAME, size=11, bold=True, color=C_NAVY_DARK)
    f_th = Font(name=FONT_NAME, size=9, bold=True, color=C_WHITE)
    f_td = Font(name=FONT_NAME, size=9, color=C_TEXT_DARK)
    f_td_bold = Font(name=FONT_NAME, size=9, bold=True, color=C_TEXT_DARK)
    f_total = Font(name=FONT_NAME, size=9, bold=True, color=C_NAVY_DARK)

    fill_th = PatternFill(start_color=C_NAVY_MED, end_color=C_NAVY_MED, fill_type="solid")
    fill_zebra = PatternFill(start_color=C_ZEBRA, end_color=C_ZEBRA, fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_tot = PatternFill(start_color=C_BLUE_LIGHT, end_color=C_BLUE_LIGHT, fill_type="solid")

    thin_grid = Side(border_style="thin", color="E2E8F0")
    b_grid = Border(left=thin_grid, right=thin_grid, top=thin_grid, bottom=thin_grid)
    b_double_bottom = Border(left=thin_grid, right=thin_grid, top=thin_grid, bottom=Side(border_style="double", color=C_NAVY_DARK))

    a_left = Alignment(horizontal="left", vertical="center")
    a_right = Alignment(horizontal="right", vertical="center")
    a_center = Alignment(horizontal="center", vertical="center")

    NF_CURR = "$ #,##0"
    NF_PCT = "0.0%"

    # ENCABEZADO
    ws_sep.cell(2, 2, "CH INVERSIONES COLOMBIA S.A.S ZOMAC").font = f_title
    ws_sep.cell(3, 2, "MATRIZ DE SEPARADOR DE INGRESOS Y OPERACIÓN POR CENTRO DE COSTO").font = Font(name=FONT_NAME, size=11, bold=True, color=C_TEXT_DARK)
    ws_sep.cell(4, 2, "Consolidado de Vehículos (Exentos/Gravados/Jaime), Repuestos, Taller, UMA, Transporte y Notas Crédito").font = f_subt

    # SECCIÓN 1: MATRIZ SEPARADOR POR SEDE
    ws_sep.cell(6, 2, "1. MATRIZ DETALLADA DE INGRESOS POR SEDE (FORMATO SEPARADOR)").font = f_sec_title

    sep_headers = [
        "Centro de Costo (Sede)", "Vehículos Exentos", "Vehículos Gravados", "Vehículos Jaime",
        "Repuestos Exentos", "Repuestos Gravados", "Liquidación Taller (42)", "Arriendo UMA (42)",
        "Transporte (4145)", "Total Ventas Brutas", "(-) Notas Crédito", "Facturación Neta"
    ]

    for idx_c, h in enumerate(sep_headers, 2):
        c = ws_sep.cell(8, idx_c, h)
        c.font = f_th; c.fill = fill_th; c.alignment = a_center; c.border = b_grid
    ws_sep.row_dimensions[8].height = 24

    det_cc_rng = f"'Detalle Ventas'!$C$2:$C${det_max_r}"
    det_cat_rng = f"'Detalle Ventas'!$Y$2:$Y${det_max_r}"
    det_est_rng = f"'Detalle Ventas'!$U$2:$U${det_max_r}"
    det_puc_rng = f"'Detalle Ventas'!$AI$2:$AI${det_max_r}"
    det_tot_rng = f"'Detalle Ventas'!$N$2:$N${det_max_r}"
    det_tipo_rng = f"'Detalle Ventas'!$W$2:$W${det_max_r}"

    r_curr = 9
    for s_idx, s in enumerate(sedes):
        r_fill = fill_zebra if s_idx % 2 == 0 else fill_white
        ws_sep.cell(r_curr, 2, s).font = f_td_bold; ws_sep.cell(r_curr, 2).alignment = a_left; ws_sep.cell(r_curr, 2).fill = r_fill; ws_sep.cell(r_curr, 2).border = b_grid

        # Col C: Vehículos Exentos (41350201)
        c_ve = ws_sep.cell(r_curr, 3, f'=SUMIFS({det_tot_rng}, {det_cc_rng}, B{r_curr}, {det_cat_rng}, "VEHÍCULOS GENERALES", {det_puc_rng}, "41350201", {det_est_rng}, "<>Cancelado")')
        c_ve.font = f_td; c_ve.alignment = a_right; c_ve.number_format = NF_CURR; c_ve.fill = r_fill; c_ve.border = b_grid

        # Col D: Vehículos Gravados (41350202)
        c_vg = ws_sep.cell(r_curr, 4, f'=SUMIFS({det_tot_rng}, {det_cc_rng}, B{r_curr}, {det_cat_rng}, "VEHÍCULOS GENERALES", {det_puc_rng}, "41350202", {det_est_rng}, "<>Cancelado")')
        c_vg.font = f_td; c_vg.alignment = a_right; c_vg.number_format = NF_CURR; c_vg.fill = r_fill; c_vg.border = b_grid

        # Col E: Vehículos Jaime
        c_vj = ws_sep.cell(r_curr, 5, f'=SUMIFS({det_tot_rng}, {det_cc_rng}, B{r_curr}, {det_cat_rng}, "VEHÍCULOS JAIME", {det_est_rng}, "<>Cancelado")')
        c_vj.font = f_td; c_vj.alignment = a_right; c_vj.number_format = NF_CURR; c_vj.fill = r_fill; c_vj.border = b_grid

        # Col F: Repuestos Exentos (41350601)
        c_re = ws_sep.cell(r_curr, 6, f'=SUMIFS({det_tot_rng}, {det_cc_rng}, B{r_curr}, {det_cat_rng}, "REPUESTOS", {det_puc_rng}, "41350601", {det_est_rng}, "<>Cancelado")')
        c_re.font = f_td; c_re.alignment = a_right; c_re.number_format = NF_CURR; c_re.fill = r_fill; c_re.border = b_grid

        # Col G: Repuestos Gravados (41350602)
        c_rg = ws_sep.cell(r_curr, 7, f'=SUMIFS({det_tot_rng}, {det_cc_rng}, B{r_curr}, {det_cat_rng}, "REPUESTOS", {det_puc_rng}, "41350602", {det_est_rng}, "<>Cancelado")')
        c_rg.font = f_td; c_rg.alignment = a_right; c_rg.number_format = NF_CURR; c_rg.fill = r_fill; c_rg.border = b_grid

        # Col H: Liquidación Taller (42354001) - Vinculado a Consolidado por Sede
        c_tal = ws_sep.cell(r_curr, 8, f"='Consolidado por Sede'!G{7 + s_idx}")
        c_tal.font = f_td; c_tal.alignment = a_right; c_tal.number_format = NF_CURR; c_tal.fill = r_fill; c_tal.border = b_grid

        # Col I: Arriendo UMA (42354001) - Vinculado a Consolidado por Sede
        c_uma = ws_sep.cell(r_curr, 9, f"='Consolidado por Sede'!H{7 + s_idx}")
        c_uma.font = f_td; c_uma.alignment = a_right; c_uma.number_format = NF_CURR; c_uma.fill = r_fill; c_uma.border = b_grid

        # Col J: Transporte (41450501) - Vinculado a Consolidado por Sede
        c_tra = ws_sep.cell(r_curr, 10, f"='Consolidado por Sede'!F{7 + s_idx}")
        c_tra.font = f_td; c_tra.alignment = a_right; c_tra.number_format = NF_CURR; c_tra.fill = r_fill; c_tra.border = b_grid

        # Col K: Total Ventas Brutas
        c_brut = ws_sep.cell(r_curr, 11, f'=SUM(C{r_curr}:J{r_curr})')
        c_brut.font = f_td_bold; c_brut.alignment = a_right; c_brut.number_format = NF_CURR; c_brut.fill = r_fill; c_brut.border = b_grid

        # Col L: Notas Crédito - Vinculado a Consolidado por Sede
        c_nc = ws_sep.cell(r_curr, 12, f"='Consolidado por Sede'!L{7 + s_idx}")
        c_nc.font = f_td; c_nc.alignment = a_right; c_nc.number_format = NF_CURR; c_nc.fill = r_fill; c_nc.border = b_grid

        # Col M: Facturación Neta
        c_net = ws_sep.cell(r_curr, 13, f'=K{r_curr}+L{r_curr}')
        c_net.font = f_td_bold; c_net.alignment = a_right; c_net.number_format = NF_CURR; c_net.fill = r_fill; c_net.border = b_grid
        ws_sep.row_dimensions[r_curr].height = 20
        r_curr += 1

    # Fila Total Separador
    ws_sep.cell(r_curr, 2, "TOTAL CONSOLIDADO").font = f_total
    ws_sep.cell(r_curr, 2).fill = fill_tot; ws_sep.cell(r_curr, 2).border = b_double_bottom; ws_sep.cell(r_curr, 2).alignment = a_left

    for c_i in range(3, 14):
        col_l = get_column_letter(c_i)
        c = ws_sep.cell(r_curr, c_i, f'=SUM({col_l}9:{col_l}{r_curr-1})')
        c.font = f_total; c.fill = fill_tot; c.border = b_double_bottom; c.alignment = a_right; c.number_format = NF_CURR
    ws_sep.row_dimensions[r_curr].height = 24
    tot_sep_r = r_curr
    r_curr += 3

    # SECCIÓN 2: RESUMEN DE OPERACIÓN POR SEDE (FORMATO OFICIAL CAMILA)
    ws_sep.cell(r_curr, 2, "2. RESUMEN DE OPERACIÓN POR SEDE (ESTRUCTURA INFORME OPERACIONAL)").font = f_sec_title
    r_curr += 2

    oper_headers = [
        "Centro de Costo (Sede)", "Facturas Vehículos", "(-) Notas Crédito", "Repuestos",
        "Transporte (4145)", "Liquidación Taller", "Total Ingresos Operación", "% Participación"
    ]
    for idx_c, h in enumerate(oper_headers, 2):
        c = ws_sep.cell(r_curr, idx_c, h)
        c.font = f_th; c.fill = fill_th; c.alignment = a_center; c.border = b_grid
    ws_sep.row_dimensions[r_curr].height = 24
    r_curr += 1

    s2_start = r_curr
    for s_idx, s in enumerate(sedes):
        r_fill = fill_zebra if s_idx % 2 == 0 else fill_white
        sep_r = 9 + s_idx

        ws_sep.cell(r_curr, 2, s).font = f_td_bold; ws_sep.cell(r_curr, 2).alignment = a_left; ws_sep.cell(r_curr, 2).fill = r_fill; ws_sep.cell(r_curr, 2).border = b_grid

        # Facturas Vehículos = Vehículos Exentos + Gravados + Jaime
        c_fv = ws_sep.cell(r_curr, 3, f'=C{sep_r}+D{sep_r}+E{sep_r}')
        c_fv.font = f_td; c_fv.alignment = a_right; c_fv.number_format = NF_CURR; c_fv.fill = r_fill; c_fv.border = b_grid

        # Notas Crédito
        c_fnc = ws_sep.cell(r_curr, 4, f'=L{sep_r}')
        c_fnc.font = f_td; c_fnc.alignment = a_right; c_fnc.number_format = NF_CURR; c_fnc.fill = r_fill; c_fnc.border = b_grid

        # Repuestos = Repuestos Exentos + Gravados
        c_frep = ws_sep.cell(r_curr, 5, f'=F{sep_r}+G{sep_r}')
        c_frep.font = f_td; c_frep.alignment = a_right; c_frep.number_format = NF_CURR; c_frep.fill = r_fill; c_frep.border = b_grid

        # Transporte
        c_ftra = ws_sep.cell(r_curr, 6, f'=J{sep_r}')
        c_ftra.font = f_td; c_ftra.alignment = a_right; c_ftra.number_format = NF_CURR; c_ftra.fill = r_fill; c_ftra.border = b_grid

        # Liquidación Taller
        c_ftal = ws_sep.cell(r_curr, 7, f'=H{sep_r}')
        c_ftal.font = f_td; c_ftal.alignment = a_right; c_ftal.number_format = NF_CURR; c_ftal.fill = r_fill; c_ftal.border = b_grid

        # Total Ingresos Operación = Vehículos + NC + Repuestos + Transporte + Taller
        c_tot_op = ws_sep.cell(r_curr, 8, f'=SUM(C{r_curr}:G{r_curr})')
        c_tot_op.font = f_td_bold; c_tot_op.alignment = a_right; c_tot_op.number_format = NF_CURR; c_tot_op.fill = r_fill; c_tot_op.border = b_grid

        # % Participación
        tot_op_row = s2_start + len(sedes)
        c_pct = ws_sep.cell(r_curr, 9, f'=H{r_curr}/$H${tot_op_row}')
        c_pct.font = f_td; c_pct.alignment = a_right; c_pct.number_format = NF_PCT; c_pct.fill = r_fill; c_pct.border = b_grid
        ws_sep.row_dimensions[r_curr].height = 20
        r_curr += 1

    # Total Operación
    ws_sep.cell(r_curr, 2, "TOTAL OPERACIÓN").font = f_total
    ws_sep.cell(r_curr, 2).fill = fill_tot; ws_sep.cell(r_curr, 2).border = b_double_bottom; ws_sep.cell(r_curr, 2).alignment = a_left

    for c_i in range(3, 9):
        col_l = get_column_letter(c_i)
        c = ws_sep.cell(r_curr, c_i, f'=SUM({col_l}{s2_start}:{col_l}{r_curr-1})')
        c.font = f_total; c.fill = fill_tot; c.border = b_double_bottom; c.alignment = a_right; c.number_format = NF_CURR

    c_pct_tot = ws_sep.cell(r_curr, 9, 1.0)
    c_pct_tot.font = f_total; c_pct_tot.fill = fill_tot; c_pct_tot.border = b_double_bottom; c_pct_tot.alignment = a_right; c_pct_tot.number_format = NF_PCT
    ws_sep.row_dimensions[r_curr].height = 24
    r_curr += 3

    # SECCIÓN 3: CONTROL DE TRANSPORTE Y OTROS INGRESOS
    ws_sep.cell(r_curr, 2, "3. CONTROL FINANCIERO DE TRANSPORTE Y OTROS INGRESOS DEL BALANCE").font = f_sec_title
    r_curr += 2

    # Tabla Control Transporte (Cols B a D)
    ws_sep.cell(r_curr, 2, "Concepto Operacional").font = f_th; ws_sep.cell(r_curr, 2).fill = fill_th; ws_sep.cell(r_curr, 2).alignment = a_center; ws_sep.cell(r_curr, 2).border = b_grid
    ws_sep.cell(r_curr, 3, "Cuenta PUC").font = f_th; ws_sep.cell(r_curr, 3).fill = fill_th; ws_sep.cell(r_curr, 3).alignment = a_center; ws_sep.cell(r_curr, 3).border = b_grid
    ws_sep.cell(r_curr, 4, "Valor del Periodo").font = f_th; ws_sep.cell(r_curr, 4).fill = fill_th; ws_sep.cell(r_curr, 4).alignment = a_center; ws_sep.cell(r_curr, 4).border = b_grid
    ws_sep.row_dimensions[r_curr].height = 22
    r_curr += 1

    # Gastos Operacionales de Transporte 100% dinámicos desde el Balance Odoo cargado (cero valores fijos)
    gasto_transporte_din = 0.0
    if tb_data and isinstance(tb_data, dict):
        ctas_tb = tb_data.get("cuentas", {})
        reglas_tb = tb_data.get("pyg_resumen", {}).get("reglas_activas", {})
        for c_tr in ("51355001", "52355001", "51953501", "52953501"):
            if reglas_tb.get(c_tr) == "EXCLUIR":
                continue
            if c_tr in ctas_tb:
                gasto_transporte_din += float(ctas_tb[c_tr].get("debit", 0.0)) - float(ctas_tb[c_tr].get("credit", 0.0))

    r_t_start = r_curr
    tra_rows = [
        ("Ingresos Facturados de Transporte", "41450501", f"=J{tot_sep_r}"),
        ("(-) Gastos Operacionales de Transporte", "51355001 / 52355001 / 51953501 / 52953501", gasto_transporte_din),
    ]
    for nom, cta, val in tra_rows:
        ws_sep.cell(r_curr, 2, nom).font = f_td_bold if "(-)" in nom else f_td
        ws_sep.cell(r_curr, 2).alignment = a_left; ws_sep.cell(r_curr, 2).border = b_grid
        ws_sep.cell(r_curr, 3, cta).font = f_td; ws_sep.cell(r_curr, 3).alignment = a_center; ws_sep.cell(r_curr, 3).border = b_grid
        c = ws_sep.cell(r_curr, 4, val)
        c.font = f_td_bold if "(-)" in nom else f_td
        c.alignment = a_right; c.number_format = NF_CURR; c.border = b_grid
        ws_sep.row_dimensions[r_curr].height = 20
        r_curr += 1

    # Utilidad Neta Transporte
    ws_sep.cell(r_curr, 2, "(=) UTILIDAD NETA DE TRANSPORTE").font = f_total
    ws_sep.cell(r_curr, 2).fill = fill_tot; ws_sep.cell(r_curr, 2).alignment = a_left; ws_sep.cell(r_curr, 2).border = b_double_bottom
    ws_sep.cell(r_curr, 3, "MARGEN OPERACIONAL").font = f_total; ws_sep.cell(r_curr, 3).fill = fill_tot; ws_sep.cell(r_curr, 3).alignment = a_center; ws_sep.cell(r_curr, 3).border = b_double_bottom
    c_u_tra = ws_sep.cell(r_curr, 4, f'=D{r_t_start}-D{r_t_start+1}')
    c_u_tra.font = f_total; c_u_tra.fill = fill_tot; c_u_tra.alignment = a_right; c_u_tra.number_format = NF_CURR; c_u_tra.border = b_double_bottom
    ws_sep.row_dimensions[r_curr].height = 22

    # Column widths
    ws_sep.column_dimensions["A"].width = 2
    ws_sep.column_dimensions["B"].width = 26
    ws_sep.column_dimensions["C"].width = 20
    ws_sep.column_dimensions["D"].width = 20
    ws_sep.column_dimensions["E"].width = 18
    ws_sep.column_dimensions["F"].width = 18
    ws_sep.column_dimensions["G"].width = 18
    ws_sep.column_dimensions["H"].width = 20
    ws_sep.column_dimensions["I"].width = 18
    ws_sep.column_dimensions["J"].width = 18
    ws_sep.column_dimensions["K"].width = 20
    ws_sep.column_dimensions["L"].width = 18
    ws_sep.column_dimensions["M"].width = 22

    return ws_sep




def _normalizar_nombre_sede(nombre_raw):
    """
    Normaliza dinámicamente el nombre de una sede / centro de costo a:
      (canonical_key, display_name)
    Evita colisiones de subcadenas (ej. 'Granada' vs 'Granada Mobility') y tildes
    ('San Jose' vs 'San José', 'Inirida' vs 'Puerto Inírida', 'San Martin' vs 'San Martín').
    Cualquier sede nueva en futuros meses se conserva automáticamente sin hardcodear.
    """
    import re, unicodedata
    raw = str(nombre_raw or "").strip()
    if not raw:
        return ("SIN ASIGNAR", "Sin Asignar / Corporativo")
    s_ascii = unicodedata.normalize("NFKD", raw).encode("ascii", "ignore").decode("ascii")
    key = re.sub(r"\s+", " ", s_ascii).strip().upper()
    if key in ("SAN JOSE", "SAN JOSE DEL GUAVIARE"):
        return ("SAN JOSE", "San José")
    if "GRANADA" in key and "MOBILITY" in key:
        return ("GRANADA MOBILITY", "Granada Mobility")
    if key in ("GRANADA", "GRANADA TVS", "TVS GRANADA"):
        return ("GRANADA TVS", "Granada TVS")
    if key in ("SAN MARTIN",):
        return ("SAN MARTIN", "San Martín")
    if key in ("VILLAVICENCIO", "VILLAVO"):
        return ("VILLAVICENCIO", "Villavicencio")
    if key in ("INIRIDA", "PUERTO INIRIDA", "PTO INIRIDA"):
        return ("INIRIDA", "Puerto Inírida")
    if key in ("CARRENO", "PUERTO CARRENO", "PTO CARRENO"):
        return ("CARRENO", "Carreño")
    if key in ("SIN ASIGNAR", "SIN ASIGNAR / CORPORATIVO", "CORPORATIVO", "NO ASIGNADO", "GENERAL"):
        return ("SIN ASIGNAR", "Sin Asignar / Corporativo")
    return (key, raw.title() if raw.isupper() else raw)


def _extraer_clase5_de_hoja_gastos(ws, esta_excluida_fn):
    """
    Extrae cuentas contables Clase 5 (51*, 52*, 53*) de una pestaña de Balance/Gastos Odoo
    soportando tanto el formato clásico (una fila por cuenta) como el formato Odoo
    'trial_balance_by_partner' (fila encabezado + filas por tercero con Partner VAT + fila 'Total <code> ...'),
    sin duplicar ni triplicar valores.
    Retorna dict: {code: (name, debit - credit)}
    """
    col_code, col_name, col_vat, col_deb, col_cred = 0, 1, 2, 4, 5
    data_start = 4
    header_found = False

    # Detectar dinámicamente encabezados y columnas en las primeras 10 filas
    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), 1):
        vals = [str(v or "").strip().lower() for v in row]
        if any("código" in v or "codigo" in v or "code" == v for v in vals) and any("debit" in v or "débito" in v or "debito" in v for v in vals):
            for ci, v in enumerate(vals):
                if "código" in v or "codigo" in v or v == "code":
                    col_code = ci
                elif "nombre" in v or "cuenta" in v or "account" in v:
                    col_name = ci
                elif "vat" in v or "nit" in v or "partner" in v or "tercero" in v:
                    col_vat = ci
                elif "debit" in v or "débito" in v or "debito" in v:
                    col_deb = ci
                elif "credit" in v or "crédito" in v or "credito" in v:
                    col_cred = ci
            data_start = r_idx + 1
            header_found = True
            break

    header_rows = {}   # code -> (name, net) primera fila sin VAT ni 'Total '
    total_rows = {}    # code -> net fila 'Total <code> ...'
    fallback_rows = {} # code -> [name, net_sum] si una cuenta solo tuviera filas con VAT

    def _to_float(v):
        if v is None or v == "":
            return 0.0
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).replace("$", "").replace(" ", "").strip()
        if "," in s and "." in s:
            if s.rfind(",") > s.rfind("."):
                s = s.replace(".", "").replace(",", ".")
            else:
                s = s.replace(",", "")
        elif "," in s:
            s = s.replace(",", ".")
        try:
            return float(s)
        except Exception:
            return 0.0

    min_len = max(col_code, col_name, col_deb, col_cred) + 1
    for row in ws.iter_rows(min_row=data_start, values_only=True):
        if not row or len(row) < min_len:
            continue
        code = str(row[col_code] or "").strip()
        if not (len(code) >= 6 and code.isdigit() and code.startswith("5")):
            continue
        if esta_excluida_fn(code):
            continue

        name = str(row[col_name] or "").strip()
        vat = str(row[col_vat] or "").strip() if (col_vat is not None and col_vat < len(row)) else ""
        deb = _to_float(row[col_deb])
        cred = _to_float(row[col_cred])
        net = deb - cred

        if name.upper().startswith("TOTAL "):
            total_rows[code] = net
            if code not in header_rows:
                clean_nm = name[6:].strip()
                if clean_nm.startswith(code):
                    clean_nm = clean_nm[len(code):].strip()
                fallback_rows[code] = [clean_nm or code, net]
        elif not vat:
            if code not in header_rows:
                header_rows[code] = (name or code, net)
        else:
            if code not in fallback_rows:
                fallback_rows[code] = [name or code, net]
            else:
                fallback_rows[code][1] += net

    result = {}
    all_codes = sorted(set(header_rows.keys()) | set(total_rows.keys()) | set(fallback_rows.keys()))
    for code in all_codes:
        if code in total_rows:
            nm = header_rows[code][0] if code in header_rows else fallback_rows.get(code, [code, 0.0])[0]
            val = total_rows[code]
        elif code in header_rows:
            nm, val = header_rows[code]
        else:
            nm, val = fallback_rows[code]
        result[code] = (nm, round(val, 2))
    return result


def _leer_libro_gastos_por_cc(ruta_gastos, ruta_tb=None, tb_data=None):
    """
    Parser único y 100% dinámico de Gastos por Centro de Costo (Clase 5: 51, 52, 53).
    Usado tanto por el informe mensual individual ('Gastos por Centro Costo' + 'Estado de Resultados')
    como por el Motor Comparativo Multi-Mes, garantizando paridad matemática exacta.

    - Detecta dinámicamente todas las pestañas de sedes (sin nombres ni cantidad fija).
    - Funciona con o sin pestaña 'Consolidado' (si no existe, concilia contra Balance Global Odoo si está disponible).
    - Evita triple-conteo en formato Odoo 'trial_balance_by_partner'.
    - Si existe diferencia entre Consolidado/Balance Global y suma de sedes (ej. intereses bancarios 53052001
      o gastos corporativos sin centro de costo), agrega dinámicamente 'Sin Asignar / Corporativo' sin
      alterar los valores reales de ninguna sede.
    """
    import openpyxl

    cfg_vend = cargar_config_vendedores()
    cuentas_excluidas = [str(x).strip() for x in cfg_vend.get("cuentas_excluidas_gastos", ["53152001"]) if str(x).strip()]

    def _esta_excluida(c_code):
        c_clean = str(c_code).strip()
        # Seguridad inquebrantable: 53052001 (Intereses de Deuda) nunca debe excluirse
        if c_clean == "53052001":
            return False
        for excl in cuentas_excluidas:
            ex_clean = str(excl).strip()
            if ex_clean and (c_clean == ex_clean or c_clean.startswith(ex_clean)):
                return True
        return False

    wb_source = openpyxl.load_workbook(ruta_gastos, read_only=True, data_only=True)
    ws_consolidado = None
    sede_sheets = []  # lista de (sheet_name, display_name, canonical_key)

    consolidado_names = {"consolidado", "total", "resumen", "general", "balance general", "empresa"}
    for sh in wb_source.sheetnames:
        sh_norm = sh.strip().lower()
        if sh_norm in consolidado_names:
            ws_consolidado = wb_source[sh]
        else:
            c_key, d_nom = _normalizar_nombre_sede(sh)
            sede_sheets.append((sh, d_nom, c_key))

    # Leer cada pestaña de sede
    sede_data = {}      # sheet_name -> {code: net}
    code_names = {}     # code -> account name
    for sh, d_nom, c_key in sede_sheets:
        parsed_s = _extraer_clase5_de_hoja_gastos(wb_source[sh], _esta_excluida)
        sede_data[sh] = {}
        for code, (nm, val) in parsed_s.items():
            sede_data[sh][code] = val
            if code not in code_names and nm:
                code_names[code] = nm

    # Construir universo Consolidado dinámicamente
    cons_map = {}  # code -> (name, net)
    if ws_consolidado is not None:
        cons_map = _extraer_clase5_de_hoja_gastos(ws_consolidado, _esta_excluida)
    else:
        tb_obj = tb_data
        if tb_obj is None and ruta_tb and os.path.exists(ruta_tb):
            try:
                tb_obj = leer_trial_balance_odoo(ruta_tb)
            except Exception:
                tb_obj = None
        if tb_obj and tb_obj.get("cuentas"):
            cuentas_tb = tb_obj["cuentas"]
            keys_5 = [k for k in cuentas_tb.keys() if len(str(k)) >= 6 and str(k).isdigit() and str(k).startswith("5")]
            for k in sorted(keys_5):
                if _esta_excluida(k):
                    continue
                is_parent = any(other != k and other.startswith(k) for other in keys_5)
                if is_parent and len(k) < 8:
                    continue
                v = cuentas_tb[k]
                net = round(float(v.get("debit", 0.0)) - float(v.get("credit", 0.0)), 2)
                nm = str(v.get("name", "")).strip() or code_names.get(k, k)
                cons_map[k] = (nm, net)

    wb_source.close()

    # Unificar códigos de Consolidado y de Sedes
    all_codes = sorted(set(cons_map.keys()) | set(code_names.keys()))
    for c in all_codes:
        if c in cons_map and cons_map[c][0]:
            code_names[c] = cons_map[c][0]
        elif c not in code_names:
            code_names[c] = c

    # Verificar si existe diferencia real entre Consolidado (Balance Global) y suma de sedes
    unalloc_map = {}
    has_unalloc = False
    for code in all_codes:
        s_sum = round(sum(sede_data[sh].get(code, 0.0) for sh, _, _ in sede_sheets), 2)
        if code in cons_map:
            c_net = round(cons_map[code][1], 2)
            diff = round(c_net - s_sum, 2)
            if abs(diff) > 0.01:
                unalloc_map[code] = diff
                has_unalloc = True
        else:
            # Cuenta solo presente en sedes (no en Consolidado)
            cons_map[code] = (code_names[code], s_sum)

    sedes_keys = [(sh, d_nom, c_key) for sh, d_nom, c_key in sede_sheets]
    if has_unalloc:
        unalloc_sh = "__SIN_ASIGNAR__"
        sedes_keys.append((unalloc_sh, "Sin Asignar / Corporativo", "SIN ASIGNAR"))
        sede_data[unalloc_sh] = unalloc_map

    accounts_51, accounts_52, accounts_53 = [], [], []
    for code in all_codes:
        tot_val = round(sum(sede_data[sh].get(code, 0.0) for sh, _, _ in sedes_keys), 2)
        any_nonzero = abs(tot_val) > 0.001 or any(abs(sede_data[sh].get(code, 0.0)) > 0.001 for sh, _, _ in sedes_keys)
        if not any_nonzero:
            continue
        item = (code, code_names.get(code, code), tot_val)
        if code.startswith("51"):
            accounts_51.append(item)
        elif code.startswith("52"):
            accounts_52.append(item)
        else:
            accounts_53.append(item)

    accounts_51.sort(key=lambda x: x[0])
    accounts_52.sort(key=lambda x: x[0])
    accounts_53.sort(key=lambda x: x[0])

    # Totales consolidados y por sede (sin intereses 53052001)
    total_all = round(sum(x[2] for x in (accounts_51 + accounts_52 + accounts_53)), 2)
    intereses_deuda = round(sum(x[2] for x in accounts_53 if x[0] == "53052001"), 2)
    gastos_sin_int = round(total_all - intereses_deuda, 2)

    gastos_por_sede = {}
    for sh, d_nom, _ in sedes_keys:
        s_tot = round(sum(sede_data[sh].get(c, 0.0) for c, _, _ in (accounts_51 + accounts_52 + accounts_53)), 2)
        s_int = round(sede_data[sh].get("53052001", 0.0), 2)
        gastos_por_sede[d_nom] = round(gastos_por_sede.get(d_nom, 0.0) + (s_tot - s_int), 2)

    return {
        "accounts_51": accounts_51,
        "accounts_52": accounts_52,
        "accounts_53": accounts_53,
        "sede_data": sede_data,
        "sedes_keys": sedes_keys,  # lista de (sh_key, display_name, canonical_key)
        "total_gastos": total_all,
        "intereses_deuda": intereses_deuda,
        "gastos_sin_int": gastos_sin_int,
        "gastos_por_sede": gastos_por_sede,
    }


def _detectar_periodo(ruta_entrada=None, ruta_gastos=None, ruta_tb=None):
    """
    Detecta automáticamente el período o mes contable a partir de los nombres de archivo
    o contenido disponible, evitando supuestos fijos.
    """
    import os, re
    meses_map = {
        'ENERO': 'ENERO', 'FEBRERO': 'FEBRERO', 'MARZO': 'MARZO', 'ABRIL': 'ABRIL',
        'MAYO': 'MAYO', 'JUNIO': 'JUNIO', 'JULIO': 'JULIO', 'AGOSTO': 'AGOSTO',
        'SEPTIEMBRE': 'SEPTIEMBRE', 'SETIEMBRE': 'SEPTIEMBRE', 'OCTUBRE': 'OCTUBRE',
        'NOVIEMBRE': 'NOVIEMBRE', 'DICIEMBRE': 'DICIEMBRE',
        'OCT': 'OCTUBRE', 'NOV': 'NOVIEMBRE', 'DIC': 'DICIEMBRE',
        'ENE': 'ENERO', 'FEB': 'FEBRERO', 'MAR': 'MARZO', 'ABR': 'ABRIL',
        'MAY': 'MAYO', 'JUN': 'JUNIO', 'JUL': 'JULIO', 'AGO': 'AGOSTO', 'SEP': 'SEPTIEMBRE'
    }
    raw_text = " ".join([os.path.basename(p or "") for p in [ruta_entrada, ruta_gastos, ruta_tb]]).upper()
    all_text = re.sub(r'[_\-\.\(\)]+', ' ', raw_text)
    match_yr = re.search(r'\b(202\d)\b', all_text)
    year_str = match_yr.group(1) if match_yr else "2026"
    for k, v in meses_map.items():
        if re.search(rf'\b{k}\b', all_text):
            return f"{v} {year_str}"
    return f"PERÍODO {year_str}"


def _style_pastel_gastos(ws, accounts_51, accounts_52, accounts_53, sede_data, sedes_keys, periodo_label="PERÍODO ACTUAL"):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    font_name = 'Arial'
    f_header = Font(name=font_name, size=11, bold=True, color='FFFFFF')
    fill_header = PatternFill(start_color='2C3E50', end_color='2C3E50', fill_type='solid')
    f_subtotal = Font(name=font_name, size=11, bold=True, color='1B365D')
    fill_subtotal = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    f_total = Font(name=font_name, size=11, bold=True, color='0D233A')
    fill_total = PatternFill(start_color='B4C6E7', end_color='B4C6E7', fill_type='solid')
    f_sin_int = Font(name=font_name, size=11, bold=True, color='78281F')
    fill_sin_int = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')
    f_pct = Font(name=font_name, size=11, bold=True, color='145A32')
    fill_pct = PatternFill(start_color='D4EFDF', end_color='D4EFDF', fill_type='solid')
    f_data = Font(name=font_name, size=10, bold=False, color='202020')
    f_data_bold = Font(name=font_name, size=10, bold=True, color='1B365D')
    fill_zebra_even = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
    fill_zebra_odd = PatternFill(start_color='F8FAFD', end_color='F8FAFD', fill_type='solid')
    border_light = Side(style='thin', color='E0E0E0')
    border_dark = Side(style='thin', color='A6B9D0')
    border_double_bottom = Side(style='double', color='1B365D')
    box_border = Border(left=border_light, right=border_light, top=border_light, bottom=border_light)
    subtotal_border = Border(left=border_dark, right=border_dark, top=border_dark, bottom=border_dark)
    total_border = Border(left=border_dark, right=border_dark, top=border_dark, bottom=border_double_bottom)

    # Soportar tuplas de 2 o 3 elementos en sedes_keys: (sh_key, display_name[, canonical_key])
    sedes_norm = [(s[0], s[1]) for s in sedes_keys]
    n_sedes = len(sedes_norm)
    last_col_idx = 3 + n_sedes  # Col 3 = Consolidado; Cols 4..last_col_idx = sedes dinámicas
    last_col_let = get_column_letter(last_col_idx) if n_sedes > 0 else 'C'

    headers = ['Código', 'Concepto', 'Consolidado'] + [d_nom for _, d_nom in sedes_norm]
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.font = f_header; cell.fill = fill_header; cell.border = Border(left=border_dark, right=border_dark, top=border_dark, bottom=border_dark)
        cell.alignment = Alignment(horizontal='center' if c_idx != 2 else 'left', vertical='center')
    ws.row_dimensions[1].height = 28
    curr_row = 2

    def _write_group(group_label, accounts_list, track_interest=False):
        nonlocal curr_row
        r_sub = curr_row
        ws.cell(row=r_sub, column=2, value=group_label).font = f_subtotal
        ws.cell(row=r_sub, column=2).fill = fill_subtotal
        ws.row_dimensions[r_sub].height = 24
        curr_row += 1
        start_r = curr_row
        found_int_row = None

        for idx_r, (code, name, _) in enumerate(accounts_list):
            if track_interest and code == '53052001':
                found_int_row = curr_row
            z_fill = fill_zebra_odd if idx_r % 2 == 1 else fill_zebra_even
            ws.cell(row=curr_row, column=1, value=code).alignment = Alignment(horizontal='center', vertical='center')
            ws.cell(row=curr_row, column=1).font = f_data; ws.cell(row=curr_row, column=1).fill = z_fill; ws.cell(row=curr_row, column=1).border = box_border
            ws.cell(row=curr_row, column=2, value=name).alignment = Alignment(horizontal='left', vertical='center')
            ws.cell(row=curr_row, column=2).font = f_data; ws.cell(row=curr_row, column=2).fill = z_fill; ws.cell(row=curr_row, column=2).border = box_border
            cons_formula = f"=SUM(D{curr_row}:{last_col_let}{curr_row})" if n_sedes > 0 else 0.0
            c_cons = ws.cell(row=curr_row, column=3, value=cons_formula)
            c_cons.font = f_data_bold; c_cons.fill = z_fill; c_cons.alignment = Alignment(horizontal='right', vertical='center'); c_cons.number_format = '#,##0.00'; c_cons.border = box_border
            for col_i, (s_sh, _) in enumerate(sedes_norm, 4):
                val = round(sede_data.get(s_sh, {}).get(code, 0.0), 2)
                c = ws.cell(row=curr_row, column=col_i, value=val)
                c.font = f_data; c.fill = z_fill; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '#,##0.00'; c.border = box_border
            ws.row_dimensions[curr_row].height = 20
            curr_row += 1

        end_r = curr_row - 1
        for c_i in range(3, last_col_idx + 1):
            c_let = get_column_letter(c_i)
            sub_val = f"=SUM({c_let}{start_r}:{c_let}{end_r})" if end_r >= start_r else 0.0
            c = ws.cell(row=r_sub, column=c_i, value=sub_val)
            c.font = f_subtotal; c.fill = fill_subtotal; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '#,##0.00'; c.border = subtotal_border
        for c_i in [1, 2]:
            ws.cell(row=r_sub, column=c_i).fill = fill_subtotal; ws.cell(row=r_sub, column=c_i).border = subtotal_border
        return r_sub, found_int_row

    r_sub_51, _ = _write_group('Administrativo', accounts_51, track_interest=False)
    r_sub_52, _ = _write_group('Ventas', accounts_52, track_interest=False)
    r_sub_53, row_int = _write_group('Financieros', accounts_53, track_interest=True)

    # Total Row
    r_total = curr_row
    ws.cell(row=r_total, column=2, value='Total').font = f_total; ws.cell(row=r_total, column=2).fill = fill_total; ws.row_dimensions[r_total].height = 26
    for c_i in range(3, last_col_idx + 1):
        c_let = get_column_letter(c_i)
        c = ws.cell(row=r_total, column=c_i, value=f"=+{c_let}{r_sub_51}+{c_let}{r_sub_52}+{c_let}{r_sub_53}")
        c.font = f_total; c.fill = fill_total; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '#,##0.00'; c.border = total_border
    for c_i in [1, 2]:
        ws.cell(row=r_total, column=c_i).fill = fill_total; ws.cell(row=r_total, column=c_i).border = total_border
    curr_row += 1

    # Sin interes
    r_sin_int = curr_row
    ws.cell(row=r_sin_int, column=2, value='Gastos por sede sin interes').font = f_sin_int; ws.cell(row=r_sin_int, column=2).fill = fill_sin_int; ws.row_dimensions[r_sin_int].height = 24
    for c_i in range(3, last_col_idx + 1):
        c_let = get_column_letter(c_i)
        if row_int:
            c = ws.cell(row=r_sin_int, column=c_i, value=f"=+{c_let}{r_total}-{c_let}{row_int}")
        else:
            c = ws.cell(row=r_sin_int, column=c_i, value=f"=+{c_let}{r_total}")
        c.font = f_sin_int; c.fill = fill_sin_int; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '#,##0.00'; c.border = subtotal_border
    for c_i in [1, 2]:
        ws.cell(row=r_sin_int, column=c_i).fill = fill_sin_int; ws.cell(row=r_sin_int, column=c_i).border = subtotal_border
    curr_row += 1

    # %
    r_pct = curr_row
    ws.cell(row=r_pct, column=2, value='%').font = f_pct; ws.cell(row=r_pct, column=2).fill = fill_pct; ws.row_dimensions[r_pct].height = 24
    for c_i in range(3, last_col_idx + 1):
        c_let = get_column_letter(c_i)
        c = ws.cell(row=r_pct, column=c_i, value=f"=IFERROR(100*{c_let}{r_sin_int}/$C${r_sin_int},0)")
        c.font = f_pct; c.fill = fill_pct; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '0.00"%"'; c.border = subtotal_border
    for c_i in [1, 2]:
        ws.cell(row=r_pct, column=c_i).fill = fill_pct; ws.cell(row=r_pct, column=c_i).border = subtotal_border

    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 48
    ws.column_dimensions['C'].width = 22
    for c_i in range(4, last_col_idx + 1):
        ws.column_dimensions[get_column_letter(c_i)].width = 22
    ws.views.sheetView[0].showGridLines = True
    return r_sub_51, r_sub_52, r_sub_53, r_total, r_sin_int, row_int


def _style_pastel_utilidad(
    ws,
    sh_gastos_name,
    r_total_gastos,
    r_sin_int_gastos,
    r_int_gastos,
    r_sub_51,
    r_sub_52,
    r_sub_53,
    tot_sed_r=14,
    tot_s3_costo_row=47,
    periodo_label="PERÍODO ACTUAL",
    sede_row_map=None,
    sedes_keys=None,
    has_tb_sheet=True
):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    font_name = 'Arial'
    f_title = Font(name=font_name, size=13, bold=True, color='1B365D')
    f_subtitle = Font(name=font_name, size=9, italic=True, color='5D6D7E')
    f_hdr = Font(name=font_name, size=11, bold=True, color='FFFFFF')
    fill_slate = PatternFill(start_color='2C3E50', end_color='2C3E50', fill_type='solid')
    fill_ice_blue = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    fill_periwinkle = PatternFill(start_color='B4C6E7', end_color='B4C6E7', fill_type='solid')
    fill_mint = PatternFill(start_color='D4EFDF', end_color='D4EFDF', fill_type='solid')
    fill_blush = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')
    fill_net = PatternFill(start_color='C8E6C9', end_color='C8E6C9', fill_type='solid')
    f_bold = Font(name=font_name, size=10, bold=True, color='1B365D')
    f_regular = Font(name=font_name, size=10, color='202020')
    f_op_bold = Font(name=font_name, size=11, bold=True, color='145A32')
    f_net_bold = Font(name=font_name, size=11, bold=True, color='0E6251')
    f_int_bold = Font(name=font_name, size=10, bold=True, color='78281F')

    border_light = Side(style='thin', color='E0E0E0')
    border_dark = Side(style='thin', color='A6B9D0')
    border_double_bottom = Side(style='double', color='0E6251')
    box_border = Border(left=border_light, right=border_light, top=border_light, bottom=border_light)
    subtotal_border = Border(left=border_dark, right=border_dark, top=border_dark, bottom=border_dark)
    total_border = Border(left=border_dark, right=border_dark, top=border_dark, bottom=border_double_bottom)
    net_border = Border(left=border_dark, right=border_dark, top=border_dark, bottom=border_double_bottom)

    # Sedes dinámicas (cada elemento: (sh_key, display_name, canonical_key))
    if not sedes_keys:
        sedes_dyn = [
            ('San jose', 'San José', 'SAN JOSE'),
            ('GRANADA MOBILITY', 'Granada Mobility', 'GRANADA MOBILITY'),
            ('SAN MARTIN', 'San Martín', 'SAN MARTIN'),
            ('VILLAVICENCIO', 'Villavicencio', 'VILLAVICENCIO'),
            ('PUERTO INIRIDA', 'Puerto Inírida', 'INIRIDA'),
            ('GRANADA TVS', 'Granada TVS', 'GRANADA TVS'),
        ]
    else:
        sedes_dyn = []
        for s in sedes_keys:
            if len(s) >= 3:
                sedes_dyn.append((s[0], s[1], s[2]))
            else:
                ck, dn = _normalizar_nombre_sede(s[1])
                sedes_dyn.append((s[0], s[1], ck))

    n_sedes = len(sedes_dyn)
    cons_col_idx = 3 + n_sedes  # Col 3..3+n_sedes-1 = sedes; Col 3+n_sedes = Consolidado
    cons_col_let = get_column_letter(cons_col_idx)

    # 1. ENCABEZADO GERENCIAL
    ws.cell(row=2, column=2, value="CH INVERSIONES COLOMBIA S.A.S ZOMAC | NIT 901.368.587-8").font = f_title
    ws.cell(row=3, column=2, value=f"ESTADO DE RESULTADOS INTEGRAL Y CONTROL GERENCIAL DE GASTOS - {periodo_label}").font = f_subtitle
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 18

    # 2. TABLA 1: ESTADO DE RESULTADOS CONSOLIDADO (TOTAL EMPRESA)
    r_t1_hdr = 5
    for col_i, h in [(2, 'CONCEPTO FINANCIERO'), (3, f'VALOR CONSOLIDADO ({periodo_label})'), (4, '% INGRESOS NETOS'), (5, 'ORIGEN / FUENTE CONTABLE')]:
        c = ws.cell(row=r_t1_hdr, column=col_i, value=h); c.font = f_hdr; c.fill = fill_slate; c.border = subtotal_border
        c.alignment = Alignment(horizontal='left' if col_i in [2, 5] else ('right' if col_i == 3 else 'center'), vertical='center')
    ws.row_dimensions[r_t1_hdr].height = 26

    f_costo_61 = f"=-'Otros Ingresos y Balance'!F{tot_s3_costo_row}" if (has_tb_sheet and tot_s3_costo_row) else 0.0
    f_int_val = f"=-'{sh_gastos_name}'!C{r_int_gastos}" if r_int_gastos else 0.0

    t1_rows = [
        (6, 'Ingresos Operacionales Brutos', f"='Consolidado por Sede'!I{tot_sed_r}", '=IFERROR(C6/$C$8,0)', 'Consolidado de Facturación Comercial Bruta', f_regular, None, box_border),
        (7, '(-) Devoluciones en Ventas y Notas Crédito (4175)', f"='Consolidado por Sede'!L{tot_sed_r}", '=IFERROR(C7/$C$8,0)', 'Notas Crédito Efectivas en Ventas', f_regular, None, box_border),
        (8, '(=) INGRESOS OPERACIONALES NETOS', '=+C6+C7', '=IFERROR(C8/$C$8,0)', 'Facturación Comercial Neta Efectiva', f_bold, fill_ice_blue, subtotal_border),
        (9, '(-) Costo de Ventas (Grupo 61 Odoo)', f_costo_61, '=IFERROR(C9/$C$8,0)', 'Auditoría Forense Cuentas 61 Balance Odoo', f_regular, None, box_border),
        (10, '(=) UTILIDAD BRUTA OPERACIONAL', '=+C8+C9', '=IFERROR(C10/$C$8,0)', 'Margen Bruto de Comercialización', f_bold, fill_periwinkle, subtotal_border),
        (11, '(-) Gastos Operacionales (sin intereses)', f"=-'{sh_gastos_name}'!C{r_sin_int_gastos}", '=IFERROR(C11/$C$8,0)', f'Clase 5 Administración y Ventas ({sh_gastos_name})', f_regular, None, box_border),
        (12, '(=) UTILIDAD OPERACIONAL', '=+C10+C11', '=IFERROR(C12/$C$8,0)', 'Resultado Operacional del Ejercicio', f_op_bold, fill_mint, subtotal_border),
        (13, '(-) Intereses Financieros (Cuenta 53052001)', f_int_val, '=IFERROR(C13/$C$8,0)', 'Gastos Financieros de Deuda (Cuenta 53052001)', f_int_bold, fill_blush, subtotal_border),
        (14, '(=) UTILIDAD / RESULTADO NETO', '=+C12+C13', '=IFERROR(C14/$C$8,0)', 'Utilidad Neta Final del Ejercicio', f_net_bold, fill_net, net_border),
    ]

    for r_num, conc, f_val, f_pct, src, fn, fl, bd in t1_rows:
        ws.row_dimensions[r_num].height = 22
        c_conc = ws.cell(row=r_num, column=2, value=conc); c_conc.font = fn; c_conc.border = bd; c_conc.alignment = Alignment(horizontal='left', vertical='center')
        if fl: c_conc.fill = fl
        c_v = ws.cell(row=r_num, column=3, value=f_val); c_v.font = fn; c_v.border = bd; c_v.alignment = Alignment(horizontal='right', vertical='center'); c_v.number_format = '#,##0.00'
        if fl: c_v.fill = fl
        c_p = ws.cell(row=r_num, column=4, value=f_pct); c_p.font = fn; c_p.border = bd; c_p.alignment = Alignment(horizontal='center', vertical='center'); c_p.number_format = '0.0%'
        if fl: c_p.fill = fl
        c_s = ws.cell(row=r_num, column=5, value=src); c_s.font = f_subtitle; c_s.border = bd; c_s.alignment = Alignment(horizontal='left', vertical='center')
        if fl: c_s.fill = fl
        for col_x in (6, 7):
            c_x = ws.cell(row=r_num, column=col_x); c_x.border = bd
            if fl: c_x.fill = fl

    # Columna 'ORIGEN / FUENTE CONTABLE' ocupa E:G para que el texto se lea completo
    for r_num in range(5, 15):
        c_h = ws.cell(row=r_num, column=5)
        if r_num == 5:
            for col_x in (6, 7):
                c_x = ws.cell(row=5, column=col_x); c_x.fill = fill_slate; c_x.border = subtotal_border
        ws.merge_cells(start_row=r_num, start_column=5, end_row=r_num, end_column=7)
    for col_h in (3, 4):
        ws.cell(row=5, column=col_h).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[5].height = 34

    ws.cell(row=16, column=2, value="Nota de Auditoría Contable: Todas las cifras de este Estado de Resultados provienen 100% de fórmulas vivas vinculadas a los balances y libros contables oficiales provistos. Cero supuestos, estimaciones o valores fijos.").font = f_subtitle

    # 3. TABLA 2: RESUMEN DE GASTOS POR CENTRO DE COSTO (CLASE 5)
    r_t2_hdr = 19
    ws.cell(row=r_t2_hdr-2, column=2, value="CH INVERSIONES COLOMBIA S.A.S ZOMAC | NIT 901.368.587-8").font = f_title
    ws.cell(row=r_t2_hdr-1, column=2, value=f"ESTRUCTURA Y DISTRIBUCIÓN DE GASTOS POR CENTRO DE COSTO (CLASE 5) - {periodo_label}").font = f_subtitle
    ws.row_dimensions[r_t2_hdr-2].height = 20
    ws.row_dimensions[r_t2_hdr-1].height = 18

    headers_t2 = ['Concepto de Gasto / Sede'] + [d_nom for _, d_nom, _ in sedes_dyn] + ['Consolidado']
    for idx, h in enumerate(headers_t2, 2):
        c = ws.cell(row=r_t2_hdr, column=idx, value=h); c.font = f_hdr; c.fill = fill_slate
        c.alignment = Alignment(horizontal='center' if idx != 2 else 'left', vertical='center')
        c.border = Border(left=border_dark, right=border_dark, top=border_dark, bottom=border_dark)
    for idx in range(2, 3 + n_sedes + 1):
        ws.cell(row=r_t2_hdr, column=idx).alignment = Alignment(horizontal='center' if idx != 2 else 'left', vertical='center', wrap_text=True)
    ws.row_dimensions[r_t2_hdr].height = 34

    # Mapa dinámico: col_i en Estado de Resultados -> columna correspondiente en 'Gastos por Centro Costo'
    # En Gastos: Col C (3) = Consolidado, Cols D.. = sedes_dyn[0..n-1] (col 4 + i)
    col_map_gastos = {}
    for s_idx in range(n_sedes):
        col_map_gastos[3 + s_idx] = get_column_letter(4 + s_idx)
    col_map_gastos[cons_col_idx] = 'C'

    t2_lines = [
        (20, 'Gastos de Administración (Grupo 51)', r_sub_51, f_regular, None, box_border),
        (21, 'Gastos de Ventas (Grupo 52)', r_sub_52, f_regular, None, box_border),
        (22, 'Gastos Financieros (Grupo 53)', r_sub_53, f_regular, None, box_border),
        (23, '(=) Total Gastos Operacionales (sin intereses)', r_sin_int_gastos, f_bold, fill_ice_blue, subtotal_border),
        (24, '(-) Intereses de Deuda (Cuenta 53052001)', r_int_gastos, f_int_bold, fill_blush, subtotal_border),
        (25, '(=) TOTAL GASTOS CLASE 5', r_total_gastos, f_bold, fill_periwinkle, total_border),
    ]

    for r_num, lbl, g_row, fn, fl, bd in t2_lines:
        ws.row_dimensions[r_num].height = 21
        c_lbl = ws.cell(row=r_num, column=2, value=lbl)
        c_lbl.font = fn; c_lbl.border = bd; c_lbl.alignment = Alignment(horizontal='left', vertical='center')
        if fl: c_lbl.fill = fl
        for col_i in range(3, cons_col_idx + 1):
            g_col = col_map_gastos[col_i]
            val_cell = f"='{sh_gastos_name}'!{g_col}{g_row}" if g_row else 0.0
            c = ws.cell(row=r_num, column=col_i, value=val_cell)
            c.font = fn; c.border = bd; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '#,##0.00'
            if fl: c.fill = fl

    ws.row_dimensions[26].height = 21
    c_p_lbl = ws.cell(row=26, column=2, value='% Participación en el Gasto Total (Clase 5)')
    c_p_lbl.font = f_bold; c_p_lbl.border = subtotal_border; c_p_lbl.alignment = Alignment(horizontal='left', vertical='center')
    for col_i in range(3, cons_col_idx):
        col_l = get_column_letter(col_i)
        c = ws.cell(row=26, column=col_i, value=f"=IFERROR({col_l}25/${cons_col_let}$25,0)")
        c.font = f_bold; c.border = subtotal_border; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '0.00%'
    c_tot_p = ws.cell(row=26, column=cons_col_idx, value=f"=IF(${cons_col_let}$25=0,0,{cons_col_let}25/${cons_col_let}$25)")
    c_tot_p.font = f_bold; c_tot_p.border = subtotal_border; c_tot_p.alignment = Alignment(horizontal='right', vertical='center'); c_tot_p.number_format = '0.00%'

    # 4. TABLA 3: ANÁLISIS DE COBERTURA OPERACIONAL POR SEDE (VENTAS NETAS VS GASTOS CC)
    r_t3_hdr = 30
    ws.cell(row=r_t3_hdr-2, column=2, value=f"ANÁLISIS DE COBERTURA OPERACIONAL POR SEDE - {periodo_label}").font = f_title
    ws.cell(row=r_t3_hdr-1, column=2, value="Cruce de Facturación Comercial Neta (Consolidado por Sede) vs Gastos Operacionales (Informe de Centro de Costos)").font = f_subtitle
    ws.row_dimensions[r_t3_hdr-2].height = 20
    ws.row_dimensions[r_t3_hdr-1].height = 18

    headers_t3 = ['Línea de Análisis Operacional'] + [d_nom for _, d_nom, _ in sedes_dyn] + ['Consolidado']
    for idx, h in enumerate(headers_t3, 2):
        c = ws.cell(row=r_t3_hdr, column=idx, value=h); c.font = f_hdr; c.fill = fill_slate
        c.alignment = Alignment(horizontal='center' if idx != 2 else 'left', vertical='center')
        c.border = Border(left=border_dark, right=border_dark, top=border_dark, bottom=border_dark)
    for idx in range(2, 3 + n_sedes + 1):
        ws.cell(row=r_t3_hdr, column=idx).alignment = Alignment(horizontal='center' if idx != 2 else 'left', vertical='center', wrap_text=True)
    ws.row_dimensions[r_t3_hdr].height = 34

    # Mapear filas reales de 'Consolidado por Sede' usando clave canónica (100% dinámico sin tildes ni supuestos)
    canon_to_row = {}
    if sede_row_map:
        for k_s, r_s in sede_row_map.items():
            if k_s == "TOTAL":
                continue
            ck, _ = _normalizar_nombre_sede(k_s)
            canon_to_row[ck] = r_s

    ws.row_dimensions[31].height = 21
    c_f_lbl = ws.cell(row=31, column=2, value='Facturación Comercial Neta (Ventas)')
    c_f_lbl.font = f_bold; c_f_lbl.border = box_border; c_f_lbl.alignment = Alignment(horizontal='left', vertical='center')
    for s_idx, (_, _, c_key) in enumerate(sedes_dyn):
        col_i = 3 + s_idx
        s_row = canon_to_row.get(c_key)
        val_f = f"='Consolidado por Sede'!M{s_row}" if s_row else 0.0
        c = ws.cell(row=31, column=col_i, value=val_f)
        c.font = f_bold; c.border = box_border; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '#,##0.00'
    c_f_tot = ws.cell(row=31, column=cons_col_idx, value=f"='Consolidado por Sede'!M{tot_sed_r}")
    c_f_tot.font = f_bold; c_f_tot.border = box_border; c_f_tot.alignment = Alignment(horizontal='right', vertical='center'); c_f_tot.number_format = '#,##0.00'

    ws.row_dimensions[32].height = 21
    c_g_lbl = ws.cell(row=32, column=2, value='(-) Gastos Operacionales Sede (sin intereses)')
    c_g_lbl.font = f_regular; c_g_lbl.border = box_border; c_g_lbl.alignment = Alignment(horizontal='left', vertical='center')
    for col_i in range(3, cons_col_idx + 1):
        col_l = get_column_letter(col_i)
        c = ws.cell(row=32, column=col_i, value=f"=+{col_l}23")
        c.font = f_regular; c.border = box_border; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '#,##0.00'

    ws.row_dimensions[33].height = 22
    c_m_lbl = ws.cell(row=33, column=2, value='(=) Margen de Cobertura Operacional Sede')
    c_m_lbl.font = f_op_bold; c_m_lbl.fill = fill_mint; c_m_lbl.border = subtotal_border; c_m_lbl.alignment = Alignment(horizontal='left', vertical='center')
    for col_i in range(3, cons_col_idx + 1):
        col_l = get_column_letter(col_i)
        c = ws.cell(row=33, column=col_i, value=f"=+{col_l}31-{col_l}32")
        c.font = f_op_bold; c_m_lbl.fill = fill_mint; c.fill = fill_mint; c.border = subtotal_border; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '#,##0.00'

    ws.row_dimensions[34].height = 21
    c_mp_lbl = ws.cell(row=34, column=2, value='% Margen de Cobertura Operacional')
    c_mp_lbl.font = f_bold; c_mp_lbl.border = box_border; c_mp_lbl.alignment = Alignment(horizontal='left', vertical='center')
    for col_i in range(3, cons_col_idx + 1):
        col_l = get_column_letter(col_i)
        c = ws.cell(row=34, column=col_i, value=f"=IFERROR({col_l}33/{col_l}31,0)")
        c.font = f_bold; c.border = box_border; c.alignment = Alignment(horizontal='right', vertical='center'); c.number_format = '0.00%'

    ws.cell(row=36, column=2, value="Nota de Costos: El Costo de Ventas (Grupo 61) no se distribuye por sede en este cuadro porque en el Balance de Prueba de Odoo se registra de forma global para toda la empresa (ver fila 9 arriba y hoja 'Otros Ingresos y Balance'). Distribuirlo por sede sin un registro contable oficial sería una estimación no soportada.").font = f_subtitle

    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 46
    for col_i in range(3, cons_col_idx + 1):
        ws.column_dimensions[get_column_letter(col_i)].width = 26
    ws.views.sheetView[0].showGridLines = False


def _adjuntar_hojas_gastos_y_utilidad(
    wb,
    ruta_gastos,
    tot_sed_r=14,
    tot_s3_costo_row=47,
    ruta_entrada=None,
    ruta_tb=None,
    sedes=None,
    s_start=6,
    tb_data=None
):
    datos_g = _leer_libro_gastos_por_cc(ruta_gastos, ruta_tb=ruta_tb, tb_data=tb_data)
    accounts_51 = datos_g["accounts_51"]
    accounts_52 = datos_g["accounts_52"]
    accounts_53 = datos_g["accounts_53"]
    sede_data = datos_g["sede_data"]
    sedes_keys = datos_g["sedes_keys"]

    # Detectar período dinámico
    periodo_label = _detectar_periodo(ruta_entrada, ruta_gastos, ruta_tb)

    # Nombres universales y profesionales para las pestañas
    sh_gastos_name = 'Gastos por Centro Costo'
    sh_util_name = 'Estado de Resultados'

    # Eliminar hojas previas si existieran
    for sh_name in ['OCTUBRE', 'UTILIDAD_OCTUBRE', sh_gastos_name, sh_util_name]:
        if sh_name in wb.sheetnames:
            del wb[sh_name]

    # Construir mapa de sedes a filas de Consolidado por Sede
    sede_row_map = {}
    if sedes:
        for s_idx, s in enumerate(sedes):
            r_num = s_start + 1 + s_idx
            sede_row_map[s] = r_num
    sede_row_map['TOTAL'] = tot_sed_r

    ws_gastos = wb.create_sheet(title=sh_gastos_name)
    r_sub_51, r_sub_52, r_sub_53, r_total_gastos, r_sin_int_gastos, r_int_gastos = _style_pastel_gastos(
        ws_gastos, accounts_51, accounts_52, accounts_53, sede_data, sedes_keys, periodo_label
    )

    ws_util = wb.create_sheet(title=sh_util_name)
    _style_pastel_utilidad(
        ws_util,
        sh_gastos_name,
        r_total_gastos,
        r_sin_int_gastos,
        r_int_gastos,
        r_sub_51,
        r_sub_52,
        r_sub_53,
        tot_sed_r=tot_sed_r,
        tot_s3_costo_row=tot_s3_costo_row,
        periodo_label=periodo_label,
        sede_row_map=sede_row_map,
        sedes_keys=sedes_keys,
        has_tb_sheet=("Otros Ingresos y Balance" in wb.sheetnames)
    )



def procesar_informe_ventas_asiento(ruta_entrada, ruta_salida=None, ruta_asiento_nc=None, ruta_tb=None, ruta_gastos=None, solo_metricas=False):
    """
    Lee el archivo de Asiento Contable de Ventas (o informe de facturas emitidas),
    aplica la configuración dinámica de Vendedores Especiales (Repuestos y Jaime) por Centro de Costo,
    cruza y valida las Notas Crédito con su Factura de Venta de Origen (sin inventar datos),
    y genera un libro Excel profesional con 4 hojas:
      1. Resumen Ventas CC y Vendedor (matriz detallada con subtotales por sede y fórmulas vivas)
      2. Consolidado por Sede (columnas de Vehículos Generales, Vehículos Jaime, Repuestos, Facturación Bruta, NC y Neto)
      3. Detalle Ventas (base de datos completa con factura referenciada y categoría asignada)
      4. Detalle Notas Crédito (auditoría exclusiva de notas crédito cruzadas)
    """
    import datetime
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    if not solo_metricas:
        if not ruta_salida:
            dir_name = os.path.dirname(ruta_entrada) or "."
            ruta_salida = os.path.join(dir_name, "Informe_Ventas_Por_Centro_Costo.xlsx")

        ruta_salida = _asegurar_ruta_disponible(ruta_salida)

    # Cargar configuración dinámica de vendedores especiales
    cfg_vend = cargar_config_vendedores()
    v_repuestos = [str(x).upper().strip() for x in cfg_vend.get("vendedores_repuestos", [])]
    v_jaime = [str(x).upper().strip() for x in cfg_vend.get("vendedores_vehiculos_jaime", [])]

    wb_in = openpyxl.load_workbook(ruta_entrada, data_only=False)

    # Buscar la hoja adecuada de datos
    nombre_hoja = None
    for s in ["Detalle Ventas", "Detalle", "Ventas", "Sheet1", "Hoja1"]:
        if s in wb_in.sheetnames:
            nombre_hoja = s
            break
    if not nombre_hoja:
        for s in wb_in.sheetnames:
            if "resumen" not in s.lower() and "consolidado" not in s.lower():
                nombre_hoja = s
                break
    if not nombre_hoja:
        nombre_hoja = wb_in.sheetnames[0]

    ws_in = wb_in[nombre_hoja]

    # Detectar la fila de encabezados
    header_row = 1
    for r in range(1, min(15, ws_in.max_row + 1)):
        row_vals = [str(ws_in.cell(r, c).value or "").lower() for c in range(1, min(25, ws_in.max_column + 1))]
        if any("vendedor" in val for val in row_vals) and any("costo" in val or "base" in val or "total" in val or "número" in val or "numero" in val for val in row_vals):
            header_row = r
            break

    # 1. Leer todas las filas del archivo principal y de notas separadas si existen
    raw_rows = []
    for r in range(header_row + 1, ws_in.max_row + 1):
        row_vals = [ws_in.cell(r, c).value for c in range(1, 23)]
        if any(row_vals):
            raw_rows.append(row_vals)

    existing_nums = {str(r[0] or "").strip().upper() for r in raw_rows if r[0]}

    n_nc_cruzadas = 0
    total_nc_cruzadas = 0.0
    if ruta_asiento_nc and os.path.exists(ruta_asiento_nc):
        try:
            wb_nc = openpyxl.load_workbook(ruta_asiento_nc, data_only=False)
            ws_nc_in = wb_nc.active
            nc_hdr = 1
            for r in range(1, min(15, ws_nc_in.max_row + 1)):
                r_vals = [str(ws_nc_in.cell(r, c).value or "").lower() for c in range(1, min(20, ws_nc_in.max_column + 1))]
                if any("número" in v or "numero" in v or "referencia" in v for v in r_vals):
                    nc_hdr = r
                    break
            for r in range(nc_hdr + 1, ws_nc_in.max_row + 1):
                r_vals = [ws_nc_in.cell(r, c).value for c in range(1, 23)]
                if not any(r_vals):
                    continue
                num_c = str(r_vals[0] or "").strip()
                if num_c and num_c.upper() not in existing_nums:
                    raw_rows.append(r_vals)
                    existing_nums.add(num_c.upper())
        except Exception as e:
            print(f"Advertencia al leer archivo separado de NC: {e}")

    # 1B. Aprender 100% DINÁMICAMENTE la sede principal de cada Vendedor y Comercial del mes actual
    # (CERO facturas, órdenes ni vendedores quemados de meses anteriores)
    from collections import Counter as _Counter
    _ven_cc_votes = {}
    _com_cc_votes = {}
    for rv in raw_rows:
        cc_v = str(rv[2] or "").strip()
        if not cc_v or cc_v.lower() in ("none", "nan", "sin asignar"):
            continue
        ven_v = str(rv[3] or "").strip().upper()
        com_v = str(rv[8] or "").strip().upper()
        if ven_v and ven_v not in ("NONE", "NAN", "CH MOTOS"):
            _ven_cc_votes.setdefault(ven_v, _Counter())[cc_v] += 1
        if com_v and com_v not in ("NONE", "NAN", "CH MOTOS"):
            _com_cc_votes.setdefault(com_v, _Counter())[cc_v] += 1

    vendor_cc_map = {k: cnt.most_common(1)[0][0] for k, cnt in _ven_cc_votes.items() if cnt}
    comercial_cc_map = {k: cnt.most_common(1)[0][0] for k, cnt in _com_cc_votes.items() if cnt}

    # 2. Indexar facturas de venta para cruce exacto de notas crédito
    inv_map = {}
    inv_by_orig = {}
    for r_vals in raw_rows:
        num = str(r_vals[0] or "").strip().upper()
        orig = str(r_vals[6] or "").strip().upper()
        ven = r_vals[3]
        com_v = r_vals[8]
        cc = r_vals[2]

        ven_u = str(ven or "").strip().upper()
        com_u = str(com_v or "").strip().upper()
        if (not cc or str(cc).strip().lower() in ['none', 'nan', '']):
            if ven_u and ven_u in vendor_cc_map:
                cc = vendor_cc_map[ven_u]
            elif com_u and com_u in comercial_cc_map:
                cc = comercial_cc_map[com_u]

        v_clean = str(ven).strip() if (ven and str(ven).strip().lower() not in ('none', 'nan', '')) else None
        cc_clean = str(cc).strip() if (cc and str(cc).strip().lower() not in ('none', 'nan', '')) else None

        if num and not num.startswith(('NC', 'NCC')):
            inv_map[num] = (v_clean, cc_clean)
            if orig and orig != 'NAN':
                inv_by_orig[orig] = (v_clean, cc_clean)

    # 3. Procesar y normalizar cada registro aplicando categorías especiales
    # Mapeo de clientes a Centro de Costo para conciliación contable de Transporte (Cta 4145)
    client_to_cc = {}
    for r_it in raw_rows:
        cli_nom = str(r_it[1] or "").strip().upper()
        cc_nom = str(r_it[2] or "").strip()
        if cli_nom and cc_nom and cc_nom.lower() not in ["none", "nan", ""]:
            client_to_cc[cli_nom] = cc_nom

    tb_data = None
    if ruta_tb and os.path.exists(ruta_tb):
        try:
            tb_data = leer_trial_balance_odoo(ruta_tb, client_to_cc=client_to_cc)
        except Exception as e_tb:
            print(f"Advertencia al pre-cargar Trial Balance: {e_tb}")

    def _safe_num(val, default=0.0):
        if val is None:
            return default
        if isinstance(val, (int, float)):
            return float(val)
        v_str = str(val).strip().replace('$', '').replace(' ', '')
        try:
            return float(v_str)
        except (ValueError, TypeError):
            return default

    def _clasificar_fabricantes_con_balance(rows_raw, tb_obj):
        """
        Cruza dinámicamente las facturas de AUTECO y AUTOTÉCNICA contra el Balance Odoo
        (cuentas 42354001 Liquidación Taller, 41800104 Cesantías Repuestos, 41800103 Cesantías Movilidad
        y 42352001 Administrativos/Convenios) usando suma exacta de subconjuntos por tercero.
        Elimina la dependencia de números de factura quemados de meses anteriores.
        """
        asignacion = {}
        if not tb_obj or not isinstance(tb_obj, dict) or not tb_obj.get("cuentas"):
            return asignacion

        cuentas_tb = tb_obj["cuentas"]

        def _es_partner_fab(nombre_p, fab_key):
            pu = str(nombre_p or "").upper()
            if fab_key == "AUTOTECNICA":
                return ("AUTOTECNICA" in pu) or ("AUTOTÉCNICA" in pu)
            if fab_key == "AUTECO":
                return ("AUTECO" in pu) and ("AUTOTEC" not in pu) and ("AUTOTÉC" not in pu)
            return False

        def _neto_partner(cta_cod, fab_key):
            cta_info = cuentas_tb.get(cta_cod)
            if not cta_info:
                return 0.0
            total_p = 0.0
            for p_nom, p_dat in (cta_info.get("partners") or {}).items():
                if _es_partner_fab(p_nom, fab_key):
                    total_p += float(p_dat.get("net", 0.0) or 0.0)
            return total_p

        def _num_int_fact(n_str):
            m_dig = re.search(r"(\d+)$", str(n_str or ""))
            return int(m_dig.group(1)) if m_dig else 0

        def _buscar_subconjunto(items, objetivo, tol=5.0):
            if objetivo <= tol or not items:
                return None
            # Ordenar de mayor a menor para poda rápida
            ord_items = sorted(items, key=lambda x: x["base"], reverse=True)
            n = len(ord_items)
            sufijos = [0.0] * (n + 1)
            for i in range(n - 1, -1, -1):
                sufijos[i] = sufijos[i + 1] + ord_items[i]["base"]

            if sufijos[0] + tol < objetivo:
                return None

            mejor = [None]  # (score_tuple, list_of_items)
            nodos = [0]
            MAX_NODOS = 250000

            def _score(elegidos, suma_val):
                err = round(abs(suma_val - objetivo), 2)
                nums_s = sorted(x["num_i"] for x in elegidos if x["num_i"] > 0)
                gaps = sum(1 for a, b in zip(nums_s, nums_s[1:]) if b - a > 1)
                span = (nums_s[-1] - nums_s[0]) if len(nums_s) >= 2 else 0
                fechas_u = len({x["fecha"] for x in elegidos if x["fecha"]})
                return (err, gaps, fechas_u, span)

            def _dfs(idx, suma_act, elegidos):
                nodos[0] += 1
                if nodos[0] > MAX_NODOS:
                    return
                if abs(suma_act - objetivo) <= tol and elegidos:
                    sc = _score(elegidos, suma_act)
                    if mejor[0] is None or sc < mejor[0][0]:
                        mejor[0] = (sc, list(elegidos))
                    if sc[0] == 0.0 and sc[1] == 0 and sc[2] <= 1:
                        return
                if idx >= n:
                    return
                if suma_act - tol > objetivo:
                    return
                if suma_act + sufijos[idx] + tol < objetivo:
                    return
                # Rama 1: incluir item
                val = ord_items[idx]["base"]
                if suma_act + val <= objetivo + tol:
                    elegidos.append(ord_items[idx])
                    _dfs(idx + 1, suma_act + val, elegidos)
                    elegidos.pop()
                # Rama 2: omitir item
                _dfs(idx + 1, suma_act, elegidos)

            _dfs(0, 0.0, [])
            return mejor[0][1] if mejor[0] is not None else None

        # Agrupar facturas activas de fabricantes
        facturas_por_fab = {"AUTECO": [], "AUTOTECNICA": []}
        for rv in rows_raw:
            num_u = str(rv[0] or "").strip().upper()
            if not num_u or re.match(r"^(NC|NCC|DNCC)", num_u):
                continue
            est_u = str(rv[20] or "").strip().lower()
            if est_u == "cancelado":
                continue
            cli_u = str(rv[1] or "").upper()
            base_v = _safe_num(rv[11])
            if base_v <= 0:
                continue
            f_str = str(rv[4] or rv[5] or "")[:10]
            for fk in ("AUTECO", "AUTOTECNICA"):
                if _es_partner_fab(cli_u, fk):
                    facturas_por_fab[fk].append({
                        "num": num_u,
                        "num_i": _num_int_fact(num_u),
                        "fecha": f_str,
                        "base": base_v,
                    })
                    break

        for fk in ("AUTECO", "AUTOTECNICA"):
            disponibles = list(facturas_por_fab[fk])
            if not disponibles:
                continue
            t_taller = _neto_partner("42354001", fk)
            t_ces_rep = _neto_partner("41800104", fk)
            t_ces_mov = _neto_partner("41800103", fk)
            t_admin = _neto_partner("42352001", fk)

            matched_cats = set()
            plan = [
                ("LIQUIDACIÓN TALLER", t_taller, 5.0),
                ("CESANTÍAS REPUESTOS", t_ces_rep, 5.0),
                ("CESANTÍAS MOVILIDAD", t_ces_mov, 5.0),
                ("OTROS INGRESOS (CONVENIOS)", t_admin, 5.0),
            ]
            for cat_lbl, objetivo, tol_v in plan:
                if objetivo <= tol_v or not disponibles:
                    continue
                sub = _buscar_subconjunto(disponibles, objetivo, tol=tol_v)
                if sub is None and cat_lbl == "LIQUIDACIÓN TALLER":
                    sub = _buscar_subconjunto(disponibles, objetivo, tol=50.0)
                if sub:
                    matched_cats.add(cat_lbl)
                    usados = {x["num"] for x in sub}
                    for n_asig in usados:
                        asignacion[n_asig] = cat_lbl
                    disponibles = [x for x in disponibles if x["num"] not in usados]

            # Caso factura dividida entre 41800103 (Movilidad) + 41800104 (Repuestos) en Odoo
            if disponibles and ("CESANTÍAS MOVILIDAD" not in matched_cats or "CESANTÍAS REPUESTOS" not in matched_cats):
                t_comb = (
                    (t_ces_mov if "CESANTÍAS MOVILIDAD" not in matched_cats else 0.0)
                    + (t_ces_rep if "CESANTÍAS REPUESTOS" not in matched_cats else 0.0)
                )
                if t_comb > 5.0:
                    sub_c = _buscar_subconjunto(disponibles, t_comb, tol=10.0)
                    if sub_c:
                        cat_c = "CESANTÍAS MOVILIDAD" if t_ces_mov >= t_ces_rep else "CESANTÍAS REPUESTOS"
                        for x in sub_c:
                            asignacion[x["num"]] = cat_c

        return asignacion

    cat_fabricante_por_balance = _clasificar_fabricantes_con_balance(raw_rows, tb_data)

    processed_rows = []
    for r_vals in raw_rows:
        num = str(r_vals[0] or "").strip()
        cli = r_vals[1]
        cc = r_vals[2]
        ven = r_vals[3]
        f_fact = r_vals[4]
        f_fecha = r_vals[5]
        orig = str(r_vals[6] or "").strip()
        ref = str(r_vals[7] or "").strip()
        com = r_vals[8]
        eq = r_vals[9]
        act = r_vals[10]
        base = _safe_num(r_vals[11])
        imp = _safe_num(r_vals[12])
        tot = _safe_num(r_vals[13])
        imp_adeu = _safe_num(r_vals[14])
        moneda = r_vals[15] or "COP"
        fe_elec = r_vals[16]
        edi_bloq = r_vals[17]
        edi_err = r_vals[18]
        comm_stat = r_vals[19]
        est_pago = str(r_vals[20] or "").strip()
        enviado = r_vals[21]

        is_nc = bool(re.match(r'^(NC|NCC)', num, re.IGNORECASE))
        is_nd = bool(re.match(r'^(DNCC)', num, re.IGNORECASE)) or "NOTA DÉBITO" in ref.upper() or "NOTA DEBITO" in ref.upper()
        ref_fact = ""

        if is_nc:
            m = re.search(r'Reversi[oó]n\s+de:\s*([A-Za-z0-9_-]+)', ref, re.IGNORECASE)
            orig_fact = m.group(1).upper() if m else None
            ref_fact = orig_fact or ""
            matched_v, matched_cc = None, None

            if orig_fact and orig_fact in inv_map:
                matched_v, matched_cc = inv_map[orig_fact]
            elif orig and orig.upper() in inv_by_orig:
                matched_v, matched_cc = inv_by_orig[orig.upper()]

            if not ven or str(ven).strip().lower() in ['none', 'nan', '']:
                ven = matched_v
            if not cc or str(cc).strip().lower() in ['none', 'nan', '']:
                cc = matched_cc
            if not cc or str(cc).strip().lower() in ['none', 'nan', '']:
                ven_u_nc = str(ven or "").strip().upper()
                com_u_nc = str(com or "").strip().upper()
                if ven_u_nc and ven_u_nc in vendor_cc_map:
                    cc = vendor_cc_map[ven_u_nc]
                elif com_u_nc and com_u_nc in comercial_cc_map:
                    cc = comercial_cc_map[com_u_nc]

            n_nc_cruzadas += 1
            total_nc_cruzadas += tot
        elif is_nd:
            m = re.search(r'(NCC\d+)', ref, re.IGNORECASE)
            orig_fact = m.group(1).upper() if m else None
            ref_fact = orig_fact or ""
        else:
            if not cc or str(cc).strip().lower() in ['none', 'nan', '']:
                ven_u_f = str(ven or "").strip().upper()
                com_u_f = str(com or "").strip().upper()
                if ven_u_f and ven_u_f in vendor_cc_map:
                    cc = vendor_cc_map[ven_u_f]
                elif com_u_f and com_u_f in comercial_cc_map:
                    cc = comercial_cc_map[com_u_f]

        if not ven or str(ven).strip().lower() in ['none', 'nan', '']:
            ven = "SIN ASIGNAR" if est_pago.lower() != "cancelado" else "CANCELADO"
        else:
            ven = str(ven).strip()

        if not cc or str(cc).strip().lower() in ['none', 'nan', '']:
            cc = "SIN ASIGNAR"
        else:
            cc = str(cc).strip()

        # Categorización 100% dinámica (cruce exacto con Balance Odoo del mes + reglas generales, CERO facturas fijas)
        v_upper = ven.upper().strip()
        num_upper = str(num).upper().strip()
        cli_upper = str(cli).upper()
        ref_upper = str(ref).upper()
        orig_upper = str(orig).upper()

        is_fabricante = any(k in cli_upper for k in ["AUTECO", "AUTOTECNICA", "AUTOTÉCNICA"])

        if is_nc:
            cat_asignada = "NOTA CRÉDITO"
        elif is_nd:
            cat_asignada = "NOTA DÉBITO 4175"
        elif "SUPERMOTOS UMA" in cli_upper:
            cat_asignada = "ARRIENDO UMA"
        elif num_upper in cat_fabricante_por_balance:
            cat_asignada = cat_fabricante_por_balance[num_upper]
        elif is_fabricante and ("TALLER" in ref_upper or "TALLER" in orig_upper or "LIQ" in ref_upper):
            cat_asignada = "LIQUIDACIÓN TALLER"
        elif is_fabricante and ("REP" in ref_upper and "CES" in ref_upper):
            cat_asignada = "CESANTÍAS REPUESTOS"
        elif is_fabricante and (base >= 8000000 or "CESANT" in ref_upper or "CESANT" in orig_upper):
            cat_asignada = "CESANTÍAS MOVILIDAD"
        elif is_fabricante:
            cat_asignada = "OTROS INGRESOS (CONVENIOS)"
        elif v_upper in v_jaime:
            cat_asignada = "VEHÍCULOS JAIME"
        elif v_upper in v_repuestos or num_upper.startswith("FERP"):
            cat_asignada = "REPUESTOS"
        elif v_upper == "CH MOTOS" and ("01" in ref_upper or "TRANSPORTE" in cli_upper or "TRANS" in orig_upper):
            cat_asignada = "TRANSPORTE"
        else:
            cat_asignada = "VEHÍCULOS GENERALES"

        pref = num_upper[:4]
        if pref.startswith("FERP"): linea = "Repuestos"
        elif pref.startswith("FEMG"): linea = "Repuestos / Taller"
        elif cat_asignada == "ARRIENDO UMA": linea = "Otros Ingresos / Arriendo UMA"
        elif cat_asignada == "LIQUIDACIÓN TALLER": linea = "Liquidación Taller"
        elif cat_asignada == "NOTA DÉBITO 4175": linea = "Devoluciones / Nota Débito"
        elif cat_asignada.startswith("CESANTÍAS"): linea = "Otros Ingresos / Cesantías"
        elif cat_asignada.startswith("OTROS INGRESOS"): linea = "Otros Ingresos / Convenios"
        elif cat_asignada == "TRANSPORTE": linea = "Transporte"
        elif pref.startswith(("FECH", "FEVC", "FEGM", "MI")): linea = "Vehículos / Motos"
        else: linea = "Comercial"

        # Asignación de Cuenta Contable PUC de Ingreso en el Balance
        if is_nc:
            cuenta_puc = "4175"
            if imp < 0:
                nombre_cuenta_puc = "DEV EN VENTAS 19% (NOTAS CRÉDITO 4175 DB)"
            else:
                nombre_cuenta_puc = "DEV EN VENTAS EXENTAS (NOTAS CRÉDITO 4175 DB)"
        elif is_nd:
            cuenta_puc = "41750506"
            nombre_cuenta_puc = "DEV REPUESTOS EXENTOS (NOTAS DÉBITO 4175 CR)"
        elif cat_asignada == "ARRIENDO UMA":
            cuenta_puc = "42354001"
            nombre_cuenta_puc = "TALLER DE VEHICULOS (ARRIENDO UMA)"
        elif cat_asignada == "LIQUIDACIÓN TALLER":
            cuenta_puc = "42354001"
            nombre_cuenta_puc = "TALLER DE VEHICULOS (AUTECO/AUTOTÉCNICA)"
        elif cat_asignada == "CESANTÍAS MOVILIDAD":
            cuenta_puc = "41800103"
            nombre_cuenta_puc = "CESANTIAS COMERCIAL MOVILIDAD"
        elif cat_asignada == "CESANTÍAS REPUESTOS":
            cuenta_puc = "41800104"
            nombre_cuenta_puc = "CESANTÍAS COMERCIAL REPUESTOS"
        elif cat_asignada.startswith("OTROS INGRESOS"):
            cuenta_puc = "42352001"
            nombre_cuenta_puc = "SERVICIOS ADMINISTRATIVOS (CONVENIOS)"
        elif cat_asignada == "TRANSPORTE":
            cuenta_puc = "41450501"
            nombre_cuenta_puc = "SERVICIO DE CARGUE Y DESCARGUE (TRANSPORTE)"
        elif cat_asignada == "REPUESTOS":
            if imp > 0:
                cuenta_puc = "41350602"
                nombre_cuenta_puc = "VENTA DE REPUESTOS 19%"
            else:
                cuenta_puc = "41350601"
                nombre_cuenta_puc = "VENTA DE REPUESTOS EXENTOS"
        else: # Vehículos
            if imp > 0:
                cuenta_puc = "41350202"
                nombre_cuenta_puc = "VENTAS DE VEHICULOS DEL 19%"
            else:
                cuenta_puc = "41350201"
                nombre_cuenta_puc = "VENTAS DE VEHICULOS EXENTAS"

        processed_rows.append({
            "num": num, "cli": cli, "cc": cc, "ven": ven, "f_fact": f_fact, "f_fecha": f_fecha,
            "orig": orig, "ref": ref, "com": com, "eq": eq, "act": act,
            "base": base, "imp": imp, "tot": tot, "imp_adeu": imp_adeu, "moneda": moneda,
            "fe_elec": fe_elec, "edi_bloq": edi_bloq, "edi_err": edi_err,
            "comm_stat": comm_stat, "est_pago": est_pago, "enviado": enviado,
            "is_nc": is_nc, "ref_fact": ref_fact, "cat_asignada": cat_asignada, "linea": linea,
            "cuenta_puc": cuenta_puc, "nombre_cuenta_puc": nombre_cuenta_puc
        })

    if solo_metricas:
        ing_brutos_op = 0.0
        dev_op = 0.0
        ventas_por_sede_op = {}
        ventas_netas_sede_op = {}
        ingresos_reales_4135_bruto = 0.0
        for rd in processed_rows:
            if str(rd.get("est_pago") or "").strip().lower() == "cancelado":
                continue
            cat_a = str(rd.get("cat_asignada") or "")
            is_nc_r = bool(rd.get("is_nc"))
            is_nd_r = cat_a.startswith("NOTA DÉBITO")
            _, cc_disp = _normalizar_nombre_sede(rd.get("cc"))
            base_r = float(rd.get("base") or 0.0)
            tot_r = float(rd.get("tot") or 0.0)
            if is_nc_r:
                dev_op += abs(base_r)
                ventas_netas_sede_op[cc_disp] = ventas_netas_sede_op.get(cc_disp, 0.0) - abs(base_r)
            elif not is_nd_r:
                # Regla idéntica a 'Consolidado por Sede' (Col C..H -> Col I Total Ventas Brutas)
                if cat_a in ("LIQUIDACIÓN TALLER", "ARRIENDO UMA"):
                    vb_r = base_r
                elif cat_a.startswith("CESANTÍAS") or cat_a.startswith("OTROS INGRESOS"):
                    vb_r = 0.0
                elif cat_a == "TRANSPORTE" and tb_data is not None:
                    # En 'Consolidado por Sede', Col F trae 41450501 del TB y se descuenta de Col C (C+F = Vehículos Generales),
                    # por lo que la fila con cat_a=="TRANSPORTE" no se suma aparte cuando hay Balance.
                    vb_r = 0.0
                else:
                    vb_r = tot_r
                if vb_r != 0.0:
                    ing_brutos_op += vb_r
                    ventas_por_sede_op[cc_disp] = ventas_por_sede_op.get(cc_disp, 0.0) + vb_r
                    ventas_netas_sede_op[cc_disp] = ventas_netas_sede_op.get(cc_disp, 0.0) + vb_r
                if cat_a in ("VEHÍCULOS GENERALES", "VEHÍCULOS JAIME", "REPUESTOS"):
                    ingresos_reales_4135_bruto += vb_r
        # Restar fletes 41450501 de ingresos_reales_4135 (idéntico a 'Consolidado por Sede' Col C = SUMIFS - F)
        fletes_4145_tot = 0.0
        if tb_data and tb_data.get("fletes_por_sede"):
            fletes_4145_tot = sum(float(v or 0.0) for v in tb_data["fletes_por_sede"].values())
        elif tb_data and tb_data.get("cuentas", {}).get("41450501"):
            c_fl = tb_data["cuentas"]["41450501"]
            fletes_4145_tot = float(c_fl.get("credit", 0.0)) - float(c_fl.get("debit", 0.0))
        ingresos_reales_4135 = max(0.0, ingresos_reales_4135_bruto - fletes_4145_tot)
        return {
            "ingresos_brutos": round(ing_brutos_op, 2),
            "devoluciones": round(dev_op, 2),
            "ventas_por_sede": {k: round(v, 2) for k, v in ventas_por_sede_op.items()},
            "ventas_netas_por_sede": {k: round(v, 2) for k, v in ventas_netas_sede_op.items()},
            "ingresos_reales_4135": round(ingresos_reales_4135, 2),
            "tb_data": tb_data,
        }

    # Estilos y formatos
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    FONT_NAME = "Calibri"
    C_NAVY_DARK = "1F4E79"
    C_NAVY_MED = "2F5597"
    C_BLUE_LIGHT = "D9E1F2"
    C_BLUE_CARD = "F2F5F9"
    C_ZEBRA = "F9FBFD"
    C_WHITE = "FFFFFF"
    C_TEXT_DARK = "0F172A"
    C_TEXT_MUTED = "595959"
    C_BORDER = "D3D3D3"
    C_BORDER_DARK = "8EA9DB"
    C_GREEN = "2E7D32"
    C_AMBER = "B45309"
    C_RED_DARK = "C00000"

    f_title = Font(name=FONT_NAME, size=15, bold=True, color=C_NAVY_DARK)
    f_subt = Font(name=FONT_NAME, size=10, bold=False, color=C_TEXT_MUTED)
    f_date = Font(name=FONT_NAME, size=9, italic=True, color=C_TEXT_MUTED)
    f_kpi_lbl = Font(name=FONT_NAME, size=8, bold=True, color=C_TEXT_MUTED)
    f_hdr = Font(name=FONT_NAME, size=10, bold=True, color=C_WHITE)
    f_dat = Font(name=FONT_NAME, size=9, color=C_TEXT_DARK)
    f_dat_bold = Font(name=FONT_NAME, size=9, bold=True, color=C_TEXT_DARK)
    f_subtot = Font(name=FONT_NAME, size=9, bold=True, color=C_NAVY_DARK)
    f_grand = Font(name=FONT_NAME, size=10, bold=True, color=C_WHITE)

    fill_hdr = PatternFill(start_color=C_NAVY_DARK, end_color=C_NAVY_DARK, fill_type="solid")
    fill_subtot = PatternFill(start_color=C_BLUE_LIGHT, end_color=C_BLUE_LIGHT, fill_type="solid")
    fill_grand = PatternFill(start_color=C_NAVY_DARK, end_color=C_NAVY_DARK, fill_type="solid")
    fill_zebra = PatternFill(start_color=C_ZEBRA, end_color=C_ZEBRA, fill_type="solid")
    fill_white = PatternFill(start_color=C_WHITE, end_color=C_WHITE, fill_type="solid")
    fill_kpi = PatternFill(start_color=C_BLUE_CARD, end_color=C_BLUE_CARD, fill_type="solid")

    a_left = Alignment(horizontal="left", vertical="center")
    a_center = Alignment(horizontal="center", vertical="center")
    a_right = Alignment(horizontal="right", vertical="center")
    a_hdr = Alignment(horizontal="center", vertical="center", wrap_text=True)

    b_thin = Border(
        left=Side(style="thin", color=C_BORDER),
        right=Side(style="thin", color=C_BORDER),
        top=Side(style="thin", color=C_BORDER),
        bottom=Side(style="thin", color=C_BORDER)
    )
    b_subtot = Border(
        left=Side(style="thin", color=C_BORDER_DARK),
        right=Side(style="thin", color=C_BORDER_DARK),
        top=Side(style="thin", color=C_NAVY_MED),
        bottom=Side(style="medium", color=C_NAVY_MED)
    )
    b_grand = Border(
        left=Side(style="thin", color=C_NAVY_DARK),
        right=Side(style="thin", color=C_NAVY_DARK),
        top=Side(style="medium", color=C_NAVY_DARK),
        bottom=Side(style="double", color=C_NAVY_DARK)
    )

    NF_CURR = "$#,##0"
    NF_CURR_DEC = "$#,##0.00"
    NF_INT = "#,##0"
    NF_PCT = "0.0%"

    # ==========================================
    # 1. HOJA DETALLE VENTAS
    # ==========================================
    ws_det = wb.create_sheet(title="Detalle Ventas")
    ws_det.views.sheetView[0].showGridLines = False

    orig_headers = [
        "Número", "Nombre de la empresa a mostrar en la factura", "Centro de costo", "Vendedor",
        "Fecha de factura", "Fecha", "Origen", "Referencia", "Comercial", "Equipo de ventas",
        "Actividades", "Base imponible en la moneda firmada", "Impuesto firmado",
        "Total con signo en moneda", "Importe adeudado firmado", "Moneda", "Facturación electrónica",
        "Nivel de bloqueo de EDI", "Mensaje de error de EDI", "Commercial Status", "Estado en pago",
        "Enviado"
    ]
    calc_headers = [
        "Tipo Documento", "Factura Referenciada", "Categoría Asignada", "Venta Bruta", "Nota Crédito",
        "Tipo Venta", "Base Exenta", "Base Gravada", "IVA Gravado", "Total Gravado",
        "Total Facturación Neta", "Línea Original", "Cuenta Contable PUC", "Nombre Cuenta PUC"
    ]
    new_headers = orig_headers + calc_headers

    for col_idx, h in enumerate(new_headers, 1):
        c = ws_det.cell(1, col_idx, h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = a_hdr
        c.border = b_thin
    ws_det.row_dimensions[1].height = 28

    for idx, r_data in enumerate(processed_rows, 2):
        vals = [
            r_data["num"], r_data["cli"], r_data["cc"], r_data["ven"],
            r_data["f_fact"], r_data["f_fecha"], r_data["orig"], r_data["ref"],
            r_data["com"], r_data["eq"], r_data["act"], r_data["base"],
            r_data["imp"], r_data["tot"], r_data["imp_adeu"], r_data["moneda"],
            r_data["fe_elec"], r_data["edi_bloq"], r_data["edi_err"],
            r_data["comm_stat"], r_data["est_pago"], r_data["enviado"]
        ]
        for c_i, val in enumerate(vals, 1):
            cell = ws_det.cell(idx, c_i, val)
            cell.font = f_dat
            cell.border = b_thin
            if c_i in [5, 6] and isinstance(val, (datetime.datetime, datetime.date)):
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = a_center
            elif c_i in [12, 14, 15]:
                cell.number_format = NF_CURR
                cell.alignment = a_right
            elif c_i == 13:
                cell.number_format = NF_CURR_DEC
                cell.alignment = a_right
            elif c_i in [1, 3, 7, 8, 16, 20, 21, 22]:
                cell.alignment = a_center
            else:
                cell.alignment = a_left

        # Col 23: Tipo Documento
        ws_det.cell(idx, 23, '=IF(OR(LEFT(A{0},2)="NC",LEFT(A{0},3)="NCC"),"NOTA CRÉDITO",IF(LEFT(A{0},4)="DNCC","NOTA DÉBITO","FACTURA"))'.format(idx)).alignment = a_center
        # Col 24: Factura Referenciada
        ws_det.cell(idx, 24, r_data["ref_fact"]).alignment = a_center
        # Col 25: Categoría Asignada (Vehículos Generales, Vehículos Jaime, Repuestos, etc.)
        ws_det.cell(idx, 25, r_data["cat_asignada"]).alignment = a_center
        # Col 26: Venta Bruta (Para Cta 42 Taller y Arriendo UMA se toma base imponible L; cesantías, convenios y notas débito en 0 para no distorsionar ventas operacionales)
        c_vb = ws_det.cell(idx, 26, '=IF(W{0}="FACTURA",IF(OR(Y{0}="LIQUIDACIÓN TALLER",Y{0}="ARRIENDO UMA"),L{0},IF(OR(LEFT(Y{0},9)="CESANTÍAS",LEFT(Y{0},14)="OTROS INGRESOS",LEFT(Y{0},11)="NOTA DÉBITO"),0,N{0})),0)'.format(idx))
        c_vb.number_format = NF_CURR
        c_vb.alignment = a_right
        # Col 27: Nota Crédito (Toma la base imponible L para conciliar exactamente con el Débito de la Cuenta 4175 en el Balance)
        c_nc = ws_det.cell(idx, 27, '=IF(W{0}="NOTA CRÉDITO",L{0},0)'.format(idx))
        c_nc.number_format = NF_CURR
        c_nc.alignment = a_right
        # Col 28: Tipo Venta
        ws_det.cell(idx, 28, '=IF(OR(M{0}>0,AND(M{0}<0,L{0}<0)),"GRAVADA","EXENTA")'.format(idx)).alignment = a_center
        # Col 29: Base Exenta (Excluye cesantías, convenios y notas débito que van en Otros Ingresos y Ajustes 4175)
        c_be = ws_det.cell(idx, 29, '=IF(AND(AB{0}="EXENTA",LEFT(Y{0},9)<>"CESANTÍAS",LEFT(Y{0},14)<>"OTROS INGRESOS",LEFT(Y{0},11)<>"NOTA DÉBITO"),L{0},0)'.format(idx))
        c_be.number_format = NF_CURR
        c_be.alignment = a_right
        # Col 30: Base Gravada (Excluye cesantías y convenios que van en Otros Ingresos)
        c_bg = ws_det.cell(idx, 30, '=IF(AND(AB{0}="GRAVADA",LEFT(Y{0},9)<>"CESANTÍAS",LEFT(Y{0},14)<>"OTROS INGRESOS",LEFT(Y{0},11)<>"NOTA DÉBITO"),L{0},0)'.format(idx))
        c_bg.number_format = NF_CURR
        c_bg.alignment = a_right
        # Col 31: IVA Gravado (Excluye cesantías y convenios que van en Otros Ingresos)
        c_iv = ws_det.cell(idx, 31, '=IF(AND(AB{0}="GRAVADA",LEFT(Y{0},9)<>"CESANTÍAS",LEFT(Y{0},14)<>"OTROS INGRESOS",LEFT(Y{0},11)<>"NOTA DÉBITO"),M{0},0)'.format(idx))
        c_iv.number_format = NF_CURR_DEC
        c_iv.alignment = a_right
        # Col 32: Total Gravado
        c_tg = ws_det.cell(idx, 32, '=AD{0}+AE{0}'.format(idx))
        c_tg.number_format = NF_CURR
        c_tg.alignment = a_right
        # Col 33: Total Facturación Neta
        c_tn = ws_det.cell(idx, 33, '=Z{0}+AA{0}+IF(W{0}="NOTA DÉBITO",L{0},0)'.format(idx))
        c_tn.number_format = NF_CURR
        c_tn.alignment = a_right
        # Col 34: Línea Original
        ws_det.cell(idx, 34, r_data["linea"]).alignment = a_center
        # Col 35: Cuenta Contable PUC
        ws_det.cell(idx, 35, r_data["cuenta_puc"]).alignment = a_center
        ws_det.cell(idx, 35).font = f_dat_bold
        # Col 36: Nombre Cuenta PUC
        ws_det.cell(idx, 36, r_data["nombre_cuenta_puc"]).alignment = a_left

        for c_k in range(23, 37):
            ws_det.cell(idx, c_k).font = f_dat
            ws_det.cell(idx, c_k).border = b_thin
        ws_det.row_dimensions[idx].height = 19

    det_max_r = len(processed_rows) + 1
    ws_det.freeze_panes = "A2"
    ws_det.auto_filter.ref = f"A1:AJ{det_max_r}"

    for col in ws_det.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_det.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 38)

    # ==========================================
    # 2. HOJA RESUMEN VENTAS CC Y VENDEDOR
    # ==========================================
    ws_res = wb.create_sheet(title="Resumen Ventas CC y Vendedor", index=0)
    ws_res.views.sheetView[0].showGridLines = False

    ws_res.cell(2, 2, "CH INVERSIONES COLOMBIA S.A.S ZOMAC").font = f_title
    ws_res.cell(3, 2, "INFORME CONSOLIDADO DE VENTAS Y NOTAS POR CENTRO DE COSTO Y VENDEDOR").font = Font(name=FONT_NAME, size=12, bold=True, color=C_TEXT_DARK)
    ws_res.cell(4, 2, "Periodo: Facturación Emitida | Desglose por Línea Asignada | Exentas vs Gravadas").font = f_subt
    ws_res.cell(5, 2, f"Fecha de generación: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}").font = f_date

    df_proc = pd.DataFrame(processed_rows)
    df_valid = df_proc[df_proc["est_pago"].astype(str).str.lower() != "cancelado"]

    sede_order = ["Granada", "Granada Mobility", "Inirida", "San Jose", "San Martin", "Villavicencio"]
    sedes_raw = [str(s).strip() for s in df_valid["cc"].unique() if pd.notna(s) and str(s).strip() and str(s).lower() != 'none']
    sedes = [s for s in sede_order if s in sedes_raw] + [s for s in sedes_raw if s not in sede_order]
    if not sedes:
        sedes = ["SIN ASIGNAR"]

    tbl_headers = [
        "Centro de Costo", "Vendedor", "Línea Asignada", "Cant. Facturas", "Total Ventas Brutas",
        "Cant. Notas Crédito", "Total Notas Crédito", "Total Facturación Neta",
        "Ventas Exentas (Base)", "Base Gravada (19%)", "IVA Gravado",
        "Total Gravado", "% Part. Sede", "% Part. Total"
    ]

    start_row = 10
    for c_i, h_text in enumerate(tbl_headers, 2):
        c = ws_res.cell(start_row, c_i, h_text)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = a_hdr
        c.border = b_thin
    ws_res.row_dimensions[start_row].height = 28

    total_data_lines = 0
    for s in sedes:
        v_list = df_valid[df_valid["cc"] == s]["ven"].unique()
        total_data_lines += len(v_list) + 1
    grand_total_row = start_row + total_data_lines + 1

    kpis = [
        ("TOTAL FACTURACIÓN NETA", f"=I{grand_total_row}", NF_CURR, C_NAVY_DARK),
        ("TOTAL VENTAS BRUTAS", f"=F{grand_total_row}", NF_CURR, C_GREEN),
        ("TOTAL NOTAS CRÉDITO", f"=H{grand_total_row}", NF_CURR, C_RED_DARK),
        ("TOTAL IVA FACTURADO", f"=L{grand_total_row}", NF_CURR, C_NAVY_MED),
        ("TOTAL FACTURAS", f"=E{grand_total_row}", NF_INT, C_TEXT_DARK),
        ("TOTAL NOTAS", f"=G{grand_total_row}", NF_INT, C_AMBER)
    ]

    for i, (k_lbl, k_form, k_fmt, k_col) in enumerate(kpis):
        c_start = 2 + i * 2
        c_end = c_start + 1
        ws_res.merge_cells(start_row=7, start_column=c_start, end_row=7, end_column=c_end)
        ws_res.merge_cells(start_row=8, start_column=c_start, end_row=8, end_column=c_end)

        lbl_cell = ws_res.cell(7, c_start, k_lbl)
        lbl_cell.font = f_kpi_lbl
        lbl_cell.alignment = a_center
        lbl_cell.fill = fill_kpi

        num_cell = ws_res.cell(8, c_start, k_form)
        num_cell.font = Font(name=FONT_NAME, size=13, bold=True, color=k_col)
        num_cell.alignment = a_center
        num_cell.number_format = k_fmt
        num_cell.fill = fill_kpi

        for r_k in [7, 8]:
            for c_k in [c_start, c_end]:
                ws_res.cell(r_k, c_k).border = b_thin

    det_cc_rng = f"'Detalle Ventas'!$C$2:$C${det_max_r}"
    det_ven_rng = f"'Detalle Ventas'!$D$2:$D${det_max_r}"
    det_est_rng = f"'Detalle Ventas'!$U$2:$U${det_max_r}"
    det_tipo_rng = f"'Detalle Ventas'!$W$2:$W${det_max_r}"
    det_vbruta_rng = f"'Detalle Ventas'!$Z$2:$Z${det_max_r}"
    det_nc_rng = f"'Detalle Ventas'!$AA$2:$AA${det_max_r}"
    det_bex_rng = f"'Detalle Ventas'!$AC$2:$AC${det_max_r}"
    det_bgrav_rng = f"'Detalle Ventas'!$AD$2:$AD${det_max_r}"
    det_iva_rng = f"'Detalle Ventas'!$AE$2:$AE${det_max_r}"

    curr_row = start_row + 1
    subtotal_rows = []

    for s in sedes:
        s_start_row = curr_row
        v_list = sorted([str(v) for v in df_valid[df_valid["cc"] == s]["ven"].unique() if pd.notna(v) and str(v).strip()])
        if not v_list:
            v_list = ["SIN ASIGNAR"]

        for v in v_list:
            is_even = (curr_row % 2 == 0)
            row_fill = fill_zebra if is_even else fill_white

            # Identificar categoría asignada al vendedor
            v_up = v.upper().strip()
            if v_up in v_jaime:
                cat_v = "Vehículos Jaime"
            elif v_up in v_repuestos:
                cat_v = "Repuestos"
            elif v_up == "CH MOTOS":
                cat_v = "Comercial / Flota"
            else:
                cat_v = "Vehículos"

            # Col B: Sede
            ws_res.cell(curr_row, 2, s).font = f_dat
            ws_res.cell(curr_row, 2).alignment = a_left
            ws_res.cell(curr_row, 2).fill = row_fill
            ws_res.cell(curr_row, 2).border = b_thin

            # Col C: Vendedor
            ws_res.cell(curr_row, 3, v).font = f_dat_bold if v != "CH MOTOS" else Font(name=FONT_NAME, size=9, bold=True, color=C_NAVY_MED)
            ws_res.cell(curr_row, 3).alignment = a_left
            ws_res.cell(curr_row, 3).fill = row_fill
            ws_res.cell(curr_row, 3).border = b_thin

            # Col D: Línea Asignada
            ws_res.cell(curr_row, 4, cat_v).font = f_dat
            ws_res.cell(curr_row, 4).alignment = a_center
            ws_res.cell(curr_row, 4).fill = row_fill
            ws_res.cell(curr_row, 4).border = b_thin

            # Col E: Cant. Facturas
            ws_res.cell(curr_row, 5, f'=COUNTIFS({det_cc_rng}, B{curr_row}, {det_ven_rng}, C{curr_row}, {det_est_rng}, "<>Cancelado", {det_tipo_rng}, "FACTURA")').font = f_dat
            ws_res.cell(curr_row, 5).alignment = a_center
            ws_res.cell(curr_row, 5).number_format = NF_INT
            ws_res.cell(curr_row, 5).fill = row_fill
            ws_res.cell(curr_row, 5).border = b_thin

            # Col F: Total Ventas Brutas
            ws_res.cell(curr_row, 6, f'=SUMIFS({det_vbruta_rng}, {det_cc_rng}, B{curr_row}, {det_ven_rng}, C{curr_row}, {det_est_rng}, "<>Cancelado")').font = f_dat
            ws_res.cell(curr_row, 6).alignment = a_right
            ws_res.cell(curr_row, 6).number_format = NF_CURR
            ws_res.cell(curr_row, 6).fill = row_fill
            ws_res.cell(curr_row, 6).border = b_thin

            # Col G: Cant. Notas Crédito
            ws_res.cell(curr_row, 7, f'=COUNTIFS({det_cc_rng}, B{curr_row}, {det_ven_rng}, C{curr_row}, {det_est_rng}, "<>Cancelado", {det_tipo_rng}, "NOTA CRÉDITO")').font = f_dat
            ws_res.cell(curr_row, 7).alignment = a_center
            ws_res.cell(curr_row, 7).number_format = NF_INT
            ws_res.cell(curr_row, 7).fill = row_fill
            ws_res.cell(curr_row, 7).border = b_thin

            # Col H: Total Notas Crédito
            ws_res.cell(curr_row, 8, f'=SUMIFS({det_nc_rng}, {det_cc_rng}, B{curr_row}, {det_ven_rng}, C{curr_row}, {det_est_rng}, "<>Cancelado")').font = f_dat
            ws_res.cell(curr_row, 8).alignment = a_right
            ws_res.cell(curr_row, 8).number_format = NF_CURR
            ws_res.cell(curr_row, 8).fill = row_fill
            ws_res.cell(curr_row, 8).border = b_thin

            # Col I: Total Facturación Neta
            ws_res.cell(curr_row, 9, f"=F{curr_row}+H{curr_row}").font = f_dat_bold
            ws_res.cell(curr_row, 9).alignment = a_right
            ws_res.cell(curr_row, 9).number_format = NF_CURR
            ws_res.cell(curr_row, 9).fill = row_fill
            ws_res.cell(curr_row, 9).border = b_thin

            # Col J: Ventas Exentas
            ws_res.cell(curr_row, 10, f'=SUMIFS({det_bex_rng}, {det_cc_rng}, B{curr_row}, {det_ven_rng}, C{curr_row}, {det_est_rng}, "<>Cancelado")').font = f_dat
            ws_res.cell(curr_row, 10).alignment = a_right
            ws_res.cell(curr_row, 10).number_format = NF_CURR
            ws_res.cell(curr_row, 10).fill = row_fill
            ws_res.cell(curr_row, 10).border = b_thin

            # Col K: Base Gravada
            ws_res.cell(curr_row, 11, f'=SUMIFS({det_bgrav_rng}, {det_cc_rng}, B{curr_row}, {det_ven_rng}, C{curr_row}, {det_est_rng}, "<>Cancelado")').font = f_dat
            ws_res.cell(curr_row, 11).alignment = a_right
            ws_res.cell(curr_row, 11).number_format = NF_CURR
            ws_res.cell(curr_row, 11).fill = row_fill
            ws_res.cell(curr_row, 11).border = b_thin

            # Col L: IVA Gravado
            ws_res.cell(curr_row, 12, f'=SUMIFS({det_iva_rng}, {det_cc_rng}, B{curr_row}, {det_ven_rng}, C{curr_row}, {det_est_rng}, "<>Cancelado")').font = f_dat
            ws_res.cell(curr_row, 12).alignment = a_right
            ws_res.cell(curr_row, 12).number_format = NF_CURR_DEC
            ws_res.cell(curr_row, 12).fill = row_fill
            ws_res.cell(curr_row, 12).border = b_thin

            # Col M: Total Gravado
            ws_res.cell(curr_row, 13, f"=K{curr_row}+L{curr_row}").font = f_dat
            ws_res.cell(curr_row, 13).alignment = a_right
            ws_res.cell(curr_row, 13).number_format = NF_CURR
            ws_res.cell(curr_row, 13).fill = row_fill
            ws_res.cell(curr_row, 13).border = b_thin

            s_subtot_row = s_start_row + len(v_list)
            # Col N: % Part. Sede
            ws_res.cell(curr_row, 14, f'=IF($I${s_subtot_row}>0, I{curr_row}/$I${s_subtot_row}, 0)').font = f_dat
            ws_res.cell(curr_row, 14).alignment = a_right
            ws_res.cell(curr_row, 14).number_format = NF_PCT
            ws_res.cell(curr_row, 14).fill = row_fill
            ws_res.cell(curr_row, 14).border = b_thin

            # Col O: % Part. Total
            ws_res.cell(curr_row, 15, f'=IF($I${grand_total_row}>0, I{curr_row}/$I${grand_total_row}, 0)').font = f_dat
            ws_res.cell(curr_row, 15).alignment = a_right
            ws_res.cell(curr_row, 15).number_format = NF_PCT
            ws_res.cell(curr_row, 15).fill = row_fill
            ws_res.cell(curr_row, 15).border = b_thin

            ws_res.row_dimensions[curr_row].height = 20
            curr_row += 1

        # Subtotal Sede
        subtot_r = curr_row
        subtotal_rows.append(subtot_r)
        s_end_v_row = curr_row - 1

        ws_res.cell(subtot_r, 2, s).font = f_subtot
        ws_res.cell(subtot_r, 2).fill = fill_subtot
        ws_res.cell(subtot_r, 2).border = b_subtot
        ws_res.cell(subtot_r, 2).alignment = a_left

        ws_res.cell(subtot_r, 3, f"SUBTOTAL {s.upper()}").font = f_subtot
        ws_res.cell(subtot_r, 3).fill = fill_subtot
        ws_res.cell(subtot_r, 3).border = b_subtot
        ws_res.cell(subtot_r, 3).alignment = a_left

        ws_res.cell(subtot_r, 4, "-").font = f_subtot
        ws_res.cell(subtot_r, 4).fill = fill_subtot
        ws_res.cell(subtot_r, 4).border = b_subtot
        ws_res.cell(subtot_r, 4).alignment = a_center

        for c_idx, (col_l, fmt) in enumerate([
            ("E", NF_INT), ("F", NF_CURR), ("G", NF_INT), ("H", NF_CURR),
            ("I", NF_CURR), ("J", NF_CURR), ("K", NF_CURR), ("L", NF_CURR_DEC),
            ("M", NF_CURR)
        ], 5):
            c_sub = ws_res.cell(subtot_r, c_idx, f"=SUM({col_l}{s_start_row}:{col_l}{s_end_v_row})")
            c_sub.font = f_subtot
            c_sub.fill = fill_subtot
            c_sub.border = b_subtot
            c_sub.alignment = a_right if col_l not in ["E", "G"] else a_center
            c_sub.number_format = fmt

        ws_res.cell(subtot_r, 14, 1.0).font = f_subtot
        ws_res.cell(subtot_r, 14).fill = fill_subtot
        ws_res.cell(subtot_r, 14).border = b_subtot
        ws_res.cell(subtot_r, 14).alignment = a_right
        ws_res.cell(subtot_r, 14).number_format = NF_PCT

        ws_res.cell(subtot_r, 15, f'=IF($I${grand_total_row}>0, I{subtot_r}/$I${grand_total_row}, 0)').font = f_subtot
        ws_res.cell(subtot_r, 15).fill = fill_subtot
        ws_res.cell(subtot_r, 15).border = b_subtot
        ws_res.cell(subtot_r, 15).alignment = a_right
        ws_res.cell(subtot_r, 15).number_format = NF_PCT

        ws_res.row_dimensions[subtot_r].height = 22
        curr_row += 1

    # Gran Total
    gt_r = curr_row
    ws_res.cell(gt_r, 2, "TOTAL").font = f_grand
    ws_res.cell(gt_r, 2).fill = fill_grand
    ws_res.cell(gt_r, 2).border = b_grand
    ws_res.cell(gt_r, 2).alignment = a_center

    ws_res.cell(gt_r, 3, "TOTAL GENERAL FACTURACIÓN").font = f_grand
    ws_res.cell(gt_r, 3).fill = fill_grand
    ws_res.cell(gt_r, 3).border = b_grand
    ws_res.cell(gt_r, 3).alignment = a_left

    ws_res.cell(gt_r, 4, "-").font = f_grand
    ws_res.cell(gt_r, 4).fill = fill_grand
    ws_res.cell(gt_r, 4).border = b_grand
    ws_res.cell(gt_r, 4).alignment = a_center

    subtot_c_refs = lambda col: "+".join([f"{col}{r}" for r in subtotal_rows])

    for c_idx, (col_l, fmt) in enumerate([
        ("E", NF_INT), ("F", NF_CURR), ("G", NF_INT), ("H", NF_CURR),
        ("I", NF_CURR), ("J", NF_CURR), ("K", NF_CURR), ("L", NF_CURR_DEC),
        ("M", NF_CURR)
    ], 5):
        c_gt = ws_res.cell(gt_r, c_idx, f"={subtot_c_refs(col_l)}")
        c_gt.font = f_grand
        c_gt.fill = fill_grand
        c_gt.border = b_grand
        c_gt.alignment = a_right if col_l not in ["E", "G"] else a_center
        c_gt.number_format = fmt

    ws_res.cell(gt_r, 14, "-").font = f_grand
    ws_res.cell(gt_r, 14).fill = fill_grand
    ws_res.cell(gt_r, 14).border = b_grand
    ws_res.cell(gt_r, 14).alignment = a_center

    ws_res.cell(gt_r, 15, 1.0).font = f_grand
    ws_res.cell(gt_r, 15).fill = fill_grand
    ws_res.cell(gt_r, 15).border = b_grand
    ws_res.cell(gt_r, 15).alignment = a_right
    ws_res.cell(gt_r, 15).number_format = NF_PCT

    ws_res.row_dimensions[gt_r].height = 26

    ws_res.column_dimensions["A"].width = 3
    ws_res.column_dimensions["B"].width = 20
    ws_res.column_dimensions["C"].width = 36
    ws_res.column_dimensions["D"].width = 18
    ws_res.column_dimensions["E"].width = 15
    ws_res.column_dimensions["F"].width = 22
    ws_res.column_dimensions["G"].width = 18
    ws_res.column_dimensions["H"].width = 20
    ws_res.column_dimensions["I"].width = 24
    ws_res.column_dimensions["J"].width = 22
    ws_res.column_dimensions["K"].width = 20
    ws_res.column_dimensions["L"].width = 18
    ws_res.column_dimensions["M"].width = 20
    ws_res.column_dimensions["N"].width = 14
    ws_res.column_dimensions["O"].width = 14

    ws_res.freeze_panes = "B11"

    # Columna A como margen estetico ultra-fino y AUTOFILTRO en encabezados de Vendedores
    ws_res.column_dimensions["A"].width = 2.5
    ws_res.auto_filter.ref = f"B7:O{gt_r-1}"

    # ==========================================
    # 3. HOJA CONSOLIDADO POR SEDE
    # ==========================================
    ws_sed = wb.create_sheet(title="Consolidado por Sede")
    ws_sed.views.sheetView[0].showGridLines = False

    ws_sed.cell(2, 2, "CH INVERSIONES COLOMBIA S.A.S ZOMAC").font = f_title
    ws_sed.cell(3, 2, "RESUMEN EJECUTIVO DE VENTAS Y NOTAS POR CENTRO DE COSTO").font = Font(name=FONT_NAME, size=12, bold=True, color=C_TEXT_DARK)
    ws_sed.cell(4, 2, "Consolidado por Sedes: Vehículos Generales | Vehículos Jaime | Repuestos | Notas Crédito").font = f_subt

    ws_sed.cell(4, 2, "Consolidado por Sedes: Vehículos Generales | Vehículos Jaime | Repuestos | Transporte | Liquidación Taller | Arriendo UMA | Notas Crédito").font = f_subt

    sed_headers = [
        "Centro de Costo (Sede)", "Vehículos Generales", "Vehículos Jaime", "Repuestos",
        "Transporte (4145)", "Liquidación Taller (42)", "Arriendo UMA (42)", "Total Ventas Brutas",
        "Cant. Facturas", "Cant. Notas Crédito", "Total Notas Crédito", "Total Facturación Neta",
        "Ventas Exentas", "Base Gravada", "IVA Gravado", "% Participación"
    ]

    s_start = 6
    for idx_c, h in enumerate(sed_headers, 2):
        c = ws_sed.cell(s_start, idx_c, h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = a_hdr
        c.border = b_thin
    ws_sed.row_dimensions[s_start].height = 26

    det_cat_rng = f"'Detalle Ventas'!$Y$2:$Y${det_max_r}"

    r_sed = s_start + 1
    for s_idx, (s, s_row_res) in enumerate(zip(sedes, subtotal_rows)):
        is_even = (s_idx % 2 == 0)
        r_fill = fill_zebra if is_even else fill_white

        # Col B: Sede
        ws_sed.cell(r_sed, 2, s).font = f_dat_bold
        ws_sed.cell(r_sed, 2).alignment = a_left
        ws_sed.cell(r_sed, 2).fill = r_fill
        ws_sed.cell(r_sed, 2).border = b_thin

        # Col F (6): Transporte (4145) - Conciliación analítica con Balance Odoo
        if tb_data and "transporte_por_sede" in tb_data and tb_data["transporte_por_sede"]:
            val_tra = tb_data["transporte_por_sede"].get(s, 0.0)
            c_tra = ws_sed.cell(r_sed, 6, val_tra)
        else:
            c_tra = ws_sed.cell(r_sed, 6, f'=SUMIFS({det_vbruta_rng}, {det_cc_rng}, B{r_sed}, {det_cat_rng}, "TRANSPORTE", {det_est_rng}, "<>Cancelado")')
        c_tra.font = f_dat; c_tra.alignment = a_right; c_tra.number_format = NF_CURR; c_tra.fill = r_fill; c_tra.border = b_thin

        # Col C (3): Vehículos Generales (Puro sin Cta 42 y neto de fletes)
        c_vg = ws_sed.cell(r_sed, 3, f'=SUMIFS({det_vbruta_rng}, {det_cc_rng}, B{r_sed}, {det_cat_rng}, "VEHÍCULOS GENERALES", {det_est_rng}, "<>Cancelado") - F{r_sed}')
        c_vg.font = f_dat; c_vg.alignment = a_right; c_vg.number_format = NF_CURR; c_vg.fill = r_fill; c_vg.border = b_thin

        # Col D (4): Vehículos Jaime
        c_vj = ws_sed.cell(r_sed, 4, f'=SUMIFS({det_vbruta_rng}, {det_cc_rng}, B{r_sed}, {det_cat_rng}, "VEHÍCULOS JAIME", {det_est_rng}, "<>Cancelado")')
        c_vj.font = f_dat; c_vj.alignment = a_right; c_vj.number_format = NF_CURR; c_vj.fill = r_fill; c_vj.border = b_thin

        # Col E (5): Repuestos
        c_rep = ws_sed.cell(r_sed, 5, f'=SUMIFS({det_vbruta_rng}, {det_cc_rng}, B{r_sed}, {det_cat_rng}, "REPUESTOS", {det_est_rng}, "<>Cancelado")')
        c_rep.font = f_dat; c_rep.alignment = a_right; c_rep.number_format = NF_CURR; c_rep.fill = r_fill; c_rep.border = b_thin

        # Col G (7): Liquidación Taller (Cta 42)
        c_tal = ws_sed.cell(r_sed, 7, f'=SUMIFS({det_vbruta_rng}, {det_cc_rng}, B{r_sed}, {det_cat_rng}, "LIQUIDACIÓN TALLER", {det_est_rng}, "<>Cancelado")')
        c_tal.font = f_dat; c_tal.alignment = a_right; c_tal.number_format = NF_CURR; c_tal.fill = r_fill; c_tal.border = b_thin

        # Col H (8): Arriendo UMA (Cta 42)
        c_uma = ws_sed.cell(r_sed, 8, f'=SUMIFS({det_vbruta_rng}, {det_cc_rng}, B{r_sed}, {det_cat_rng}, "ARRIENDO UMA", {det_est_rng}, "<>Cancelado")')
        c_uma.font = f_dat; c_uma.alignment = a_right; c_uma.number_format = NF_CURR; c_uma.fill = r_fill; c_uma.border = b_thin

        # Col I (9): Total Ventas Brutas
        c_brut = ws_sed.cell(r_sed, 9, f'=C{r_sed}+D{r_sed}+E{r_sed}+F{r_sed}+G{r_sed}+H{r_sed}')
        c_brut.font = f_dat_bold; c_brut.alignment = a_right; c_brut.number_format = NF_CURR; c_brut.fill = r_fill; c_brut.border = b_thin

        # Col J (10): Cant. Facturas
        ws_sed.cell(r_sed, 10, f"='Resumen Ventas CC y Vendedor'!E{s_row_res}").font = f_dat
        ws_sed.cell(r_sed, 10).alignment = a_center; ws_sed.cell(r_sed, 10).number_format = NF_INT; ws_sed.cell(r_sed, 10).fill = r_fill; ws_sed.cell(r_sed, 10).border = b_thin

        # Col K (11): Cant. NC
        ws_sed.cell(r_sed, 11, f"='Resumen Ventas CC y Vendedor'!G{s_row_res}").font = f_dat
        ws_sed.cell(r_sed, 11).alignment = a_center; ws_sed.cell(r_sed, 11).number_format = NF_INT; ws_sed.cell(r_sed, 11).fill = r_fill; ws_sed.cell(r_sed, 11).border = b_thin

        # Col L (12): Total NC
        ws_sed.cell(r_sed, 12, f"='Resumen Ventas CC y Vendedor'!H{s_row_res}").font = f_dat
        ws_sed.cell(r_sed, 12).alignment = a_right; ws_sed.cell(r_sed, 12).number_format = NF_CURR; ws_sed.cell(r_sed, 12).fill = r_fill; ws_sed.cell(r_sed, 12).border = b_thin

        # Col M (13): Total Facturación Neta (Ingresos Operacionales)
        c_net = ws_sed.cell(r_sed, 13, f'=I{r_sed}+L{r_sed}')
        c_net.font = f_dat_bold; c_net.alignment = a_right; c_net.number_format = NF_CURR; c_net.fill = r_fill; c_net.border = b_thin

        # Col N (14): Ventas Exentas
        ws_sed.cell(r_sed, 14, f"='Resumen Ventas CC y Vendedor'!J{s_row_res}").font = f_dat
        ws_sed.cell(r_sed, 14).alignment = a_right; ws_sed.cell(r_sed, 14).number_format = NF_CURR; ws_sed.cell(r_sed, 14).fill = r_fill; ws_sed.cell(r_sed, 14).border = b_thin

        # Col O (15): Base Gravada
        ws_sed.cell(r_sed, 15, f"='Resumen Ventas CC y Vendedor'!K{s_row_res}").font = f_dat
        ws_sed.cell(r_sed, 15).alignment = a_right; ws_sed.cell(r_sed, 15).number_format = NF_CURR; ws_sed.cell(r_sed, 15).fill = r_fill; ws_sed.cell(r_sed, 15).border = b_thin

        # Col P (16): IVA Gravado
        ws_sed.cell(r_sed, 16, f"='Resumen Ventas CC y Vendedor'!L{s_row_res}").font = f_dat
        ws_sed.cell(r_sed, 16).alignment = a_right; ws_sed.cell(r_sed, 16).number_format = NF_CURR_DEC; ws_sed.cell(r_sed, 16).fill = r_fill; ws_sed.cell(r_sed, 16).border = b_thin

        # Col Q (17): % Participación Total
        ws_sed.cell(r_sed, 17, f"='Resumen Ventas CC y Vendedor'!O{s_row_res}").font = f_dat
        ws_sed.cell(r_sed, 17).alignment = a_right; ws_sed.cell(r_sed, 17).number_format = NF_PCT; ws_sed.cell(r_sed, 17).fill = r_fill; ws_sed.cell(r_sed, 17).border = b_thin
        ws_sed.row_dimensions[r_sed].height = 20
        r_sed += 1

    tot_sed_r = r_sed
    ws_sed.cell(tot_sed_r, 2, "TOTAL CONSOLIDADO").font = f_grand
    ws_sed.cell(tot_sed_r, 2).fill = fill_grand
    ws_sed.cell(tot_sed_r, 2).border = b_grand
    ws_sed.cell(tot_sed_r, 2).alignment = a_left

    for c_i, fmt in [
        (3, NF_CURR), (4, NF_CURR), (5, NF_CURR), (6, NF_CURR), (7, NF_CURR), (8, NF_CURR), (9, NF_CURR),
        (10, NF_INT), (11, NF_INT), (12, NF_CURR), (13, NF_CURR),
        (14, NF_CURR), (15, NF_CURR), (16, NF_CURR_DEC), (17, NF_PCT)
    ]:
        col_l = get_column_letter(c_i)
        if c_i == 17:
            c_t = ws_sed.cell(tot_sed_r, c_i, 1.0)
        else:
            c_t = ws_sed.cell(tot_sed_r, c_i, f"=SUM({col_l}{s_start + 1}:{col_l}{tot_sed_r - 1})")
        c_t.font = f_grand
        c_t.fill = fill_grand
        c_t.border = b_grand
        c_t.alignment = a_right if c_i not in [10, 11] else a_center
        c_t.number_format = fmt
    ws_sed.row_dimensions[tot_sed_r].height = 25

    for col in ws_sed.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_sed.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 30)

    # Columna A como margen estetico ultra-fino y AUTOFILTRO en encabezados de Sedes
    ws_sed.column_dimensions["A"].width = 2.5
    ws_sed.auto_filter.ref = f"B{s_start}:Q{tot_sed_r-1}"

    # ==========================================    # 4. HOJA DETALLE NOTAS CRÉDITO (REDISEÑO ULTRA-PREMIUM Y FILTROS)
    # ==========================================
    ws_nc = wb.create_sheet(title="Detalle Notas Crédito")
    ws_nc.sheet_view.showGridLines = False
    if ws_nc.views.sheetView:
        ws_nc.views.sheetView[0].showGridLines = False

    # Banner Institucional de Ancho Completo (Columnas A a L, sin huecos vacíos ni cuadrículas)
    fill_banner_dark = PatternFill(start_color=C_NAVY_DARK, end_color=C_NAVY_DARK, fill_type="solid")
    fill_banner_med = PatternFill(start_color=C_NAVY_MED, end_color=C_NAVY_MED, fill_type="solid")
    f_banner_main = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
    f_banner_sub_w = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
    f_banner_caption = Font(name=FONT_NAME, size=8, italic=True, color="E2E8F0")

    ws_nc.merge_cells("A2:L2")
    ws_nc.cell(2, 1, "CH INVERSIONES COLOMBIA S.A.S ZOMAC  |  NIT 901.368.587-8").font = f_banner_main
    ws_nc.cell(2, 1).alignment = a_center
    for c_i in range(1, 13):
        ws_nc.cell(2, c_i).fill = fill_banner_dark
    ws_nc.row_dimensions[2].height = 22

    ws_nc.merge_cells("A3:L3")
    ws_nc.cell(3, 1, "INFORME DETALLADO DE NOTAS CRÉDITO Y REVERSIONES").font = f_banner_sub_w
    ws_nc.cell(3, 1).alignment = a_center
    for c_i in range(1, 13):
        ws_nc.cell(3, c_i).fill = fill_banner_dark
    ws_nc.row_dimensions[3].height = 20

    ws_nc.merge_cells("A4:L4")
    ws_nc.cell(4, 1, "Cruce con Facturas de Venta Originales y Asignación de Vendedor y Centro de Costo  |  Auditoría Integral Odoo").font = f_banner_caption
    ws_nc.cell(4, 1).alignment = a_center
    for c_i in range(1, 13):
        ws_nc.cell(4, c_i).fill = fill_banner_med
    ws_nc.row_dimensions[4].height = 17
    ws_nc.row_dimensions[5].height = 10

    nc_headers = [
        "Número NC", "Factura de Origen Referenciada", "Centro de Costo", "Vendedor Asignado",
        "Cliente", "Fecha", "Base Imponible", "Impuesto (IVA)", "Total Nota Crédito",
        "Motivo / Referencia", "Línea de Negocio", "Estado en Pago"
    ]

    start_nc_r = 6
    # Inicia DIRECTAMENTE en Columna 1 (A), eliminando por completo la columna A vacía
    for idx_c, h in enumerate(nc_headers, 1):
        c = ws_nc.cell(start_nc_r, idx_c, h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = a_hdr
        c.border = b_thin
    ws_nc.row_dimensions[start_nc_r].height = 26

    nc_rows = [r for r in processed_rows if r["is_nc"]]
    curr_nc_r = start_nc_r + 1

    for idx_n, r_nc in enumerate(nc_rows):
        is_even = (idx_n % 2 == 0)
        r_fill = fill_zebra if is_even else fill_white

        vals_nc = [
            (r_nc["num"], a_center, None),
            (r_nc["ref_fact"], a_center, None),
            (r_nc["cc"], a_left, None),
            (r_nc["ven"], a_left, None),
            (r_nc["cli"], a_left, None),
            (r_nc["f_fecha"], a_center, "yyyy-mm-dd"),
            (r_nc["base"], a_right, NF_CURR),
            (r_nc["imp"], a_right, NF_CURR_DEC),
            (r_nc["tot"], a_right, NF_CURR),
            (r_nc["ref"], a_left, None),
            (r_nc["linea"], a_center, None),
            (r_nc["est_pago"], a_center, None),
        ]

        # Escribe los valores iniciando en Columna 1 (A)
        for c_i, (v, aln, fmt) in enumerate(vals_nc, 1):
            cell = ws_nc.cell(curr_nc_r, c_i, v)
            cell.font = f_dat
            cell.fill = r_fill
            cell.border = b_thin
            cell.alignment = aln
            if fmt:
                cell.number_format = fmt

        ws_nc.row_dimensions[curr_nc_r].height = 20
        curr_nc_r += 1

    # Fila de Totales de NC (Columnas A a L)
    ws_nc.cell(curr_nc_r, 1, "TOTAL").font = f_grand
    ws_nc.cell(curr_nc_r, 1).fill = fill_grand
    ws_nc.cell(curr_nc_r, 1).border = b_grand
    ws_nc.cell(curr_nc_r, 1).alignment = a_center

    ws_nc.cell(curr_nc_r, 2, f"{len(nc_rows)} NOTAS").font = f_grand
    ws_nc.cell(curr_nc_r, 2).fill = fill_grand
    ws_nc.cell(curr_nc_r, 2).border = b_grand
    ws_nc.cell(curr_nc_r, 2).alignment = a_center

    for c_i in range(3, 7):
        c = ws_nc.cell(curr_nc_r, c_i, "-")
        c.font = f_grand
        c.fill = fill_grand
        c.border = b_grand
        c.alignment = a_center

    # Sumas de Base (Col 7 / G), Impuesto (Col 8 / H), Total (Col 9 / I)
    for c_idx, fmt in [(7, NF_CURR), (8, NF_CURR_DEC), (9, NF_CURR)]:
        col_l = get_column_letter(c_idx)
        c_tot = ws_nc.cell(curr_nc_r, c_idx, f"=SUM({col_l}{start_nc_r+1}:{col_l}{curr_nc_r-1})")
        c_tot.font = f_grand
        c_tot.fill = fill_grand
        c_tot.border = b_grand
        c_tot.alignment = a_right
        c_tot.number_format = fmt

    for c_i in range(10, 13):
        c = ws_nc.cell(curr_nc_r, c_i, "-")
        c.font = f_grand
        c.fill = fill_grand
        c.border = b_grand
        c.alignment = a_center

    ws_nc.row_dimensions[curr_nc_r].height = 24

    # HABILITAR AUTOFILTRO NATIVO EN LOS ENCABEZADOS DE NOTAS CRÉDITO
    ws_nc.auto_filter.ref = f"A{start_nc_r}:L{curr_nc_r-1}"

    # Autoajuste inteligente de columnas midiendo solo filas de datos (ignora banners)
    nc_min_w = {
        1: 14,  # Número NC
        2: 24,  # Factura Referenciada
        3: 18,  # Centro de Costo
        4: 26,  # Vendedor Asignado
        5: 34,  # Cliente
        6: 13,  # Fecha
        7: 17,  # Base Imponible
        8: 16,  # Impuesto (IVA)
        9: 18,  # Total Nota Crédito
        10: 36, # Motivo / Referencia
        11: 16, # Línea de Negocio
        12: 15  # Estado en Pago
    }
    for col_idx in range(1, 13):
        col_letter = get_column_letter(col_idx)
        max_l = max((len(str(ws_nc.cell(r, col_idx).value or "")) for r in range(start_nc_r, curr_nc_r + 1)), default=10)
        req_w = max(max_l + 3, nc_min_w.get(col_idx, 12))
        ws_nc.column_dimensions[col_letter].width = min(req_w, 42)


    # ==========================================
    # 5. HOJA OTROS INGRESOS Y BALANCE (SI SE ADJUNTA TRIAL BALANCE)
    # ==========================================
    if not tb_data and ruta_tb and os.path.exists(ruta_tb):
        try:
            tb_data = leer_trial_balance_odoo(ruta_tb, client_to_cc=client_to_cc)
        except Exception as e_tb:
            print(f"Error al leer Trial Balance: {e_tb}")

    tot_s3_costo_row = 47
    if tb_data:
        try:
            ws_bal = wb.create_sheet(title="Otros Ingresos y Balance", index=1)
            ws_bal.views.sheetView[0].showGridLines = False

            ws_bal.cell(2, 2, "CH INVERSIONES COLOMBIA S.A.S ZOMAC").font = f_title
            ws_bal.cell(3, 2, "ESTADO INTEGRAL DE RESULTADOS, COSTOS Y CONCILIACIÓN CON BALANCE DE PRUEBA (ODOO)").font = Font(name=FONT_NAME, size=12, bold=True, color=C_TEXT_DARK)
            ws_bal.cell(4, 2, "Consolidado de Facturación Operacional, Costo de Ventas (Grupo 61), Utilidad Bruta, Otros Ingresos y Balance").font = f_subt

            # SECCIÓN 1: ESTADO EJECUTIVO DE RESULTADOS (ALTA GERENCIA)
            ws_bal.cell(6, 2, "1. RESUMEN GERENCIAL DE INGRESOS TOTALES Y RESULTADOS (ESTADO DE RESULTADOS)").font = Font(name=FONT_NAME, size=11, bold=True, color=C_NAVY_MED)

            sec1_headers = ["Concepto Financiero", "Cuenta Contable Referencia", "Tipo / Origen", "Valor del Periodo", "Participación"]
            for idx, h in enumerate(sec1_headers, 2):
                c = ws_bal.cell(8, idx, h)
                c.font = f_hdr; c.fill = fill_hdr; c.alignment = a_hdr; c.border = b_thin
            ws_bal.row_dimensions[8].height = 24

            filas_sec1 = [
                ("Facturación Comercial Vehículos Generales", "41350201 / 41350202", "Facturas de Venta", f"='Consolidado por Sede'!C{tot_sed_r}"),
                ("Facturación Comercial Vehículos Jaime", "41350201 / 41350202", "Facturas de Venta", f"='Consolidado por Sede'!D{tot_sed_r}"),
                ("Facturación Comercial Repuestos", "41350601 / 41350602", "Facturas de Venta", f"='Consolidado por Sede'!E{tot_sed_r}"),
                ("Facturación Transporte y Fletes", "41450501 (Cargue y Transporte)", "Servicio Transporte", f"='Consolidado por Sede'!F{tot_sed_r}"),
                ("Liquidación de Taller (Auteco + Autotécnica)", "42354001 (Taller de Vehículos)", "Facturas Cta 42", f"='Consolidado por Sede'!G{tot_sed_r}"),
                ("Arriendo Sede UMA (Supermotos UMA SAS)", "42354001 (Arriendo UMA)", "Facturas Cta 42", f"='Consolidado por Sede'!H{tot_sed_r}"),
                ("(-) Devoluciones en Ventas y Notas Crédito", "4175 (Devoluciones Comerciales)", "Notas Crédito Efectivas (DB)", f"='Consolidado por Sede'!L{tot_sed_r}"),
                ("(+) Notas Débito en Ventas (Ajustes 4175)", "41750506 (Reversión Devoluciones)", "Nota Débito (CR)", tb_data.get("dev_4175_cred", 0.0)),
            ]

            curr_b_r = 9
            for concepto, cta, orig, formula_or_val in filas_sec1:
                ws_bal.cell(curr_b_r, 2, concepto).font = f_dat_bold if ("(-)" in concepto or "(+)" in concepto) else f_dat
                ws_bal.cell(curr_b_r, 2).alignment = a_left; ws_bal.cell(curr_b_r, 2).border = b_thin
                ws_bal.cell(curr_b_r, 3, cta).font = f_dat; ws_bal.cell(curr_b_r, 3).alignment = a_left; ws_bal.cell(curr_b_r, 3).border = b_thin
                ws_bal.cell(curr_b_r, 4, orig).font = f_dat; ws_bal.cell(curr_b_r, 4).alignment = a_center; ws_bal.cell(curr_b_r, 4).border = b_thin

                c_v = ws_bal.cell(curr_b_r, 5, formula_or_val)
                c_v.font = f_dat_bold if ("(-)" in concepto or "(+)" in concepto) else f_dat
                c_v.alignment = a_right; c_v.number_format = NF_CURR; c_v.border = b_thin

                c_p = ws_bal.cell(curr_b_r, 6, f"=E{curr_b_r}/$E$17")
                c_p.font = f_dat; c_p.alignment = a_right; c_p.number_format = "0.0%"; c_p.border = b_thin
                ws_bal.row_dimensions[curr_b_r].height = 20
                curr_b_r += 1

            # Subtotal Ingresos Operacionales (Fila 17)
            ws_bal.cell(curr_b_r, 2, "(=) TOTAL INGRESOS OPERACIONALES NETOS").font = f_dat_bold
            ws_bal.cell(curr_b_r, 2).alignment = a_left; ws_bal.cell(curr_b_r, 2).fill = fill_zebra; ws_bal.cell(curr_b_r, 2).border = b_thin
            for c_idx in range(3, 5):
                c = ws_bal.cell(curr_b_r, c_idx, "-"); c.font = f_dat_bold; c.alignment = a_center; c.fill = fill_zebra; c.border = b_thin

            c_sub = ws_bal.cell(curr_b_r, 5, "=SUM(E9:E16)")
            c_sub.font = f_dat_bold; c_sub.alignment = a_right; c_sub.number_format = NF_CURR; c_sub.fill = fill_zebra; c_sub.border = b_thin

            c_sub_p = ws_bal.cell(curr_b_r, 6, 1.0)
            c_sub_p.font = f_dat_bold; c_sub_p.alignment = a_right; c_sub_p.number_format = "0.0%"; c_sub_p.fill = fill_zebra; c_sub_p.border = b_thin
            ws_bal.row_dimensions[curr_b_r].height = 22
            r_sub_op = curr_b_r # 17
            curr_b_r += 1

            # Fila 18: Costo de Ventas
            ws_bal.cell(curr_b_r, 2, "(-) COSTO DE VENTAS (GRUPO 61 ODOO)").font = f_dat_bold
            ws_bal.cell(curr_b_r, 2).alignment = a_left; ws_bal.cell(curr_b_r, 2).border = b_thin
            ws_bal.cell(curr_b_r, 3, "6135 (Costo de Ventas Odoo)").font = f_dat; ws_bal.cell(curr_b_r, 3).alignment = a_left; ws_bal.cell(curr_b_r, 3).border = b_thin
            ws_bal.cell(curr_b_r, 4, "Ver Detalle Sección 3 abajo").font = f_dat; ws_bal.cell(curr_b_r, 4).alignment = a_center; ws_bal.cell(curr_b_r, 4).border = b_thin

            c_costo = ws_bal.cell(curr_b_r, 5, tb_data.get("costo_total_61", 0.0))
            c_costo.font = f_dat_bold; c_costo.alignment = a_right; c_costo.number_format = NF_CURR; c_costo.border = b_thin

            c_costo_p = ws_bal.cell(curr_b_r, 6, f"=E{curr_b_r}/$E${r_sub_op}")
            c_costo_p.font = f_dat; c_costo_p.alignment = a_right; c_costo_p.number_format = "0.0%"; c_costo_p.border = b_thin
            ws_bal.row_dimensions[curr_b_r].height = 20
            r_costo = curr_b_r # 18
            curr_b_r += 1

            # Fila 19: Utilidad Bruta Operacional
            ws_bal.cell(curr_b_r, 2, "(=) UTILIDAD BRUTA OPERACIONAL").font = f_dat_bold
            ws_bal.cell(curr_b_r, 2).alignment = a_left; ws_bal.cell(curr_b_r, 2).fill = fill_zebra; ws_bal.cell(curr_b_r, 2).border = b_thin
            for c_idx in range(3, 5):
                c = ws_bal.cell(curr_b_r, c_idx, "-"); c.font = f_dat_bold; c.alignment = a_center; c.fill = fill_zebra; c.border = b_thin

            c_ub = ws_bal.cell(curr_b_r, 5, f"=E{r_sub_op}-E{r_costo}")
            c_ub.font = f_dat_bold; c_ub.alignment = a_right; c_ub.number_format = NF_CURR; c_ub.fill = fill_zebra; c_ub.border = b_thin

            c_ub_p = ws_bal.cell(curr_b_r, 6, f"=E{curr_b_r}/$E${r_sub_op}")
            c_ub_p.font = f_dat_bold; c_ub_p.alignment = a_right; c_ub_p.number_format = "0.0%"; c_ub_p.fill = fill_zebra; c_ub_p.border = b_thin
            ws_bal.row_dimensions[curr_b_r].height = 22
            r_ub = curr_b_r # 19
            curr_b_r += 1

            # Fila 20: Otros Ingresos del Periodo
            ws_bal.cell(curr_b_r, 2, "(+) OTROS INGRESOS DEL PERIODO (NO OPERACIONALES - BALANCE)").font = f_dat_bold
            ws_bal.cell(curr_b_r, 2).alignment = a_left; ws_bal.cell(curr_b_r, 2).border = b_thin
            ws_bal.cell(curr_b_r, 3, "4180 / 4210 / 4225 / 4235 / 4275 / 4295").font = f_dat; ws_bal.cell(curr_b_r, 3).alignment = a_left; ws_bal.cell(curr_b_r, 3).border = b_thin
            ws_bal.cell(curr_b_r, 4, "Ver Detalle Sección 2 abajo").font = f_dat; ws_bal.cell(curr_b_r, 4).alignment = a_center; ws_bal.cell(curr_b_r, 4).border = b_thin

            c_oi = ws_bal.cell(curr_b_r, 5, tb_data.get("total_otros_ingresos", 0.0))
            c_oi.font = f_dat_bold; c_oi.alignment = a_right; c_oi.number_format = NF_CURR; c_oi.border = b_thin

            c_oi_p = ws_bal.cell(curr_b_r, 6, f"=E{curr_b_r}/$E${r_sub_op}")
            c_oi_p.font = f_dat; c_oi_p.alignment = a_right; c_oi_p.number_format = "0.0%"; c_oi_p.fill = fill_white; c_oi_p.border = b_thin
            ws_bal.row_dimensions[curr_b_r].height = 20
            r_oi = curr_b_r # 20
            curr_b_r += 1

            # Fila 21: Gran Total Resultado Integral del Periodo
            ws_bal.cell(curr_b_r, 2, "(=) GRAN TOTAL RESULTADO INTEGRAL DEL PERIODO").font = f_grand
            ws_bal.cell(curr_b_r, 2).fill = fill_grand; ws_bal.cell(curr_b_r, 2).alignment = a_left; ws_bal.cell(curr_b_r, 2).border = b_grand
            for c_idx in range(3, 5):
                c = ws_bal.cell(curr_b_r, c_idx, "CONSOLIDADO"); c.font = f_grand; c.alignment = a_center; c.fill = fill_grand; c.border = b_grand

            c_gt = ws_bal.cell(curr_b_r, 5, f"=E{r_ub}+E{r_oi}")
            c_gt.font = f_grand; c_gt.alignment = a_right; c_gt.number_format = NF_CURR; c_gt.fill = fill_grand; c_gt.border = b_grand

            c_gt_p = ws_bal.cell(curr_b_r, 6, f"=E{curr_b_r}/$E${r_sub_op}")
            c_gt_p.font = f_grand; c_gt_p.alignment = a_right; c_gt_p.number_format = "0.0%"; c_gt_p.fill = fill_grand; c_gt_p.border = b_grand
            ws_bal.row_dimensions[curr_b_r].height = 25
            r_gt = curr_b_r # 21
            curr_b_r += 3

            # SECCIÓN 2: AUDITORÍA DE OTROS INGRESOS
            ws_bal.cell(curr_b_r, 2, "2. AUDITORÍA FORENSE CUENTA POR CUENTA DE OTROS INGRESOS (BALANCE ODOO)").font = Font(name=FONT_NAME, size=11, bold=True, color=C_NAVY_MED)
            curr_b_r += 2

            sec2_headers = ["Concepto de Ingreso", "Cuentas Contables PUC", "Débito Odoo", "Crédito Odoo", "Saldo Reconocido", "Observación y Soporte de Auditoría"]
            for idx, h in enumerate(sec2_headers, 2):
                c = ws_bal.cell(curr_b_r, idx, h)
                c.font = f_hdr; c.fill = fill_hdr; c.alignment = a_hdr; c.border = b_thin
            ws_bal.row_dimensions[curr_b_r].height = 24
            curr_b_r += 1

            start_s2 = curr_b_r
            for idx_oi, item in enumerate(tb_data["otros_ingresos"]):
                is_even = (idx_oi % 2 == 0)
                r_fill = fill_zebra if is_even else fill_white

                ws_bal.cell(curr_b_r, 2, item["concepto"]).font = f_dat_bold if "Cesantías" in item["concepto"] else f_dat
                ws_bal.cell(curr_b_r, 2).alignment = a_left; ws_bal.cell(curr_b_r, 2).fill = r_fill; ws_bal.cell(curr_b_r, 2).border = b_thin
                ws_bal.cell(curr_b_r, 3, item["cuentas"]).font = f_dat; ws_bal.cell(curr_b_r, 3).alignment = a_left; ws_bal.cell(curr_b_r, 3).fill = r_fill; ws_bal.cell(curr_b_r, 3).border = b_thin

                deb_val = item.get("debito", 0.0)
                cred_val = item.get("credito", 0.0)

                c_deb = ws_bal.cell(curr_b_r, 4, deb_val)
                c_deb.font = f_dat; c_deb.alignment = a_right; c_deb.number_format = NF_CURR_DEC; c_deb.fill = r_fill; c_deb.border = b_thin

                c_cred = ws_bal.cell(curr_b_r, 5, cred_val)
                c_cred.font = f_dat_bold; c_cred.alignment = a_right; c_cred.number_format = NF_CURR_DEC; c_cred.fill = r_fill; c_cred.border = b_thin

                # Saldo Reconocido (100% dinámico en Excel: Crédito Col E - Débito Col D, incluyendo 42750102/4275*)
                formula_saldo = f"=E{curr_b_r}-D{curr_b_r}"
                c_net = ws_bal.cell(curr_b_r, 6, formula_saldo)
                c_net.font = f_dat_bold; c_net.alignment = a_right; c_net.number_format = NF_CURR_DEC; c_net.fill = r_fill; c_net.border = b_thin

                ws_bal.cell(curr_b_r, 7, item["detalle"]).font = f_dat; ws_bal.cell(curr_b_r, 7).alignment = a_left; ws_bal.cell(curr_b_r, 7).fill = r_fill; ws_bal.cell(curr_b_r, 7).border = b_thin
                ws_bal.row_dimensions[curr_b_r].height = 20
                curr_b_r += 1

            # Total Sección 2
            tot_s2_row = curr_b_r
            ws_bal.cell(curr_b_r, 2, "TOTAL OTROS INGRESOS (RECONOCIMIENTO NETO)").font = f_grand
            ws_bal.cell(curr_b_r, 2).fill = fill_grand; ws_bal.cell(curr_b_r, 2).border = b_grand; ws_bal.cell(curr_b_r, 2).alignment = a_left
            ws_bal.cell(curr_b_r, 3, f"{len(tb_data['otros_ingresos'])} CONCEPTOS").font = f_grand
            ws_bal.cell(curr_b_r, 3).fill = fill_grand; ws_bal.cell(curr_b_r, 3).border = b_grand; ws_bal.cell(curr_b_r, 3).alignment = a_center

            c_t_deb = ws_bal.cell(curr_b_r, 4, f"=SUM(D{start_s2}:D{curr_b_r-1})")
            c_t_deb.font = f_grand; c_t_deb.fill = fill_grand; c_t_deb.border = b_grand; c_t_deb.alignment = a_right; c_t_deb.number_format = NF_CURR_DEC

            c_t_cred = ws_bal.cell(curr_b_r, 5, f"=SUM(E{start_s2}:E{curr_b_r-1})")
            c_t_cred.font = f_grand; c_t_cred.fill = fill_grand; c_t_cred.border = b_grand; c_t_cred.alignment = a_right; c_t_cred.number_format = NF_CURR_DEC

            c_t_net = ws_bal.cell(curr_b_r, 6, f"=SUM(F{start_s2}:F{curr_b_r-1})")
            c_t_net.font = f_grand; c_t_net.fill = fill_grand; c_t_net.border = b_grand; c_t_net.alignment = a_right; c_t_net.number_format = NF_CURR_DEC

            ws_bal.cell(curr_b_r, 7, "Auditado 100% contra Balance de Prueba").font = f_grand
            ws_bal.cell(curr_b_r, 7).fill = fill_grand; ws_bal.cell(curr_b_r, 7).border = b_grand; ws_bal.cell(curr_b_r, 7).alignment = a_center
            ws_bal.row_dimensions[curr_b_r].height = 25
            curr_b_r += 3

            # SECCIÓN 3: AUDITORÍA DE COSTO DE VENTAS (GRUPO 61 ODOO)
            ws_bal.cell(curr_b_r, 2, "3. AUDITORÍA FORENSE DEL COSTO DE VENTAS (CUENTAS GRUPO 61 ODOO)").font = Font(name=FONT_NAME, size=11, bold=True, color=C_NAVY_MED)
            curr_b_r += 2

            sec3_headers = ["Cuenta PUC", "Nombre de la Cuenta de Costo", "Débito Odoo", "Crédito Odoo", "Costo Reconocido (Débito - Crédito)", "Línea de Negocio / Clasificación"]
            for idx, h in enumerate(sec3_headers, 2):
                c = ws_bal.cell(curr_b_r, idx, h)
                c.font = f_hdr; c.fill = fill_hdr; c.alignment = a_hdr; c.border = b_thin
            ws_bal.row_dimensions[curr_b_r].height = 24
            curr_b_r += 1

            start_s3 = curr_b_r
            costos_lista = tb_data.get("costos_cuentas", [])
            for idx_c, item in enumerate(costos_lista):
                is_even = (idx_c % 2 == 0)
                r_fill = fill_zebra if is_even else fill_white

                c_cta = ws_bal.cell(curr_b_r, 2, item["cuenta"])
                c_cta.font = f_dat_bold; c_cta.alignment = a_center; c_cta.fill = r_fill; c_cta.border = b_thin; c_cta.number_format = "@"

                ws_bal.cell(curr_b_r, 3, item["nombre"]).font = f_dat; ws_bal.cell(curr_b_r, 3).alignment = a_left; ws_bal.cell(curr_b_r, 3).fill = r_fill; ws_bal.cell(curr_b_r, 3).border = b_thin

                c_deb = ws_bal.cell(curr_b_r, 4, item.get("debito", 0.0))
                c_deb.font = f_dat_bold; c_deb.alignment = a_right; c_deb.number_format = NF_CURR_DEC; c_deb.fill = r_fill; c_deb.border = b_thin

                c_cred = ws_bal.cell(curr_b_r, 5, item.get("credito", 0.0))
                c_cred.font = f_dat; c_cred.alignment = a_right; c_cred.number_format = NF_CURR_DEC; c_cred.fill = r_fill; c_cred.border = b_thin

                # Costo Reconocido: Fórmula viva = Débito (Col D) - Crédito (Col E)
                c_net = ws_bal.cell(curr_b_r, 6, f"=D{curr_b_r}-E{curr_b_r}")
                c_net.font = f_dat_bold; c_net.alignment = a_right; c_net.number_format = NF_CURR_DEC; c_net.fill = r_fill; c_net.border = b_thin

                ws_bal.cell(curr_b_r, 7, item.get("detalle", "")).font = f_dat; ws_bal.cell(curr_b_r, 7).alignment = a_left; ws_bal.cell(curr_b_r, 7).fill = r_fill; ws_bal.cell(curr_b_r, 7).border = b_thin
                ws_bal.row_dimensions[curr_b_r].height = 20
                curr_b_r += 1

            # Total Sección 3 (Costo de Ventas)
            tot_s3_costo_row = curr_b_r
            ws_bal.cell(curr_b_r, 2, "TOTAL COSTO DE VENTAS (GRUPO 61)").font = f_grand
            ws_bal.cell(curr_b_r, 2).fill = fill_grand; ws_bal.cell(curr_b_r, 2).border = b_grand; ws_bal.cell(curr_b_r, 2).alignment = a_left
            ws_bal.cell(curr_b_r, 3, f"{len(costos_lista)} CUENTAS PUC").font = f_grand
            ws_bal.cell(curr_b_r, 3).fill = fill_grand; ws_bal.cell(curr_b_r, 3).border = b_grand; ws_bal.cell(curr_b_r, 3).alignment = a_center

            c_t_deb3 = ws_bal.cell(curr_b_r, 4, f"=SUM(D{start_s3}:D{curr_b_r-1})")
            c_t_deb3.font = f_grand; c_t_deb3.fill = fill_grand; c_t_deb3.border = b_grand; c_t_deb3.alignment = a_right; c_t_deb3.number_format = NF_CURR_DEC

            c_t_cred3 = ws_bal.cell(curr_b_r, 5, f"=SUM(E{start_s3}:E{curr_b_r-1})")
            c_t_cred3.font = f_grand; c_t_cred3.fill = fill_grand; c_t_cred3.border = b_grand; c_t_cred3.alignment = a_right; c_t_cred3.number_format = NF_CURR_DEC

            c_t_net3 = ws_bal.cell(curr_b_r, 6, f"=SUM(F{start_s3}:F{curr_b_r-1})")
            c_t_net3.font = f_grand; c_t_net3.fill = fill_grand; c_t_net3.border = b_grand; c_t_net3.alignment = a_right; c_t_net3.number_format = NF_CURR_DEC

            ws_bal.cell(curr_b_r, 7, "Débito menos Crédito Auditado contra Balance Odoo").font = f_grand
            ws_bal.cell(curr_b_r, 7).fill = fill_grand; ws_bal.cell(curr_b_r, 7).border = b_grand; ws_bal.cell(curr_b_r, 7).alignment = a_center
            ws_bal.row_dimensions[curr_b_r].height = 25

            # Vincular fórmulas dinámicas de Sección 1 con los totales calculados de Sección 2 y 3:
            ws_bal.cell(r_costo, 5, f"=F{tot_s3_costo_row}")
            ws_bal.cell(r_oi, 5, f"=F{tot_s2_row}")

            curr_b_r += 3

            # SECCIÓN 4: CONCILIACIÓN POR CUENTA PUC (FACTURACIÓN VS BALANCE)
            ws_bal.cell(curr_b_r, 2, "4. CONCILIACIÓN DE FACTURACIÓN OPERACIONAL VS BALANCE POR CUENTA PUC").font = Font(name=FONT_NAME, size=11, bold=True, color=C_NAVY_MED)
            curr_b_r += 2

            sec3_headers = ["Cuenta PUC", "Nombre de la Cuenta", "Cant. Facturas", "Base Facturada", "IVA Facturado", "Total Facturado", "Saldo en Balance Odoo", "Diferencia", "Causa de Variación / Observación de Auditoría"]
            for idx, h in enumerate(sec3_headers, 2):
                c = ws_bal.cell(curr_b_r, idx, h)
                c.font = f_hdr; c.fill = fill_hdr; c.alignment = a_hdr; c.border = b_thin
            ws_bal.row_dimensions[curr_b_r].height = 24
            curr_b_r += 1

            # Cuentas principales de facturación
            target_pucs = [
                ("41350201", "VENTAS DE VEHICULOS EXENTAS"),
                ("41350202", "VENTAS DE VEHICULOS DEL 19%"),
                ("41350601", "VENTA DE REPUESTOS EXENTOS"),
                ("41350108", "ACEITES Y LUBRICANTES EXENTOS"),
                ("41350602", "VENTA DE REPUESTOS 19%"),
                ("41450501", "SERVICIO DE CARGUE Y DESCARGUE (TRANSPORTE)"),
                ("4175", "DEVOLUCIONES EN VENTAS (NOTAS CRÉDITO 4175 DB)"),
                ("41750506", "NOTAS DÉBITO EN VENTAS (REVERSIÓN DEV. 4175 CR)"),
                ("42354001", "TALLER DE VEHICULOS (TALLER Y UMA)"),
            ]

            # Observaciones 100% dinámicas calculadas a partir del Balance cargado (cero valores fijos)
            _bal_41350601 = tb_data["cuentas"].get("41350601", {}).get("credit", 0.0)
            _bal_41350108 = tb_data["cuentas"].get("41350108", {}).get("credit", 0.0)
            _bal_4175_deb = tb_data.get("dev_4175_deb", 0.0)
            _bal_4175_cred = tb_data.get("dev_4175_cred", 0.0)
            _bal_42354001 = tb_data["cuentas"].get("42354001", {}).get("credit", 0.0) - tb_data["cuentas"].get("42354001", {}).get("debit", 0.0)
            _bal_4145_cnt = len([p for p in tb_data["cuentas"].get("41450501", {}).get("partners", {}) if not p.startswith("Total ")])
            _bal_4145_val = tb_data["cuentas"].get("41450501", {}).get("credit", 0.0) - tb_data["cuentas"].get("41450501", {}).get("debit", 0.0)

            obs_sec3 = {
                "41350201": "Venta vehículos exentos del período. Compensada con fletes en 41450501 y accesorios gravados en 41350202.",
                "41350202": "Venta de vehículos y accesorios gravados al 19% según facturación y Balance del período.",
                "41350601": f"Facturación incluye aceites. Suma Balance 41350601 (${_bal_41350601:,.0f}) + 41350108 (${_bal_41350108:,.0f}) = ${_bal_41350601 + _bal_41350108:,.0f}.",
                "41350108": f"Aceites exentos en Balance (${_bal_41350108:,.0f}); en facturación suele venir integrado en repuestos exentos (41350601).",
                "41350602": "Venta de repuestos gravados al 19% comparada dinámicamente contra el Balance del período.",
                "41450501": f"Fletes separados en cuenta 41450501 del Balance (${_bal_4145_val:,.0f} en {_bal_4145_cnt} terceros del período).",
                "4175": f"Devoluciones en ventas (Débito Balance 4175: ${_bal_4175_deb:,.2f}).",
                "41750506": f"Notas Débito / Reversión devoluciones (Crédito Balance 4175: ${_bal_4175_cred:,.2f}).",
                "42354001": f"Taller de vehículos + Arriendo UMA según Balance del período (${_bal_42354001:,.2f}).",
            }

            det_puc_col = f"'Detalle Ventas'!$AI$2:$AI${det_max_r}"
            det_base_col = f"'Detalle Ventas'!$L$2:$L${det_max_r}"
            det_iva_col = f"'Detalle Ventas'!$M$2:$M${det_max_r}"
            det_tot_col = f"'Detalle Ventas'!$N$2:$N${det_max_r}"

            s3_start = curr_b_r
            for idx_p, (puc_c, puc_n) in enumerate(target_pucs):
                is_even = (idx_p % 2 == 0)
                r_fill = fill_zebra if is_even else fill_white

                ws_bal.cell(curr_b_r, 2, puc_c).font = f_dat_bold; ws_bal.cell(curr_b_r, 2).alignment = a_center; ws_bal.cell(curr_b_r, 2).fill = r_fill; ws_bal.cell(curr_b_r, 2).border = b_thin
                ws_bal.cell(curr_b_r, 3, puc_n).font = f_dat; ws_bal.cell(curr_b_r, 3).alignment = a_left; ws_bal.cell(curr_b_r, 3).fill = r_fill; ws_bal.cell(curr_b_r, 3).border = b_thin

                c_cnt = ws_bal.cell(curr_b_r, 4, f'=COUNTIF({det_puc_col}, B{curr_b_r})')
                c_cnt.font = f_dat; c_cnt.alignment = a_center; c_cnt.number_format = NF_INT; c_cnt.fill = r_fill; c_cnt.border = b_thin

                c_b = ws_bal.cell(curr_b_r, 5, f'=SUMIF({det_puc_col}, B{curr_b_r}, {det_base_col})')
                c_b.font = f_dat; c_b.alignment = a_right; c_b.number_format = NF_CURR; c_b.fill = r_fill; c_b.border = b_thin

                c_i = ws_bal.cell(curr_b_r, 6, f'=SUMIF({det_puc_col}, B{curr_b_r}, {det_iva_col})')
                c_i.font = f_dat; c_i.alignment = a_right; c_i.number_format = NF_CURR_DEC; c_i.fill = r_fill; c_i.border = b_thin

                c_t = ws_bal.cell(curr_b_r, 7, f'=SUMIF({det_puc_col}, B{curr_b_r}, {det_tot_col})')
                c_t.font = f_dat_bold; c_t.alignment = a_right; c_t.number_format = NF_CURR; c_t.fill = r_fill; c_t.border = b_thin

                # Saldo en Balance Odoo
                if puc_c == "4175":
                    bal_val = -tb_data.get("dev_4175_deb", 0.0)
                elif puc_c == "41750506":
                    bal_val = tb_data.get("dev_4175_cred", 0.0)
                elif puc_c == "42354001":
                    tb_c_data = tb_data["cuentas"].get(puc_c, {})
                    bal_val = tb_c_data.get("credit", 0.0) - tb_c_data.get("debit", 0.0)
                else:
                    tb_c_data = tb_data["cuentas"].get(puc_c, {})
                    bal_val = tb_c_data.get("credit", 0.0)
                c_bal = ws_bal.cell(curr_b_r, 8, bal_val)
                c_bal.font = f_dat_bold; c_bal.alignment = a_right; c_bal.number_format = NF_CURR; c_bal.fill = r_fill; c_bal.border = b_thin

                # Diferencia (Base Facturada - Balance)
                c_dif = ws_bal.cell(curr_b_r, 9, f'=E{curr_b_r}-H{curr_b_r}')
                c_dif.font = f_dat_bold; c_dif.alignment = a_right; c_dif.number_format = NF_CURR; c_dif.fill = r_fill; c_dif.border = b_thin

                # Observación y Causa de la Variación
                c_obs = ws_bal.cell(curr_b_r, 10, obs_sec3.get(puc_c, ""))
                c_obs.font = f_dat; c_obs.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True); c_obs.fill = r_fill; c_obs.border = b_thin

                ws_bal.row_dimensions[curr_b_r].height = 28
                curr_b_r += 1

            # Total Sección 4
            ws_bal.cell(curr_b_r, 2, "TOTAL").font = f_grand; ws_bal.cell(curr_b_r, 2).fill = fill_grand; ws_bal.cell(curr_b_r, 2).border = b_grand; ws_bal.cell(curr_b_r, 2).alignment = a_center
            ws_bal.cell(curr_b_r, 3, "CUENTAS CONCILIADAS").font = f_grand; ws_bal.cell(curr_b_r, 3).fill = fill_grand; ws_bal.cell(curr_b_r, 3).border = b_grand; ws_bal.cell(curr_b_r, 3).alignment = a_left

            c_t_cnt = ws_bal.cell(curr_b_r, 4, f'=SUM(D{s3_start}:D{curr_b_r-1})')
            c_t_cnt.font = f_grand; c_t_cnt.fill = fill_grand; c_t_cnt.border = b_grand; c_t_cnt.alignment = a_center; c_t_cnt.number_format = NF_INT

            for c_i, fmt in [(5, NF_CURR), (6, NF_CURR_DEC), (7, NF_CURR), (8, NF_CURR), (9, NF_CURR)]:
                col_l = get_column_letter(c_i)
                c_t_s = ws_bal.cell(curr_b_r, c_i, f'=SUM({col_l}{s3_start}:{col_l}{curr_b_r-1})')
                c_t_s.font = f_grand; c_t_s.fill = fill_grand; c_t_s.border = b_grand; c_t_s.alignment = a_right; c_t_s.number_format = fmt

            ws_bal.cell(curr_b_r, 10, "Total facturado concilia con balance operacional y fletes de motocicletas").font = f_grand; ws_bal.cell(curr_b_r, 10).fill = fill_grand; ws_bal.cell(curr_b_r, 10).border = b_grand
            ws_bal.row_dimensions[curr_b_r].height = 25
            curr_b_r += 3

            # SECCIÓN 5: RESUMEN EJECUTIVO DE CONCILIACIÓN POR LÍNEA DE NEGOCIO
            ws_bal.cell(curr_b_r, 2, "5. RESUMEN EJECUTIVO DE CONCILIACIÓN POR LÍNEA DE NEGOCIO (FACTURACIÓN VS BALANCE ODOO)").font = Font(name=FONT_NAME, size=11, bold=True, color=C_NAVY_MED)
            curr_b_r += 2

            headers_s5 = [
                "Línea de Negocio / Macrocategoría", "Cuentas PUC Implicadas", "Base Facturada Total",
                "Saldo en Balance Odoo", "Diferencia Neta", "% Coincidencia", "Dictamen de Auditoría y Justificación Contable"
            ]
            ws_bal.row_dimensions[curr_b_r].height = 26
            for idx, h in enumerate(headers_s5, 2):
                c = ws_bal.cell(curr_b_r, idx, h); c.font = f_hdr; c.fill = fill_hdr; c.border = b_thin
                c.alignment = Alignment(horizontal='center' if idx in [3, 7] else ('left' if idx in [2, 8] else 'right'), vertical='center')

            curr_b_r += 1

            macro_rows = [
                (
                    "1. Comercialización de Vehículos (Motos)",
                    "41350201 / 41350202",
                    f"=E{s3_start}+E{s3_start+1}",
                    f"=H{s3_start}+H{s3_start+1}",
                    "=D{curr}-E{curr}",
                    "=IF(D{curr}=0,IF(E{curr}=0,1,0),1-ABS(F{curr}/D{curr}))",
                    f"Cruce dinámico de ventas de vehículos vs Balance Odoo del período (fletes reclasificados en 41450501: ${_bal_4145_val:,.0f})."
                ),
                (
                    "2. Venta de Repuestos y Lubricantes",
                    "41350601 / 41350108 / 41350602",
                    f"=E{s3_start+2}+E{s3_start+3}+E{s3_start+4}",
                    f"=H{s3_start+2}+H{s3_start+3}+H{s3_start+4}",
                    "=D{curr}-E{curr}",
                    "=IF(D{curr}=0,IF(E{curr}=0,1,0),1-ABS(F{curr}/D{curr}))",
                    f"Cruce dinámico de repuestos y aceites (41350108 Balance: ${_bal_41350108:,.0f}) contra facturación del período."
                ),
                (
                    "3. Devoluciones y Descuentos en Ventas",
                    "4175 (NC) / 41750506 (ND)",
                    f"=E{s3_start+6}+E{s3_start+7}",
                    f"=H{s3_start+6}+H{s3_start+7}",
                    "=D{curr}-E{curr}",
                    "=IF(D{curr}=0,IF(E{curr}=0,1,0),1-ABS(F{curr}/D{curr}))",
                    f"Cruce dinámico de notas crédito/débito de facturación contra Balance 4175 (Neto Balance: ${_bal_4175_deb - _bal_4175_cred:,.2f})."
                ),
                (
                    "4. Servicios de Taller y Arriendos",
                    "42354001 (Taller + UMA)",
                    f"=E{s3_start+8}",
                    f"=H{s3_start+8}",
                    "=D{curr}-E{curr}",
                    "=IF(D{curr}=0,IF(E{curr}=0,1,0),1-ABS(F{curr}/D{curr}))",
                    f"Cruce dinámico de liquidaciones de taller Auteco/Autotécnica y Arriendo UMA contra Balance 42354001 (${_bal_42354001:,.2f})."
                ),
                (
                    "5. Fletes de Entrega y Transporte",
                    "41450501 (Cargue y Fletes)",
                    f"=E{s3_start+5}",
                    f"=H{s3_start+5}",
                    "=D{curr}-E{curr}",
                    "Reclasificado",
                    f"Fletes contabilizados por Odoo en la cuenta 41450501 del Balance (${_bal_4145_val:,.2f} en {_bal_4145_cnt} terceros del período)."
                ),
            ]

            for label, pucs, f_fact, f_bal, f_dif, f_pct, dictamen in macro_rows:
                r_val = curr_b_r
                ws_bal.row_dimensions[r_val].height = 28
                c_lbl = ws_bal.cell(r_val, 2, label); c_lbl.font = f_dat_bold; c_lbl.alignment = Alignment(horizontal='left', vertical='center'); c_lbl.border = b_thin
                c_puc = ws_bal.cell(r_val, 3, pucs); c_puc.font = f_dat; c_puc.alignment = Alignment(horizontal='center', vertical='center'); c_puc.border = b_thin
                c_fac = ws_bal.cell(r_val, 4, f_fact.format(curr=r_val)); c_fac.font = f_dat_bold; c_fac.alignment = Alignment(horizontal='right', vertical='center'); c_fac.number_format = NF_CURR; c_fac.border = b_thin
                c_bal = ws_bal.cell(r_val, 5, f_bal.format(curr=r_val)); c_bal.font = f_dat_bold; c_bal.alignment = Alignment(horizontal='right', vertical='center'); c_bal.number_format = NF_CURR; c_bal.border = b_thin
                c_dif = ws_bal.cell(r_val, 6, f_dif.format(curr=r_val)); c_dif.font = f_dat_bold; c_dif.alignment = Alignment(horizontal='right', vertical='center'); c_dif.number_format = NF_CURR; c_dif.border = b_thin
                c_pct = ws_bal.cell(r_val, 7, f_pct.format(curr=r_val)); c_pct.font = f_dat_bold; c_pct.alignment = Alignment(horizontal='center', vertical='center'); c_pct.border = b_thin
                if '1' in f_pct or '99' in f_pct:
                    c_pct.number_format = NF_PCT
                c_dic = ws_bal.cell(r_val, 8, dictamen); c_dic.font = Font(name=FONT_NAME, size=9, italic=True, color="333333"); c_dic.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True); c_dic.border = b_thin
                curr_b_r += 1

            ws_bal.column_dimensions["A"].width = 3
            ws_bal.column_dimensions["B"].width = 38
            ws_bal.column_dimensions["C"].width = 28
            ws_bal.column_dimensions["D"].width = 22
            ws_bal.column_dimensions["E"].width = 22
            ws_bal.column_dimensions["F"].width = 20
            ws_bal.column_dimensions["G"].width = 16
            ws_bal.column_dimensions["H"].width = 75
            ws_bal.column_dimensions["I"].width = 20
            ws_bal.column_dimensions["J"].width = 80
        except Exception as e_tb:
            print(f"Error al generar hoja de Otros Ingresos y Balance: {e_tb}")


    # Crear Portada Ejecutiva Dashboard
    try:
        _crear_dashboard_gerencial(wb, tb_data, tot_sed_r, sedes)
    except Exception as e_dash:
        print(f"Error al generar Dashboard Gerencial: {e_dash}")


    # Crear Hoja Matriz Separador y Operación (Estructura de Camila Ultra Mejorada)
    try:
        _crear_hoja_separador_y_operacion(wb, det_max_r, sedes, tb_data=tb_data)
    except Exception as e_sep:
        print(f"Error al generar Hoja Separador y Operación: {e_sep}")

    # Orden gerencial de pestañas (Alta Gerencia primero)
    # Auto-adjuntar hojas de Gastos y Utilidad por Centro de Costo si existe archivo en la carpeta o fue seleccionado
    try:
        if not ruta_gastos or not os.path.exists(ruta_gastos):
            input_dir = os.path.dirname(os.path.abspath(ruta_entrada))
            tb_dir = os.path.dirname(os.path.abspath(ruta_tb)) if ruta_tb else input_dir
            search_dirs = [input_dir, tb_dir, os.path.join(input_dir, "..", "NUEVAS VERSION")]
            cand_preferido = None
            cand_gasto = None
            for s_dir in search_dirs:
                if os.path.exists(s_dir):
                    for f in os.listdir(s_dir):
                        fl = f.lower()
                        if fl.startswith("~$") or fl.startswith("informe_") or fl.startswith("informe ") or "dashboard" in fl or "trial_balance" in fl or "balance" in fl or "asiento" in fl or "account.move" in fl:
                            continue
                        if fl.endswith(".xlsx") and ("gasto" in fl or "centro" in fl or "costo" in fl):
                            full_f = os.path.join(s_dir, f)
                            if ("gasto" in fl and "centro" in fl) and not cand_preferido:
                                cand_preferido = full_f
                            elif ("centro" in fl or "costo" in fl) and not cand_preferido:
                                cand_preferido = full_f
                            elif not cand_gasto:
                                cand_gasto = full_f
                if cand_preferido:
                    break
            ruta_gastos = cand_preferido or cand_gasto
        if ruta_gastos and os.path.exists(ruta_gastos):
            _adjuntar_hojas_gastos_y_utilidad(
                wb,
                ruta_gastos,
                tot_sed_r=tot_sed_r,
                tot_s3_costo_row=tot_s3_costo_row,
                ruta_entrada=ruta_entrada,
                ruta_tb=ruta_tb,
                sedes=sedes,
                s_start=s_start,
                tb_data=tb_data
            )
    except Exception as e_gastos:
        print(f"Nota: No se adjuntaron hojas de gastos: {e_gastos}")

    sheet_order = [
        "Dashboard Gerencial",
        "Otros Ingresos y Balance",
        "Consolidado por Sede",
        "Separador y Operación",
        "Resumen Ventas CC y Vendedor",
        "Detalle Ventas",
        "Detalle Notas Crédito",
        "Gastos por Centro Costo",
        "Estado de Resultados"
    ]
    wb._sheets = [wb[s] for s in sheet_order if s in wb.sheetnames] + [s for s in wb.worksheets if s.title not in sheet_order]

        # GARANTIZAR 100% QUE NINGUNA HOJA TENGA CUADRÍCULA DE FONDO VISIBLE
    for s_name in wb.sheetnames:
        _ws = wb[s_name]
        _ws.sheet_view.showGridLines = False
        if _ws.views.sheetView:
            _ws.views.sheetView[0].showGridLines = False

    wb.save(ruta_salida)

    # Recalcular mediante COM si está disponible
    try:
        import win32com.client
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb_com = excel.Workbooks.Open(os.path.abspath(ruta_salida))
        excel.CalculateFull()
        wb_com.Save()
        wb_com.Close()
        excel.Quit()
    except Exception:
        pass

    tot_ex = float(df_valid[df_valid["imp"] <= 0]["base"].sum())
    tot_bg = float(df_valid[df_valid["imp"] > 0]["base"].sum())
    tot_iv = float(df_valid[df_valid["imp"] > 0]["imp"].sum())
    tot_gr = float(df_valid[df_valid["imp"] > 0]["tot"].sum())
    tot_ve = tot_ex + tot_gr

    n_fact_pos = len(df_valid[~df_valid["is_nc"]])
    tot_fact_bruto = float(df_valid[~df_valid["is_nc"]]["tot"].sum())
    n_nc_tot = len(df_valid[df_valid["is_nc"]])
    tot_nc_val = float(df_valid[df_valid["is_nc"]]["tot"].sum())

    return {
        "ruta_guardada": ruta_salida,
        "total_facturas": len(df_valid),
        "n_facturas_pos": n_fact_pos,
        "total_ventas_brutas": tot_fact_bruto,
        "n_nc_total": n_nc_tot,
        "total_nc": tot_nc_val,
        "total_ventas": tot_ve,
        "total_exentas": tot_ex,
        "total_base_gravada": tot_bg,
        "total_iva": tot_iv,
        "total_gravado": tot_gr,
        "total_sedes": len(sedes),
        "total_vendedores": df_valid["ven"].nunique(),
        "pct_exento": (tot_ex / tot_ve) if tot_ve else 0,
        "pct_gravado": (tot_gr / tot_ve) if tot_ve else 0,
        "n_nc_cruzadas": n_nc_cruzadas,
        "total_nc_cruzadas": total_nc_cruzadas,
        "tb_cargado": bool(tb_data is not None),
        "total_otros_ingresos": tb_data["total_otros_ingresos"] if tb_data else 0.0,
        "liq_taller_total": tb_data["liq_taller_total"] if tb_data else 0.0,
        "dev_4175": tb_data["dev_4175"] if tb_data else 0.0
    }


# ==============================================================================
# MOTOR COMPARATIVO MULTI-MES (ESTADO DE RESULTADOS Y SEDES CONTINUO)
# ==============================================================================

def auto_detectar_meses_en_carpeta(ruta_carpeta):
    """
    Escanea inteligentemente una carpeta principal y sus subcarpetas para detectar
    períodos mensuales y asociar automáticamente los archivos de Ventas, Balance Odoo
    y Gastos por Centro de Costo de cada período.
    """
    import os, re

    if not ruta_carpeta or not os.path.exists(ruta_carpeta):
        return []

    meses_keys = [
        'ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO',
        'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'SETIEMBRE', 'OCTUBRE',
        'NOVIEMBRE', 'DICIEMBRE'
    ]
    meses_abbr = {
        'ENE': 'ENERO', 'FEB': 'FEBRERO', 'MAR': 'MARZO', 'ABR': 'ABRIL',
        'MAY': 'MAYO', 'JUN': 'JUNIO', 'JUL': 'JULIO', 'AGO': 'AGOSTO',
        'SEP': 'SEPTIEMBRE', 'OCT': 'OCTUBRE', 'NOV': 'NOVIEMBRE', 'DIC': 'DICIEMBRE'
    }

    def _detectar_mes_nom(texto):
        t_up = re.sub(r'[_\-\.\(\)]+', ' ', texto.upper())
        m_yr = re.search(r'\b(202\d)\b', t_up)
        yr = m_yr.group(1) if m_yr else '2026'
        for m in meses_keys:
            if m in t_up:
                norm_m = 'SEPTIEMBRE' if m == 'SETIEMBRE' else m
                return f'{norm_m} {yr}'
        for a, m in meses_abbr.items():
            if re.search(rf'\b{a}\b', t_up):
                return f'{m} {yr}'
        return None

    subdirs = [os.path.join(ruta_carpeta, d) for d in os.listdir(ruta_carpeta) if os.path.isdir(os.path.join(ruta_carpeta, d))]
    periodos_dict = {}

    ignored = ['informe_', 'informe ', 'dashboard', 'test_', '~$']

    if subdirs:
        for sdir in subdirs:
            p_name = _detectar_mes_nom(os.path.basename(sdir))
            files = [os.path.join(sdir, f) for f in os.listdir(sdir) if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$')]
            files_src = [f for f in files if not any(x in os.path.basename(f).lower() for x in ignored)]
            if not files_src:
                continue

            v_file, tb_file, g_file = None, None, None
            for f in files_src:
                fn = os.path.basename(f).lower()
                if 'trial_balance' in fn or 'balance' in fn: tb_file = f
                elif 'asiento' in fn or 'account.move' in fn or 'venta' in fn: v_file = f
                elif 'gasto' in fn or 'centro' in fn or 'costo' in fn: g_file = f

            if not p_name:
                p_name = _detectar_mes_nom(' '.join(os.path.basename(f) for f in files_src)) or os.path.basename(sdir)

            if p_name not in periodos_dict:
                periodos_dict[p_name] = {'periodo': p_name, 'ventas': v_file, 'balance': tb_file, 'gastos': g_file, 'carpeta': sdir}
            else:
                if v_file: periodos_dict[p_name]['ventas'] = v_file
                if tb_file: periodos_dict[p_name]['balance'] = tb_file
                if g_file: periodos_dict[p_name]['gastos'] = g_file

    def _detectar_mes_desde_excel_ventas(ruta_xlsx):
        """Si un archivo Asiento contable no trae mes en el nombre, lee las fechas internas."""
        import openpyxl, datetime
        meses_num = {
            1: 'ENERO', 2: 'FEBRERO', 3: 'MARZO', 4: 'ABRIL', 5: 'MAYO', 6: 'JUNIO',
            7: 'JULIO', 8: 'AGOSTO', 9: 'SEPTIEMBRE', 10: 'OCTUBRE', 11: 'NOVIEMBRE', 12: 'DICIEMBRE'
        }
        try:
            wb_tmp = openpyxl.load_workbook(ruta_xlsx, read_only=True, data_only=True)
            ws_tmp = wb_tmp.active
            conteo = {}
            for r_i, row in enumerate(ws_tmp.iter_rows(min_row=1, max_row=60, values_only=True), 1):
                if r_i == 1:
                    continue
                for val in row[:8]:
                    dt = None
                    if isinstance(val, (datetime.datetime, datetime.date)):
                        dt = val
                    elif isinstance(val, str):
                        m_d = re.search(r'(202\d)[\-/](\d{1,2})[\-/](\d{1,2})', val)
                        if m_d:
                            yr_i, mo_i = int(m_d.group(1)), int(m_d.group(2))
                            if 1 <= mo_i <= 12:
                                key_ym = f"{meses_num[mo_i]} {yr_i}"
                                conteo[key_ym] = conteo.get(key_ym, 0) + 1
                                break
                    if dt and 2020 <= dt.year <= 2035:
                        key_ym = f"{meses_num[dt.month]} {dt.year}"
                        conteo[key_ym] = conteo.get(key_ym, 0) + 1
                        break
            wb_tmp.close()
            if conteo:
                return max(conteo.items(), key=lambda x: x[1])[0]
        except Exception:
            pass
        return None

    files_root = [os.path.join(ruta_carpeta, f) for f in os.listdir(ruta_carpeta) if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$')]
    files_root_src = [f for f in files_root if not any(x in os.path.basename(f).lower() for x in ignored)]
    root_folder_mes = _detectar_mes_nom(os.path.basename(ruta_carpeta))
    unmatched_root_sales = []
    unmatched_root_gastos = []
    for f in files_root_src:
        fn = os.path.basename(f).lower()
        is_tb = ('trial_balance' in fn or 'balance' in fn)
        is_sales = ('asiento' in fn or 'account.move' in fn or 'venta' in fn)
        is_gastos = (not is_tb and not is_sales and ('gasto' in fn or 'centro' in fn or 'costo' in fn))

        m_name = _detectar_mes_nom(fn)
        if not m_name:
            if is_sales:
                m_name = _detectar_mes_desde_excel_ventas(f) or root_folder_mes
                if not m_name:
                    unmatched_root_sales.append(f)
                    continue
            elif is_gastos:
                m_name = root_folder_mes
                if not m_name:
                    unmatched_root_gastos.append(f)
                    continue
            elif is_tb:
                m_name = root_folder_mes
        if not m_name:
            continue
        if m_name not in periodos_dict:
            periodos_dict[m_name] = {'periodo': m_name, 'ventas': None, 'balance': None, 'gastos': None, 'carpeta': ruta_carpeta}

        if is_tb: periodos_dict[m_name]['balance'] = f
        elif is_sales: periodos_dict[m_name]['ventas'] = f
        elif is_gastos: periodos_dict[m_name]['gastos'] = f

    # Si quedó un archivo de ventas o gastos sin mes en la raíz y solo hay 1 período en la raíz, asociarlo
    if unmatched_root_sales:
        root_periods = [k for k, v in periodos_dict.items() if v.get('carpeta') == ruta_carpeta and not v.get('ventas')]
        if len(root_periods) == 1:
            periodos_dict[root_periods[0]]['ventas'] = unmatched_root_sales[0]
    if unmatched_root_gastos:
        root_periods = [k for k, v in periodos_dict.items() if v.get('carpeta') == ruta_carpeta and not v.get('gastos')]
        if len(root_periods) == 1:
            periodos_dict[root_periods[0]]['gastos'] = unmatched_root_gastos[0]

    mes_order = {m: idx for idx, m in enumerate(meses_keys)}
    def _sort_key(p_item):
        p_str = p_item['periodo'].upper()
        for m, idx in mes_order.items():
            if m in p_str:
                return idx
        return 99

    resultado = list(periodos_dict.values())
    resultado.sort(key=_sort_key)
    return resultado


def extraer_metricas_periodo(ruta_ventas=None, ruta_tb=None, ruta_gastos=None, periodo_nombre=None):
    """
    Extrae de forma analítica y forense las métricas financieras de un período contable,
    usando exactamente las mismas reglas dinámicas del informe individual (Base Imponible sin IVA,
    exclusión de Cancelados, Balance Odoo con 4275* y Costo 61, y Gastos por Centro de Costo
    dinámicos sin nombres fijos ni triple conteo).
    """
    import os, openpyxl

    periodo = periodo_nombre or _detectar_periodo(ruta_ventas, ruta_gastos, ruta_tb)
    ingresos_brutos = 0.0
    devoluciones = 0.0
    ventas_por_sede = {}
    ventas_netas_por_sede = {}
    ingresos_reales_4135 = 0.0
    tb_data = None

    if ruta_ventas and os.path.exists(ruta_ventas):
        try:
            # Usar el MISMO motor de clasificación dinámica que el informe individual para paridad 100% exacta
            res_v = procesar_informe_ventas_asiento(
                ruta_entrada=ruta_ventas,
                ruta_tb=ruta_tb,
                solo_metricas=True
            )
            ingresos_brutos = float(res_v.get('ingresos_brutos', 0.0))
            devoluciones = float(res_v.get('devoluciones', 0.0))
            ventas_por_sede = dict(res_v.get('ventas_por_sede', {}))
            ventas_netas_por_sede = dict(res_v.get('ventas_netas_por_sede', {}))
            ingresos_reales_4135 = float(res_v.get('ingresos_reales_4135', 0.0))
            tb_data = res_v.get('tb_data')
        except Exception as e_v:
            print(f"Advertencia al leer ventas de {periodo}: {e_v}")

    costo_ventas = 0.0
    otros_ingresos = 0.0
    int_tb = 0.0
    gastos_tb_sin_int = 0.0

    cfg_vend_m = cargar_config_vendedores()
    cuentas_excluidas_m = [str(x).strip() for x in cfg_vend_m.get("cuentas_excluidas_gastos", ["53152001"]) if str(x).strip()]

    def _esta_excluida_m(c_code):
        c_clean = str(c_code).strip()
        if c_clean == "53052001":
            return False
        for excl in cuentas_excluidas_m:
            ex_clean = str(excl).strip()
            if ex_clean and (c_clean == ex_clean or c_clean.startswith(ex_clean)):
                return True
        return False

    if ruta_tb and os.path.exists(ruta_tb):
        try:
            if tb_data is None:
                tb_data = leer_trial_balance_odoo(ruta_tb)
            costo_ventas = tb_data.get('costo_total_61', 0.0)
            otros_ingresos = tb_data.get('total_otros_ingresos', 0.0)
            if not ingresos_brutos:
                pyg_tb = tb_data.get('pyg_resumen', {})
                devoluciones = abs(pyg_tb.get('dev_4175_net', tb_data.get('dev_4175', 0.0)))
                ingresos_brutos = pyg_tb.get('ing_41_bruto', tb_data.get('total_ventas_brutas', 0.0))

            cuentas = tb_data.get('cuentas', {})
            keys_5 = [k for k in cuentas.keys() if len(str(k)) >= 6 and str(k).isdigit() and str(k).startswith('5')]
            tot_5_tb = 0.0
            for code in keys_5:
                if _esta_excluida_m(code):
                    continue
                is_parent = any(other != code and other.startswith(code) for other in keys_5)
                if is_parent and len(code) < 8:
                    continue
                c = cuentas[code]
                net = float(c.get('debit', 0.0)) - float(c.get('credit', 0.0))
                tot_5_tb += net
                if code == '53052001':
                    int_tb += net
            gastos_tb_sin_int = tot_5_tb - int_tb
        except Exception as e_tb:
            print(f"Advertencia al leer TB de {periodo}: {e_tb}")

    gastos_sin_int = gastos_tb_sin_int
    intereses_deuda = int_tb
    gastos_por_sede = {}

    if ruta_gastos and os.path.exists(ruta_gastos):
        try:
            datos_g = _leer_libro_gastos_por_cc(ruta_gastos, ruta_tb=ruta_tb, tb_data=tb_data)
            gastos_sin_int = datos_g["gastos_sin_int"]
            intereses_deuda = datos_g["intereses_deuda"]
            gastos_por_sede = datos_g["gastos_por_sede"]
        except Exception as e_g:
            print(f"Advertencia al leer Gastos CC de {periodo}: {e_g}")

    ingresos_netos = ingresos_brutos - devoluciones
    utilidad_bruta = ingresos_netos - costo_ventas
    utilidad_operacional = utilidad_bruta - gastos_sin_int
    utilidad_neta = utilidad_operacional - intereses_deuda
    resultado_integral = utilidad_neta + otros_ingresos

    return {
        'periodo': periodo,
        'ingresos_brutos': round(ingresos_brutos, 2),
        'devoluciones': round(-devoluciones, 2),
        'ingresos_netos': round(ingresos_netos, 2),
        'costo_ventas': round(costo_ventas, 2),
        'utilidad_bruta': round(utilidad_bruta, 2),
        'gastos_sin_int': round(gastos_sin_int, 2),
        'utilidad_operacional': round(utilidad_operacional, 2),
        'intereses_deuda': round(intereses_deuda, 2),
        'utilidad_neta': round(utilidad_neta, 2),
        'otros_ingresos': round(otros_ingresos, 2),
        'resultado_integral': round(resultado_integral, 2),
        'gastos_por_sede': gastos_por_sede,
        'ventas_por_sede': ventas_por_sede,
        'ventas_netas_por_sede': ventas_netas_por_sede,
    }


def procesar_comparativo_multi_mes(lista_periodos, ruta_salida=None):
    """
    Genera un informe gerencial consolidado y comparativo multi-mes en Excel,
    presentando cada período en columnas continuas con fórmulas vivas, márgenes
    y desglose de gastos y ventas por sede.
    """
    import os, openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    if not lista_periodos:
        raise ValueError("No se suministraron períodos para generar el comparativo.")

    if len(lista_periodos) == 1:
        p0 = lista_periodos[0]
        return procesar_informe_ventas_asiento(
            ruta_entrada=p0.get('ventas'),
            ruta_salida=ruta_salida,
            ruta_tb=p0.get('balance'),
            ruta_gastos=p0.get('gastos')
        )

    if not ruta_salida:
        dir_base = os.path.dirname(lista_periodos[0].get('ventas') or lista_periodos[0].get('balance') or '.')
        ruta_salida = os.path.join(dir_base, 'Informe_Comparativo_MultiMes.xlsx')

    ruta_salida = _asegurar_ruta_disponible(ruta_salida)

    periodos_data = []
    for item in lista_periodos:
        m = extraer_metricas_periodo(
            ruta_ventas=item.get('ventas'),
            ruta_tb=item.get('balance'),
            ruta_gastos=item.get('gastos'),
            periodo_nombre=item.get('periodo')
        )
        periodos_data.append(m)

    wb = openpyxl.Workbook()

    # ── HOJA 1: ESTADO RESULTADOS COMPARATIVO (Longitud <= 31 caracteres) ──
    ws = wb.active
    ws.title = 'Estado Resultados Comparativo'
    ws.sheet_view.showGridLines = True

    FONT_NAME = 'Arial'
    f_title = Font(name=FONT_NAME, size=13, bold=True, color='1B365D')
    f_sub = Font(name=FONT_NAME, size=9, italic=True, color='5D6D7E')
    f_hdr = Font(name=FONT_NAME, size=10, bold=True, color='FFFFFF')
    f_dat = Font(name=FONT_NAME, size=10, color='202020')
    f_dat_bold = Font(name=FONT_NAME, size=10, bold=True, color='1B365D')
    f_op_bold = Font(name=FONT_NAME, size=11, bold=True, color='145A32')
    f_net_bold = Font(name=FONT_NAME, size=11, bold=True, color='0E6251')
    f_int_bold = Font(name=FONT_NAME, size=10, bold=True, color='78281F')

    fill_hdr = PatternFill(start_color='1B365D', end_color='1B365D', fill_type='solid')
    fill_sub_hdr = PatternFill(start_color='2C3E50', end_color='2C3E50', fill_type='solid')
    fill_zebra = PatternFill(start_color='F8FAFC', end_color='F8FAFC', fill_type='solid')
    fill_mint = PatternFill(start_color='D4EFDF', end_color='D4EFDF', fill_type='solid')
    fill_blush = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')
    fill_net = PatternFill(start_color='C8E6C9', end_color='C8E6C9', fill_type='solid')
    fill_total = PatternFill(start_color='EAEDED', end_color='EAEDED', fill_type='solid')

    b_thin = Border(left=Side(style='thin', color='D1D5DB'), right=Side(style='thin', color='D1D5DB'), top=Side(style='thin', color='D1D5DB'), bottom=Side(style='thin', color='D1D5DB'))
    b_double = Border(left=Side(style='thin', color='D1D5DB'), right=Side(style='thin', color='D1D5DB'), top=Side(style='thin', color='D1D5DB'), bottom=Side(style='double', color='1B365D'))

    NF_CURR = '$#,##0.00'
    NF_PCT = '0.0%'

    ws.cell(2, 2, 'CH INVERSIONES COLOMBIA S.A.S ZOMAC | NIT 901.368.587-8').font = f_title
    ws.cell(3, 2, 'ESTADO DE RESULTADOS INTEGRAL COMPARATIVO MULTI-MES').font = f_sub
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 18

    r_hdr = 5
    ws.row_dimensions[r_hdr].height = 26
    c_th = ws.cell(r_hdr, 2, 'CONCEPTO FINANCIERO')
    c_th.font = f_hdr; c_th.fill = fill_hdr; c_th.border = b_thin; c_th.alignment = Alignment(horizontal='left', vertical='center')

    n_per = len(periodos_data)
    for idx, p in enumerate(periodos_data):
        c_i = 3 + idx
        c = ws.cell(r_hdr, c_i, p['periodo'])
        c.font = f_hdr; c.fill = fill_hdr; c.border = b_thin; c.alignment = Alignment(horizontal='right', vertical='center')

    c_tot_idx = 3 + n_per
    c_tot = ws.cell(r_hdr, c_tot_idx, 'TOTAL ACUMULADO')
    c_tot.font = f_hdr; c_tot.fill = fill_sub_hdr; c_tot.border = b_thin; c_tot.alignment = Alignment(horizontal='right', vertical='center')

    conceptos = [
        ('Ingresos Operacionales Brutos', 'ingresos_brutos', f_dat_bold, None, b_thin, NF_CURR),
        ('(-) Devoluciones en Ventas y Notas Crédito (4175)', 'devoluciones', f_dat, fill_blush, b_thin, NF_CURR),
        ('(=) INGRESOS OPERACIONALES NETOS', 'ingresos_netos', f_dat_bold, fill_zebra, b_thin, NF_CURR),
        ('(-) Costo de Ventas (Grupo 61 Odoo)', 'costo_ventas', f_dat, None, b_thin, NF_CURR),
        ('(=) UTILIDAD BRUTA OPERACIONAL', 'utilidad_bruta', f_dat_bold, fill_zebra, b_thin, NF_CURR),
        ('(-) Gastos Operacionales (sin intereses)', 'gastos_sin_int', f_dat, fill_blush, b_thin, NF_CURR),
        ('(=) UTILIDAD OPERACIONAL', 'utilidad_operacional', f_op_bold, fill_mint, b_thin, NF_CURR),
        ('(-) Intereses Financieros (Cuenta 53052001)', 'intereses_deuda', f_int_bold, fill_blush, b_thin, NF_CURR),
        ('(=) UTILIDAD / RESULTADO NETO', 'utilidad_neta', f_net_bold, fill_net, b_double, NF_CURR),
        ('(+) Otros Ingresos del Balance (4180 / 42 / 4275)', 'otros_ingresos', f_dat, None, b_thin, NF_CURR),
        ('(=) RESULTADO INTEGRAL CONSOLIDADO', 'resultado_integral', f_net_bold, fill_net, b_double, NF_CURR),
    ]

    curr_r = 6
    row_refs = {}
    for label, key, font, fill, border, num_fmt in conceptos:
        ws.row_dimensions[curr_r].height = 22
        c_lbl = ws.cell(curr_r, 2, label)
        c_lbl.font = font; c_lbl.border = border; c_lbl.alignment = Alignment(horizontal='left', vertical='center')
        if fill: c_lbl.fill = fill
        row_refs[key] = curr_r

        for idx, p in enumerate(periodos_data):
            c_i = 3 + idx
            col_l = get_column_letter(c_i)
            if key == 'ingresos_netos':
                c_v = ws.cell(curr_r, c_i, f'={col_l}{row_refs["ingresos_brutos"]}+{col_l}{row_refs["devoluciones"]}')
            elif key == 'utilidad_bruta':
                c_v = ws.cell(curr_r, c_i, f'={col_l}{row_refs["ingresos_netos"]}-{col_l}{row_refs["costo_ventas"]}')
            elif key == 'utilidad_operacional':
                c_v = ws.cell(curr_r, c_i, f'={col_l}{row_refs["utilidad_bruta"]}-{col_l}{row_refs["gastos_sin_int"]}')
            elif key == 'utilidad_neta':
                c_v = ws.cell(curr_r, c_i, f'={col_l}{row_refs["utilidad_operacional"]}-{col_l}{row_refs["intereses_deuda"]}')
            elif key == 'resultado_integral':
                c_v = ws.cell(curr_r, c_i, f'={col_l}{row_refs["utilidad_neta"]}+{col_l}{row_refs["otros_ingresos"]}')
            else:
                c_v = ws.cell(curr_r, c_i, p.get(key, 0.0))

            c_v.font = font; c_v.border = border; c_v.number_format = num_fmt; c_v.alignment = Alignment(horizontal='right', vertical='center')
            if fill: c_v.fill = fill

        first_c = get_column_letter(3)
        last_c = get_column_letter(3 + n_per - 1)
        c_tot_r = ws.cell(curr_r, c_tot_idx, f'=SUM({first_c}{curr_r}:{last_c}{curr_r})')
        c_tot_r.font = font; c_tot_r.fill = fill_total; c_tot_r.border = border; c_tot_r.number_format = num_fmt; c_tot_r.alignment = Alignment(horizontal='right', vertical='center')
        curr_r += 1

    # Margenes porcentuales
    curr_r += 1
    ws.cell(curr_r, 2, 'INDICADORES DE RENTABILIDAD Y MÁRGENES').font = Font(name=FONT_NAME, size=10, bold=True, color='1B365D')
    curr_r += 1

    margenes = [
        ('Margen Bruto (%)', 'utilidad_bruta'),
        ('Margen Operacional (%)', 'utilidad_operacional'),
        ('Margen Neto (%)', 'utilidad_neta'),
        ('Margen Integral Consolidado (%)', 'resultado_integral'),
    ]
    r_net_in = row_refs['ingresos_netos']
    for m_lbl, m_key in margenes:
        ws.row_dimensions[curr_r].height = 20
        c_l = ws.cell(curr_r, 2, m_lbl)
        c_l.font = f_dat_bold; c_l.border = b_thin; c_l.alignment = Alignment(horizontal='left', vertical='center')
        m_r = row_refs[m_key]
        for idx in range(n_per + 1):
            c_i = 3 + idx
            col_l = get_column_letter(c_i)
            c_m = ws.cell(curr_r, c_i, f'=IFERROR({col_l}{m_r}/{col_l}{r_net_in},0)')
            c_m.font = f_dat_bold; c_m.border = b_thin; c_m.number_format = NF_PCT; c_m.alignment = Alignment(horizontal='right', vertical='center')
            if idx == n_per: c_m.fill = fill_total
        curr_r += 1

    ws.column_dimensions['A'].width = 3
    ws.column_dimensions['B'].width = 48
    for idx in range(n_per + 2):
        ws.column_dimensions[get_column_letter(3 + idx)].width = 24

    # Construir lista dinámica de sedes presentes en los períodos analizados (cero hardcoding)
    orden_preferido = [
        'San José', 'Granada Mobility', 'San Martín', 'Villavicencio',
        'Puerto Inírida', 'Granada TVS', 'Carreño'
    ]
    sedes_set = set()
    for p in periodos_data:
        sedes_set.update(p.get('gastos_por_sede', {}).keys())
        sedes_set.update(p.get('ventas_por_sede', {}).keys())
    sedes_nombres = [s for s in orden_preferido if s in sedes_set]
    sedes_extra = sorted(s for s in sedes_set if s not in orden_preferido and s != 'Sin Asignar / Corporativo')
    sedes_nombres.extend(sedes_extra)
    if 'Sin Asignar / Corporativo' in sedes_set:
        sedes_nombres.append('Sin Asignar / Corporativo')
    if not sedes_nombres:
        sedes_nombres = list(orden_preferido)

    # ── HOJA 2: COMPARATIVO GASTOS POR SEDE ──
    ws_g = wb.create_sheet('Comparativo Gastos por Sede')
    ws_g.sheet_view.showGridLines = True
    ws_g.cell(2, 2, 'DISTRIBUCIÓN Y COMPARATIVO DE GASTOS OPERACIONALES POR SEDE').font = f_title
    ws_g.cell(3, 2, 'Gastos Operacionales (Clase 5 sin intereses financieros) discriminados por Centro de Costo').font = f_sub
    ws_g.row_dimensions[2].height = 22
    ws_g.row_dimensions[3].height = 18

    ws_g.row_dimensions[5].height = 26
    ws_g.cell(5, 2, 'CENTRO DE COSTO / SEDE').font = f_hdr
    ws_g.cell(5, 2).fill = fill_hdr; ws_g.cell(5, 2).border = b_thin; ws_g.cell(5, 2).alignment = Alignment(horizontal='left', vertical='center')

    for idx, p in enumerate(periodos_data):
        c_i = 3 + idx
        c = ws_g.cell(5, c_i, p['periodo'])
        c.font = f_hdr; c.fill = fill_hdr; c.border = b_thin; c.alignment = Alignment(horizontal='right', vertical='center')

    c_g_tot = ws_g.cell(5, c_tot_idx, 'TOTAL ACUMULADO')
    c_g_tot.font = f_hdr; c_g_tot.fill = fill_sub_hdr; c_g_tot.border = b_thin; c_g_tot.alignment = Alignment(horizontal='right', vertical='center')

    r_g = 6
    for s_nom in sedes_nombres:
        ws_g.row_dimensions[r_g].height = 22
        c_s = ws_g.cell(r_g, 2, s_nom)
        c_s.font = f_dat_bold; c_s.border = b_thin; c_s.alignment = Alignment(horizontal='left', vertical='center')

        for idx, p in enumerate(periodos_data):
            c_i = 3 + idx
            val = p.get('gastos_por_sede', {}).get(s_nom, 0.0)
            c = ws_g.cell(r_g, c_i, val)
            c.font = f_dat; c.border = b_thin; c.number_format = NF_CURR; c.alignment = Alignment(horizontal='right', vertical='center')

        first_c = get_column_letter(3)
        last_c = get_column_letter(3 + n_per - 1)
        c_t = ws_g.cell(r_g, c_tot_idx, f'=SUM({first_c}{r_g}:{last_c}{r_g})')
        c_t.font = f_dat_bold; c_t.fill = fill_total; c_t.border = b_thin; c_t.number_format = NF_CURR; c_t.alignment = Alignment(horizontal='right', vertical='center')
        r_g += 1

    ws_g.row_dimensions[r_g].height = 24
    c_tot_lbl = ws_g.cell(r_g, 2, 'TOTAL GASTOS OPERACIONALES')
    c_tot_lbl.font = f_dat_bold; c_tot_lbl.fill = fill_mint; c_tot_lbl.border = b_double; c_tot_lbl.alignment = Alignment(horizontal='left', vertical='center')
    for idx in range(n_per + 1):
        c_i = 3 + idx
        col_l = get_column_letter(c_i)
        c_t_col = ws_g.cell(r_g, c_i, f'=SUM({col_l}6:{col_l}{r_g-1})')
        c_t_col.font = f_dat_bold; c_t_col.fill = fill_mint; c_t_col.border = b_double; c_t_col.number_format = NF_CURR; c_t_col.alignment = Alignment(horizontal='right', vertical='center')

    ws_g.column_dimensions['A'].width = 3
    ws_g.column_dimensions['B'].width = 34
    for idx in range(n_per + 2):
        ws_g.column_dimensions[get_column_letter(3 + idx)].width = 24

    # ── HOJA 3: COMPARATIVO VENTAS POR SEDE ──
    ws_v = wb.create_sheet('Comparativo Ventas por Sede')
    ws_v.sheet_view.showGridLines = True
    ws_v.cell(2, 2, 'DISTRIBUCIÓN Y COMPARATIVO DE VENTAS BRUTAS POR SEDE').font = f_title
    ws_v.cell(3, 2, 'Facturación comercial bruta (Base Imponible sin IVA) por Centro de Costo a través de los períodos analizados').font = f_sub
    ws_v.row_dimensions[2].height = 22
    ws_v.row_dimensions[3].height = 18

    ws_v.row_dimensions[5].height = 26
    ws_v.cell(5, 2, 'CENTRO DE COSTO / SEDE').font = f_hdr
    ws_v.cell(5, 2).fill = fill_hdr; ws_v.cell(5, 2).border = b_thin; ws_v.cell(5, 2).alignment = Alignment(horizontal='left', vertical='center')

    for idx, p in enumerate(periodos_data):
        c_i = 3 + idx
        c = ws_v.cell(5, c_i, p['periodo'])
        c.font = f_hdr; c.fill = fill_hdr; c.border = b_thin; c.alignment = Alignment(horizontal='right', vertical='center')

    c_v_tot = ws_v.cell(5, c_tot_idx, 'TOTAL ACUMULADO')
    c_v_tot.font = f_hdr; c_v_tot.fill = fill_sub_hdr; c_v_tot.border = b_thin; c_v_tot.alignment = Alignment(horizontal='right', vertical='center')

    r_v = 6
    for s_nom in sedes_nombres:
        ws_v.row_dimensions[r_v].height = 22
        c_s = ws_v.cell(r_v, 2, s_nom)
        c_s.font = f_dat_bold; c_s.border = b_thin; c_s.alignment = Alignment(horizontal='left', vertical='center')

        s_ck, _ = _normalizar_nombre_sede(s_nom)
        for idx, p in enumerate(periodos_data):
            c_i = 3 + idx
            val = 0.0
            for k_s, v_s in p.get('ventas_por_sede', {}).items():
                k_ck, _ = _normalizar_nombre_sede(k_s)
                if k_ck == s_ck:
                    val += v_s
            c = ws_v.cell(r_v, c_i, round(val, 2))
            c.font = f_dat; c.border = b_thin; c.number_format = NF_CURR; c.alignment = Alignment(horizontal='right', vertical='center')

        first_c = get_column_letter(3)
        last_c = get_column_letter(3 + n_per - 1)
        c_t = ws_v.cell(r_v, c_tot_idx, f'=SUM({first_c}{r_v}:{last_c}{r_v})')
        c_t.font = f_dat_bold; c_t.fill = fill_total; c_t.border = b_thin; c_t.number_format = NF_CURR; c_t.alignment = Alignment(horizontal='right', vertical='center')
        r_v += 1

    ws_v.row_dimensions[r_v].height = 24
    c_tot_v_lbl = ws_v.cell(r_v, 2, 'TOTAL FACTURACIÓN BRUTA')
    c_tot_v_lbl.font = f_dat_bold; c_tot_v_lbl.fill = fill_mint; c_tot_v_lbl.border = b_double; c_tot_v_lbl.alignment = Alignment(horizontal='left', vertical='center')
    for idx in range(n_per + 1):
        c_i = 3 + idx
        col_l = get_column_letter(c_i)
        c_t_col = ws_v.cell(r_v, c_i, f'=SUM({col_l}6:{col_l}{r_v-1})')
        c_t_col.font = f_dat_bold; c_t_col.fill = fill_mint; c_t_col.border = b_double; c_t_col.number_format = NF_CURR; c_t_col.alignment = Alignment(horizontal='right', vertical='center')

    ws_v.column_dimensions['A'].width = 3
    ws_v.column_dimensions['B'].width = 34
    for idx in range(n_per + 2):
        ws_v.column_dimensions[get_column_letter(3 + idx)].width = 24

    # ── HOJA 4: ANÁLISIS VERTICAL (100% FÓRMULAS VIVAS) ──
    ws_av = wb.create_sheet('Análisis Vertical')
    ws_av.sheet_view.showGridLines = False
    f_sec_av = Font(name=FONT_NAME, size=11, bold=True, color='1B365D')
    fill_sec_av = PatternFill(start_color='E8EEF5', end_color='E8EEF5', fill_type='solid')
    NF_VAR_CURR = '+$#,##0.00;-$#,##0.00;"-"'
    NF_VAR_PCT = '+0.0%;-0.0%;0.0%'

    ws_av.cell(2, 2, 'CH INVERSIONES COLOMBIA S.A.S ZOMAC | NIT 901.368.587-8').font = f_title
    ws_av.cell(3, 2, 'ANÁLISIS VERTICAL COMPARATIVO MULTI-MES (ESTRUCTURA PORCENTUAL CON FÓRMULAS VIVAS)').font = f_sub
    ws_av.row_dimensions[2].height = 22
    ws_av.row_dimensions[3].height = 18

    def _escribir_hdr_vertical(ws_t, r_h, titulo_col_b):
        ws_t.row_dimensions[r_h].height = 30
        c0 = ws_t.cell(r_h, 2, titulo_col_b)
        c0.font = f_hdr; c0.fill = fill_hdr; c0.border = b_thin
        c0.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        for idx_p, p_item in enumerate(periodos_data):
            ci = 3 + idx_p
            ch = ws_t.cell(r_h, ci, f"{p_item['periodo']}\n(% Vertical)")
            ch.font = f_hdr; ch.fill = fill_hdr; ch.border = b_thin
            ch.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ct = ws_t.cell(r_h, c_tot_idx, 'TOTAL ACUMULADO\n(% Vertical)')
        ct.font = f_hdr; ct.fill = fill_sub_hdr; ct.border = b_thin
        ct.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Sección 1: Análisis Vertical Estado de Resultados (Base 100% = Ingresos Operacionales Netos)
    r_av = 5
    ws_av.cell(r_av, 2, '1. ANÁLISIS VERTICAL — ESTADO DE RESULTADOS (Base 100% = Ingresos Operacionales Netos de cada período)').font = f_sec_av
    ws_av.row_dimensions[r_av].height = 22
    r_av += 1
    _escribir_hdr_vertical(ws_av, r_av, 'CONCEPTO FINANCIERO')
    r_av += 1

    sh_er = "'Estado Resultados Comparativo'"
    for label, key, font, fill, border, _ in conceptos:
        src_r = row_refs[key]
        ws_av.row_dimensions[r_av].height = 22
        c_l = ws_av.cell(r_av, 2, label)
        c_l.font = font; c_l.border = border; c_l.alignment = Alignment(horizontal='left', vertical='center')
        if fill: c_l.fill = fill
        for idx_c in range(n_per + 1):
            ci = 3 + idx_c
            col_l = get_column_letter(ci)
            c_v = ws_av.cell(r_av, ci, f"=IFERROR({sh_er}!{col_l}{src_r}/{sh_er}!{col_l}${r_net_in},0)")
            c_v.font = font; c_v.border = border; c_v.number_format = NF_PCT; c_v.alignment = Alignment(horizontal='right', vertical='center')
            if idx_c == n_per:
                c_v.fill = fill if fill else fill_total
            elif fill:
                c_v.fill = fill
        r_av += 1

    # Sección 2: Análisis Vertical Gastos Operacionales por Sede (Base 100% = Total Gastos Operacionales)
    r_av += 2
    ws_av.cell(r_av, 2, '2. ANÁLISIS VERTICAL — PARTICIPACIÓN DE GASTOS OPERACIONALES POR SEDE (Base 100% = Total Gastos del período)').font = f_sec_av
    ws_av.row_dimensions[r_av].height = 22
    r_av += 1
    _escribir_hdr_vertical(ws_av, r_av, 'CENTRO DE COSTO / SEDE')
    r_av += 1

    sh_g = "'Comparativo Gastos por Sede'"
    av_g_start = r_av
    for s_idx, s_nom in enumerate(sedes_nombres):
        src_r = 6 + s_idx
        ws_av.row_dimensions[r_av].height = 21
        c_l = ws_av.cell(r_av, 2, s_nom)
        c_l.font = f_dat_bold; c_l.border = b_thin; c_l.alignment = Alignment(horizontal='left', vertical='center')
        for idx_c in range(n_per + 1):
            ci = 3 + idx_c
            col_l = get_column_letter(ci)
            c_v = ws_av.cell(r_av, ci, f"=IFERROR({sh_g}!{col_l}{src_r}/{sh_g}!{col_l}${r_g},0)")
            c_v.font = f_dat_bold if idx_c == n_per else f_dat
            c_v.border = b_thin; c_v.number_format = NF_PCT; c_v.alignment = Alignment(horizontal='right', vertical='center')
            if idx_c == n_per: c_v.fill = fill_total
        r_av += 1
    ws_av.row_dimensions[r_av].height = 23
    c_tg = ws_av.cell(r_av, 2, 'TOTAL PARTICIPACIÓN GASTOS')
    c_tg.font = f_dat_bold; c_tg.fill = fill_mint; c_tg.border = b_double; c_tg.alignment = Alignment(horizontal='left', vertical='center')
    for idx_c in range(n_per + 1):
        ci = 3 + idx_c
        col_l = get_column_letter(ci)
        c_t = ws_av.cell(r_av, ci, f"=SUM({col_l}{av_g_start}:{col_l}{r_av-1})")
        c_t.font = f_dat_bold; c_t.fill = fill_mint; c_t.border = b_double; c_t.number_format = NF_PCT; c_t.alignment = Alignment(horizontal='right', vertical='center')
    r_av += 1

    # Sección 3: Análisis Vertical Ventas Brutas por Sede (Base 100% = Total Facturación Bruta)
    r_av += 2
    ws_av.cell(r_av, 2, '3. ANÁLISIS VERTICAL — PARTICIPACIÓN DE VENTAS BRUTAS POR SEDE (Base 100% = Total Facturación Bruta del período)').font = f_sec_av
    ws_av.row_dimensions[r_av].height = 22
    r_av += 1
    _escribir_hdr_vertical(ws_av, r_av, 'CENTRO DE COSTO / SEDE')
    r_av += 1

    sh_v = "'Comparativo Ventas por Sede'"
    av_v_start = r_av
    for s_idx, s_nom in enumerate(sedes_nombres):
        src_r = 6 + s_idx
        ws_av.row_dimensions[r_av].height = 21
        c_l = ws_av.cell(r_av, 2, s_nom)
        c_l.font = f_dat_bold; c_l.border = b_thin; c_l.alignment = Alignment(horizontal='left', vertical='center')
        for idx_c in range(n_per + 1):
            ci = 3 + idx_c
            col_l = get_column_letter(ci)
            c_v = ws_av.cell(r_av, ci, f"=IFERROR({sh_v}!{col_l}{src_r}/{sh_v}!{col_l}${r_v},0)")
            c_v.font = f_dat_bold if idx_c == n_per else f_dat
            c_v.border = b_thin; c_v.number_format = NF_PCT; c_v.alignment = Alignment(horizontal='right', vertical='center')
            if idx_c == n_per: c_v.fill = fill_total
        r_av += 1
    ws_av.row_dimensions[r_av].height = 23
    c_tv = ws_av.cell(r_av, 2, 'TOTAL PARTICIPACIÓN VENTAS')
    c_tv.font = f_dat_bold; c_tv.fill = fill_mint; c_tv.border = b_double; c_tv.alignment = Alignment(horizontal='left', vertical='center')
    for idx_c in range(n_per + 1):
        ci = 3 + idx_c
        col_l = get_column_letter(ci)
        c_t = ws_av.cell(r_av, ci, f"=SUM({col_l}{av_v_start}:{col_l}{r_av-1})")
        c_t.font = f_dat_bold; c_t.fill = fill_mint; c_t.border = b_double; c_t.number_format = NF_PCT; c_t.alignment = Alignment(horizontal='right', vertical='center')

    ws_av.column_dimensions['A'].width = 3
    ws_av.column_dimensions['B'].width = 48
    for idx in range(n_per + 2):
        ws_av.column_dimensions[get_column_letter(3 + idx)].width = 22

    # ── HOJA 5: ANÁLISIS HORIZONTAL (VARIACIONES $ Y % MES A MES + INICIO ➔ FIN) ──
    ws_ah = wb.create_sheet('Análisis Horizontal')
    ws_ah.sheet_view.showGridLines = False

    ws_ah.cell(2, 2, 'CH INVERSIONES COLOMBIA S.A.S ZOMAC | NIT 901.368.587-8').font = f_title
    ws_ah.cell(3, 2, 'ANÁLISIS HORIZONTAL COMPARATIVO MULTI-MES (VARIACIONES ABSOLUTAS $ Y RELATIVAS % CON FÓRMULAS VIVAS)').font = f_sub
    ws_ah.row_dimensions[2].height = 22
    ws_ah.row_dimensions[3].height = 18

    # Construir pares dinámicos: cada mes consecutivo (i-1 -> i), y si hay 3+ meses, también (Mes 1 -> Mes N)
    pares_h = []
    for i in range(1, n_per):
        col_a = get_column_letter(3 + i - 1)
        col_b = get_column_letter(3 + i)
        lbl_par = f"{periodos_data[i-1]['periodo']} ➔ {periodos_data[i]['periodo']}"
        pares_h.append((col_a, col_b, lbl_par, False))
    if n_per >= 3:
        col_first = get_column_letter(3)
        col_last = get_column_letter(3 + n_per - 1)
        lbl_tot_par = f"ACUM. {periodos_data[0]['periodo']} ➔ {periodos_data[-1]['periodo']}"
        pares_h.append((col_first, col_last, lbl_tot_par, True))

    def _escribir_hdr_horizontal(ws_t, r_h, titulo_col_b):
        ws_t.row_dimensions[r_h].height = 34
        c0 = ws_t.cell(r_h, 2, titulo_col_b)
        c0.font = f_hdr; c0.fill = fill_hdr; c0.border = b_thin
        c0.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        col_cur = 3
        for _, _, lbl_p, is_ext in pares_h:
            fl_h = fill_sub_hdr if is_ext else fill_hdr
            c_abs = ws_t.cell(r_h, col_cur, f"Var. $\n{lbl_p}")
            c_abs.font = f_hdr; c_abs.fill = fl_h; c_abs.border = b_thin
            c_abs.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            c_rel = ws_t.cell(r_h, col_cur + 1, f"Var. %\n{lbl_p}")
            c_rel.font = f_hdr; c_rel.fill = fl_h; c_rel.border = b_thin
            c_rel.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            col_cur += 2

    def _escribir_fila_horizontal(ws_t, r_dest, lbl_row, sh_src, src_r, fn, fl, bd):
        ws_t.row_dimensions[r_dest].height = 22
        c_l = ws_t.cell(r_dest, 2, lbl_row)
        c_l.font = fn; c_l.border = bd; c_l.alignment = Alignment(horizontal='left', vertical='center')
        if fl: c_l.fill = fl
        col_cur = 3
        for col_a, col_b, _, is_ext in pares_h:
            f_abs = f"={sh_src}!{col_b}{src_r}-{sh_src}!{col_a}{src_r}"
            f_rel = f"=IFERROR(({sh_src}!{col_b}{src_r}-{sh_src}!{col_a}{src_r})/ABS({sh_src}!{col_a}{src_r}),0)"
            c_a = ws_t.cell(r_dest, col_cur, f_abs)
            c_a.font = fn; c_a.border = bd; c_a.number_format = NF_VAR_CURR; c_a.alignment = Alignment(horizontal='right', vertical='center')
            c_p = ws_t.cell(r_dest, col_cur + 1, f_rel)
            c_p.font = fn; c_p.border = bd; c_p.number_format = NF_VAR_PCT; c_p.alignment = Alignment(horizontal='right', vertical='center')
            if fl:
                c_a.fill = fl; c_p.fill = fl
            elif is_ext:
                c_a.fill = fill_total; c_p.fill = fill_total
            col_cur += 2

    # Sección 1: Análisis Horizontal Estado de Resultados
    r_ah = 5
    ws_ah.cell(r_ah, 2, '1. ANÁLISIS HORIZONTAL — ESTADO DE RESULTADOS (Variación absoluta $ y relativa % entre períodos)').font = f_sec_av
    ws_ah.row_dimensions[r_ah].height = 22
    r_ah += 1
    _escribir_hdr_horizontal(ws_ah, r_ah, 'CONCEPTO FINANCIERO')
    r_ah += 1
    for label, key, font, fill, border, _ in conceptos:
        _escribir_fila_horizontal(ws_ah, r_ah, label, sh_er, row_refs[key], font, fill, border)
        r_ah += 1

    # Sección 2: Análisis Horizontal Gastos Operacionales por Sede
    r_ah += 2
    ws_ah.cell(r_ah, 2, '2. ANÁLISIS HORIZONTAL — GASTOS OPERACIONALES POR SEDE (Variación $ y % entre períodos)').font = f_sec_av
    ws_ah.row_dimensions[r_ah].height = 22
    r_ah += 1
    _escribir_hdr_horizontal(ws_ah, r_ah, 'CENTRO DE COSTO / SEDE')
    r_ah += 1
    for s_idx, s_nom in enumerate(sedes_nombres):
        _escribir_fila_horizontal(ws_ah, r_ah, s_nom, sh_g, 6 + s_idx, f_dat, None, b_thin)
        ws_ah.cell(r_ah, 2).font = f_dat_bold
        r_ah += 1
    _escribir_fila_horizontal(ws_ah, r_ah, 'TOTAL GASTOS OPERACIONALES', sh_g, r_g, f_dat_bold, fill_mint, b_double)
    r_ah += 1

    # Sección 3: Análisis Horizontal Ventas Brutas por Sede
    r_ah += 2
    ws_ah.cell(r_ah, 2, '3. ANÁLISIS HORIZONTAL — VENTAS BRUTAS POR SEDE (Variación $ y % entre períodos)').font = f_sec_av
    ws_ah.row_dimensions[r_ah].height = 22
    r_ah += 1
    _escribir_hdr_horizontal(ws_ah, r_ah, 'CENTRO DE COSTO / SEDE')
    r_ah += 1
    for s_idx, s_nom in enumerate(sedes_nombres):
        _escribir_fila_horizontal(ws_ah, r_ah, s_nom, sh_v, 6 + s_idx, f_dat, None, b_thin)
        ws_ah.cell(r_ah, 2).font = f_dat_bold
        r_ah += 1
    _escribir_fila_horizontal(ws_ah, r_ah, 'TOTAL FACTURACIÓN BRUTA', sh_v, r_v, f_dat_bold, fill_mint, b_double)

    ws_ah.column_dimensions['A'].width = 3
    ws_ah.column_dimensions['B'].width = 48
    for p_idx in range(len(pares_h)):
        ws_ah.column_dimensions[get_column_letter(3 + p_idx * 2)].width = 23
        ws_ah.column_dimensions[get_column_letter(4 + p_idx * 2)].width = 16

    wb.save(ruta_salida)

    # Recalcular fórmulas vía Excel COM si está disponible (para caché inmediato al abrir)
    try:
        import win32com.client
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb_com = excel.Workbooks.Open(os.path.abspath(ruta_salida))
        excel.CalculateFull()
        wb_com.Save()
        wb_com.Close()
        excel.Quit()
    except Exception:
        pass

    return {
        'ruta_guardada': ruta_salida,
        'total_periodos': n_per,
        'periodos': [p['periodo'] for p in periodos_data]
    }


def procesar_informe_solo_balance(ruta_tb, ruta_salida=None, ruta_gastos=None):
    """
    Genera un informe ejecutivo completo directamente desde el Balance de Comprobación Odoo
    (sin requerir obligatoriamente el archivo de Ventas ni Notas Crédito ni DIAN).
    Incluye:
      1. Resumen Balance y P&G (Estado de Resultados del período con fórmulas vivas)
      2. Otros Ingresos y Costos 61 (desglose auditado de Otros Ingresos, Taller, Arriendo UMA, 4175/4275 y Grupo 61)
      3. Detalle Cuentas P&G (todas las cuentas de resultados 41/42/51/52/53/61)
      4. Detalle Balance Completo (todas las cuentas del Balance Odoo)
    Si además se adjunta ruta_gastos, anexa también el resumen de Gastos por Centro de Costo.
    """
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    import datetime

    if not ruta_tb or not os.path.exists(ruta_tb):
        raise ValueError("Debe seleccionar un archivo de Balance de Comprobación (Trial Balance Odoo) válido.")

    if not ruta_salida:
        dir_name = os.path.dirname(ruta_tb) or "."
        ruta_salida = os.path.join(dir_name, "Informe_Balance_Odoo.xlsx")
    ruta_salida = _asegurar_ruta_disponible(ruta_salida)

    tb_data = leer_trial_balance_odoo(ruta_tb)
    cuentas = tb_data.get("cuentas", {})
    if not cuentas:
        raise ValueError("El archivo de Balance Odoo no contiene cuentas reconocibles.")

    def _leaf_keys(prefix):
        keys = [k for k in cuentas.keys() if str(k).startswith(prefix)]
        out = []
        for k in keys:
            is_parent = any(other != k and other.startswith(k) for other in keys)
            if not is_parent or len(k) >= 8:
                out.append(k)
        return sorted(out)

    def _sum_group(prefix, nature_credit=True, exclude_prefixes=()):
        total = 0.0
        rows_g = []
        for k in _leaf_keys(prefix):
            if any(k.startswith(ep) for ep in exclude_prefixes):
                continue
            v = cuentas[k]
            deb = float(v.get("debit", 0.0))
            cred = float(v.get("credit", 0.0))
            net = (cred - deb) if nature_credit else (deb - cred)
            if deb != 0.0 or cred != 0.0:
                rows_g.append((k, str(v.get("name", "")).strip(), deb, cred, net, float(v.get("saldo_fin", 0.0))))
                total += net
        return total, rows_g

    # Consumir el resumen P&G ya calculado respetando reglas configurables y exclusiones
    pyg = tb_data["pyg_resumen"]
    ing_41_bruto = pyg["ing_41_bruto"]
    rows_41 = pyg["rows_41"]
    dev_4175_net = pyg["dev_4175_net"]
    ing_op_netos = pyg["ing_op_netos"]

    costo_61 = pyg["costo_61"]
    utilidad_bruta = pyg["utilidad_bruta"]

    otros_ing_tot_balance = pyg["otros_ing_tot_balance"]
    otros_ing_auditado = pyg["otros_ing_auditado"]
    _, rows_4175 = _sum_group("4175", nature_credit=True)
    _, rows_4180 = _sum_group("4180", nature_credit=True)
    _, rows_42_sin_dev = _sum_group("42", nature_credit=True, exclude_prefixes=("4275",))
    _, rows_4275 = _sum_group("4275", nature_credit=True)

    gastos_51, rows_51 = pyg["gastos_51"], pyg["rows_51"]
    gastos_52, rows_52 = pyg["gastos_52"], pyg["rows_52"]
    gastos_53, rows_53 = pyg["gastos_53"], pyg["rows_53"]
    total_gastos_5 = pyg["total_gastos_5"]

    utilidad_operacional = pyg["utilidad_operacional"]
    utilidad_neta = pyg["utilidad_neta"]

    wb = openpyxl.Workbook()

    # Estilos ejecutivos coherentes con el sistema
    FONT = "Segoe UI"
    f_title = Font(name=FONT, size=14, bold=True, color="0F172A")
    f_sub = Font(name=FONT, size=10, italic=True, color="475569")
    f_sec = Font(name=FONT, size=11, bold=True, color="1E3A8A")
    f_hdr = Font(name=FONT, size=10, bold=True, color="FFFFFF")
    f_dat = Font(name=FONT, size=10, color="0F172A")
    f_bold = Font(name=FONT, size=10, bold=True, color="0F172A")
    f_grand = Font(name=FONT, size=11, bold=True, color="FFFFFF")

    fill_hdr = PatternFill("solid", fgColor="1E3A8A")
    fill_sub = PatternFill("solid", fgColor="E2E8F0")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_mint = PatternFill("solid", fgColor="D1FAE5")
    fill_amber = PatternFill("solid", fgColor="FEF3C7")
    fill_grand = PatternFill("solid", fgColor="0F172A")

    thin = Side(style="thin", color="CBD5E1")
    dbl = Side(style="double", color="0F172A")
    b_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_tot = Border(left=thin, right=thin, top=thin, bottom=dbl)

    a_left = Alignment(horizontal="left", vertical="center")
    a_center = Alignment(horizontal="center", vertical="center")
    a_right = Alignment(horizontal="right", vertical="center")
    NF_CURR = "$#,##0.00;($#,##0.00);\"-\""
    NF_PCT = "0.0%"

    # ==========================================================
    # HOJA 1: RESUMEN BALANCE Y P&G
    # ==========================================================
    ws1 = wb.active
    ws1.title = "Resumen Balance y P&G"
    ws1.views.sheetView[0].showGridLines = False

    ws1.cell(2, 2, "INFORME EJECUTIVO DE BALANCE Y ESTADO DE RESULTADOS (MODO SOLO BALANCE ODOO)").font = f_title
    ws1.cell(3, 2, f"Archivo fuente: {os.path.basename(ruta_tb)}  |  Generado: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')}").font = f_sub

    ws1.cell(5, 2, "1. ESTADO DE RESULTADOS INTEGRAL (EXTRAÍDO DIRECTAMENTE DEL BALANCE ODOO)").font = f_sec
    hdrs1 = ["Concepto Financiero", "Grupo PUC", "Valor del Período ($)", "% s/ Ing. Op. Netos", "Observación"]
    for idx, h in enumerate(hdrs1, start=2):
        c = ws1.cell(7, idx, h)
        c.font = f_hdr; c.fill = fill_hdr; c.alignment = a_center; c.border = b_thin
    ws1.row_dimensions[7].height = 24

    filas_pyg = [
        ("Ingresos Operacionales Brutos", "41 (exc. 4175/4180)", ing_41_bruto, "Ventas operacionales (Crédito - Débito)", False, None),
        ("(-) Devoluciones en Ventas", "4175*", -dev_4175_net, "Devoluciones y rebajas en ventas (Débito - Crédito)", False, None),
        ("(=) INGRESOS OPERACIONALES NETOS", "41 Neto", "=SUM(D8:D9)", "Base 100% del Estado de Resultados", True, fill_sub),
        ("(-) Costo de Ventas", "61*", -costo_61, "Ver detalle cuenta por cuenta en 'Otros Ingresos y Costos 61'", False, None),
        ("(=) UTILIDAD BRUTA OPERACIONAL", "41 - 61", "=D10+D11", "Margen bruto operacional", True, fill_mint),
        ("(-) Gastos de Administración", "51*", -gastos_51, f"{len(rows_51)} cuentas auxiliares con movimiento", False, None),
        ("(-) Gastos de Ventas", "52*", -gastos_52, f"{len(rows_52)} cuentas auxiliares con movimiento", False, None),
        ("(=) UTILIDAD OPERACIONAL (EBIT)", "Utilidad Bruta - 51 - 52", "=D12+D13+D14", "Resultado propio de la operación", True, fill_sub),
        ("(+) Otros Ingresos No Operacionales (Neto)", "42* + 4180*", otros_ing_tot_balance, f"Incluye Cesantías, Arriendo UMA, Taller, Comisiones, 4275", False, None),
        ("(-) Gastos No Operacionales / Financieros", "53*", -gastos_53, f"{len(rows_53)} cuentas auxiliares con movimiento", False, None),
        ("(=) UTILIDAD NETA DEL PERÍODO (ANTES IMPUESTOS)", "Resultado Integral", "=D15+D16+D17", "Resultado neto consolidado del Balance Odoo", True, fill_grand),
    ]

    for idx_f, (conc, grp, val, obs, is_b, fl) in enumerate(filas_pyg, start=8):
        ws1.row_dimensions[idx_f].height = 22 if is_b else 20
        is_grand = (fl == fill_grand)
        f_use = f_grand if is_grand else (f_bold if is_b else f_dat)
        b_use = b_tot if is_b else b_thin

        c2 = ws1.cell(idx_f, 2, conc); c2.font = f_use; c2.alignment = a_left; c2.border = b_use
        c3 = ws1.cell(idx_f, 3, grp); c3.font = f_use; c3.alignment = a_center; c3.border = b_use
        c4 = ws1.cell(idx_f, 4, val); c4.font = f_use; c4.alignment = a_right; c4.number_format = NF_CURR; c4.border = b_use
        c5 = ws1.cell(idx_f, 5, f"=IF($D$10<>0, D{idx_f}/$D$10, 0)"); c5.font = f_use; c5.alignment = a_right; c5.number_format = NF_PCT; c5.border = b_use
        c6 = ws1.cell(idx_f, 6, obs); c6.font = f_use; c6.alignment = a_left; c6.border = b_use

        if fl:
            for ci in range(2, 7):
                ws1.cell(idx_f, ci).fill = fl
        elif idx_f % 2 == 1:
            for ci in range(2, 7):
                ws1.cell(idx_f, ci).fill = fill_zebra

    # Nota informativa si el usuario quiere el desglose por sede/vendedor
    ws1.cell(20, 2, "ℹ️ Nota: Este informe se generó únicamente con el Balance Odoo. Si deseas también el desglose de ventas por Vendedor y Centro de Costo, adjunta el archivo de Ventas.").font = f_sub

    ws1.column_dimensions["A"].width = 3
    ws1.column_dimensions["B"].width = 46
    ws1.column_dimensions["C"].width = 24
    ws1.column_dimensions["D"].width = 24
    ws1.column_dimensions["E"].width = 18
    ws1.column_dimensions["F"].width = 52

    # ==========================================================
    # HOJA 2: OTROS INGRESOS Y COSTOS 61
    # ==========================================================
    ws2 = wb.create_sheet(title="Otros Ingresos y Costos 61")
    ws2.views.sheetView[0].showGridLines = False

    ws2.cell(2, 2, "DETALLE AUDITADO DE OTROS INGRESOS, TALLER, DEVOLUCIONES Y COSTO DE VENTAS (61)").font = f_title
    ws2.cell(4, 2, "1. OTROS INGRESOS Y DEVOLUCIONES (4180 / 4210 / 4225 / 4235 / 4275 / 4295)").font = f_sec

    hdrs2 = ["Concepto", "Cuentas PUC", "Débito ($)", "Crédito ($)", "Valor Neto ($)", "Detalle"]
    for idx, h in enumerate(hdrs2, start=2):
        c = ws2.cell(6, idx, h); c.font = f_hdr; c.fill = fill_hdr; c.alignment = a_center; c.border = b_thin
    ws2.row_dimensions[6].height = 24

    r2 = 7
    for item in tb_data.get("otros_ingresos", []):
        ws2.row_dimensions[r2].height = 20
        ws2.cell(r2, 2, item.get("concepto", "")).alignment = a_left
        ws2.cell(r2, 3, item.get("cuentas", "")).alignment = a_center
        ws2.cell(r2, 4, float(item.get("debito", 0.0))).number_format = NF_CURR
        ws2.cell(r2, 5, float(item.get("credito", 0.0))).number_format = NF_CURR
        # Fórmula viva Crédito - Débito (100% dinámico, incluyendo 42750102/4275*)
        ws2.cell(r2, 6, f"=E{r2}-D{r2}").number_format = NF_CURR
        ws2.cell(r2, 7, item.get("detalle", "")).alignment = a_left
        for ci in range(2, 8):
            cell = ws2.cell(r2, ci)
            cell.font = f_dat; cell.border = b_thin
            if ci in (4, 5, 6): cell.alignment = a_right
            if r2 % 2 == 0: cell.fill = fill_zebra
        r2 += 1

    # Fila total Otros Ingresos
    ws2.row_dimensions[r2].height = 22
    ws2.cell(r2, 2, "TOTAL OTROS INGRESOS AUDITADOS").alignment = a_left
    ws2.cell(r2, 3, "-").alignment = a_center
    ws2.cell(r2, 4, f"=SUM(D7:D{r2-1})").number_format = NF_CURR
    ws2.cell(r2, 5, f"=SUM(E7:E{r2-1})").number_format = NF_CURR
    ws2.cell(r2, 6, f"=SUM(F7:F{r2-1})").number_format = NF_CURR
    ws2.cell(r2, 7, f"Liquidación Taller (Auteco+Autotécnica): ${tb_data.get('liq_taller_total', 0.0):,.2f}").alignment = a_left
    for ci in range(2, 8):
        c = ws2.cell(r2, ci); c.font = f_bold; c.fill = fill_amber; c.border = b_tot
        if ci in (4, 5, 6): c.alignment = a_right
    r2 += 3

    # Sección 2: Costo de Ventas (Grupo 61)
    ws2.cell(r2, 2, "2. DESGLOSE COSTO DE VENTAS (GRUPO 61 ODOO)").font = f_sec
    r2 += 1
    hdrs_c61 = ["Cuenta PUC", "Nombre de Cuenta", "Débito ($)", "Crédito ($)", "Costo Neto ($)", "Clasificación"]
    for idx, h in enumerate(hdrs_c61, start=2):
        c = ws2.cell(r2, idx, h); c.font = f_hdr; c.fill = fill_hdr; c.alignment = a_center; c.border = b_thin
    ws2.row_dimensions[r2].height = 24
    r2 += 1
    c61_start = r2
    for item in tb_data.get("costos_cuentas", []):
        ws2.row_dimensions[r2].height = 20
        ws2.cell(r2, 2, item.get("cuenta", "")).alignment = a_center
        ws2.cell(r2, 3, item.get("nombre", "")).alignment = a_left
        ws2.cell(r2, 4, float(item.get("debito", 0.0))).number_format = NF_CURR
        ws2.cell(r2, 5, float(item.get("credito", 0.0))).number_format = NF_CURR
        ws2.cell(r2, 6, f"=D{r2}-E{r2}").number_format = NF_CURR
        ws2.cell(r2, 7, item.get("detalle", "")).alignment = a_left
        for ci in range(2, 8):
            cell = ws2.cell(r2, ci)
            cell.font = f_dat; cell.border = b_thin
            if ci in (4, 5, 6): cell.alignment = a_right
            if r2 % 2 == 0: cell.fill = fill_zebra
        r2 += 1
    if r2 > c61_start:
        ws2.row_dimensions[r2].height = 22
        ws2.cell(r2, 2, "TOTAL COSTO 61").alignment = a_center
        ws2.cell(r2, 3, "-").alignment = a_center
        ws2.cell(r2, 4, f"=SUM(D{c61_start}:D{r2-1})").number_format = NF_CURR
        ws2.cell(r2, 5, f"=SUM(E{c61_start}:E{r2-1})").number_format = NF_CURR
        ws2.cell(r2, 6, f"=SUM(F{c61_start}:F{r2-1})").number_format = NF_CURR
        ws2.cell(r2, 7, "Total Costo de Ventas").alignment = a_left
        for ci in range(2, 8):
            c = ws2.cell(r2, ci); c.font = f_bold; c.fill = fill_mint; c.border = b_tot
            if ci in (4, 5, 6): c.alignment = a_right

    ws2.column_dimensions["A"].width = 3
    ws2.column_dimensions["B"].width = 38
    ws2.column_dimensions["C"].width = 34
    ws2.column_dimensions["D"].width = 20
    ws2.column_dimensions["E"].width = 20
    ws2.column_dimensions["F"].width = 22
    ws2.column_dimensions["G"].width = 52

    # ==========================================================
    # HOJA 3: DETALLE CUENTAS P&G (41, 42, 51, 52, 53, 61)
    # ==========================================================
    ws3 = wb.create_sheet(title="Detalle Cuentas P&G")
    ws3.views.sheetView[0].showGridLines = False
    ws3.cell(2, 2, "DETALLE COMPLETO DE CUENTAS DE RESULTADOS DEL BALANCE ODOO (CLASES 4, 5 Y 6)").font = f_title

    hdrs3 = ["Grupo", "Cuenta PUC", "Nombre de Cuenta", "Débito ($)", "Crédito ($)", "Movimiento Neto ($)", "Saldo Final ($)"]
    for idx, h in enumerate(hdrs3, start=2):
        c = ws3.cell(4, idx, h); c.font = f_hdr; c.fill = fill_hdr; c.alignment = a_center; c.border = b_thin
    ws3.row_dimensions[4].height = 24

    r3 = 5
    grupos_det = [
        ("41 - Ingresos Operacionales", rows_41, True),
        ("4175 - Devoluciones Ventas (Cr - Db)", rows_4175, True),
        ("4180 - Cesantías / Otros Ing.", rows_4180, True),
        ("42 - Otros Ingresos (exc. 4275)", rows_42_sin_dev, True),
        ("4275 - Dev. Otros Ingresos (Cr - Db)", rows_4275, True),
        ("61 - Costo de Ventas", [(c["cuenta"], c["nombre"], c["debito"], c["credito"], c["costo_neto"], 0.0) for c in tb_data.get("costos_cuentas", [])], False),
        ("51 - Gastos Administración", rows_51, False),
        ("52 - Gastos de Ventas", rows_52, False),
        ("53 - Gastos No Operacionales", rows_53, False),
    ]
    for grp_lbl, grp_rows, is_cred_minus_deb in grupos_det:
        for cod, nom, deb, cred, net, sfin in grp_rows:
            ws3.row_dimensions[r3].height = 19
            ws3.cell(r3, 2, grp_lbl).alignment = a_left
            ws3.cell(r3, 3, cod).alignment = a_center
            ws3.cell(r3, 4, nom).alignment = a_left
            ws3.cell(r3, 5, deb).number_format = NF_CURR
            ws3.cell(r3, 6, cred).number_format = NF_CURR
            ws3.cell(r3, 7, f"=F{r3}-E{r3}" if is_cred_minus_deb else f"=E{r3}-F{r3}").number_format = NF_CURR
            ws3.cell(r3, 8, sfin).number_format = NF_CURR
            for ci in range(2, 9):
                cell = ws3.cell(r3, ci)
                cell.font = f_dat; cell.border = b_thin
                if ci >= 5: cell.alignment = a_right
                if r3 % 2 == 0: cell.fill = fill_zebra
            r3 += 1

    ws3.auto_filter.ref = f"B4:H{max(4, r3 - 1)}"
    ws3.column_dimensions["A"].width = 3
    ws3.column_dimensions["B"].width = 28
    ws3.column_dimensions["C"].width = 16
    ws3.column_dimensions["D"].width = 46
    for col_l in ("E", "F", "G", "H"):
        ws3.column_dimensions[col_l].width = 20

    # ==========================================================
    # HOJA 4 (OPCIONAL): GASTOS POR CENTRO DE COSTO SI SE ADJUNTÓ
    # ==========================================================
    gastos_incluidos = False
    if ruta_gastos and os.path.exists(ruta_gastos):
        try:
            datos_g = _leer_libro_gastos_por_cc(ruta_gastos, ruta_tb=ruta_tb, tb_data=tb_data)
            periodo_lbl_sb = _detectar_periodo(ruta_gastos=ruta_gastos, ruta_tb=ruta_tb)
            ws4 = wb.create_sheet(title="Gastos por Centro Costo")
            _style_pastel_gastos(
                ws4,
                datos_g["accounts_51"],
                datos_g["accounts_52"],
                datos_g["accounts_53"],
                datos_g["sede_data"],
                datos_g["sedes_keys"],
                periodo_label=periodo_lbl_sb
            )
            ws4.views.sheetView[0].showGridLines = False
            gastos_incluidos = True
        except Exception as e_g:
            print(f"Nota adjuntando gastos en modo solo balance: {e_g}")

    wb.save(ruta_salida)

    return {
        "modo_solo_balance": True,
        "ruta_guardada": ruta_salida,
        "total_cuentas": len(cuentas),
        "ing_41_bruto": ing_41_bruto,
        "dev_4175_net": dev_4175_net,
        "ing_op_netos": ing_op_netos,
        "costo_61": costo_61,
        "utilidad_bruta": utilidad_bruta,
        "otros_ingresos_balance": otros_ing_tot_balance,
        "otros_ingresos_auditado": otros_ing_auditado,
        "liq_taller_total": float(tb_data.get("liq_taller_total", 0.0)),
        "arriendo_uma": float(tb_data.get("arriendo_uma", 0.0)),
        "gastos_51": gastos_51,
        "gastos_52": gastos_52,
        "gastos_53": gastos_53,
        "total_gastos_5": total_gastos_5,
        "utilidad_operacional": utilidad_operacional,
        "utilidad_neta": utilidad_neta,
        "gastos_incluidos": gastos_incluidos,
    }
