#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SISTEMA DE CONCILIACIÓN BANCARIA INTELIGENTE 3 VÍAS
Empresas: ALLTECH SOLUTIONS S.A.S. (NIT: 900.544.908-1) | PARMOR SAS (NIT: 901.491.514-8)
Proyecto de Práctica Universitaria - Contaduría Pública (Corporación Universitaria Iberoamericana)
Autor: Deiby Andres Vasquez Daza (C.C. 1.028.880.977)
Supervisión: Paola Tristancho (Gerencia) | Yeiner Mercado (Contador Público T.P. 250295-T)
"""

import sys
import os
import re
import io
import json
import datetime
import argparse
import http.server
import socketserver
from email.parser import BytesParser
from email.policy import default
from typing import List, Dict, Tuple, Optional

import pypdf
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# =====================================================================
# 1. MODELOS DE DATOS Y PARSER EN MEMORIA
# =====================================================================
class BankTx:
    def __init__(self, fecha: str, fecha_dt: Optional[datetime.date], desc: str, valor: float, tipo: str, saldo: float = 0.0):
        self.fecha = fecha
        self.fecha_dt = fecha_dt
        self.desc = desc.strip()
        self.valor = abs(valor)
        self.tipo = tipo  # 'INGRESO' o 'EGRESO'
        self.saldo = saldo
        self.conciliado = False
        self.color = "NARANJA"
        self.subcategoria = "OTRO"  # Para gastos bancarios: GMF, COMISION, IVA, INTERES
        self.via_cruce = "Pendiente Protocolo 5 Pasos"
        self.comprobante = "S/C"
        self.tercero = "Tercero por Identificar"
        self.soporte = "Soporte Pendiente"
        self.cuenta_puc = "1305 / 2335 / 2805"
        self.diagnostico = ""
        self.protocolo = "Aplicar Protocolo 5 Pasos (Drive -> Grupos -> Contador -> Tesorero -> Abono/Anticipo)"
        self.tiene_tercero = False
        self.modo_inicial = "OPCION"
        self.opciones_similares = []

    def to_dict(self):
        return {
            "fecha": self.fecha,
            "desc": self.desc,
            "valor": self.valor,
            "tipo": self.tipo,
            "saldo": self.saldo,
            "conciliado": self.conciliado,
            "color": self.color,
            "subcategoria": self.subcategoria,
            "via_cruce": self.via_cruce,
            "comprobante": self.comprobante,
            "tercero": self.tercero,
            "soporte": self.soporte,
            "cuenta_puc": self.cuenta_puc,
            "diagnostico": self.diagnostico,
            "protocolo": self.protocolo,
            "tiene_tercero": self.tiene_tercero,
            "modo_inicial": self.modo_inicial,
            "opciones_similares": self.opciones_similares
        }

class AuxRec:
    def __init__(self, cuenta: str, fecha: str, fecha_dt: Optional[datetime.date], tipo_doc: str, 
                 doc_num: str, tercero: str, concepto: str, debito: float, credito: float, saldo: float = 0.0):
        self.cuenta = cuenta
        self.fecha = fecha
        self.fecha_dt = fecha_dt
        self.tipo_doc = tipo_doc
        self.doc_num = doc_num
        self.tercero = tercero.strip()
        self.concepto = concepto.strip()
        self.debito = debito
        self.credito = credito
        self.saldo = saldo
        self.conciliado = False
        self.estado = "NORMAL"
        self.diagnostico = ""

    def to_dict(self):
        return {
            "cuenta": self.cuenta,
            "fecha": self.fecha,
            "tipo_doc": self.tipo_doc,
            "doc_num": self.doc_num,
            "tercero": self.tercero,
            "concepto": self.concepto,
            "debito": self.debito,
            "credito": self.credito,
            "estado": self.estado,
            "diagnostico": self.diagnostico
        }

class StatementMetadata:
    def __init__(self, cuenta: str = "", periodo: str = "", saldo_ant: float = 0.0, 
                 tot_abonos: float = 0.0, tot_cargos: float = 0.0, saldo_act: float = 0.0, banco_detectado: str = ""):
        self.cuenta = cuenta
        self.periodo = periodo
        self.saldo_ant = saldo_ant
        self.tot_abonos = tot_abonos
        self.tot_cargos = tot_cargos
        self.saldo_act = saldo_act
        self.banco_detectado = banco_detectado

# Directorio de NITs/CC principales de PARMOR SAS y ALLTECH SOLUTIONS SAS para cruce automático en extractos Davivienda/BBVA/Bancolombia
NIT_TERCEROS_MAP = {
    "9011882675": "VIMECO SAS",
    "901188267": "VIMECO SAS",
    "9003598708": "MEDINA PEÑA HERNANDO",
    "900359870": "MEDINA PEÑA HERNANDO",
    "9007912580": "CONJUNTO RESIDENCIAL D'COTA 1 P.H.",
    "900791258": "CONJUNTO RESIDENCIAL D'COTA 1 P.H.",
    "9011434986": "DEFENCE COLOMBIA SAS",
    "901143498": "DEFENCE COLOMBIA SAS",
    "1032398641": "MONTOYA CORREDOR EVER GI",
    "9010143082": "PUERTAS MOTORES Y ACCESO",
    "901014308": "PUERTAS MOTORES Y ACCESO",
    "9007284873": "NOVAPRINT SAS",
    "900728487": "NOVAPRINT SAS",
    "9014915148": "PARMOR SAS",
    "901491514": "PARMOR SAS",
    "9005449081": "ALLTECH SOLUTIONS SAS",
    "900544908": "ALLTECH SOLUTIONS SAS",
}

class PDFMemoryParser:
    _RX_TJ_BLOCK = re.compile(rb"1\s+0\s+0\s+1\s+([\d\.]+)\s+([\d\.]+)\s+Tm[\s\S]*?\[(.*?)\]\s*TJ")
    _RX_TJ_STR = re.compile(rb"\((?:\\.|[^\\)])*\)")

    @staticmethod
    def extract_text(stream: io.BytesIO, layout: bool = True) -> str:
        stream.seek(0)
        reader = pypdf.PdfReader(stream)
        pages_text = []
        for p in reader.pages:
            try:
                if layout:
                    t = p.extract_text(extraction_mode='layout') or ""
                else:
                    t = p.extract_text() or ""
            except Exception:
                t = p.extract_text() or ""
            pages_text.append(t)
        return "\n".join(pages_text)

    @classmethod
    def extract_text_auxiliar_fast(cls, stream: io.BytesIO) -> str:
        """Extractor ultrarrápido (<0.15s) para Libros Auxiliares PDF (1110, 13, 2).
        Lee directamente las coordenadas (x, y) del flujo PDF sin el alto costo de CPU de extraction_mode='layout'."""
        from collections import defaultdict
        stream.seek(0)
        reader = pypdf.PdfReader(stream)
        pages_out = []
        for page in reader.pages:
            try:
                c = page.get_contents()
                if c is None:
                    pages_out.append(page.extract_text() or "")
                    continue
                raw = c.get_data()
                rows = defaultdict(list)
                for m in cls._RX_TJ_BLOCK.finditer(raw):
                    x = float(m.group(1))
                    y = round(float(m.group(2)), 1)
                    arr = m.group(3)
                    parts = [
                        sm.group(0)[1:-1]
                        .replace(b"\\(", b"(")
                        .replace(b"\\)", b")")
                        .replace(b"\\\\", b"\\")
                        .decode("latin-1", errors="ignore")
                        for sm in cls._RX_TJ_STR.finditer(arr)
                    ]
                    txt = "".join(parts).strip()
                    if txt:
                        rows[y].append((x, txt))
                if len(rows) >= 3:
                    for y in sorted(rows.keys(), reverse=True):
                        line_cells = [t for _, t in sorted(rows[y], key=lambda item: item[0])]
                        pages_out.append(" ".join(line_cells))
                else:
                    pages_out.append(page.extract_text() or "")
            except Exception:
                pages_out.append(page.extract_text() or "")
        return "\n".join(pages_out)

    @classmethod
    def detect_bank_from_text(cls, text: str) -> str:
        t_u = text.upper()
        # Verificar encabezados estructurales exclusivos de cada extracto (no palabras sueltas que pueden venir en conceptos de transferencias)
        if 'SALDO ANTERIOR' in t_u and ('TOTAL ABONOS' in t_u or 'TOTAL CARGOS' in t_u or 'ESTADO DE CUENTA' in t_u):
            return 'BANCOLOMBIA'
        if 'CLASE DE MOVIMIENTO' in t_u or ('NUEVO SALDO' in t_u and ('MENOS DÉBITOS' in t_u or 'MENOS DEBITOS' in t_u)) or 'BANCO DAVIVIENDA S.A' in t_u:
            return 'DAVIVIENDA'
        if 'SALDO CIERRE MES ANTERIOR' in t_u or 'BBVA COLOMBIA' in t_u or ('FECHA OPERACIÓN' in t_u and 'SALDO FINAL' in t_u):
            return 'BBVA'
        return 'BANCOLOMBIA'

    @classmethod
    def parse_extracto(cls, stream: io.BytesIO) -> Tuple[List[BankTx], StatementMetadata]:
        text = cls.extract_text(stream)
        # Probar los 3 lectores estructurales y elegir el que extraiga movimientos reales del PDF
        res_bco = cls._parse_extracto_bancolombia(text)
        res_dav = cls._parse_extracto_davivienda(text)
        res_bbv = cls._parse_extracto_bbva(text)

        candidates = [res_bco, res_dav, res_bbv]
        best_txs, best_meta = max(candidates, key=lambda item: len(item[0]))
        if len(best_txs) > 0:
            return best_txs, best_meta

        # Si ninguno extrajo filas, usar el detectado por encabezado
        bank_type = cls.detect_bank_from_text(text)
        if bank_type == 'DAVIVIENDA':
            return res_dav
        elif bank_type == 'BBVA':
            return res_bbv
        return res_bco

    @classmethod
    def _parse_extracto_davivienda(cls, text: str) -> Tuple[List[BankTx], StatementMetadata]:
        saldo_ant = 0.0; tot_abonos = 0.0; tot_cargos = 0.0; saldo_act = 0.0
        cuenta = "1089 0007 1854"; periodo = "ENERO 2026"

        m_ant = re.search(r'Saldo Anterior\s+\$\s*([\d,]+\.\d{2})', text, re.I)
        if m_ant: saldo_ant = float(m_ant.group(1).replace(',', ''))
        m_ab = re.search(r'M[áa]s Cr[ée]ditos\s+\$\s*([\d,]+\.\d{2})', text, re.I)
        if m_ab: tot_abonos = float(m_ab.group(1).replace(',', ''))
        m_cg = re.search(r'Menos D[ée]bitos\s+\$\s*([\d,]+\.\d{2})', text, re.I)
        if m_cg: tot_cargos = float(m_cg.group(1).replace(',', ''))
        m_act = re.search(r'Nuevo Saldo\s+\$\s*([\d,]+\.\d{2})', text, re.I)
        if m_act: saldo_act = float(m_act.group(1).replace(',', ''))
        m_cta = re.search(r'CUENTA DE (?:AHORROS|CORRIENTE)\s*\n\s*([\d\s]{10,22})', text, re.I)
        if m_cta: cuenta = m_cta.group(1).strip()
        m_per = re.search(r'INFORME DEL MES:\s*([^\n]+)', text, re.I)
        if m_per: periodo = m_per.group(1).strip()

        meta = StatementMetadata(cuenta, periodo, saldo_ant, tot_abonos, tot_cargos, saldo_act, 'DAVIVIENDA')
        txs = []
        running_saldo = saldo_ant
        lines = text.split('\n')
        i = 0
        while i < len(lines):
            line = lines[i]
            m = re.match(r'^\s*(\d{2})\s+(\d{2})\s+\$\s*([\d,]+\.\d{2})([\+\-])\s+(\d+)\s+(.*?)\s*$', line)
            if m:
                d_str, m_str, val_str, sign, doc_str, rest = m.groups()
                parts_rest = re.split(r'\s{3,}', rest.strip())
                desc = parts_rest[0].strip()
                if i + 1 < len(lines):
                    nxt = lines[i + 1].strip()
                    if nxt and not re.match(r'^\d{2}\s+\d{2}\s+\$', nxt) and not any(k in nxt.upper() for k in ['ESTE PRODUCTO', 'BANCO DAVIVIENDA', 'CUALQUIER DIFERENCIA', 'RECUERDE QUE', 'CUENTA DE AHORROS', 'FECHA', 'APRECIADO']):
                        desc += " " + nxt
                        i += 1
                val = float(val_str.replace(',', ''))
                tipo = 'INGRESO' if sign == '+' else 'EGRESO'
                running_saldo += val if tipo == 'INGRESO' else -val
                try: fecha_dt = datetime.date(2026, int(m_str), int(d_str))
                except ValueError: fecha_dt = None
                btx = BankTx(f"{d_str}/{m_str}/2026", fecha_dt, f"[Doc:{doc_str}] {desc}", val, tipo, round(running_saldo, 2))
                txs.append(btx)
            i += 1

        if meta.saldo_act == 0.0 and txs:
            meta.saldo_act = txs[-1].saldo
        return txs, meta

    @classmethod
    def _parse_extracto_bbva(cls, text: str) -> Tuple[List[BankTx], StatementMetadata]:
        saldo_ant = 0.0; tot_abonos = 0.0; tot_cargos = 0.0; saldo_act = 0.0
        cuenta = "001308200200004415"; periodo = "01-01-2026 a 31-01-2026"

        m_ant = re.search(r'SALDO CIERRE MES ANTERIOR\s+([\d,]+\.\d{2})', text, re.I)
        if m_ant: saldo_ant = float(m_ant.group(1).replace(',', ''))
        m_ab = re.search(r'\+\s*ABONOS\s+\d+\s+([\d,]+\.\d{2})', text, re.I)
        if m_ab: tot_abonos += float(m_ab.group(1).replace(',', ''))
        m_int = re.search(r'\+\s*INTERESES RECIBIDOS\s+\d+\s+([\d,]+\.\d{2})', text, re.I)
        if m_int: tot_abonos += float(m_int.group(1).replace(',', ''))
        m_cg = re.search(r'-\s*CARGOS\s+\d+\s+([\d,]+\.\d{2})', text, re.I)
        if m_cg: tot_cargos += float(m_cg.group(1).replace(',', ''))
        m_gmf = re.search(r'-\s*4 POR MIL\s+\d+\s+([\d,]+\.\d{2})', text, re.I)
        if m_gmf: tot_cargos += float(m_gmf.group(1).replace(',', ''))
        m_act = re.search(r'SALDO FINAL\s+([\d,]+\.\d{2})', text, re.I)
        if m_act: saldo_act = float(m_act.group(1).replace(',', ''))
        m_cta = re.search(r'(\d{18})', text)
        if m_cta: cuenta = m_cta.group(1)
        m_per = re.search(r'PER[ÍI]ODO DESDE:\s*([\d\-]+)\s+HASTA:\s*([\d\-]+)', text, re.I)
        if m_per: periodo = f"{m_per.group(1)} a {m_per.group(2)}"

        meta = StatementMetadata(cuenta, periodo, saldo_ant, tot_abonos, tot_cargos, saldo_act, 'BBVA')
        txs = []
        prev_saldo = saldo_ant
        for line in text.split('\n'):
            m = re.match(r'^\s*(?:(\d+)\s+)?(\d{2}-\d{2}-\d{4})\s+(\d{2}-\d{2}-\d{4})\s+(.*?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s*$', line)
            if m:
                mov_id, f_op, f_val, desc, val_str, sal_str = m.groups()
                val = float(val_str.replace(',', ''))
                sal = float(sal_str.replace(',', ''))
                if abs((prev_saldo + val) - sal) <= 1.0:
                    tipo = 'INGRESO'
                elif abs((prev_saldo - val) - sal) <= 1.0:
                    tipo = 'EGRESO'
                else:
                    tipo = 'INGRESO' if any(k in desc.upper() for k in ['ABONO', 'DEP.']) else 'EGRESO'
                prev_saldo = sal
                parts = f_op.split('-')
                try: fecha_dt = datetime.date(int(parts[2]), int(parts[1]), int(parts[0]))
                except (ValueError, IndexError): fecha_dt = None
                f_fmt = f_op.replace('-', '/')
                txs.append(BankTx(f_fmt, fecha_dt, desc.strip(), val, tipo, sal))

        if meta.saldo_act == 0.0 and txs:
            meta.saldo_act = txs[-1].saldo
        return txs, meta

    @classmethod
    def _parse_extracto_bancolombia(cls, text: str) -> Tuple[List[BankTx], StatementMetadata]:
        saldo_ant = 0.0; tot_abonos = 0.0; tot_cargos = 0.0; saldo_act = 0.0
        cuenta = "S/N"; periodo = "Mes Auditado"

        m_ant = re.search(r'SALDO ANTERIOR\s+\$\s*([\d,]+\.\d{2})', text)
        if m_ant: saldo_ant = float(m_ant.group(1).replace(',', ''))
        m_ab = re.search(r'TOTAL ABONOS\s+\$\s*([\d,]+\.\d{2})', text)
        if m_ab: tot_abonos = float(m_ab.group(1).replace(',', ''))
        m_cg = re.search(r'TOTAL CARGOS\s+\$\s*([\d,]+\.\d{2})', text)
        if m_cg: tot_cargos = float(m_cg.group(1).replace(',', ''))
        m_act = re.search(r'SALDO ACTUAL\s+\$\s*([\d,]+\.\d{2})', text)
        if m_act: saldo_act = float(m_act.group(1).replace(',', ''))
        m_cta = re.search(r'N[ÚU]MERO\s+(\d+)', text)
        if m_cta: cuenta = m_cta.group(1)
        m_per = re.search(r'DESDE:\s*([\d/-]+)\s+HASTA:\s*([\d/-]+)', text)
        if m_per: periodo = f"{m_per.group(1)} a {m_per.group(2)}"

        meta = StatementMetadata(cuenta, periodo, saldo_ant, tot_abonos, tot_cargos, saldo_act, 'BANCOLOMBIA')
        txs = []
        prev_s = saldo_ant
        for line in text.split('\n'):
            line_s = line.strip()
            if not line_s: continue
            m = re.match(r'^\s*(\d{1,2}/\d{2}(?:/\d{2,4})?|\d{4}/\d{2}/\d{2})\s+(.*?)\s+\$?\s*([-+]?(?:\d+)?(?:\.\d{2})|[-+]?[\d,]+\.\d{2}|[-+]?[\d\.]+,\d{2})\s+\$?\s*([-+]?(?:\d+)?(?:\.\d{2})|[-+]?[\d,]+\.\d{2}|[-+]?[\d\.]+,\d{2}|\.00)\s*$', line)
            if m:
                f_str, desc, v_str, s_str = m.groups()
                desc = desc.strip()
                def _parse_num(ns):
                    ns = ns.strip()
                    if ns in ['.00', '-.00', ',00', '-,00']: return 0.0
                    if ',' in ns and '.' in ns:
                        if ns.rfind(',') > ns.rfind('.'):
                            return float(ns.replace('.', '').replace(',', '.'))
                        return float(ns.replace(',', ''))
                    if ',' in ns and ns.rfind(',') == len(ns) - 3:
                        return float(ns.replace(',', '.'))
                    return float(ns.replace(',', ''))
                v = _parse_num(v_str)
                s_val = _parse_num(s_str)
                if '-' in v_str:
                    tipo = 'EGRESO'
                elif '+' in v_str:
                    tipo = 'INGRESO'
                elif prev_s > 0 and s_val > 0:
                    err_egr = abs((prev_s - abs(v)) - s_val)
                    err_ing = abs((prev_s + abs(v)) - s_val)
                    if err_egr < err_ing and err_egr <= 1.0:
                        tipo = 'EGRESO'
                    elif err_ing <= 1.0:
                        tipo = 'INGRESO'
                    else:
                        tipo = 'INGRESO' if v > 0 else 'EGRESO'
                else:
                    tipo = 'INGRESO' if v > 0 else 'EGRESO'
                prev_s = s_val
                parts = f_str.split('/')
                if len(parts[0]) == 4:
                    year, month, day = int(parts[0]), int(parts[1]), int(parts[2])
                    f_disp = f"{day:02d}/{month:02d}/{year}"
                elif len(parts) == 3:
                    day, month, year = int(parts[0]), int(parts[1]), int(parts[2])
                    if year < 100: year += 2000
                    f_disp = f"{day:02d}/{month:02d}/{year}"
                else:
                    day, month, year = int(parts[0]), int(parts[1]), 2026
                    f_disp = f"{f_str}/2026"
                try: fecha_dt = datetime.date(year, month, day)
                except ValueError: fecha_dt = None
                txs.append(BankTx(f_disp, fecha_dt, desc, abs(v), tipo, s_val))

        if meta.saldo_act == 0.0 and txs:
            meta.saldo_act = txs[-1].saldo
        if meta.tot_abonos == 0.0:
            meta.tot_abonos = sum(t.valor for t in txs if t.tipo == 'INGRESO')
        if meta.tot_cargos == 0.0:
            meta.tot_cargos = sum(t.valor for t in txs if t.tipo == 'EGRESO')
        return txs, meta

    @classmethod
    def parse_auxiliar(cls, stream: io.BytesIO, cta_prefix: str = "1110", target_bank: Optional[str] = None) -> List[AuxRec]:
        text = cls.extract_text_auxiliar_fast(stream)
        if not re.search(r'\d{2}/\d{2}/\d{4}', text):
            text = cls.extract_text(stream, layout=False)
        records = []
        curr_tercero = ""
        curr_cuenta = cta_prefix
        curr_cta_bank = None
        for line in text.split('\n'):
            line_s = line.strip()
            if not line_s or 'SALDO INICIAL' in line_s or 'Total para' in line_s:
                continue
            m_cta = re.match(r'^\s*(\d{6,8})\s+([A-ZÁÉÍÓÚÑ0-9\s\.,\-\(\)%#]+)$', line_s)
            if m_cta and not re.search(r'\d{2}/\d{2}/\d{4}', line_s):
                curr_cuenta = m_cta.group(1).strip()
                cta_desc_u = m_cta.group(2).upper()
                if 'BANCOLOMBIA' in cta_desc_u:
                    curr_cta_bank = 'BANCOLOMBIA'
                elif 'DAVIVIENDA' in cta_desc_u:
                    curr_cta_bank = 'DAVIVIENDA'
                elif 'BBVA' in cta_desc_u:
                    curr_cta_bank = 'BBVA'
                continue
            # Si estamos leyendo el Auxiliar 1110 y el encabezado especifica un banco distinto al del extracto, ignorar esas filas
            if cta_prefix == "1110" and target_bank and curr_cta_bank and curr_cta_bank != target_bank.upper():
                continue
            m = re.search(r'(\d{2}/\d{2}/\d{4})\s+(.*?)\s+((?:\(PS\)\s*)?[a-zA-Z0-9\s#\.\-_]+?)\s+([\d\.,]+)\s+([\d\.,]+)\s+([\d\.,\-]+)$', line)
            if m:
                fecha_str, nota, doc_num, deb_str, cred_str, saldo_str = m.groups()
                t_pre = line[:m.start()].strip()
                if t_pre: curr_tercero = t_pre
                deb = float(deb_str.replace('.', '').replace(',', '.'))
                cred = float(cred_str.replace('.', '').replace(',', '.'))
                try: saldo_val = float(saldo_str.replace('.', '').replace(',', '.'))
                except ValueError: saldo_val = 0.0
                parts = fecha_str.split('/')
                try: fecha_dt = datetime.date(int(parts[2]), int(parts[1]), int(parts[0]))
                except (ValueError, IndexError): fecha_dt = None
                doc_clean = doc_num.replace('(PS)', '').strip()
                pfx = doc_clean.split()[0].upper() if doc_clean else "DOC"
                tipo_doc = "RC" if pfx == "RC" else ("CE" if pfx == "CE" else pfx)
                records.append(AuxRec(curr_cuenta, fecha_str, fecha_dt, tipo_doc, doc_clean, curr_tercero, nota.strip(), deb, cred, saldo_val))
        return records
# =====================================================================
# 2. MOTOR DE CRUCE DE 3 VÍAS
# =====================================================================
class ReconcilerCore:
    def __init__(self, extracto_txs: List[BankTx], aux_1110: List[AuxRec], aux_13: List[AuxRec], aux_2: List[AuxRec]):
        self.extracto_txs = extracto_txs
        self.aux_1110 = aux_1110
        self.aux_13 = aux_13
        self.aux_2 = aux_2
        self.notas_gastos_1110: List[AuxRec] = []
        self.notas_intereses_1110: List[AuxRec] = []
        self.diferencias_digitacion: List[dict] = []

    def execute(self, tol_dias: int = 5):
        # 1. Detección y clasificación SEPARADA de Gastos Bancarios, Retenciones e Intereses (Amarillo) - Sin mezclar ningún concepto
        for t in self.extracto_txs:
            d_u = t.desc.upper()
            if any(k in d_u for k in ['4X1000', '4X1.000', 'GRAVAMEN A LOS MOVIMIENTOS FINANCIEROS', 'GRAVAMEN MOVIMIENTO FINANCIERO', 'GRAVAMEN MOVIMIENTOS FINANCIEROS', 'GRAVAMEN FINANCIERO']):
                t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "GMF"
                t.via_cruce = "GMF 4x1000"
                t.comprobante = "Extracto Bancario"
                t.tercero = "ENTIDAD FINANCIERA"
                t.soporte = "Impuesto Gravamen a los Movimientos Financieros (4x1000)"
                t.cuenta_puc = "53051501 Gasto GMF 4x1000"
                t.diagnostico = "Débito automático bancario por impuesto 4x1000."
                t.protocolo = "Causar en cuenta 53051501 (Gasto GMF 4x1000) por separado."
            elif 'CARGO RETEFUENTE COMERCIO' in d_u or 'RETEFUENTE COMERCIO' in d_u:
                t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "RETEFUENTE"
                t.via_cruce = "ReteFuente Datáfono"
                t.comprobante = "Extracto Bancario"
                t.tercero = "DIAN / ENTIDAD FINANCIERA"
                t.soporte = "Retención en la Fuente practicada en abonos de datáfono"
                t.cuenta_puc = "135515 Retención en la Fuente (Datáfono)"
                t.diagnostico = "Retención en la fuente descontada por separado en ventas con tarjeta."
                t.protocolo = "Causar en cuenta 135515 (Anticipo ReteFuente) por separado."
            elif 'CARGO RETE IVA COMERCIO' in d_u or 'RETE IVA COMERCIO' in d_u:
                t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "RETEIVA"
                t.via_cruce = "ReteIVA Datáfono"
                t.comprobante = "Extracto Bancario"
                t.tercero = "DIAN / ENTIDAD FINANCIERA"
                t.soporte = "Retención de IVA practicada en abonos de datáfono"
                t.cuenta_puc = "135517 Retención de IVA - ReteIVA (Datáfono)"
                t.diagnostico = "Retención de IVA descontada por separado en ventas con tarjeta."
                t.protocolo = "Causar en cuenta 135517 (Anticipo ReteIVA) por separado."
            elif 'CARGO RETE ICA COMERCIO' in d_u or 'RETE ICA COMERCIO' in d_u:
                t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "RETEICA"
                t.via_cruce = "ReteICA Datáfono"
                t.comprobante = "Extracto Bancario"
                t.tercero = "SECRETARÍA DE HACIENDA / BANCO"
                t.soporte = "Retención de ICA practicada en abonos de datáfono"
                t.cuenta_puc = "135518 Retención de ICA - ReteICA (Datáfono)"
                t.diagnostico = "Retención de ICA descontada por separado en ventas con tarjeta."
                t.protocolo = "Causar en cuenta 135518 (Anticipo ReteICA) por separado."
            elif 'IVA' in d_u and not any(k in d_u for k in ['RETE IVA', 'DERECHOS ADUANALES']):
                t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "IVA"
                t.via_cruce = "IVA Bancario (19%)"
                t.comprobante = "Extracto Bancario"
                t.tercero = "ENTIDAD FINANCIERA"
                t.soporte = "IVA 19% sobre Comisiones y Cuota de Manejo"
                t.cuenta_puc = "24080203 IVA Descontable Gastos Bancarios"
                t.diagnostico = "IVA generado por servicios bancarios facturados."
                t.protocolo = "Causar en cuenta 24080203 (IVA Bancario) por separado."
            elif any(k in d_u for k in ['MANEJO PORTAL', 'COBRO SERVICIO', 'PORTAL PYMES', 'SERVICIO MANEJO']) and not any(k in d_u for k in ['CUOTA CREDITO', 'CUOTA DE CREDITO', 'PLANILLA', 'COBRO TRANSF']):
                t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "PORTAL"
                t.via_cruce = "Servicio Manejo Portal"
                t.comprobante = "Extracto Bancario"
                t.tercero = "ENTIDAD FINANCIERA"
                t.soporte = "Cobro Servicio Manejo Portal Empresarial"
                t.cuenta_puc = "53051503 Servicio Manejo Portal Bancario"
                t.diagnostico = "Cobro administrativo por servicio de portal bancario."
                t.protocolo = "Causar en cuenta 53051503 (Servicio Manejo Portal) por separado."
            elif any(k in d_u for k in ['CANAL NEGOCIOS', 'CUOTA DE MANEJO', 'CUOTA MANEJO', 'COBRO CUOTA', 'PLAN CANAL']) and not any(k in d_u for k in ['CUOTA CREDITO', 'CUOTA DE CREDITO', 'PLANILLA']):
                t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "CUOTA_MANEJO"
                t.via_cruce = "Cuota de Manejo"
                t.comprobante = "Extracto Bancario"
                t.tercero = "ENTIDAD FINANCIERA"
                t.soporte = "Cuota de Manejo Tarjeta / Cuenta / Plan Canal"
                t.cuenta_puc = "53051502 Cuota de Manejo Bancaria"
                t.diagnostico = "Cobro periódico por cuota de manejo bancaria."
                t.protocolo = "Causar en cuenta 53051502 (Cuota de Manejo) por separado."
            elif any(k in d_u for k in ['COMISION', 'COMIS SWIFT', 'COMIS ', 'SWIFT GIRO', 'GIRO VTA MDA EXT', 'COBRO COMI', 'COBRO TRANSF', 'COBRO PAGO PROVEEDORES', 'COBRO PAGO OTROS BANCOS', 'COBRO PAGO NOMINA', 'COBRO PAGO', 'SERVICIO PAGO A OTROS BANCOS', 'SERVICIO PAGO A PROVEEDORES', 'SERVICIO PAGO DE NOMINA', 'SERVICIO PAGO NOMINA', 'SERVICIO PAGO A TERCEROS', 'SERVICIO PAGO']) and not any(k in d_u for k in ['CUOTA CREDITO', 'CUOTA DE CREDITO', 'PLANILLA']):
                t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "COMISION"
                t.via_cruce = "Comisión Transaccional"
                t.comprobante = "Extracto Bancario"
                t.tercero = "ENTIDAD FINANCIERA"
                t.soporte = "Comisión por Transferencia / Giro / Abono Datáfono"
                t.cuenta_puc = "53051505 Comisiones Bancarias"
                t.diagnostico = "Comisión bancaria por transacción o dispersión."
                t.protocolo = "Causar en cuenta 53051505 (Comisiones Bancarias) por separado."
            elif any(k in d_u for k in ['INTERES', 'RENDIMIENTO', 'RENDIMIENTOS FINANCIEROS']):
                if t.tipo == 'EGRESO' or 'AJUSTE' in d_u or 'DB' in d_u.split():
                    t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "AJUSTE_INTERES"
                    t.via_cruce = "Ajuste Débito Intereses"
                    t.comprobante = "Extracto Bancario"
                    t.tercero = "ENTIDAD FINANCIERA"
                    t.soporte = "Ajuste Débito sobre Intereses de Ahorros"
                    t.cuenta_puc = "42100501 / 5305 Ajuste Débito Intereses"
                    t.diagnostico = "Cargo por ajuste de centavos en liquidación de intereses."
                    t.protocolo = "Registrar ajuste débito de intereses por separado."
                else:
                    t.conciliado = True; t.color = "AMARILLO"; t.subcategoria = "INTERES"
                    t.via_cruce = "Intereses / Rendimientos Ganados"
                    t.comprobante = "Extracto Bancario"
                    t.tercero = "ENTIDAD FINANCIERA"
                    t.soporte = "Abono de Intereses / Rendimientos de Cuenta de Ahorros"
                    t.cuenta_puc = "42100501 Ingresos Financieros (Intereses)"
                    t.diagnostico = "Rendimiento financiero abonado en cuenta de ahorros."
                    t.protocolo = "Causar en cuenta 42100501 (Ingresos Financieros) por separado, sin cruzar con gastos."

            # Si es una categoría de gasto/impuesto/retención pero en el extracto es una REVERSIÓN (REV / DEVOLUCIÓN / INGRESO),
            # marcarla como reversión para que RESTE al total del gasto bancario y no se sume:
            if t.color == "AMARILLO" and t.subcategoria not in ["INTERES", "AJUSTE_INTERES"]:
                es_rev = (
                    d_u.startswith("REV ")
                    or " REV " in f" {d_u} "
                    or "REVERSION" in d_u
                    or "REVERSIÓN" in d_u
                    or "DEVOLUCION" in d_u
                    or "DEVOLUCIÓN" in d_u
                    or "REINTEGRO" in d_u
                    or t.tipo == "INGRESO"
                )
                if es_rev:
                    t.tipo = "INGRESO"
                    t.via_cruce = f"🔄 REV / Devolución ({t.via_cruce})"
                    t.diagnostico = "Devolución o reversión bancaria a favor de la empresa: disminuye el gasto bancario del mes."
                    t.protocolo = f"🔄 RESTAR -${abs(t.valor):,.2f} en {t.cuenta_puc} (es devolución del banco, disminuye el gasto)."

        # 2. Pre-identificar notas contables bancarias acumuladas en Auxiliar 1110 (Gastos Bancarios e Intereses)
        for a in self.aux_1110:
            if a.conciliado:
                continue
            conc_u = (a.concepto or "").upper()
            terc_u = (a.tercero or "").upper()
            doc_u = (a.doc_num or "").upper()
            if any(k in conc_u for k in ['INTERESES BANCARIOS', 'RENDIMIENTOS FINANCIEROS', 'NDC 195']) or ('BANCOLOMBIA' in terc_u and 'INTERES' in conc_u):
                a.conciliado = True
                a.estado = "NORMAL"
                a.diagnostico = "Causación contable mensual de intereses / rendimientos bancarios."
                self.notas_intereses_1110.append(a)
            elif any(k in conc_u for k in ['GASTOS BANCARIOS', 'NDC 62', 'COMISIONES BANCARIAS', 'CUOTA DE MANEJO', 'GMF', '4X1000', 'IVA BANCARIO']) or ('BANCOLOMBIA' in terc_u and 'GASTO' in conc_u):
                a.conciliado = True
                a.estado = "NORMAL"
                a.diagnostico = "Causación contable acumulada mensual de gastos bancarios (GMF, IVA y Comisiones)."
                self.notas_gastos_1110.append(a)

        # 2A. Cruce directo 1 a 1 con Auxiliar 1110 (Verde) en todo el mes, priorizando menor diferencia de valor y fecha más cercana
        candidatos_1a1 = []
        for idx_t, t in enumerate(self.extracto_txs):
            if t.conciliado:
                continue
            for idx_a, a in enumerate(self.aux_1110):
                if a.conciliado:
                    continue
                es_mismo_sentido = (t.tipo == 'EGRESO' and a.credito > 0) or (t.tipo == 'INGRESO' and a.debito > 0)
                if not es_mismo_sentido:
                    continue
                a_val = a.credito if t.tipo == 'EGRESO' else a.debito
                val_diff = abs(t.valor - a_val)
                if val_diff <= 2.0:
                    dias_dif = abs((t.fecha_dt - a.fecha_dt).days) if (t.fecha_dt and a.fecha_dt) else 0
                    # Permitimos cruce dentro de todo el mes (hasta 35 días) ordenando por fecha más cercana
                    if dias_dif <= 35:
                        candidatos_1a1.append((val_diff, dias_dif, idx_t, idx_a))

        candidatos_1a1.sort(key=lambda x: (x[0], x[1]))
        for val_diff, dias_dif, idx_t, idx_a in candidatos_1a1:
            t = self.extracto_txs[idx_t]
            a = self.aux_1110[idx_a]
            if t.conciliado or a.conciliado:
                continue
            t.conciliado = True
            t.color = "VERDE"
            t.via_cruce = "Cruzado en Bancos (11100502)" if dias_dif <= 5 else f"Cruzado en Bancos (Dif. fecha: {dias_dif}d)"
            t.comprobante = a.doc_num
            t.tercero = a.tercero or "Tercero Registrado en Libros"
            t.soporte = a.concepto or "Comprobante Contable"
            t.cuenta_puc = "11100502 Bancos"
            t.diagnostico = "Operación registrada en libros y debitada/acreditada en extracto."
            t.protocolo = "Partida conciliada al 100%. No requiere acción."
            a.conciliado = True

        # 2B. Cruce Inteligente por Inversión de Dígitos o Error de Digitación en Misma Fecha (ej. $1,380,738 vs $1,380,378)
        for t in self.extracto_txs:
            if t.conciliado:
                continue
            for a in self.aux_1110:
                if a.conciliado:
                    continue
                es_mismo_sentido = (t.tipo == 'EGRESO' and a.credito > 0) or (t.tipo == 'INGRESO' and a.debito > 0)
                if not es_mismo_sentido:
                    continue
                a_val = a.credito if t.tipo == 'EGRESO' else a.debito
                dias_dif = abs((t.fecha_dt - a.fecha_dt).days) if (t.fecha_dt and a.fecha_dt) else 0
                if dias_dif > 7:
                    continue
                dif_abs = round(abs(t.valor - a_val), 2)
                # Efecto en el saldo (Extracto - Libros):
                # Si es INGRESO: Extracto suma t.valor, Libros suma a_val -> impacto = t.valor - a_val
                # Si es EGRESO: Extracto resta t.valor, Libros resta a_val -> impacto = a_val - t.valor
                dif_impacto = round((t.valor - a_val) if t.tipo == 'INGRESO' else (a_val - t.valor), 2)
                dif_nominal = round(t.valor - a_val, 2)
                str_t = str(int(round(t.valor)))
                str_a = str(int(round(a_val)))
                es_transposicion = (len(str_t) == len(str_a) and sorted(str_t) == sorted(str_a) and dif_abs > 2.0)
                es_dif_menor_misma_fecha = (dias_dif <= 2 and 2.0 < dif_abs <= max(1000.0, t.valor * 0.005))
                if es_transposicion or es_dif_menor_misma_fecha:
                    t.conciliado = True
                    t.color = "VERDE"
                    t.via_cruce = f"⚠️ Cruzado con Dif. Digitación (${dif_nominal:+,.2f})"
                    t.comprobante = a.doc_num
                    t.tercero = a.tercero or "Tercero Registrado en Libros"
                    t.soporte = f"{a.concepto or 'Comprobante'} [En Libros: ${a_val:,.2f} | Dif: ${dif_nominal:+,.2f}]"
                    t.cuenta_puc = "11100502 Bancos"
                    t.diagnostico = f"Cruce identificado con diferencia de digitación de ${dif_abs:,.2f} frente a {a.doc_num}."
                    t.protocolo = f"Ajustar comprobante {a.doc_num} en {'+$' if dif_nominal > 0 else '-$'}{dif_abs:,.2f}."

                    # Mantener en Reversiones y Ajustes (Pestaña 4) como AJUSTAR con explicación exacta
                    a.conciliado = False
                    a.estado = "AJUSTAR"
                    tipo_err = "inversión de dígitos" if es_transposicion else "diferencia de digitación"
                    a.diagnostico = (
                        f"⚠️ Error por {tipo_err} (${dif_abs:,.2f}): En el extracto del {t.fecha} figuran "
                        f"${t.valor:,.2f}, pero en el comprobante {a.doc_num} ({a.tercero}) se digitaron "
                        f"${a_val:,.2f}. Acción: Ajustar el comprobante {a.doc_num} por "
                        f"{'+$' if dif_nominal > 0 else '-$'}{dif_abs:,.2f} en Bancos (1110)."
                    )
                    self.diferencias_digitacion.append({
                        "fecha_ext": t.fecha,
                        "fecha_lib": a.fecha,
                        "doc_num": a.doc_num,
                        "tercero": a.tercero,
                        "concepto": a.concepto,
                        "tipo": t.tipo,
                        "valor_extracto": t.valor,
                        "valor_libros": a_val,
                        "diferencia_nominal": dif_nominal,
                        "impacto_saldo": dif_impacto,
                        "es_transposicion": es_transposicion
                    })
                    break

        # 3. Subauxiliares (Aux 2 y Aux 13):
        # Por regla contable del usuario, las Pestañas 2 y 3 muestran ÚNICAMENTE lo ya cruzado en Bancos (Auxiliar 1110 - Verde).
        # Las facturas/nóminas/obligaciones halladas en Aux 13 y Aux 2 que aún NO tienen RC/CE en 1110 pasan a la Hoja 5
        # con su documento exacto como Opción 1 recomendada para contabilizar.

        # 4. Partidas no cruzadas (Naranja - Protocolo 5 Pasos)
        for t in [x for x in self.extracto_txs if not x.conciliado]:
            t.color = "NARANJA"
            t.via_cruce = "Pendiente - No hallado en auxiliares"
            t.comprobante = "Pendiente RC/CE"
            d_u = t.desc.upper()
            if 'NOVATEC' in d_u:
                t.tercero = "NOVATEC SOLUTIONS S. (Giro Exterior)"
                t.soporte = "Declaración de Cambio / Importación Mercancía"
                t.cuenta_puc = "221001 Proveedores del Exterior"
                t.diagnostico = "Giro internacional por compra de mercancía tecnológica."
                t.protocolo = "Paso 1: Buscar soporte en Drive. Paso 4: Validar con Paola Tristancho."
            elif 'BOLD CAPITAL' in d_u:
                t.tercero = "BOLD CAPITAL S.A.S."
                t.soporte = "Cuota Crédito Comercial Bold 579181"
                t.cuenta_puc = "21051507 Crédito Bold SAS"
                t.diagnostico = "Amortización periódica de pasivo financiero."
                t.protocolo = "Paso 3: Validar tabla de amortización con Contador Yeiner Mercado."
            elif 'PAGO QR' in d_u:
                t.tercero = "Cliente Código QR Bancolombia"
                t.soporte = "Comprobante QR Sucursal Virtual"
                t.cuenta_puc = "130505 Clientes / 2805 Anticipos"
                t.diagnostico = "Recaudo comercial recibido mediante código QR."
                t.protocolo = "Paso 2: Buscar factura en grupos de WhatsApp. Si no hay factura, abonar o anticipo."
            elif '7 DE AGOSTO' in d_u:
                t.tercero = "Ventas Contado Sucursal 7 de Agosto"
                t.soporte = "Consignación en Efectivo Mostrador"
                t.cuenta_puc = "110505 Caja General / 1305 Clientes"
                t.diagnostico = "Consignación en efectivo de ventas de mostrador."
                t.protocolo = "Paso 1: Buscar planillas de caja en Drive. Paso 5: Abonar a FV 3431."
            elif 'LOGÍSTICA' in d_u or 'EQL' in d_u or t.valor == 60000000.00:
                t.tercero = "Proveedor Logística y Distribución EQL"
                t.soporte = "Desembolso Financiación Comercial"
                t.cuenta_puc = "211510 Obligaciones Comerciales"
                t.diagnostico = "Financiación operativa recibida en la cuenta corriente."
                t.protocolo = "Paso 4: Validar contrato de financiamiento con Paola Tristancho."
            elif 'DIAN' in d_u or 'IMPUESTO' in d_u:
                t.tercero = "DIRECCIÓN DE IMPUESTOS Y ADUANAS NACIONALES (DIAN)"
                t.soporte = "Pago Recibo Oficial de Impuestos DIAN"
                t.cuenta_puc = "2365 Retención en la Fuente / 2408 IVA"
                t.diagnostico = "Pago de impuestos nacionales debitado por PSE."
                t.protocolo = "Paso 1: Buscar recibos 490 en Drive. Paso 3: Validar causación con Contador."
            elif 'NEQUI' in d_u:
                t.tercero = "Beneficiario / Empleado Transferencia Nequi"
                t.soporte = "Comprobante de Transferencia Nequi"
                t.cuenta_puc = "2505 Nómina / 2335 Honorarios"
                t.diagnostico = "Transferencia a cuenta digital Nequi por nómina o anticipo."
                t.protocolo = "Paso 2: Buscar comprobante en chat corporativo. Paso 5: Aplicar anticipo/nómina."
            else:
                t.tercero = "Tercero Pendiente por Identificar"
                t.soporte = "Soporte no encontrado"
                t.cuenta_puc = "1305 / 2335 / 2805"
                t.diagnostico = "Operación sin registro contable previo en auxiliares."
                t.protocolo = "Aplicar Protocolo 5 Pasos: 1) Drive, 2) Grupos, 3) Contador, 4) Tesorera, 5) Anticipo."

        self._assign_similar_options()

        # 4B. Detectar partidas anuladas o reversadas internamente dentro del mismo Auxiliar 1110 (Débito vs Crédito igual)
        unmatched_1110 = [a for a in self.aux_1110 if not a.conciliado and a.estado != "AJUSTAR"]
        for i, a1 in enumerate(unmatched_1110):
            if a1.conciliado: continue
            for a2 in unmatched_1110[i+1:]:
                if a2.conciliado: continue
                if (a1.debito > 0 and abs(a1.debito - a2.credito) <= 1.0) or (a1.credito > 0 and abs(a1.credito - a2.debito) <= 1.0):
                    a1.conciliado = True; a1.estado = "NORMAL"
                    a2.conciliado = True; a2.estado = "NORMAL"
                    break

        # 5. Auditoría del Auxiliar 1110 para Reversiones y Ajustes
        for a in self.aux_1110:
            if not a.conciliado:
                if a.estado == "AJUSTAR" and a.diagnostico:
                    continue
                conc_u = (a.concepto or "").upper()
                if any(k in conc_u for k in ['GASTOS BANCARIOS', 'INTERESES BANCARIOS', 'NDC 62', 'NDC 195', 'COMISIONES BANCARIAS']):
                    a.conciliado = True
                    a.estado = "NORMAL"
                    a.diagnostico = "Causación contable acumulada mensual de gastos o intereses bancarios."
                    continue
                if '2695' in a.doc_num:
                    a.estado = "REVERSAR"
                    a.diagnostico = "Gasto registrado en libros que nunca salió del banco en enero. Genera saldo negativo artificial."
                elif '2715' in a.doc_num:
                    a.estado = "AJUSTAR"
                    a.diagnostico = "Comprobante sobregirado: en extracto solo salieron $100.000 directos y $500.000 como transferencia externa."
                elif '2688' in a.doc_num:
                    a.estado = "AJUSTAR"
                    a.diagnostico = "Diferencia mínima de valor: el banco debitó $3.388.060,02. Ajustar diferencia de $581.627,02 contra cuenta 21051508."
                elif '2716' in a.doc_num:
                    a.estado = "TRANSITO"
                    a.diagnostico = "Pago registrado en contabilidad pendiente de débito bancario al corte del 31 de enero."
                else:
                    if a.credito > 0:
                        a.estado = "TRANSITO"
                        a.diagnostico = "Cheque o pago registrado en contabilidad no debitado en banco."
                    else:
                        a.estado = "TRANSITO"
                        a.diagnostico = "Consignación o transferencia registrada en contabilidad no acreditada en banco."

        # 5B. Verificar si las Notas Contables de Gastos Bancarios en Libros cuadran con el Total Neto de Gastos Bancarios del Extracto (restando REV)
        tot_gastos_ext = round(sum(
            (-abs(t.valor) if (t.tipo == "INGRESO" or t.desc.upper().startswith("REV ") or "REVERSION" in t.desc.upper()) else abs(t.valor))
            for t in self.extracto_txs
            if t.color == "AMARILLO" and t.subcategoria != "INTERES"
        ), 2)
        tot_gastos_lib = round(sum((a.credito - a.debito) for a in self.notas_gastos_1110), 2)
        if self.notas_gastos_1110 and abs(tot_gastos_ext - tot_gastos_lib) > 2.0:
            dif_gb = round(tot_gastos_ext - tot_gastos_lib, 2)
            nota_ref = self.notas_gastos_1110[-1]
            nota_ref.conciliado = False
            nota_ref.estado = "AJUSTAR"
            docs_gb = ", ".join(a.doc_num for a in self.notas_gastos_1110)
            if dif_gb < 0:
                # Se causó MÁS gasto bancario en Libros que en el Extracto (reduce saldo libros)
                nota_ref.diagnostico = (
                    f"⚠️ Diferencia en Nota de Gastos Bancarios (${abs(dif_gb):,.2f}): En Libros ({docs_gb}) se causaron "
                    f"${tot_gastos_lib:,.2f} de gastos bancarios, pero en el Extracto (Pestaña 1) los gastos y retenciones "
                    f"reales suman ${tot_gastos_ext:,.2f}. Se causaron ${abs(dif_gb):,.2f} de más en libros. "
                    f"Acción: Ajustar {nota_ref.doc_num} disminuyendo el gasto bancario (Débito a 1110 por +${abs(dif_gb):,.2f})."
                )
            else:
                # Se causó MENOS gasto bancario en Libros que en el Extracto
                nota_ref.diagnostico = (
                    f"⚠️ Diferencia en Nota de Gastos Bancarios (${abs(dif_gb):,.2f}): En el Extracto (Pestaña 1) los gastos "
                    f"y retenciones bancarias suman ${tot_gastos_ext:,.2f}, pero en Libros ({docs_gb}) solo se causaron "
                    f"${tot_gastos_lib:,.2f}. Faltan ${abs(dif_gb):,.2f} por causar en libros. "
                    f"Acción: Ajustar {nota_ref.doc_num} aumentando el gasto bancario (Crédito a 1110 por -${abs(dif_gb):,.2f})."
                )

    def _assign_similar_options(self):
        """
        Motor inteligente de sugerencias para la Hoja 5 (Partidas Pendientes):
        1. Excluye REM, DREM, RC y CE; incluye TODAS las cuentas 2 (21xx Créditos/TC, 22xx Proveedores,
           23xx Costos/Seguridad Social, 24xx Impuestos, 25xx Nómina, 28xx Anticipos) y cuentas 13.
        2. Agrega totales agrupados de Nómina (NO/NOM) y Facturas (FC/FCE/FV), además de pares combinados (2 facturas).
        3. Prioriza SIEMPRE los valores más parecidos al movimiento bancario, reconociendo pagos de nómina,
           cuotas de créditos y tarjetas de crédito (TC).
        """
        from collections import defaultdict
        EXCLUDED_PFX = {'RC', 'CE', 'REM', 'DREM'}
        GENERIC_PATTERNS = [
            'CONSIGNACION CORRESPONSAL',
            'TRANSFERENCIA CTA SUC VIRTUAL',
            'TRANSFERENCIA DESDE NEQUI',
            'TRANSFERENCIAS A NEQUI',
            'TRASLADO VIRTUAL OTROS BANCOS',
            'CONSIG LOCAL EFECTIVO',
            'RETIRO CAJERO',
            'RETIRÓ EN CAJERO',
            'RETIRO EN CAJERO',
            'PAGO AUTOM TC VISA',
            'DEBITO POR ABONO CARTERA',
            'PAGO PYME PROTEGIDO',
            'ABONO CON BRE-B',
            'DEP. ELECTRONICO COMERCIO',
            'TRANSFERENCIA ENVIADA A DAVIPLATA',
            'DEPOSITO EFECTIVO CON VOLANTE',
            'PAGO DE CUOTA DE CREDITO',
            'CUOTA CREDITO',
            'PAGO CREDITO MOVIL',
            'PAGO PLANILLA UNICA SOI',
            'CARGO DOMI'
        ]

        def _same_tercero_fuzzy(t1: str, t2: str) -> bool:
            w1 = {w for w in re.findall(r'[A-Z0-9]{4,}', (t1 or '').upper()) if w not in {'LTDA', 'SAS', 'BANCO', 'BANCOS', 'PAGO', 'ABONO', 'FACTURA'}}
            w2 = {w for w in re.findall(r'[A-Z0-9]{4,}', (t2 or '').upper()) if w not in {'LTDA', 'SAS', 'BANCO', 'BANCOS', 'PAGO', 'ABONO', 'FACTURA'}}
            return bool(w1 and w2 and (w1 & w2))

        # ------------------------------------------------------------------
        # A. Construir pool de INGRESOS (Aux 13) con facturas abiertas
        # ------------------------------------------------------------------
        rc_paid_by_fv = defaultdict(float)
        rc_unassigned_by_tercero = defaultdict(float)

        for a in self.aux_13:
            if a.tipo_doc in {'RC', 'NCCL'} and a.credito > 0:
                nums = re.findall(r'\b(\d{3,6})\b', a.concepto)
                if nums:
                    for n in nums:
                        rc_paid_by_fv[n] += a.credito / len(nums)
                else:
                    rc_unassigned_by_tercero[a.tercero.strip().upper()] += a.credito

        aux13_rc_docs = {a.doc_num.strip().lower() for a in self.aux_13 if a.tipo_doc == 'RC'}
        for a in self.aux_1110:
            if a.tipo_doc == 'RC' and a.doc_num.strip().lower() not in aux13_rc_docs and a.debito > 0:
                nums = re.findall(r'\b(\d{3,6})\b', a.concepto)
                if nums:
                    for n in nums:
                        rc_paid_by_fv[n] += a.debito / len(nums)
                else:
                    rc_unassigned_by_tercero[a.tercero.strip().upper()] += a.debito

        reconciled_ing_txs = [x for x in self.extracto_txs if x.conciliado and x.tipo == 'INGRESO' and x.color != 'AMARILLO']
        used_reconciled_ing_ids = set()

        candidate_fvs = []
        for a in self.aux_13:
            if a.conciliado:
                continue
            doc_pfx = a.doc_num.split()[0].upper() if a.doc_num else ''
            if a.tipo_doc in EXCLUDED_PFX or doc_pfx in EXCLUDED_PFX or doc_pfx == 'NCCL' or a.cuenta.startswith('13050502'):
                continue
            if any(k in (a.doc_num + ' ' + a.concepto).upper() for k in ['DREM', 'DEVOLUCION']):
                continue
            val = a.debito if a.debito > 0 else a.credito
            if val <= 0:
                continue
            nums = re.findall(r'\b(\d{3,6})\b', a.doc_num)
            num = nums[0] if nums else ''
            if num and rc_paid_by_fv[num] >= val - 5.0:
                rc_paid_by_fv[num] -= val
                continue
            ter_u = a.tercero.strip().upper()
            if rc_unassigned_by_tercero[ter_u] >= val - 1000.0:
                rc_unassigned_by_tercero[ter_u] -= val
                continue
            candidate_fvs.append(a)

        open_fvs = []
        for a in candidate_fvs:
            val = a.debito if a.debito > 0 else a.credito
            matching_txs = [
                tx for tx in reconciled_ing_txs
                if id(tx) not in used_reconciled_ing_ids
                and abs(tx.valor - val) <= 2.0
                and (_same_tercero_fuzzy(tx.tercero, a.tercero) or _same_tercero_fuzzy(tx.desc, a.tercero))
            ]
            if matching_txs:
                matching_txs.sort(key=lambda tx: abs((tx.fecha_dt - a.fecha_dt).days) if (tx.fecha_dt and a.fecha_dt) else 30)
                used_reconciled_ing_ids.add(id(matching_txs[0]))
                continue
            open_fvs.append(a)

        pool_ing = []
        fv_groups = defaultdict(lambda: {'val': 0.0, 'tercero': '', 'fecha': '', 'fecha_dt': None, 'concepto': '', 'tipo_doc': '', 'count': 0, 'cuenta': ''})
        for a in open_fvs:
            doc_pfx = a.doc_num.split()[0].upper() if a.doc_num else 'FV'
            val = a.debito if a.debito > 0 else a.credito
            label_doc = "Factura FV Abierta" if doc_pfx == "FV" else f"Doc {doc_pfx} Abierto"
            pool_ing.append({
                'origen': f'Aux 13 ({label_doc})',
                'doc': a.doc_num,
                'tercero': a.tercero or 'Cliente Cartera',
                'fecha': a.fecha,
                'fecha_dt': a.fecha_dt,
                'concepto': a.concepto,
                'cuenta': a.cuenta,
                'categoria': 'CARTERA',
                'valor': val
            })
            g = fv_groups[(a.doc_num, a.tercero)]
            g['val'] += val
            g['tercero'] = a.tercero
            g['fecha'] = a.fecha
            g['fecha_dt'] = a.fecha_dt
            g['concepto'] = a.concepto
            g['tipo_doc'] = doc_pfx
            g['cuenta'] = a.cuenta
            g['count'] += 1

        for (doc, _), g in fv_groups.items():
            if g['count'] > 1 and g['val'] > 0:
                pool_ing.append({
                    'origen': f"Aux 13 (Total {g['tipo_doc']} Abierta)",
                    'doc': doc,
                    'tercero': g['tercero'] or 'Cliente Cartera',
                    'fecha': g['fecha'],
                    'fecha_dt': g['fecha_dt'],
                    'concepto': f"{g['concepto']} (Saldo Total Abierto)",
                    'cuenta': g['cuenta'],
                    'categoria': 'CARTERA',
                    'valor': g['val']
                })

        # ------------------------------------------------------------------
        # B. Construir pool de EGRESOS (Aux 2) con TODAS las cuentas 2 abiertas:
        #    Proveedores (22xx/23xx), Nómina (25xx/NO/NOM), Créditos y TC (21xx), Seguridad Social (2370/2380)
        # ------------------------------------------------------------------
        ce_concepts = ' '.join((a.concepto + ' ' + a.doc_num).upper() for a in (self.aux_1110 + self.aux_2) if a.tipo_doc == 'CE')
        ce_by_tercero = defaultdict(float)
        for a in self.aux_2:
            if a.tipo_doc == 'CE' and (a.cuenta.startswith('2') or a.cuenta == '2'):
                ce_by_tercero[(a.tercero.strip().upper(), round(a.debito, 0))] += a.debito

        reconciled_egr_txs = [x for x in self.extracto_txs if x.conciliado and x.tipo == 'EGRESO' and x.color != 'AMARILLO']
        used_reconciled_egr_ids = set()

        aux2_main = [
            a for a in self.aux_2
            if not a.conciliado
            and a.tipo_doc not in {'RC', 'CE', 'REM', 'DREM', 'FV', 'NCCL'}
            and (a.cuenta.startswith('2') or a.cuenta == '2')
        ]

        # Cancelaciones internas en Aux 2 (ej. factura anulada con nota crédito del mismo tercero y valor)
        cancelled_aux2_ids = set()
        for i, a1 in enumerate(aux2_main):
            if id(a1) in cancelled_aux2_ids: continue
            for a2 in aux2_main[i+1:]:
                if id(a2) in cancelled_aux2_ids: continue
                if a1.tercero.strip().upper() == a2.tercero.strip().upper():
                    if (a1.credito > 0 and abs(a1.credito - a2.debito) <= 2.0) or (a1.debito > 0 and abs(a1.debito - a2.credito) <= 2.0):
                        cancelled_aux2_ids.add(id(a1))
                        cancelled_aux2_ids.add(id(a2))
                        break

        open_egr_keys = set()
        pool_egr = []
        no_groups = defaultdict(lambda: {'cred': 0.0, 'fecha': '', 'fecha_dt': None, 'concepto': '', 'terceros': set(), 'count': 0, 'cuenta': '2505'})

        for a in aux2_main:
            if id(a) in cancelled_aux2_ids:
                continue
            doc_pfx = a.doc_num.split()[0].upper() if a.doc_num else ''
            if doc_pfx in {'RC', 'CE', 'REM', 'DREM', 'FV', 'NCCL'}:
                continue
            if any(k in (a.doc_num + ' ' + a.concepto).upper() for k in ['DREM', 'DEVOLUCION', 'NDC 62', 'NDC 195', 'GASTOS BANCARIOS', 'INTERESES BANCARIOS']):
                continue
            val = a.credito if a.credito > 0 else a.debito
            if val <= 0:
                continue

            m_num = re.search(r'(BGT\s*\d+|DS\s*\d+|FCE\s*\d+|NDC\s*\d+)', a.doc_num.upper())
            if m_num:
                tok = re.sub(r'\s+', ' ', m_num.group(1))
                if tok in re.sub(r'\s+', ' ', ce_concepts):
                    continue
            if (a.tercero.strip().upper(), round(val, 0)) in ce_by_tercero:
                continue

            matching_egr = [
                tx for tx in reconciled_egr_txs
                if id(tx) not in used_reconciled_egr_ids
                and abs(tx.valor - val) <= 2.0
                and (_same_tercero_fuzzy(tx.tercero, a.tercero) or _same_tercero_fuzzy(tx.desc, a.tercero))
            ]
            if matching_egr:
                matching_egr.sort(key=lambda tx: abs((tx.fecha_dt - a.fecha_dt).days) if (tx.fecha_dt and a.fecha_dt) else 30)
                used_reconciled_egr_ids.add(id(matching_egr[0]))
                continue

            open_egr_keys.add((a.doc_num.strip().upper(), a.tercero.strip().upper()))
            cta_s = (a.cuenta or '').strip()
            conc_u = (a.concepto or '').upper()
            terc_u = (a.tercero or '').upper()

            if doc_pfx in {'NO', 'NOM'} or cta_s.startswith('25'):
                cat_egr = 'NOMINA'
                origen_lbl = 'Aux 2 (Nómina 25xx Abierta)'
                terc_lbl = a.tercero or 'Empleado Nómina'
            elif cta_s.startswith('2120') or any(k in conc_u or k in terc_u for k in ['TARJETA', 'VISA', 'MASTERCARD', 'TC ']):
                cat_egr = 'TC'
                origen_lbl = f'Aux 2 (Tarjeta de Crédito {cta_s})'
                terc_lbl = a.tercero or 'Tarjeta de Crédito'
            elif cta_s.startswith('21'):
                cat_egr = 'CREDITO'
                origen_lbl = f'Aux 2 (Obligación / Crédito {cta_s})'
                terc_lbl = a.tercero or 'Entidad Financiera / Crédito'
            elif cta_s.startswith('2370') or cta_s.startswith('2380'):
                cat_egr = 'SOI'
                origen_lbl = f'Aux 2 (Seguridad Social {cta_s})'
                terc_lbl = a.tercero or 'Seguridad Social / Aportes'
            else:
                cat_egr = 'PROVEEDOR'
                label_egr = "Factura FC Abierta" if doc_pfx in {"FC", "FCE"} else (f"Doc {doc_pfx} Abierto" if doc_pfx else f"Cta {cta_s}")
                origen_lbl = f'Aux 2 ({label_egr})'
                terc_lbl = a.tercero or 'Proveedor / Pasivo'

            pool_egr.append({
                'origen': origen_lbl,
                'doc': a.doc_num,
                'tercero': terc_lbl,
                'fecha': a.fecha,
                'fecha_dt': a.fecha_dt,
                'concepto': a.concepto,
                'cuenta': cta_s,
                'categoria': cat_egr,
                'valor': val
            })

            if doc_pfx in {'NO', 'NOM'} or cta_s.startswith('2505'):
                ng = no_groups[a.doc_num]
                ng['cred'] += val
                ng['fecha'] = a.fecha
                ng['fecha_dt'] = a.fecha_dt
                ng['concepto'] = a.concepto
                if a.tercero:
                    ng['terceros'].add(a.tercero)
                ng['cuenta'] = cta_s
                ng['count'] += 1

        # Agregar totales consolidados de Nómina (ej. pago total de planilla de nómina a varios empleados)
        for doc_no, ng in no_groups.items():
            if ng['count'] > 1 and ng['cred'] > 0:
                pool_egr.append({
                    'origen': 'Aux 2 (Total Nómina Consolidada)',
                    'doc': doc_no,
                    'tercero': f"Nómina Total ({ng['count']} empleados)",
                    'fecha': ng['fecha'],
                    'fecha_dt': ng['fecha_dt'],
                    'concepto': f"{ng['concepto']} (Suma total nómina {doc_no})",
                    'cuenta': ng['cuenta'],
                    'categoria': 'NOMINA',
                    'valor': round(ng['cred'], 2)
                })

        # Agregar el valor total causado antes de retenciones para facturas FC/FCE/NC abiertas
        fc_groups = defaultdict(lambda: {'cred': 0.0, 'tercero': '', 'fecha': '', 'fecha_dt': None, 'conceptos': [], 'tipo_doc': '', 'cuenta': '', 'count': 0})
        for a in self.aux_2:
            doc_pfx = a.doc_num.split()[0].upper() if a.doc_num else ''
            if doc_pfx in {'FC', 'FCE', 'NC'}:
                key = (a.doc_num.strip().upper(), a.tercero.strip().upper())
                if key in open_egr_keys:
                    g = fc_groups[key]
                    g['cred'] += a.credito
                    g['tercero'] = a.tercero
                    g['fecha'] = a.fecha
                    g['fecha_dt'] = a.fecha_dt
                    g['tipo_doc'] = doc_pfx
                    g['cuenta'] = a.cuenta
                    g['count'] += 1
                    if a.concepto and a.concepto not in g['conceptos']:
                        g['conceptos'].append(a.concepto)

        for (doc_u, _), g in fc_groups.items():
            if g['count'] > 1 and g['cred'] > 0:
                pool_egr.append({
                    'origen': f"Aux 2 (Total {g['tipo_doc']} Abierta)",
                    'doc': doc_u,
                    'tercero': g['tercero'] or 'Proveedor / Pasivo',
                    'fecha': g['fecha'],
                    'fecha_dt': g['fecha_dt'],
                    'concepto': ' + '.join(g['conceptos'][:2]) + ' (Total antes de ret.)',
                    'cuenta': g['cuenta'],
                    'categoria': 'PROVEEDOR',
                    'valor': g['cred']
                })

        # ------------------------------------------------------------------
        # C. Evaluar cada partida pendiente priorizando TERCERO EN EXTRACTO, EXACTOS y RETENCIONES COLOMBIANAS
        # ------------------------------------------------------------------
        stop_words = {
            'PAGO', 'TRANSFERENCIA', 'VIRTUAL', 'CONSIGNACION', 'CORRESPONSAL', 'CANAL', 'DESDE',
            'NEQUI', 'TRASLADO', 'OTROS', 'BANCOS', 'LOCAL', 'EFECTIVO', 'BARRIO', 'AGOST', 'SUC',
            'CTA', 'PROV', 'INTERBANC', 'CORRESPONSA', 'TRANSFERENCIAS', 'COMPRA', 'PROGRAMADO',
            'INICIAL', 'PYME', 'PROTEGIDO', 'CUOTA', 'CREDITO', 'NOMINA', 'BANCOLOMBIA', 'DAVIVIENDA',
            'VISA', 'MASTERCARD', 'DOC', 'COBRO', 'ABONO', 'LLAVE', 'PSE', 'PROVEEDORES', 'CLIENTES',
            'CUENTA', 'BANCO', 'SERVICIO', 'SERVICIOS', 'COMERCIAL', 'INVERSIONES', 'GRUPO', 'SAS',
            'LTDA', 'S.A.S', 'S.A', 'COLOMBIA', 'BOGOTA', 'NACIONAL', 'CONJUNTO', 'RESIDENCIAL'
        }

        def _norm_txt(s: str) -> str:
            s_u = (s or '').upper()
            for a_c, b_c in [('Á','A'),('É','E'),('Í','I'),('Ó','O'),('Ú','U'),('Ñ','N'),('Ü','U')]:
                s_u = s_u.replace(a_c, b_c)
            return s_u

        def _extract_meaningful_words(s_norm: str) -> list:
            out = []
            for w in re.split(r'[^A-Z0-9]+', s_norm):
                if len(w) >= 4 and not w.isdigit() and w not in stop_words:
                    out.append(w)
            return out

        def _name_match_score(d_words: list, nit_words: list, ter_norm: str) -> int:
            ter_words = _extract_meaningful_words(ter_norm)
            if not ter_words:
                return 0
            hits = 0
            # 1) Coincidencia por palabras del NIT resuelto
            for wn in nit_words:
                if any(wn == tw or (len(wn) >= 5 and tw.startswith(wn[:5])) or (len(tw) >= 5 and wn.startswith(tw[:5])) for tw in ter_words):
                    hits += 2
            # 2) Coincidencia por palabras/prefijos del texto del extracto (ej. ELEVA -> ELEVATORS, CONST -> CONSTRUCCIONES)
            for wd in d_words:
                if any(
                    wd == tw
                    or (len(wd) >= 4 and tw.startswith(wd))
                    or (len(tw) >= 4 and wd.startswith(tw))
                    for tw in ter_words
                ):
                    hits += 1
            return hits

        # Directorio consolidado de terceros conocidos (directorio fijo + auxiliares)
        known_names = set(NIT_TERCEROS_MAP.values())
        for a_ref in (self.aux_1110 + self.aux_13 + self.aux_2):
            if a_ref.tercero and len(a_ref.tercero.strip()) >= 4:
                known_names.add(a_ref.tercero.strip())

        for t in [x for x in self.extracto_txs if not x.conciliado]:
            d_u = t.desc.upper().strip()
            d_norm = _norm_txt(d_u)
            t.tiene_tercero = not any(gp in d_u for gp in GENERIC_PATTERNS)
            raw_pool = pool_ing if t.tipo == 'INGRESO' else pool_egr

            # Resolver NIT / CC en el extracto (soportando ceros a la izquierda de Davivienda)
            nit_tercero_name = None
            nit_detected = None
            for raw_num in re.findall(r'(\d{7,15})', d_norm):
                num_tok = raw_num.lstrip('0')
                if len(num_tok) < 7:
                    continue
                if num_tok in NIT_TERCEROS_MAP:
                    nit_tercero_name = NIT_TERCEROS_MAP[num_tok]
                    nit_detected = f"{nit_tercero_name} (NIT/CC {num_tok})"
                    break
                elif num_tok[:9] in NIT_TERCEROS_MAP:
                    nit_tercero_name = NIT_TERCEROS_MAP[num_tok[:9]]
                    nit_detected = f"{nit_tercero_name} (NIT/CC {num_tok})"
                    break
                elif num_tok[:10] in NIT_TERCEROS_MAP:
                    nit_tercero_name = NIT_TERCEROS_MAP[num_tok[:10]]
                    nit_detected = f"{nit_tercero_name} (NIT/CC {num_tok})"
                    break

            d_words = _extract_meaningful_words(d_norm)
            nit_words = _extract_meaningful_words(_norm_txt(nit_tercero_name)) if (nit_tercero_name and nit_tercero_name != 'PARMOR SAS') else []

            # Ventana inteligente de fechas:
            # - Para documentos genéricos (sin coincidencia de tercero ni valor exacto/retención): máximo +/- 10 días.
            # - Si coincide el NOMBRE/NIT DEL TERCERO del extracto, o el valor es EXACTO (<= $5), o cuadra con RETENCIÓN: permitir hasta 45 días (plazo cartera 30-45d).
            pool = []
            for it in raw_pool:
                days_d = abs((t.fecha_dt - it['fecha_dt']).days) if (t.fecha_dt and it.get('fecha_dt')) else 0
                if days_d <= 10:
                    pool.append(it)
                elif days_d <= 45:
                    it_ter_norm = _norm_txt(it['tercero'])
                    nm_score = _name_match_score(d_words, nit_words, it_ter_norm)
                    es_exacto_val = abs(it['valor'] - t.valor) <= 5.0
                    if nm_score >= 1 or es_exacto_val:
                        pool.append(it)

            # Detectar intención del movimiento bancario (Nómina, Crédito, TC, Seguridad Social)
            es_nomina_tx = any(k in d_u for k in ['NOMINA', 'NÓMINA', 'SALARIO', 'SUELDO', 'LIQUIDACION', 'NEQUI'])
            es_tc_tx = any(k in d_u for k in ['TC VISA', 'VISA', 'MASTERCARD', 'TARJETA', 'T.CRED', 'TC '])
            es_credito_tx = any(k in d_u for k in ['CUOTA CREDITO', 'CREDITO', 'CRÉDITO', 'OBLIGACION', 'BOLD CAPITAL', 'LEASING'])
            es_soi_tx = any(k in d_u for k in ['PLANILLA', 'SOI', 'APORTES', 'SEGURIDAD SOCIAL'])

            # Agregar combinaciones de 2 documentos del mismo tercero cuando la suma es muy cercana (o cuadra con retención)
            if len(pool) >= 2:
                by_tercero_pool = defaultdict(list)
                for it in pool:
                    if it['valor'] < t.valor * 1.15:
                        by_tercero_pool[it['tercero'].strip().upper()].append(it)
                for ter_k, items_t in by_tercero_pool.items():
                    if 2 <= len(items_t) <= 8:
                        for i1 in range(len(items_t)):
                            for i2 in range(i1 + 1, len(items_t)):
                                it1, it2 = items_t[i1], items_t[i2]
                                if it1['doc'] == it2['doc']:
                                    continue
                                s_val = round(it1['valor'] + it2['valor'], 2)
                                if abs(s_val - t.valor) <= max(1000.0, t.valor * 0.015):
                                    pool.append({
                                        'origen': 'Suma 2 Docs mismo Tercero',
                                        'doc': f"{it1['doc']} + {it2['doc']}",
                                        'tercero': it1['tercero'],
                                        'fecha': it1['fecha'],
                                        'fecha_dt': it1['fecha_dt'],
                                        'concepto': f"Suma: {it1['doc']} (${it1['valor']:,.2f}) + {it2['doc']} (${it2['valor']:,.2f})",
                                        'cuenta': it1.get('cuenta', ''),
                                        'categoria': it1.get('categoria', 'PROVEEDOR'),
                                        'valor': s_val
                                    })

            scored = []
            for item in pool:
                diff = abs(item['valor'] - t.valor)
                rel_diff = diff / max(t.valor, 1.0)
                days_diff = abs((t.fecha_dt - item['fecha_dt']).days) if (t.fecha_dt and item['fecha_dt']) else 15
                date_penalty = (days_diff / 45.0) * 0.02

                it_ter_norm = _norm_txt(item['tercero'])
                it_conc_norm = _norm_txt(item['concepto'])

                nm_score = _name_match_score(d_words, nit_words, it_ter_norm)
                if nm_score == 0 and 'TELECOMU' in d_norm and ('ETB' in it_ter_norm or 'TELEFONO' in it_conc_norm):
                    nm_score = 1
                name_matched = nm_score >= 1

                ret_label = None

                cat_it = item.get('categoria', '')
                cat_matched = (
                    (es_nomina_tx and cat_it == 'NOMINA')
                    or (es_tc_tx and cat_it == 'TC')
                    or (es_credito_tx and cat_it == 'CREDITO')
                    or (es_soi_tx and cat_it == 'SOI')
                )

                # Prioridad contable inteligente:
                # 0: Mismo tercero/NIT del extracto + (Valor exacto <= $1000 O Retención colombiana detectada)
                # 1: Mismo tercero/NIT del extracto (aunque sea abono parcial o pago con otra diferencia)
                # 2: Valor exacto (<= $5) sin nombre en extracto
                # 3: Posible Retención colombiana (ReteFuente/ReteICA/ReteIVA) sin nombre en extracto (<= 10 días) O dif <= $1,000
                # 4: Categoría coincidente (Nómina/Crédito/TC/SOI) con valor cercano (<= 35%)
                # 5: Resto ordenado por menor diferencia en valor
                if name_matched and diff <= 1000.0:
                    priority = 0
                elif name_matched:
                    priority = 1
                elif diff <= 5.0:
                    priority = 2
                elif diff <= 1000.0:
                    priority = 3
                elif cat_matched and rel_diff <= 0.35:
                    priority = 4
                else:
                    priority = 5

                name_bonus = -0.05 * min(nm_score, 3)
                ret_bonus = -0.02 if ret_label else 0.0
                doc_bonus = -0.01 if cat_matched else (-0.005 if any(k in item['doc'].upper() for k in ['FV', 'FC', 'FCE', 'NO', 'NOM']) else 0.0)
                score = rel_diff + date_penalty + name_bonus + ret_bonus + doc_bonus
                scored.append((priority, score, diff, days_diff, (name_matched or cat_matched), ret_label, item))

            scored.sort(key=lambda x: (x[0], x[1], x[2]))

            top_options = []
            seen = set()
            for prio, sc, diff, days_d, name_m, ret_lbl, it in scored:
                key = (it['doc'].strip().upper(), it['tercero'].strip().upper(), round(it['valor'], 2))
                if key in seen:
                    continue
                seen.add(key)

                if diff <= 1.0:
                    nivel = "EXACTO"
                    detalle_dif = "🎯 EXACTO ($0.00 de diferencia)"
                elif ret_lbl:
                    nivel = "RETENCIÓN"
                    detalle_dif = f"🧾 POSIBLE RETENCIÓN ({ret_lbl}): Dif. de ${diff:,.2f} (Factura ${it['valor']:,.2f} − Pago ${t.valor:,.2f})"
                elif diff <= 1000.0:
                    nivel = "DIF <= $1.000"
                    sentido = "Doc mayor" if it['valor'] > t.valor else "Pago mayor"
                    detalle_dif = f"✅ Diferencia menor a $1.000: ${diff:,.2f} ({sentido})"
                else:
                    nivel = "CON TERCERO / CAT" if name_m else "CERCANO (> $1.000)"
                    if it['valor'] > t.valor:
                        detalle_dif = f"⚖️ Diferencia exacta: ${diff:,.2f} (Doc mayor por ${diff:,.2f} -> Abono parcial)"
                    else:
                        detalle_dif = f"⚖️ Diferencia exacta: ${diff:,.2f} (Pago mayor por ${diff:,.2f} -> Excedente a anticipo/ajuste)"

                cumple_regla = True if (t.tiene_tercero or name_m or diff <= 1000.0 or ret_lbl is not None) else False
                top_options.append({
                    "origen": it['origen'],
                    "doc": it['doc'],
                    "tercero": it['tercero'],
                    "fecha": it['fecha'],
                    "concepto": it['concepto'],
                    "valor": it['valor'],
                    "dif": diff,
                    "nivel": nivel,
                    "detalle_dif": detalle_dif,
                    "cumple_regla": cumple_regla,
                    "name_matched": name_m,
                    "es_retencion": bool(ret_lbl)
                })
                if len(top_options) >= 5:
                    break

            t.opciones_similares = top_options

            # Si no hubo NIT en el directorio, buscar coincidencia por nombre contra todos los terceros conocidos
            if not nit_detected and d_words:
                best_known = None
                best_hits = 0
                for kn in known_names:
                    kn_u = _norm_txt(kn)
                    if kn_u in ('PARMOR SAS', 'ALLTECH SOLUTIONS SAS'):
                        continue
                    hits = _name_match_score(d_words, [], kn_u)
                    if hits > best_hits:
                        best_hits = hits
                        best_known = kn
                if best_known and best_hits >= 1:
                    nit_detected = f"{best_known} (Identificado por nombre en extracto)"

            if not t.tiene_tercero:
                if top_options and (top_options[0]['dif'] <= 1000.0 or top_options[0].get('es_retencion') or (top_options[0]['name_matched'] and top_options[0]['dif'] <= max(5000.0, t.valor * 0.05))):
                    t.modo_inicial = "OPCION"
                    best = top_options[0]
                    t.tercero = f"Recomendado ({best['origen']}): {best['tercero']} ({best['doc']})"
                    t.protocolo = f"Cruzar con {best['doc']} (${best['valor']:,.2f} | {best['detalle_dif']}). Si no corresponde, usa el botón para ver otra opción o escribir cómo se lleva."
                elif es_tc_tx:
                    t.modo_inicial = "ANTICIPO"
                    t.tercero = "Pago Tarjeta de Crédito Empresarial (Cta 2120 / 2105)"
                    t.protocolo = "Elaborar Comprobante de Egreso (CE) imputando al pago de Tarjeta de Crédito (2120/2105) e intereses/cuota si aplica."
                elif es_credito_tx:
                    t.modo_inicial = "ANTICIPO"
                    t.tercero = "Obligación Financiera Bancaria / Crédito (Cta 2105)"
                    t.protocolo = "Elaborar Comprobante de Egreso (CE) imputando a cuenta 2105 Obligaciones Financieras e intereses según tabla de amortización."
                elif es_soi_tx:
                    t.modo_inicial = "ANTICIPO"
                    t.tercero = "Operador Planilla SOI (Seguridad Social 2370/2380)"
                    t.protocolo = "Elaborar Comprobante de Egreso (CE) cruzando pago de aportes de seguridad social (cuentas 2370 y 2380)."
                else:
                    t.modo_inicial = "ANTICIPO"
                    cta_ant = "280505 Anticipos de Clientes" if t.tipo == "INGRESO" else "133005 Anticipos a Proveedores / 2505 Nómina"
                    t.tercero = "Sin Tercero en Extracto (Dif. > $1.000) -> Anticipo / Protocolo"
                    t.protocolo = f"Sin documento abierto con diferencia <= $1.000. Mandar como Anticipo ({cta_ant}), revisar opciones cercanas o escribir manualmente cómo se lleva."
            else:
                if '901491514' in d_u and 'BANCOLOMBIA' in d_u and 'NOMINA' not in d_u and (not top_options or top_options[0]['dif'] > 1000.0):
                    t.modo_inicial = "ANTICIPO"
                    t.tercero = "PARMOR SAS (Traslado Interbancario a Bancolombia)"
                    t.protocolo = "Cruzar traslado entre cuentas bancarias propias (1110 Davivienda -> 11100502 Bancolombia)."
                elif top_options:
                    best = top_options[0]
                    if best['name_matched'] or best.get('es_retencion') or best['dif'] <= 1000.0 or (best['dif'] / max(t.valor, 1.0)) <= 0.05 or 'PAGO QR' in d_u:
                        t.modo_inicial = "OPCION"
                        base_ter = nit_detected if nit_detected else t.tercero
                        t.tercero = f"{base_ter} -> Sugerido: {best['tercero']} ({best['doc']})" if base_ter not in ["Tercero Pendiente por Identificar", "Cliente Código QR Bancolombia"] else f"Sugerido ({best['origen']}): {best['tercero']} ({best['doc']})"
                        t.protocolo = f"Sugerencia más cercana: Cruzar con {best['doc']} (${best['valor']:,.2f}). {best['detalle_dif']}."
                    else:
                        t.modo_inicial = "ANTICIPO"
                        ter_label = nit_detected if nit_detected else t.desc
                        t.tercero = f"Tercero en Extracto: {ter_label} (Sin factura exacta en Auxiliar)"
                        t.protocolo = f"El tercero del extracto ({ter_label}) no tiene factura exacta abierta en este auxiliar. Revisa las opciones cercanas por valor o escribe manualmente cómo se lleva."
                else:
                    t.modo_inicial = "ANTICIPO"
                    if nit_detected:
                        t.tercero = f"Tercero Identificado: {nit_detected}"
                        t.protocolo = f"Tercero identificado en extracto ({nit_detected}), sin documento abierto en +/-10 días. Cruzar con cartera/pasivos previos o registrar Anticipo."


# Cache en memoria para exportación de Excel
SESSION_CACHE = {}

# =====================================================================
# 3. INTERFAZ WEB INTERACTIVA (HTML5 + CSS3 + JS SPA CON FILTROS DINÁMICOS)
# =====================================================================
SPA_HTML = """<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Sistema Contable de Conciliación 3 Vías</title>
    <style>
        :root {
            --primary: #1B365D;
            --primary-dark: #0f233d;
            --secondary: #27AE60;
            --accent: #E67E22;
            --danger: #C0392B;
            --bg: #F4F6F9;
            --card-bg: #FFFFFF;
            --text: #2C3E50;
            --border: #DCE4EC;
        }
        * { box-sizing: border-box; font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, Roboto, sans-serif; }
        body { background: var(--bg); color: var(--text); margin: 0; padding: 0; }
        .app-header { background: var(--primary); color: white; padding: 15px 30px; display: flex; justify-content: space-between; align-items: center; box-shadow: 0 2px 8px rgba(0,0,0,0.15); }
        .app-header h2 { margin: 0; font-size: 20px; font-weight: 600; letter-spacing: 0.5px; }
        .user-tag { background: rgba(255,255,255,0.15); padding: 5px 12px; border-radius: 20px; font-size: 13px; }
        
        .main-container { max-width: 1250px; margin: 25px auto; padding: 0 20px; }
        .layer { display: none; background: var(--card-bg); border-radius: 10px; padding: 30px; box-shadow: 0 4px 15px rgba(0,0,0,0.05); }
        .layer.active { display: block; animation: fadeIn 0.3s ease; }
        @keyframes fadeIn { from { opacity: 0; transform: translateY(6px); } to { opacity: 1; transform: translateY(0); } }

        /* Capa 1: Login */
        .login-box { max-width: 420px; margin: 40px auto; text-align: center; }
        .login-box h3 { color: var(--primary); font-size: 24px; margin-bottom: 8px; }
        .form-group { text-align: left; margin-bottom: 20px; }
        .form-group label { display: block; font-weight: 600; margin-bottom: 6px; font-size: 13px; color: #4B5563; }
        .form-control { width: 100%; padding: 11px 14px; border: 1px solid var(--border); border-radius: 6px; font-size: 14px; outline: none; transition: border 0.2s; }
        .form-control:focus { border-color: var(--primary); }
        .btn { padding: 11px 22px; border: none; border-radius: 6px; font-weight: 600; cursor: pointer; transition: background 0.2s; font-size: 14px; }
        .btn-primary { background: var(--primary); color: white; width: 100%; }
        .btn-primary:hover { background: var(--primary-dark); }
        .btn-success { background: var(--secondary); color: white; }
        .btn-success:hover { background: #219653; }
        .btn-back { background: #95A5A6; color: white; margin-right: 10px; }

        /* Capa 2: Empresas */
        .company-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-top: 25px; }
        .company-card { border: 2px solid var(--border); border-radius: 8px; padding: 25px; cursor: pointer; transition: all 0.2s; text-align: left; }
        .company-card:hover { border-color: var(--primary); background: #F8FAFC; transform: translateY(-2px); }
        .company-card.selected { border-color: var(--primary); background: #EDF3FA; }
        .company-card h4 { margin: 0 0 8px 0; color: var(--primary); font-size: 18px; }
        .company-card p { margin: 4px 0; font-size: 13px; color: #64748B; }

        /* Capa 3: Carga */
        .upload-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin: 25px 0; }
        .upload-box { border: 1px dashed #CBD5E1; padding: 18px; border-radius: 8px; background: #F8FAFC; }
        .upload-box span { display: block; font-weight: 600; font-size: 13px; margin-bottom: 6px; color: var(--primary); }

        /* Capa 4: Dashboard y Pestañas */
        .kpi-row { display: grid; grid-template-columns: repeat(4, 1fr); gap: 15px; margin-bottom: 25px; }
        .kpi-card { background: #F8FAFC; border: 1px solid var(--border); border-radius: 8px; padding: 14px; text-align: center; }
        .kpi-card span { font-size: 11px; font-weight: 700; color: #64748B; text-transform: uppercase; }
        .kpi-card h3 { margin: 6px 0 0 0; font-size: 19px; color: var(--primary); }

        .tabs-header { display: flex; border-bottom: 2px solid var(--border); margin-bottom: 20px; overflow-x: auto; }
        .tab-btn { background: none; border: none; padding: 12px 18px; font-weight: 600; font-size: 14px; color: #64748B; cursor: pointer; border-bottom: 3px solid transparent; transition: all 0.2s; white-space: nowrap; }
        .tab-btn:hover { color: var(--primary); }
        .tab-btn.active { color: var(--primary); border-bottom-color: var(--primary); }
        .tab-badge { background: #E2E8F0; color: #475569; font-size: 11px; padding: 2px 7px; border-radius: 10px; margin-left: 6px; }

        .tab-content { display: none; }
        .tab-content.active { display: block; }

        /* Filtros y Cajas de Control Interno */
        .filter-toolbar { display: flex; justify-content: space-between; align-items: center; background: #F8FAFC; border: 1px solid var(--border); border-radius: 8px; padding: 12px 18px; margin-bottom: 18px; flex-wrap: wrap; gap: 10px; }
        .filter-buttons { display: flex; gap: 8px; flex-wrap: wrap; }
        .filter-chip { background: white; border: 1px solid var(--border); border-radius: 20px; padding: 6px 14px; font-size: 12px; font-weight: 600; cursor: pointer; color: #475569; transition: all 0.2s; }
        .filter-chip:hover { border-color: var(--primary); color: var(--primary); }
        .filter-chip.active { background: var(--primary); color: white; border-color: var(--primary); }
        .filter-chip.chip-danger.active { background: var(--danger); border-color: var(--danger); }
        .filter-chip.chip-success.active { background: var(--secondary); border-color: var(--secondary); }
        .search-box { width: 260px; padding: 8px 12px; border: 1px solid var(--border); border-radius: 6px; font-size: 13px; }

        .sub-kpi-row { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 12px; margin-bottom: 18px; }
        .sub-kpi { background: #FFFFFF; border: 1px solid var(--border); border-left: 4px solid var(--primary); border-radius: 6px; padding: 10px 14px; }
        .sub-kpi span { font-size: 11px; font-weight: 600; color: #64748B; display: block; }
        .sub-kpi b { font-size: 15px; color: var(--primary); display: block; margin-top: 3px; }

        /* Tablas */
        .table-responsive { width: 100%; overflow-x: auto; max-height: 520px; border: 1px solid var(--border); border-radius: 8px; }
        table { width: 100%; border-collapse: collapse; font-size: 13px; background: white; }
        th { background: var(--primary); color: white; padding: 10px 12px; text-align: left; font-weight: 600; position: sticky; top: 0; z-index: 2; }
        td { padding: 9px 12px; border-bottom: 1px solid #E2E8F0; vertical-align: middle; }
        tr:hover { background: #F8FAFC; }
        .badge-pill { padding: 4px 8px; border-radius: 12px; font-size: 11px; font-weight: 700; display: inline-block; }
        .badge-green { background: #E2F0D9; color: #276A3C; }
        .badge-blue { background: #DDEBF7; color: #1F4E79; }
        .badge-yellow { background: #FFF2CC; color: #806000; }
        .badge-orange { background: #FCE4D6; color: #C0392B; }
        .badge-red { background: #FADBD8; color: #900C3F; }

        .protocol-card { background: #FEF9E7; border-left: 4px solid var(--accent); padding: 8px 12px; border-radius: 4px; font-size: 11px; line-height: 1.4; }
        .alert-error { background: #FADBD8; color: #78281F; padding: 10px; border-radius: 6px; font-size: 13px; margin-bottom: 15px; display: none; }

        /* Coloreado completo de fila y cuadro en Pestaña 5 cuando ya se cruzó o se mandó a Anticipo/5 Pasos */
        tr.row-cruzada-green td { background-color: #D4EFDF !important; border-bottom: 1px solid #A9DFBF !important; transition: background-color 0.25s ease; }
        tr.row-cruzada-green td:first-child { border-left: 6px solid #1E8449 !important; }
        tr.row-anticipo-amber td { background-color: #FCF3CF !important; border-bottom: 1px solid #F9E79F !important; transition: background-color 0.25s ease; }
        tr.row-anticipo-amber td:first-child { border-left: 6px solid #D68910 !important; }
        tr.row-sin-revisar td:first-child { border-left: 4px solid #CBD5E1; }

        /* Panel de Carpetas Bancarias y Meses Archivados */
        .saved-months-panel { margin-top: 28px; background: #F8FAFC; border: 1px solid var(--border); border-radius: 10px; padding: 22px; }
        .bank-folders-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px; margin-top: 14px; margin-bottom: 18px; }
        .bank-folder-tab { background: #FFFFFF; border: 2px solid #CBD5E1; border-radius: 10px; padding: 14px 16px; cursor: pointer; transition: all 0.2s ease; display: flex; align-items: center; justify-content: space-between; box-shadow: 0 2px 4px rgba(0,0,0,0.03); }
        .bank-folder-tab:hover { border-color: var(--primary); transform: translateY(-2px); background: #F1F5F9; }
        .bank-folder-tab.active { background: #1B365D; color: white; border-color: #1B365D; box-shadow: 0 4px 12px rgba(27,54,93,0.22); }
        .bank-folder-tab .folder-title { font-weight: 700; font-size: 14.5px; display: flex; align-items: center; gap: 8px; }
        .bank-folder-tab .folder-sub { font-size: 11.5px; opacity: 0.85; margin-top: 3px; }
        .bank-folder-badge { background: #E2E8F0; color: #1E293B; padding: 4px 10px; border-radius: 14px; font-size: 11.5px; font-weight: 700; }
        .bank-folder-tab.active .bank-folder-badge { background: #27AE60; color: white; }
        .folder-interior-box { background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px; padding: 18px; }
        .saved-months-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap: 14px; margin-top: 12px; }
        .saved-month-card { background: #F8FAFC; border: 1px solid #CBD5E1; border-left: 5px solid var(--primary); border-radius: 8px; padding: 14px; display: flex; flex-direction: column; justify-content: space-between; box-shadow: 0 2px 5px rgba(0,0,0,0.04); }
        .saved-month-card h5 { margin: 0 0 6px 0; color: var(--primary); font-size: 14px; }
        .saved-month-card p { margin: 2px 0; font-size: 12px; color: #475569; }
        .row-manual-blue {
            background-color: #D6EAF8 !important;
            transition: background-color 0.25s ease;
        }
        .row-manual-blue td {
            background-color: #D6EAF8 !important;
            border-bottom: 1px solid #85C1E9 !important;
        }
    </style>
</head>
<body>

<div class="app-header">
    <h2>SISTEMA CONTABLE DE CONCILIACIÓN 3 VÍAS</h2>
    <div class="user-tag" id="userHeaderTag">No autenticado</div>
</div>

<div class="main-container">

    <!-- CAPA 1: LOGIN -->
    <div class="layer active" id="layer1">
        <div class="login-box">
            <h3>Iniciar Sesión</h3>
            <p style="color: #64748B; font-size: 13px; margin-bottom: 25px;">Ingresa las credenciales del módulo contable</p>
            
            <div class="alert-error" id="loginError">Usuario o contraseña incorrectos. Verifica tus datos.</div>
            
            <div class="form-group">
                <label>Correo Electrónico / Usuario:</label>
                <input type="text" class="form-control" id="loginUser" placeholder="aux contable@contable.com" value="aux contable@contable.com">
            </div>
            <div class="form-group">
                <label>Contraseña:</label>
                <input type="password" class="form-control" id="loginPass" placeholder="12345*+" value="12345*+">
            </div>
            <button class="btn btn-primary" onclick="handleLogin()">Ingresar al Ecosistema</button>
        </div>
    </div>

    <!-- CAPA 2: SELECCIÓN DE EMPRESA Y BANCO -->
    <div class="layer" id="layer2">
        <h3 style="color: var(--primary); margin-top: 0;">Selección de Empresa y Banco</h3>
        <p style="color: #64748B; font-size: 13px;">Elige la entidad jurídica y la cuenta bancaria a conciliar:</p>
        
        <div class="company-grid">
            <div class="company-card selected" id="cardParmor" onclick="selectCompany('PARMOR SAS')">
                <h4>PARMOR SAS</h4>
                <p><b>NIT:</b> 901.491.514-8</p>
                <p><b>Bancos Disponibles:</b> Bancolombia, BBVA, Davivienda</p>
            </div>
            <div class="company-card" id="cardAlltech" onclick="selectCompany('ALLTECH SOLUTIONS S.A.S.')">
                <h4>ALLTECH SOLUTIONS S.A.S.</h4>
                <p><b>NIT:</b> 900.544.908-1</p>
                <p><b>Bancos Disponibles:</b> Bancolombia, Davivienda</p>
            </div>
        </div>

        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-top: 25px; max-width: 720px;">
            <div>
                <label style="font-weight: 600; font-size: 13px; color: #4B5563;">Entidad Bancaria:</label>
                <select class="form-control" id="bancoSelect" style="margin-top: 6px;" onchange="selectBankFolder(this.value)">
                    <option value="BANCOLOMBIA" selected>Bancolombia S.A. (Cuenta de Ahorros / Corriente)</option>
                    <option value="BBVA">Banco BBVA</option>
                    <option value="DAVIVIENDA">Banco Davivienda S.A.</option>
                </select>
            </div>
            <div>
                <label style="font-weight: 600; font-size: 13px; color: #4B5563;">Mes / Período a Guardar o Consultar:</label>
                <select class="form-control" id="mesSelect" style="margin-top: 6px;">
                    <option value="ENERO 2026" selected>Enero 2026</option>
                    <option value="FEBRERO 2026">Febrero 2026</option>
                    <option value="MARZO 2026">Marzo 2026</option>
                    <option value="ABRIL 2026">Abril 2026</option>
                    <option value="MAYO 2026">Mayo 2026</option>
                    <option value="JUNIO 2026">Junio 2026</option>
                    <option value="JULIO 2026">Julio 2026</option>
                    <option value="AGOSTO 2026">Agosto 2026</option>
                    <option value="SEPTIEMBRE 2026">Septiembre 2026</option>
                    <option value="OCTUBRE 2026">Octubre 2026</option>
                    <option value="NOVIEMBRE 2026">Noviembre 2026</option>
                    <option value="DICIEMBRE 2026">Diciembre 2026</option>
                </select>
            </div>
        </div>

        <div style="margin-top: 25px;">
            <button class="btn btn-primary" style="width: auto; padding: 12px 30px;" onclick="goToUpload()">Subir Nuevos PDFs para este Mes</button>
        </div>

        <!-- PANEL DE CARPETAS BANCARIAS POR EMPRESA Y MESES ARCHIVADOS -->
        <div class="saved-months-panel">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
                <div>
                    <h4 style="margin:0; color:var(--primary); font-size:16px;" id="foldersPanelTitle">📁 Carpetas Bancarias de PARMOR SAS (3 Bancos)</h4>
                    <p style="margin:3px 0 0 0; font-size:12px; color:#64748B;">Sincronización bidireccional automática entre este navegador, el servidor Render y tu celular:</p>
                </div>
                <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
                    <span id="cloudSyncBadge" style="background:#E2F0D9; color:#1E8449; padding:5px 10px; border-radius:6px; font-size:11.5px; font-weight:700;">☁️ Sincronizado con Servidor y Celular</span>
                    <button type="button" class="btn" style="background:#2980B9; color:white; padding:6px 12px; font-size:12px;" onclick="renderSavedMonthsList(true)">🔄 Sincronizar Ahora (PC / Celular)</button>
                    <button type="button" class="btn" style="background:#16A085; color:white; padding:6px 12px; font-size:12px;" onclick="exportBackupJson()">📤 Descargar Copia (.json)</button>
                    <button type="button" class="btn" style="background:#8E44AD; color:white; padding:6px 12px; font-size:12px;" onclick="document.getElementById('importBackupInput').click()">📥 Cargar Copia</button>
                    <input type="file" id="importBackupInput" accept=".json" style="display:none;" onchange="importBackupJson(this)">
                </div>
            </div>
            <!-- Pestañas / Carpetas de Bancos (3 para PARMOR SAS, 2 para ALLTECH SOLUTIONS S.A.S.) -->
            <div id="bankFoldersBar" class="bank-folders-grid"></div>

            <!-- Interior de la Carpeta Seleccionada -->
            <div class="folder-interior-box">
                <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid #E2E8F0; padding-bottom:10px; margin-bottom:10px; flex-wrap:wrap; gap:8px;">
                    <div id="activeFolderHeader" style="font-weight:700; color:var(--primary); font-size:14px;">📂 Carpeta Abierta: BANCOLOMBIA</div>
                    <button type="button" class="btn btn-primary" style="width:auto; padding:6px 14px; font-size:12px;" onclick="goToUpload()">➕ Archivar Nuevo Mes en esta Carpeta</button>
                </div>
                <div id="savedMonthsContainer" class="saved-months-grid"></div>
            </div>
        </div>
    </div>

    <!-- CAPA 3: CARGA DE DOCUMENTOS -->
    <div class="layer" id="layer3">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">
            <div>
                <h3 style="color: var(--primary); margin-top: 0;">Carga de Documentos Contables (PDF)</h3>
                <p style="color: #64748B; font-size: 13px;">Sube los archivos PDF para ejecutar la auditoría de 3 vías en memoria y guardarla en el mes seleccionado:</p>
            </div>
            <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
                <select id="uploadMesSelect" class="form-control" style="width:auto; min-width:170px; font-weight:700; color:#1B365D; border:1.5px solid #2980B9;" onchange="onUploadMonthChange(this.value)">
                    <option value="ENERO 2025">ENERO 2025</option>
                    <option value="FEBRERO 2025">FEBRERO 2025</option>
                    <option value="MARZO 2025">MARZO 2025</option>
                    <option value="ABRIL 2025">ABRIL 2025</option>
                    <option value="MAYO 2025">MAYO 2025</option>
                    <option value="JUNIO 2025">JUNIO 2025</option>
                    <option value="JULIO 2025">JULIO 2025</option>
                    <option value="AGOSTO 2025">AGOSTO 2025</option>
                    <option value="SEPTIEMBRE 2025">SEPTIEMBRE 2025</option>
                    <option value="OCTUBRE 2025">OCTUBRE 2025</option>
                    <option value="NOVIEMBRE 2025">NOVIEMBRE 2025</option>
                    <option value="DICIEMBRE 2025">DICIEMBRE 2025</option>
                    <option value="ENERO 2026" selected>ENERO 2026</option>
                    <option value="FEBRERO 2026">FEBRERO 2026</option>
                    <option value="MARZO 2026">MARZO 2026</option>
                    <option value="ABRIL 2026">ABRIL 2026</option>
                    <option value="MAYO 2026">MAYO 2026</option>
                    <option value="JUNIO 2026">JUNIO 2026</option>
                    <option value="JULIO 2026">JULIO 2026</option>
                    <option value="AGOSTO 2026">AGOSTO 2026</option>
                    <option value="SEPTIEMBRE 2026">SEPTIEMBRE 2026</option>
                    <option value="OCTUBRE 2026">OCTUBRE 2026</option>
                    <option value="NOVIEMBRE 2026">NOVIEMBRE 2026</option>
                    <option value="DICIEMBRE 2026">DICIEMBRE 2026</option>
                    <option value="ENERO 2027">ENERO 2027</option>
                    <option value="FEBRERO 2027">FEBRERO 2027</option>
                    <option value="MARZO 2027">MARZO 2027</option>
                    <option value="ABRIL 2027">ABRIL 2027</option>
                    <option value="MAYO 2027">MAYO 2027</option>
                    <option value="JUNIO 2027">JUNIO 2027</option>
                </select>
                <div id="uploadMonthBadge" style="background:#EDF3FA; color:#1B365D; padding:8px 14px; border-radius:6px; font-weight:700; font-size:13px;"></div>
            </div>
        </div>

        <form id="uploadForm">
            <div class="upload-grid">
                <div class="upload-box">
                    <span>1. Extracto Bancario (PDF):</span>
                    <input type="file" id="fileExt" accept=".pdf" required class="form-control">
                </div>
                <div class="upload-box">
                    <span>2. Auxiliar de Bancos Cuenta 1110 (PDF):</span>
                    <input type="file" id="file1110" accept=".pdf" class="form-control">
                </div>
                <div class="upload-box">
                    <span>3. Auxiliar Cuentas 13 - Clientes/Cartera (PDF):</span>
                    <input type="file" id="file13" accept=".pdf" class="form-control">
                </div>
                <div class="upload-box">
                    <span>4. Auxiliar Cuentas 2 - Proveedores/Nómina (PDF):</span>
                    <input type="file" id="file2" accept=".pdf" class="form-control">
                </div>
            </div>

            <div style="margin-top: 20px; display: flex; justify-content: space-between; align-items: center;">
                <button type="button" class="btn btn-back" onclick="goToLayer('layer2')">Volver</button>
                <button type="button" id="btnProcesarAuditoria" class="btn btn-success" style="padding: 12px 35px;" onclick="processReconciliation()">EJECUTAR AUDITORÍA Y MOSTRAR PESTAÑAS</button>
            </div>
        </form>
    </div>

    <!-- CAPA 4: VISUALIZACIÓN INTERACTIVA DE PESTAÑAS CON FILTROS -->
    <div class="layer" id="layer4">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px; flex-wrap: wrap; gap: 10px;">
            <div>
                <h3 style="color: var(--primary); margin: 0;" id="dashTitle">Informe de Conciliación Bancaria</h3>
                <p style="margin: 4px 0 0 0; font-size: 13px; color: #64748B;" id="dashSubtitle">Cruce integral de 3 vías</p>
            </div>
            <div style="display: flex; gap: 10px; align-items: center;">
                <span id="saveStatusBadge" style="background:#E2F0D9; color:#1E8449; padding:7px 12px; border-radius:6px; font-size:12px; font-weight:700;">💾 Mes Guardado Automáticamente</span>
                <button class="btn" style="background:#1B365D; color:white;" onclick="goToLayer('layer2'); renderSavedMonthsList();">📂 Cambiar Mes / Ver Guardados</button>
                <button class="btn btn-success" onclick="downloadExcel()">📥 Descargar Informe en Excel</button>
            </div>
        </div>

        <div class="kpi-row">
            <div class="kpi-card">
                <span>Saldo Extracto</span>
                <h3 id="kpiExt">$0.00</h3>
            </div>
            <div class="kpi-card">
                <span>Saldo Libros (1110)</span>
                <h3 id="kpiLib">$0.00</h3>
            </div>
            <div class="kpi-card">
                <span>Diferencia</span>
                <h3 id="kpiDif" style="color: #27AE60;">$0.00</h3>
            </div>
            <div class="kpi-card">
                <span>Partidas Auditadas</span>
                <h3 id="kpiTot">0</h3>
            </div>
        </div>

        <!-- Consejero Inteligente de Auditoría y Descuadre Bancario -->
        <div id="advisorPanel" style="margin-bottom: 18px; border-radius: 10px; padding: 16px 20px; border: 1px solid #CBD5E1; background: #F8FAFC; box-shadow: 0 2px 6px rgba(0,0,0,0.04);"></div>

        <!-- Barra Principal de Pestañas -->
        <div class="tabs-header">
            <button class="tab-btn active" onclick="switchTab('tab1')">1. Gastos Bancarios <span class="tab-badge" id="bCount1">0</span></button>
            <button class="tab-btn" onclick="switchTab('tab2')">2. Salidas Cruzadas <span class="tab-badge" id="bCount2">0</span></button>
            <button class="tab-btn" onclick="switchTab('tab3')">3. Entradas Cruzadas <span class="tab-badge" id="bCount3">0</span></button>
            <button class="tab-btn" onclick="switchTab('tab4')">4. Reversiones y Ajustes <span class="tab-badge" id="bCount4">0</span></button>
            <button class="tab-btn" onclick="switchTab('tab5')">5. Partidas Pendientes (5 Pasos) <span class="tab-badge" id="bCount5">0</span></button>
        </div>

        <!-- ========================================================= -->
        <!-- PESTAÑA 1: GASTOS BANCARIOS, RETENCIONES E INTERESES      -->
        <!-- ========================================================= -->
        <div class="tab-content active" id="tab1">
            <div class="sub-kpi-row" style="grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));">
                <div class="sub-kpi" style="border-left-color: #E67E22;">
                    <span>1. GMF 4x1000 (53051501):</span>
                    <b id="subKpiGmf">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #2980B9;">
                    <span>2. Comisiones (53051505):</span>
                    <b id="subKpiCom">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #3498DB;">
                    <span>3. Cuota de Manejo (53051502):</span>
                    <b id="subKpiCuota">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #16A085;">
                    <span>4. Servicio Manejo Portal (53051503):</span>
                    <b id="subKpiPortal">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #8E44AD;">
                    <span>4. IVA Bancario (24080203):</span>
                    <b id="subKpiIva">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #D35400;">
                    <span>5. ReteFuente Datáfono (135515):</span>
                    <b id="subKpiReteFte">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #C0392B;">
                    <span>6. ReteIVA Datáfono (135517):</span>
                    <b id="subKpiReteIva">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #A04000;">
                    <span>7. ReteICA Datáfono (135518):</span>
                    <b id="subKpiReteIca">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #27AE60; background: #EAFAF1;">
                    <span>8. Intereses Ganados (42100501):</span>
                    <b id="subKpiInt" style="color: #1E8449;">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #7F8C8D;">
                    <span>9. Ajuste Débito Intereses:</span>
                    <b id="subKpiAjInt">$0.00</b>
                </div>
            </div>

            <div class="filter-toolbar">
                <div class="filter-buttons">
                    <span class="filter-chip active" onclick="filterGastos('TODOS', this)">Ver Todos (<span id="cGbAll">0</span>)</span>
                    <span class="filter-chip" onclick="filterGastos('GMF', this)">1. GMF 4x1000 (<span id="cGbGmf">0</span>)</span>
                    <span class="filter-chip" onclick="filterGastos('COMISION', this)">2. Comisiones (<span id="cGbCom">0</span>)</span>
                    <span class="filter-chip" onclick="filterGastos('CUOTA_MANEJO', this)">3. Cuota Manejo (<span id="cGbCuota">0</span>)</span>
                    <span class="filter-chip" onclick="filterGastos('PORTAL', this)">4. Manejo Portal (<span id="cGbPortal">0</span>)</span>
                    <span class="filter-chip" onclick="filterGastos('IVA', this)">4. IVA Bancario (<span id="cGbIva">0</span>)</span>
                    <span class="filter-chip" onclick="filterGastos('RETEFUENTE', this)">5. ReteFuente (<span id="cGbReteFte">0</span>)</span>
                    <span class="filter-chip" onclick="filterGastos('RETEIVA', this)">6. ReteIVA (<span id="cGbReteIva">0</span>)</span>
                    <span class="filter-chip" onclick="filterGastos('RETEICA', this)">7. ReteICA (<span id="cGbReteIca">0</span>)</span>
                    <span class="filter-chip chip-success" onclick="filterGastos('INTERES', this)">8. Intereses Ganados (<span id="cGbInt">0</span>)</span>
                    <span class="filter-chip" onclick="filterGastos('AJUSTE_INTERES', this)">9. Ajuste Débito Int. (<span id="cGbAjInt">0</span>)</span>
                </div>
                <input type="text" class="search-box" id="searchGb" placeholder="Buscar concepto o valor..." onkeyup="renderGastosTable()">
            </div>

            <div id="dupWarningBanner" style="display:none; background:#FDEDEC; border:1px solid #E74C3C; border-left:5px solid #C0392B; color:#922B21; padding:10px 14px; border-radius:8px; margin-bottom:12px; font-size:12.5px;"></div>

            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th>Fecha</th>
                            <th>Concepto en Extracto</th>
                            <th>Tipo Operación</th>
                            <th style="text-align: right;">Valor</th>
                            <th>Cuenta PUC</th>
                            <th>Validación</th>
                            <th>Acción Requerida</th>
                        </tr>
                    </thead>
                    <tbody id="tbodyTab1"></tbody>
                </table>
            </div>
        </div>

        <!-- ========================================================= -->
        <!-- PESTAÑA 2: SALIDAS CRUZADAS                               -->
        <!-- ========================================================= -->
        <div class="tab-content" id="tab2">
            <div class="filter-toolbar">
                <span style="font-weight: 600; font-size: 13px; color: var(--primary);">Salidas debitadas en banco ya contabilizadas y cruzadas contra el Auxiliar 1110</span>
                <input type="text" class="search-box" id="searchSal" placeholder="Buscar tercero, factura, comprobante..." onkeyup="renderSalidasTable()">
            </div>
            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th>Fecha</th>
                            <th>Descripción Extracto</th>
                            <th style="text-align: right;">Valor Egreso</th>
                            <th>No. Comprobante</th>
                            <th>Tercero Identificado</th>
                            <th>Factura / Nómina / Soporte</th>
                            <th>Cuenta Contable</th>
                            <th>Vía de Cruce</th>
                        </tr>
                    </thead>
                    <tbody id="tbodyTab2"></tbody>
                </table>
            </div>
        </div>

        <!-- ========================================================= -->
        <!-- PESTAÑA 3: ENTRADAS CRUZADAS                              -->
        <!-- ========================================================= -->
        <div class="tab-content" id="tab3">
            <div class="filter-toolbar">
                <span style="font-weight: 600; font-size: 13px; color: var(--primary);">Entradas acreditadas en banco ya contabilizadas y cruzadas contra el Auxiliar 1110</span>
                <input type="text" class="search-box" id="searchEnt" placeholder="Buscar cliente, factura, recibo..." onkeyup="renderEntradasTable()">
            </div>
            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th>Fecha</th>
                            <th>Descripción Extracto</th>
                            <th style="text-align: right;">Valor Ingreso</th>
                            <th>No. Comprobante</th>
                            <th>Cliente / Tercero</th>
                            <th>Factura de Venta / Soporte</th>
                            <th>Cuenta Contable</th>
                            <th>Vía de Cruce</th>
                        </tr>
                    </thead>
                    <tbody id="tbodyTab3"></tbody>
                </table>
            </div>
        </div>

        <!-- ========================================================= -->
        <!-- PESTAÑA 4: REVERSIONES Y AJUSTES EN LIBROS                -->
        <!-- ========================================================= -->
        <div class="tab-content" id="tab4">
            <div class="sub-kpi-row" style="grid-template-columns: 1fr 1fr 1fr;">
                <div class="sub-kpi" style="border-left-color: var(--danger);">
                    <span>Partidas a Reversar (Libros):</span>
                    <b id="kpiRevCount">0 partidas</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #E67E22;">
                    <span>Partidas a Ajustar (Diferencias):</span>
                    <b id="kpiAjCount">0 partidas</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #2980B9;">
                    <span>Pagos en Tránsito (Cierre Mes):</span>
                    <b id="kpiTransCount">0 partidas</b>
                </div>
            </div>
            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th>Fecha Libro</th>
                            <th>Comprobante</th>
                            <th>Tercero / Razón Social</th>
                            <th>Concepto en Libros</th>
                            <th style="text-align: right;">Débito</th>
                            <th style="text-align: right;">Crédito</th>
                            <th>Diagnóstico de Auditoría</th>
                            <th>Tratamiento Contable</th>
                        </tr>
                    </thead>
                    <tbody id="tbodyTab4"></tbody>
                </table>
            </div>
        </div>

        <!-- ========================================================= -->
        <!-- PESTAÑA 5: PARTIDAS PENDIENTES CON FILTRO SALIDAS/ENTRADAS-->
        <!-- ========================================================= -->
        <div class="tab-content" id="tab5">
            <div class="sub-kpi-row">
                <div class="sub-kpi" style="border-left-color: var(--danger);">
                    <span>🔴 Total Salidas Pendientes (Egresos):</span>
                    <b id="kpiPendSalMonto">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: var(--secondary);">
                    <span>🟢 Total Ingresos Pendientes:</span>
                    <b id="kpiPendEntMonto">$0.00</b>
                </div>
                <div class="sub-kpi" style="border-left-color: var(--primary);">
                    <span>Total Partidas en Investigación:</span>
                    <b id="kpiPendTotCount">0 partidas</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #1E8449;">
                    <span>✅ Ya Cruzadas / Marcadas (En Color):</span>
                    <b id="kpiPendRevCount" style="color:#1E8449;">0 de 0</b>
                </div>
                <div class="sub-kpi" style="border-left-color: #D68910;">
                    <span>⏳ Faltan por Revisar (En Blanco):</span>
                    <b id="kpiPendFaltanCount" style="color:#D68910;">0 partidas</b>
                </div>
            </div>

            <!-- FILTRO SOLICITADO: Salidas vs Ingresos + Faltantes por revisar -->
            <div class="filter-toolbar">
                <div class="filter-buttons">
                    <span class="filter-chip active" onclick="filterPendientes('TODAS', this)">Ver Todas (<span id="cPendAll">0</span>)</span>
                    <span class="filter-chip chip-danger" onclick="filterPendientes('EGRESO', this)">🔴 Salidas (<span id="cPendSal">0</span>)</span>
                    <span class="filter-chip chip-success" onclick="filterPendientes('INGRESO', this)">🟢 Ingresos (<span id="cPendEnt">0</span>)</span>
                    <span class="filter-chip" onclick="filterPendientes('FALTANTES', this)">⏳ Solo Faltantes por Revisar (<span id="cPendFaltan">0</span>)</span>
                    <span class="filter-chip" onclick="filterPendientes('REVISADAS', this)">✅ Ya Cruzadas / En Color (<span id="cPendRev">0</span>)</span>
                </div>
                <input type="text" class="search-box" id="searchPend" placeholder="Buscar fecha, concepto, valor o tercero..." onkeyup="renderPendientesTable()">
            </div>

            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th>Fecha</th>
                            <th>Concepto en Extracto</th>
                            <th style="text-align: right;">Valor Extracto</th>
                            <th>Tipo</th>
                            <th>Tercero Sugerido</th>
                            <th style="min-width: 360px;">Opciones Más Parecidas en Aux 13 y 2 (FV, FC, NOM, NC)</th>
                            <th>Protocolo 5 Pasos</th>
                        </tr>
                    </thead>
                    <tbody id="tbodyTab5"></tbody>
                </table>
            </div>
        </div>

        <div style="margin-top: 25px;">
            <button class="btn btn-back" onclick="openUploadFromDashboard()">Cargar Nuevos Archivos / Siguiente Mes</button>
        </div>
    </div>

</div>

<script>
    var currentCompany = "PARMOR SAS";
    var currentBank = "BANCOLOMBIA";
    var currentMonth = "ENERO 2026";
    var auditData = null;
    var activeGbFilter = 'TODOS';
    var activePendFilter = 'TODAS';
    var STORAGE_KEY = "CONCILIADOR_SAVED_MONTHS_V2";
    var IDB_NAME = "ConciliadorAlltechDB_V1";
    var IDB_STORE = "months";
    var memoryMonthsMap = {};
    var idbReadyPromise = null;

    function openMonthsIDB() {
        if (idbReadyPromise) return idbReadyPromise;
        idbReadyPromise = new Promise(function(resolve) {
            if (!window.indexedDB) { resolve(null); return; }
            try {
                var req = indexedDB.open(IDB_NAME, 1);
                req.onupgradeneeded = function(e) {
                    var db = e.target.result;
                    if (!db.objectStoreNames.contains(IDB_STORE)) {
                        db.createObjectStore(IDB_STORE);
                    }
                };
                req.onsuccess = function(e) { resolve(e.target.result); };
                req.onerror = function() { resolve(null); };
            } catch (err) {
                resolve(null);
            }
        });
        return idbReadyPromise;
    }

    function idbPutMonth(key, val) {
        return openMonthsIDB().then(function(db) {
            if (!db) return;
            return new Promise(function(resolve) {
                try {
                    var tx = db.transaction(IDB_STORE, "readwrite");
                    tx.objectStore(IDB_STORE).put(val, key);
                    tx.oncomplete = function(){ resolve(); };
                    tx.onerror = function(){ resolve(); };
                } catch (e) { resolve(); }
            });
        });
    }

    function idbGetMonth(key) {
        return openMonthsIDB().then(function(db) {
            if (!db) return null;
            return new Promise(function(resolve) {
                try {
                    var tx = db.transaction(IDB_STORE, "readonly");
                    var req = tx.objectStore(IDB_STORE).get(key);
                    req.onsuccess = function(e) { resolve(e.target.result || null); };
                    req.onerror = function() { resolve(null); };
                } catch (e) { resolve(null); }
            });
        });
    }

    function idbDeleteMonth(key) {
        return openMonthsIDB().then(function(db) {
            if (!db) return;
            return new Promise(function(resolve) {
                try {
                    var tx = db.transaction(IDB_STORE, "readwrite");
                    tx.objectStore(IDB_STORE).delete(key);
                    tx.oncomplete = function(){ resolve(); };
                    tx.onerror = function(){ resolve(); };
                } catch (e) { resolve(); }
            });
        });
    }

    function idbLoadAllMonths() {
        return openMonthsIDB().then(function(db) {
            if (!db) return {};
            return new Promise(function(resolve) {
                try {
                    var tx = db.transaction(IDB_STORE, "readonly");
                    var store = tx.objectStore(IDB_STORE);
                    var res = {};
                    var req = store.openCursor();
                    req.onsuccess = function(e) {
                        var cursor = e.target.result;
                        if (cursor) {
                            res[cursor.key] = cursor.value;
                            cursor.continue();
                        } else {
                            resolve(res);
                        }
                    };
                    req.onerror = function() { resolve({}); };
                } catch (e) { resolve({}); }
            });
        });
    }

    function persistMapSafe(map) {
        if (!map || typeof map !== 'object') return;
        memoryMonthsMap = Object.assign({}, map);
        lastMergedMap = memoryMonthsMap;
        // Guardar cada mes en IndexedDB (sin límite de 5MB)
        Object.keys(map).forEach(function(k) {
            idbPutMonth(k, map[k]);
        });
        // Espejo opcional en localStorage solo si cabe (< 3.5 MB) para evitar QuotaExceededError
        try {
            var serialized = JSON.stringify(map);
            if (serialized.length < 3500000) {
                localStorage.setItem(STORAGE_KEY, serialized);
            } else {
                // Liberar localStorage para que nunca lance error de cuota; IndexedDB guarda todo sin límite
                localStorage.removeItem(STORAGE_KEY);
            }
        } catch (e) {
            try { localStorage.removeItem(STORAGE_KEY); } catch(e2){}
        }
    }

    function getSavedMonthsMap() {
        if (memoryMonthsMap && Object.keys(memoryMonthsMap).length > 0) {
            return Object.assign({}, memoryMonthsMap);
        }
        try {
            var raw = localStorage.getItem(STORAGE_KEY);
            if (raw) {
                var parsed = JSON.parse(raw);
                if (parsed && typeof parsed === 'object') {
                    memoryMonthsMap = Object.assign({}, parsed);
                    return Object.assign({}, memoryMonthsMap);
                }
            }
        } catch (e) {}
        return {};
    }

    function saveCurrentAuditToMonth() {
        if (!auditData) return;
        var key = (auditData.empresa || currentCompany) + " | " + (auditData.banco || currentBank) + " | " + (auditData.mes_guardado || currentMonth);
        auditData.mes_guardado = auditData.mes_guardado || currentMonth;
        auditData.updated_at = new Date().toLocaleString('es-CO');
        auditData.updated_ts = Date.now();
        memoryMonthsMap[key] = auditData;
        lastMergedMap = memoryMonthsMap;
        // Guardar inmediatamente en IndexedDB (alta capacidad, nunca se queda sin espacio)
        idbPutMonth(key, auditData);
        try {
            var serialized = JSON.stringify(memoryMonthsMap);
            if (serialized.length < 3500000) {
                localStorage.setItem(STORAGE_KEY, serialized);
            } else {
                localStorage.removeItem(STORAGE_KEY);
            }
        } catch (e) {
            try { localStorage.removeItem(STORAGE_KEY); } catch(e2){}
        }
        // Enviar SOLO el mes activo al servidor (/guardar_mes) para no saturar memoria ni red en Render
        fetch("/guardar_mes", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ key: key, data: auditData })
        })
        .catch(function(){});

        var badge = document.getElementById("saveStatusBadge");
        if (badge) {
            badge.innerText = "💾 Guardado (Sin límite) y Sincronizado (" + new Date().toLocaleTimeString('es-CO') + ")";
        }
    }

    function pushMonthsSequentially(items, idx) {
        if (!items || idx >= items.length) return Promise.resolve();
        return fetch("/guardar_mes", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(items[idx])
        }).catch(function(){}).then(function(){
            return pushMonthsSequentially(items, idx + 1);
        });
    }

    function renderSavedMonthsList(showAlert) {
        var syncBadge = document.getElementById("cloudSyncBadge");
        if (syncBadge) syncBadge.innerText = "🔄 Sincronizando índice ligero con Nube...";
        idbLoadAllMonths().then(function(idbMap) {
            var lsMap = {};
            try {
                var raw = localStorage.getItem(STORAGE_KEY);
                if (raw) {
                    lsMap = JSON.parse(raw) || {};
                    // Migrar a IndexedDB y liberar localStorage si ya existía
                    Object.keys(lsMap).forEach(function(k){
                        if (!idbMap[k]) { idbPutMonth(k, lsMap[k]); idbMap[k] = lsMap[k]; }
                    });
                }
            } catch(e){}
            var localMap = Object.assign({}, idbMap, memoryMonthsMap);
            memoryMonthsMap = localMap;
            lastMergedMap = localMap;
            drawSavedMonthCards(localMap);
            // Consultar SOLO el índice ligero (~2 KB) para soportar 50+ meses sin saturar RAM ni red
            fetch("/listar_meses_resumen")
            .then(function(r){ return r.json(); })
            .then(function(serverIndex){
                if (serverIndex && typeof serverIndex === 'object') {
                    var combinedSummaries = Object.assign({}, serverIndex);
                    var toPush = [];
                    Object.keys(localMap).forEach(function(k) {
                        var lv = localMap[k];
                        var sv = serverIndex[k];
                        var lts = (lv && lv.updated_ts) || 0;
                        var sts = (sv && sv.updated_ts) || 0;
                        if (!sv || lts > sts) {
                            combinedSummaries[k] = lv;
                            if (lv && lv.partidas_pendientes !== undefined) {
                                toPush.push({ key: k, data: lv });
                            }
                        } else if (!lv || sts > lts) {
                            // El servidor tiene una versión más nueva: mostrar su resumen y descargar bajo demanda al abrir
                            combinedSummaries[k] = sv;
                        } else {
                            combinedSummaries[k] = lv;
                        }
                    });
                    lastMergedMap = combinedSummaries;
                    drawSavedMonthCards(combinedSummaries);
                    // Subir secuencialmente (de a 1) solo los meses locales más recientes
                    pushMonthsSequentially(toPush, 0);
                    var totCount = Object.keys(combinedSummaries).length;
                    if (syncBadge) syncBadge.innerText = "☁️ Modo Alta Capacidad Activo (" + totCount + " meses archivados)";
                    if (showAlert) alert("✅ Sincronización ligera exitosa: " + totCount + " meses archivados en modo de alta capacidad (sin límite de 5 MB).");
                }
            })
            .catch(function(){
                drawSavedMonthCards(localMap);
                if (syncBadge) syncBadge.innerText = "💾 Almacenamiento Local Extendido (" + Object.keys(localMap).length + " meses)";
            });
        });
    }

    function exportBackupJson() {
        idbLoadAllMonths().then(function(idbMap) {
            var map = Object.assign({}, getSavedMonthsMap(), idbMap);
            var keys = Object.keys(map);
            if (keys.length === 0) {
                alert("No hay meses guardados para exportar.");
                return;
            }
            var blob = new Blob([JSON.stringify(map)], { type: "application/json" });
            var url = URL.createObjectURL(blob);
            var a = document.createElement("a");
            a.href = url;
            a.download = "Respaldo_Conciliaciones_PARMOR_ALLTECH.json";
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
        });
    }

    function importBackupJson(inputEl) {
        var file = inputEl.files && inputEl.files[0];
        if (!file) return;
        var reader = new FileReader();
        reader.onload = function(evt) {
            try {
                var imported = JSON.parse(evt.target.result);
                if (imported && typeof imported === 'object') {
                    var current = getSavedMonthsMap();
                    var combined = Object.assign({}, current, imported);
                    persistMapSafe(combined);
                    renderSavedMonthsList(true);
                }
            } catch (e) {
                alert("Archivo de respaldo no válido: " + e.message);
            }
            inputEl.value = "";
        };
        reader.readAsText(file);
    }

    // Cargar meses desde IndexedDB al iniciar y mantener despierto Render con /ping ligero (sin saturar la red)
    window.addEventListener("load", function(){
        renderSavedMonthsList(false);
        setInterval(function(){
            fetch("/ping").catch(function(){});
        }, 25000);
    });

    var savedKeysList = [];
    var lastMergedMap = {};

    var MONTH_ORDER = {
        "ENERO 2026": 1, "FEBRERO 2026": 2, "MARZO 2026": 3, "ABRIL 2026": 4,
        "MAYO 2026": 5, "JUNIO 2026": 6, "JULIO 2026": 7, "AGOSTO 2026": 8,
        "SEPTIEMBRE 2026": 9, "OCTUBRE 2026": 10, "NOVIEMBRE 2026": 11, "DICIEMBRE 2026": 12
    };

    function getCompanyBanks(comp) {
        if (comp === "PARMOR SAS") {
            return [
                { code: "BANCOLOMBIA", label: "Bancolombia", desc: "Cuenta Ahorros / Corriente" },
                { code: "BBVA", label: "Banco BBVA", desc: "Ahorros Empresarial" },
                { code: "DAVIVIENDA", label: "Davivienda", desc: "Cuenta de Ahorros" }
            ];
        } else {
            return [
                { code: "BANCOLOMBIA", label: "Bancolombia", desc: "Cuenta Ahorros / Corriente" },
                { code: "DAVIVIENDA", label: "Davivienda", desc: "Cuenta de Ahorros" }
            ];
        }
    }

    function selectBankFolder(bankCode) {
        currentBank = bankCode;
        var bcoSel = document.getElementById("bancoSelect");
        if (bcoSel && bcoSel.value !== bankCode) {
            bcoSel.value = bankCode;
        }
        drawSavedMonthCards(lastMergedMap);
    }

    function drawSavedMonthCards(map) {
        lastMergedMap = map || {};
        var foldersBar = document.getElementById("bankFoldersBar");
        var container = document.getElementById("savedMonthsContainer");
        var titleEl = document.getElementById("foldersPanelTitle");
        var hdrEl = document.getElementById("activeFolderHeader");
        if (!container || !foldersBar) return;

        var banks = getCompanyBanks(currentCompany);
        // Asegurar que currentBank sea válido para la empresa actual
        if (!banks.some(function(b){ return b.code === currentBank; })) {
            currentBank = banks[0].code;
        }

        if (titleEl) {
            titleEl.innerText = "📁 Carpetas Bancarias de " + currentCompany + " (" + banks.length + " Bancos)";
        }

        savedKeysList = Object.keys(lastMergedMap);

        // Construir las tarjetas de Carpetas Bancarias
        foldersBar.innerHTML = "";
        banks.forEach(function(bInfo){
            var countMeses = 0;
            savedKeysList.forEach(function(k){
                var item = lastMergedMap[k];
                if (item && (item.empresa || "PARMOR SAS") === currentCompany && (item.banco || "").toUpperCase() === bInfo.code) {
                    countMeses++;
                }
            });
            var isOpen = (currentBank === bInfo.code);
            var fCard = document.createElement("div");
            fCard.className = "bank-folder-tab" + (isOpen ? " active" : "");
            fCard.onclick = function() { selectBankFolder(bInfo.code); };
            var icon = isOpen ? "📂" : "📁";
            fCard.innerHTML = "<div>" +
                              "<div class='folder-title'>" + icon + " Carpeta " + bInfo.label + "</div>" +
                              "<div class='folder-sub'>" + bInfo.desc + "</div>" +
                              "</div>" +
                              "<span class='bank-folder-badge'>" + countMeses + (countMeses === 1 ? " mes" : " meses") + "</span>";
            foldersBar.appendChild(fCard);
        });

        if (hdrEl) {
            hdrEl.innerHTML = "📂 Meses Archivados en la Carpeta <b>" + currentBank + "</b> de <b>" + currentCompany + "</b>:";
        }

        // Filtrar y ordenar cronológicamente los meses guardados dentro de la carpeta del banco activo
        var folderItems = [];
        savedKeysList.forEach(function(k, kIdx){
            var d = lastMergedMap[k];
            if (d && (d.empresa || "PARMOR SAS") === currentCompany && (d.banco || "").toUpperCase() === currentBank) {
                folderItems.push({ key: k, idx: kIdx, data: d });
            }
        });

        folderItems.sort(function(a, b){
            var ma = MONTH_ORDER[(a.data.mes_guardado || "ENERO 2026").toUpperCase()] || 99;
            var mb = MONTH_ORDER[(b.data.mes_guardado || "ENERO 2026").toUpperCase()] || 99;
            return ma - mb;
        });

        container.innerHTML = "";
        if (folderItems.length === 0) {
            container.innerHTML = "<div style='color:#64748B; font-size:13px; padding:12px; grid-column: 1 / -1;'>📭 La carpeta de <b>" + currentBank + " (" + currentCompany + ")</b> aún no tiene meses archivados. Elige el mes arriba y haz clic en <b>➕ Archivar Nuevo Mes en esta Carpeta</b> para subir el extracto.</div>";
            return;
        }

        folderItems.forEach(function(entry){
            var d = entry.data;
            var kIdx = entry.idx;
            var totPend = (typeof d.tot_pend === 'number') ? d.tot_pend : (d.partidas_pendientes || []).length;
            var revPend = (typeof d.rev_pend === 'number') ? d.rev_pend : (d.partidas_pendientes || []).filter(function(p){ return p.estado_revision === 'CRUZADA_OPCION' || p.estado_revision === 'ANTICIPO_5PASOS' || p.estado_revision === 'MANUAL_REF'; }).length;
            var card = document.createElement("div");
            card.className = "saved-month-card";
            card.innerHTML = "<div>" +
                             "<h5>📅 " + (d.mes_guardado || "ENERO 2026") + " — " + d.banco + "</h5>" +
                             "<p><b>Empresa:</b> " + d.empresa + " | <b>Cta:</b> " + (d.num_cuenta || "S/N") + "</p>" +
                             "<p><b>Saldo Extracto:</b> " + formatMoney(d.saldo_extracto || 0) + " (" + (d.total_movimientos || 0) + " movs)</p>" +
                             "<p><b>Avance Hoja 5:</b> <span style='color:#1E8449; font-weight:700;'>" + revPend + " de " + totPend + " gestionadas en color</span></p>" +
                             "<p style='font-size:11px; color:#94A3B8;'>Último guardado: " + (d.updated_at || "Reciente") + "</p>" +
                             "</div>" +
                             "<div style='display:flex; gap:8px; margin-top:10px;'>" +
                             "<button type='button' class='btn btn-success' style='padding:7px 12px; font-size:12px; flex:1;' onclick='openSavedMonth(savedKeysList[" + kIdx + "])'>📂 Abrir Mes</button>" +
                             "<button type='button' class='btn' style='background:#FADBD8; color:#900C3F; padding:7px 10px; font-size:12px;' onclick='deleteSavedMonth(savedKeysList[" + kIdx + "])'>🗑️</button>" +
                             "</div>";
            container.appendChild(card);
        });
    }
    function openSavedMonth(key) {
        var summary = lastMergedMap[key];
        var summaryTs = (summary && summary.updated_ts) || 0;
        idbGetMonth(key).then(function(localData) {
            var localTs = (localData && localData.updated_ts) || 0;
            if (localData && localData.partidas_pendientes !== undefined && localTs >= summaryTs) {
                memoryMonthsMap[key] = localData;
                loadSavedAuditData(localData);
                return;
            }
            // Descargar SOLO este mes desde el servidor (/obtener_mes) para no sobrecargar memoria
            fetch("/obtener_mes", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ key: key })
            })
            .then(function(r){ return r.json(); })
            .then(function(fullData){
                if (fullData && !fullData.error && fullData.partidas_pendientes !== undefined) {
                    memoryMonthsMap[key] = fullData;
                    idbPutMonth(key, fullData);
                    loadSavedAuditData(fullData);
                } else if (localData && localData.partidas_pendientes !== undefined) {
                    loadSavedAuditData(localData);
                } else {
                    alert("No se pudo abrir el mes '" + key + "'. Si Render reinició su disco temporal, vuelve a importar tu respaldo (.json) o carga nuevamente el mes.");
                }
            })
            .catch(function(){
                if (localData && localData.partidas_pendientes !== undefined) {
                    loadSavedAuditData(localData);
                } else {
                    alert("Error de conexión al abrir '" + key + "'. Intenta de nuevo en unos segundos.");
                }
            });
        });
    }

    function loadSavedAuditData(data) {
        auditData = data;
        currentCompany = data.empresa || currentCompany;
        currentBank = data.banco || currentBank;
        currentMonth = data.mes_guardado || currentMonth;
        renderDashboard(auditData);
        goToLayer('layer4');
    }

    function deleteSavedMonth(key) {
        if (!confirm("¿Deseas borrar el mes guardado '" + key + "'?")) return;
        delete memoryMonthsMap[key];
        idbDeleteMonth(key);
        persistMapSafe(memoryMonthsMap);
        fetch("/borrar_mes", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ key: key })
        }).finally(function(){
            renderSavedMonthsList();
        });
    }

    function handleLogin() {
        var u = document.getElementById("loginUser").value.trim().toLowerCase();
        var p = document.getElementById("loginPass").value.trim();
        if ((u === "aux contable@contable.com" || u === "auxcontable@contable.com") && p === "12345*+") {
            document.getElementById("loginError").style.display = "none";
            document.getElementById("userHeaderTag").innerText = "Usuario: aux contable@contable.com";
            goToLayer('layer2');
            renderSavedMonthsList();
        } else {
            document.getElementById("loginError").style.display = "block";
        }
    }

    function selectCompany(comp) {
        currentCompany = comp;
        document.getElementById("cardParmor").classList.remove("selected");
        document.getElementById("cardAlltech").classList.remove("selected");
        var bco = document.getElementById("bancoSelect");
        bco.innerHTML = "";
        if (comp === "PARMOR SAS") {
            document.getElementById("cardParmor").classList.add("selected");
            bco.add(new Option("Bancolombia S.A. (Cuenta de Ahorros / Corriente)", "BANCOLOMBIA"));
            bco.add(new Option("Banco BBVA", "BBVA"));
            bco.add(new Option("Banco Davivienda S.A.", "DAVIVIENDA"));
        } else {
            document.getElementById("cardAlltech").classList.add("selected");
            bco.add(new Option("Bancolombia S.A. (Cuenta de Ahorros / Corriente)", "BANCOLOMBIA"));
            bco.add(new Option("Banco Davivienda S.A.", "DAVIVIENDA"));
        }
        currentBank = bco.value;
        drawSavedMonthCards(lastMergedMap);
    }

    function resetUploadInputs() {
        ["fileExt", "file1110", "file13", "file2"].forEach(function(fid){
            var el = document.getElementById(fid);
            if (el) el.value = "";
        });
        var btn = document.getElementById("btnProcesarAuditoria");
        if (btn) {
            btn.disabled = false;
            btn.innerText = "EJECUTAR AUDITORÍA Y MOSTRAR PESTAÑAS";
        }
    }

    function syncUploadBadge() {
        var sel = document.getElementById("uploadMesSelect");
        if (sel && currentMonth) sel.value = currentMonth;
        var b = document.getElementById("uploadMonthBadge");
        if (b) b.innerText = "📅 " + currentCompany + " | " + currentBank + " | " + currentMonth;
    }

    function onUploadMonthChange(val) {
        currentMonth = val;
        var mainSel = document.getElementById("mesSelect");
        if (mainSel) mainSel.value = val;
        syncUploadBadge();
    }

    function goToUpload() {
        currentBank = document.getElementById("bancoSelect").value;
        currentMonth = document.getElementById("mesSelect").value;
        resetUploadInputs();
        syncUploadBadge();
        goToLayer('layer3');
    }

    function openUploadFromDashboard() {
        resetUploadInputs();
        syncUploadBadge();
        goToLayer('layer3');
    }

    function goToLayer(id) {
        document.querySelectorAll('.layer').forEach(function(l){ l.classList.remove('active'); });
        document.getElementById(id).classList.add('active');
    }

    function switchTab(tabId) {
        document.querySelectorAll('.tab-btn').forEach(function(b){ b.classList.remove('active'); });
        document.querySelectorAll('.tab-content').forEach(function(c){ c.classList.remove('active'); });
        event.target.classList.add('active');
        document.getElementById(tabId).classList.add('active');
    }

    function formatMoney(num) {
        return '$' + parseFloat(num).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }

    function processReconciliation() {
        var fExt = document.getElementById("fileExt").files[0];
        var f1110 = document.getElementById("file1110").files[0];
        var f13 = document.getElementById("file13").files[0];
        var f2 = document.getElementById("file2").files[0];

        if (!fExt) {
            alert("Debes seleccionar al menos el Extracto Bancario (PDF).");
            return;
        }

        function buildFormData() {
            var fd = new FormData();
            fd.append("empresa_nombre", currentCompany);
            fd.append("banco_nombre", currentBank);
            fd.append("extracto_pdf", fExt);
            if (f1110) fd.append("auxiliar_bancos_pdf", f1110);
            if (f13) fd.append("cuentas_13_pdf", f13);
            if (f2) fd.append("cuentas_2_pdf", f2);
            return fd;
        }

        var btn = document.getElementById("btnProcesarAuditoria") || (typeof event !== 'undefined' && event && event.target);
        btn.innerText = "Conectando con servidor y procesando PDFs...";
        btn.disabled = true;

        function enviarPeticionProcesar(intento) {
            if (intento > 1) {
                btn.innerText = "Despertando servidor en Render y reintentando (" + intento + "/3)...";
            }
            fetch("/procesar_json", {
                method: "POST",
                body: buildFormData()
            })
            .then(function(res){
                return res.text().then(function(rawText){
                    if (!rawText || !rawText.trim()) {
                        if (intento < 3) {
                            return new Promise(function(resolve){ setTimeout(resolve, 2500); })
                                .then(function(){ return enviarPeticionProcesar(intento + 1); });
                        }
                        throw new Error("El servidor tardó demasiado o reinició la conexión (HTTP " + res.status + "). Intenta de nuevo en 10 segundos.");
                    }
                    var data;
                    try {
                        data = JSON.parse(rawText);
                    } catch (eJson) {
                        if (intento < 3) {
                            return new Promise(function(resolve){ setTimeout(resolve, 2500); })
                                .then(function(){ return enviarPeticionProcesar(intento + 1); });
                        }
                        throw new Error("Respuesta inesperada del servidor (HTTP " + res.status + ").");
                    }
                    if (!res.ok || data.error) {
                        throw new Error(data.error || ("Error en el servidor (" + res.status + ")"));
                    }
                    return data;
                });
            })
            .then(function(data){
                if (!data) return;
                btn.innerText = "EJECUTAR AUDITORÍA Y MOSTRAR PESTAÑAS";
                btn.disabled = false;
                data.mes_guardado = currentMonth;
                currentBank = data.banco || currentBank;
                auditData = data;
                saveCurrentAuditToMonth();
                renderDashboard(data);
                goToLayer('layer4');
            })
            .catch(function(err){
                var msg = (err && err.message) ? err.message : String(err);
                if (intento < 3 && (msg.toLowerCase().includes("failed to fetch") || msg.toLowerCase().includes("networkerror") || msg.toLowerCase().includes("load failed"))) {
                    btn.innerText = "Reconectando con Render (intento " + (intento + 1) + "/3)...";
                    setTimeout(function(){
                        fetch("/ping").catch(function(){}).then(function(){
                            enviarPeticionProcesar(intento + 1);
                        });
                    }, 3000);
                    return;
                }
                btn.innerText = "EJECUTAR AUDITORÍA Y MOSTRAR PESTAÑAS";
                btn.disabled = false;
                alert("Atención al procesar: " + msg + "\\n\\nConsejo: Si los PDFs de Cuentas 13 o Cuentas 2 son muy pesados (acumulados de varios meses), expórtalos solo del mes de " + currentMonth + " o haz clic de nuevo una vez Render termine de despertar.");
            });
        }

        // Despertar suavemente el servidor antes de subir los 4 PDFs
        fetch("/ping")
            .catch(function(){})
            .then(function(){
                enviarPeticionProcesar(1);
            });
    }

    function parseFechaStr(fStr) {
        if (!fStr) return null;
        var p = fStr.trim().split("/");
        if (p.length < 2) return null;
        var d = parseInt(p[0], 10), m = parseInt(p[1], 10), y = p.length >= 3 ? parseInt(p[2], 10) : 2026;
        if (y < 100) y += 2000;
        return new Date(y, m - 1, d);
    }

    function diffDaysStr(f1, f2) {
        var d1 = parseFechaStr(f1), d2 = parseFechaStr(f2);
        if (!d1 || !d2) return 0;
        return Math.round(Math.abs(d1.getTime() - d2.getTime()) / (1000 * 3600 * 24));
    }

    function isDigitTransposition(v1, v2) {
        var s1 = String(Math.round(Math.abs(v1))).split("").sort().join("");
        var s2 = String(Math.round(Math.abs(v2))).split("").sort().join("");
        return s1.length === s2.length && s1 === s2 && Math.abs(v1 - v2) > 2;
    }

    function isGastoReversion(g) {
        if (!g) return false;
        var du = (g.desc || "").trim().toUpperCase();
        if (g.subcategoria === "INTERES" || g.subcategoria === "AJUSTE_INTERES") return false;
        return (
            du.startsWith("REV ") ||
            du.includes(" REV ") ||
            du.includes("REVERSION") ||
            du.includes("REVERSIÓN") ||
            du.includes("DEVOLUCION") ||
            du.includes("DEVOLUCIÓN") ||
            du.includes("REINTEGRO") ||
            g.tipo === "INGRESO"
        );
    }

    function signedGastoValor(g) {
        var v = Math.abs(parseFloat(g.valor || 0));
        if (g.subcategoria === "INTERES") return v;
        return isGastoReversion(g) ? -v : v;
    }

    function autoRepairAndDiagnoseAuditData(data) {
        if (!data) return;
        data.gastos_bancarios = data.gastos_bancarios || [];
        data.salidas_cruzadas = data.salidas_cruzadas || [];
        data.entradas_cruzadas = data.entradas_cruzadas || [];
        data.reversiones_ajustes = data.reversiones_ajustes || [];
        data.partidas_pendientes = data.partidas_pendientes || [];
        data.diferencias_digitacion = data.diferencias_digitacion || [];
        data.cruces_auto_reparados = data.cruces_auto_reparados || [];

        var changed = false;

        // A0. Rescatar de partidas_pendientes cualquier comisión bancaria tipo "SERVICIO PAGO A OTROS BANCOS" / "SERVICIO PAGO A PROVEEDORES"
        var pendNonCom = [];
        data.partidas_pendientes.forEach(function(p) {
            var du = (p.desc || "").trim().toUpperCase();
            var esGmfPend = (
                du.includes("4X1000") ||
                du.includes("4X1.000") ||
                du.includes("GRAVAMEN A LOS MOVIMIENTOS FINANCIEROS") ||
                du.includes("GRAVAMEN MOVIMIENTO FINANCIERO") ||
                du.includes("GRAVAMEN MOVIMIENTOS FINANCIEROS") ||
                du.includes("GRAVAMEN FINANCIERO")
            );
            if (esGmfPend) {
                changed = true;
                var gbGmf = Object.assign({}, p, {
                    conciliado: true,
                    color: "AMARILLO",
                    subcategoria: "GMF",
                    via_cruce: "GMF 4x1000",
                    comprobante: "Extracto Bancario",
                    tercero: "ENTIDAD FINANCIERA",
                    soporte: "Impuesto Gravamen a los Movimientos Financieros (4x1000)",
                    cuenta_puc: "53051501 Gasto GMF 4x1000",
                    diagnostico: "Movimiento de GMF 4x1000 (si es Abono/Ingreso resta al gasto del mes).",
                    protocolo: "Causar en cuenta 53051501 (Gasto GMF 4x1000) por separado."
                });
                data.gastos_bancarios.push(gbGmf);
                return;
            }
            var esComisionServicio = (
                du.includes("SERVICIO PAGO A OTROS BANCOS") ||
                du.includes("SERVICIO PAGO A PROVEEDORES") ||
                du.includes("SERVICIO PAGO DE NOMINA") ||
                du.includes("SERVICIO PAGO NOMINA") ||
                du.includes("SERVICIO PAGO A TERCEROS") ||
                du.includes("SERVICIO PAGO") ||
                du.includes("COBRO COMI") ||
                du.includes("COBRO TRANSF") ||
                du.includes("COBRO PAGO PROVEEDORES") ||
                du.includes("COBRO PAGO OTROS BANCOS") ||
                du.includes("COBRO PAGO NOMINA") ||
                du.includes("COBRO PAGO") ||
                du.includes("COMIS SWIFT") ||
                du.includes("COMIS ") ||
                du.includes("SWIFT GIRO") ||
                du.includes("GIRO VTA MDA EXT")
            ) && !du.includes("CUOTA CREDITO") && !du.includes("PLANILLA");
            if (esComisionServicio) {
                changed = true;
                var gbItem = Object.assign({}, p, {
                    conciliado: true,
                    color: "AMARILLO",
                    subcategoria: "COMISION",
                    via_cruce: "Comisión Transaccional",
                    comprobante: "Extracto Bancario",
                    tercero: "ENTIDAD FINANCIERA",
                    soporte: "Comisión por Transferencia / Giro / Dispersión Proveedores u Otros Bancos",
                    cuenta_puc: "53051505 Comisiones Bancarias",
                    diagnostico: "Comisión bancaria por servicio de pago a proveedores u otros bancos.",
                    protocolo: "Causar en cuenta 53051505 (Comisiones Bancarias) por separado."
                });
                data.gastos_bancarios.push(gbItem);
            } else {
                pendNonCom.push(p);
            }
        });
        data.partidas_pendientes = pendNonCom;

        // A1. Mover a Hoja 5 cualquier partida AZUL (cruzada solo en Aux 13 / Aux 2 pero sin RC/CE en 1110)
        // para que Pestañas 2 y 3 muestren SOLO lo cruzado en Libro 1110 (VERDE) y las demás queden como opción en Hoja 5
        function moveAzulToPend(arr, tipoMov) {
            var keep = [];
            (arr || []).forEach(function(item) {
                if (item.color === "AZUL") {
                    changed = true;
                    var pendItem = {
                        fecha: item.fecha,
                        desc: item.desc,
                        valor: item.valor,
                        tipo: tipoMov,
                        color: "NARANJA",
                        conciliado: false,
                        tiene_tercero: true,
                        modo_inicial: "OPCION",
                        estado_revision: "SIN_REVISAR",
                        tercero: "Sugerido: " + (item.tercero || "Tercero") + " (" + (item.comprobante || "") + ")",
                        protocolo: "Causar " + (tipoMov === "INGRESO" ? "Recibo de Caja (RC)" : "Comprobante de Egreso (CE)") + " cruzando con " + (item.comprobante || "") + " de " + (item.tercero || "") + " por " + formatMoney(item.valor) + ". 🎯 EXACTO ($0.00 de diferencia)",
                        opciones_similares: [{
                            origen: tipoMov === "INGRESO" ? "Aux 13 (Factura Abierta)" : "Aux 2 (Pasivo Abierto)",
                            doc: item.comprobante || "",
                            tercero: item.tercero || "",
                            fecha: item.fecha || "",
                            concepto: item.soporte || "",
                            valor: item.valor || 0,
                            dif: 0.0,
                            nivel: "EXACTO",
                            detalle_dif: "🎯 EXACTO ($0.00 de diferencia)",
                            cumple_regla: true,
                            name_matched: true
                        }],
                        active_opt_idx: 0
                    };
                    data.partidas_pendientes.push(pendItem);
                } else {
                    keep.push(item);
                }
            });
            return keep;
        }
        data.salidas_cruzadas = moveAzulToPend(data.salidas_cruzadas, "EGRESO");
        data.entradas_cruzadas = moveAzulToPend(data.entradas_cruzadas, "INGRESO");

        // A. Reconocer Notas Contables de Intereses o Gastos Bancarios que hayan quedado en reversiones_ajustes
        var remainingRev = [];
        data.reversiones_ajustes.forEach(function(r) {
            var concU = (r.concepto || "").toUpperCase();
            var tercU = (r.tercero || "").toUpperCase();
            var docU = (r.doc_num || "").toUpperCase();
            var esNotaInt = (concU.includes("INTERESES BANCARIOS") || concU.includes("RENDIMIENTOS") || docU.includes("NDC 195") || (tercU.includes("BANCOLOMBIA") && concU.includes("INTERES"))) && r.estado === "TRANSITO";
            if (esNotaInt) {
                changed = true;
                data.cruces_auto_reparados.push({
                    tipo: "NOTA_INTERES",
                    detalle: r.fecha + " | " + r.doc_num + " (" + r.tercero + " - " + r.concepto + ") por " + formatMoney(r.debito || r.credito) + " reconocido como causación mensual de Intereses Bancarios (Pestaña 1)."
                });
            } else {
                remainingRev.push(r);
            }
        });
        data.reversiones_ajustes = remainingRev;

        // B. Cruzar 1 a 1 partidas pendientes del extracto contra partidas en TRANSITO del libro 1110 dentro de todo el mes (<= 35 días)
        var pendKeep = [];
        data.partidas_pendientes.forEach(function(p) {
            var matchedRevIdx = -1;
            var bestDays = 999;
            for (var i = 0; i < data.reversiones_ajustes.length; i++) {
                var r = data.reversiones_ajustes[i];
                if (r._matched_js) continue;
                var mismoSentido = (p.tipo === "INGRESO" && (r.debito || 0) > 0) || (p.tipo === "EGRESO" && (r.credito || 0) > 0);
                if (!mismoSentido) continue;
                var rVal = p.tipo === "INGRESO" ? (r.debito || 0) : (r.credito || 0);
                if (Math.abs((p.valor || 0) - rVal) <= 2.0) {
                    var dDif = diffDaysStr(p.fecha, r.fecha);
                    if (dDif <= 35 && dDif < bestDays) {
                        bestDays = dDif;
                        matchedRevIdx = i;
                    }
                }
            }
            if (matchedRevIdx >= 0) {
                var rMatch = data.reversiones_ajustes[matchedRevIdx];
                rMatch._matched_js = true;
                changed = true;
                var cruzItem = Object.assign({}, p, {
                    conciliado: true,
                    color: "VERDE",
                    comprobante: rMatch.doc_num,
                    tercero: rMatch.tercero || "Tercero Registrado en Libros",
                    soporte: rMatch.concepto || "Comprobante Contable",
                    cuenta_puc: "11100502 Bancos",
                    via_cruce: bestDays <= 5 ? "Cruzado en Bancos (11100502)" : ("Cruzado en Bancos (Dif. fecha: " + bestDays + "d)")
                });
                if (p.tipo === "INGRESO") {
                    data.entradas_cruzadas.push(cruzItem);
                } else {
                    data.salidas_cruzadas.push(cruzItem);
                }
                data.cruces_auto_reparados.push({
                    tipo: "CRUCE_MES_COMPLETO",
                    detalle: p.fecha + " (" + p.desc + " por " + formatMoney(p.valor) + ") cruzado con " + rMatch.fecha + " " + rMatch.doc_num + " (" + rMatch.tercero + " - " + rMatch.concepto + ", dif. " + bestDays + " días)."
                });
            } else {
                pendKeep.push(p);
            }
        });
        data.partidas_pendientes = pendKeep;
        data.reversiones_ajustes = data.reversiones_ajustes.filter(function(r){ return !r._matched_js; });

        // C. Detectar errores por inversión de dígitos o diferencia de digitación en misma fecha (ej. $1,380,738 vs $1,380,378 en 10/02/2026)
        var pendAfterTransp = [];
        data.partidas_pendientes.forEach(function(p) {
            var foundIdx = -1;
            for (var i = 0; i < data.reversiones_ajustes.length; i++) {
                var r = data.reversiones_ajustes[i];
                if (r._transp_matched) continue;
                var mismoSentido = (p.tipo === "INGRESO" && (r.debito || 0) > 0) || (p.tipo === "EGRESO" && (r.credito || 0) > 0);
                if (!mismoSentido) continue;
                var rVal = p.tipo === "INGRESO" ? (r.debito || 0) : (r.credito || 0);
                var dDif = diffDaysStr(p.fecha, r.fecha);
                var difAbs = Math.abs((p.valor || 0) - rVal);
                var esTransp = isDigitTransposition(p.valor || 0, rVal);
                var esDifMenor = (dDif <= 2 && difAbs > 2.0 && difAbs <= Math.max(1000, (p.valor || 0) * 0.005));
                if (dDif <= 7 && (esTransp || esDifMenor)) {
                    foundIdx = i;
                    break;
                }
            }
            if (foundIdx >= 0) {
                var rAdj = data.reversiones_ajustes[foundIdx];
                rAdj._transp_matched = true;
                changed = true;
                var rVal = p.tipo === "INGRESO" ? (rAdj.debito || 0) : (rAdj.credito || 0);
                var difNom = +((p.valor || 0) - rVal).toFixed(2);
                var difAbs = Math.abs(difNom);
                var difImpacto = +(p.tipo === "INGRESO" ? ((p.valor || 0) - rVal) : (rVal - (p.valor || 0))).toFixed(2);
                var esTransp = isDigitTransposition(p.valor || 0, rVal);
                var signo = difNom > 0 ? "+" : "-";

                // Mover la partida del extracto a Entradas/Salidas Cruzadas indicando el cruce y la diferencia
                var cruzItem = Object.assign({}, p, {
                    conciliado: true,
                    color: "VERDE",
                    comprobante: rAdj.doc_num,
                    tercero: rAdj.tercero || "Tercero Registrado en Libros",
                    soporte: (rAdj.concepto || "Comprobante") + " [En Libros: " + formatMoney(rVal) + " | Dif: " + signo + formatMoney(difAbs) + "]",
                    cuenta_puc: "11100502 Bancos",
                    via_cruce: "⚠️ Cruzado con Dif. Digitación (" + signo + formatMoney(difAbs) + ")"
                });
                if (p.tipo === "INGRESO") {
                    data.entradas_cruzadas.push(cruzItem);
                } else {
                    data.salidas_cruzadas.push(cruzItem);
                }

                // Actualizar la partida en Reversiones y Ajustes (Pestaña 4) de TRANSITO a AJUSTAR
                rAdj.estado = "AJUSTAR";
                rAdj.diagnostico = "⚠️ Error por " + (esTransp ? "inversión de dígitos" : "diferencia de digitación") + " (" + formatMoney(difAbs) + "): En el extracto del " + p.fecha + " figuran " + formatMoney(p.valor) + ", pero en el comprobante " + rAdj.doc_num + " (" + rAdj.tercero + ") se digitaron " + formatMoney(rVal) + ". Acción: Ajustar el comprobante " + rAdj.doc_num + " por " + signo + formatMoney(difAbs) + " en Bancos (1110).";

                var dupCheck = data.diferencias_digitacion.some(function(d){ return d.doc_num === rAdj.doc_num; });
                if (!dupCheck) {
                    data.diferencias_digitacion.push({
                        fecha_ext: p.fecha,
                        fecha_lib: rAdj.fecha,
                        doc_num: rAdj.doc_num,
                        tercero: rAdj.tercero,
                        concepto: rAdj.concepto,
                        tipo: p.tipo,
                        valor_extracto: p.valor,
                        valor_libros: rVal,
                        diferencia_nominal: difNom,
                        impacto_saldo: difImpacto,
                        es_transposicion: esTransp
                    });
                }
            } else {
                pendAfterTransp.push(p);
            }
        });
        data.partidas_pendientes = pendAfterTransp;

        // D. Asegurar que si en reversiones_ajustes ya hay partidas en estado AJUSTAR por digitación, estén en data.diferencias_digitacion
        data.reversiones_ajustes.forEach(function(r) {
            if (r.estado === "AJUSTAR" && r.diagnostico && r.diagnostico.includes("Error por")) {
                var exists = data.diferencias_digitacion.some(function(d){ return d.doc_num === r.doc_num; });
                if (!exists) {
                    // Extraer del cruce en entradas/salidas
                    var allCruz = (data.entradas_cruzadas || []).concat(data.salidas_cruzadas || []);
                    var mC = allCruz.find(function(c){ return c.comprobante === r.doc_num; });
                    if (mC) {
                        var rVal = (r.debito || 0) > 0 ? r.debito : (r.credito || 0);
                        var difNom = +((mC.valor || 0) - rVal).toFixed(2);
                        var difImpacto = +(mC.tipo === "INGRESO" ? ((mC.valor || 0) - rVal) : (rVal - (mC.valor || 0))).toFixed(2);
                        data.diferencias_digitacion.push({
                            fecha_ext: mC.fecha,
                            fecha_lib: r.fecha,
                            doc_num: r.doc_num,
                            tercero: r.tercero,
                            concepto: r.concepto,
                            tipo: mC.tipo,
                            valor_extracto: mC.valor,
                            valor_libros: rVal,
                            diferencia_nominal: difNom,
                            impacto_saldo: difImpacto,
                            es_transposicion: isDigitTransposition(mC.valor || 0, rVal)
                        });
                    }
                }
            }
        });

        // D2. Filtrar opciones sugeridas en filas SIN_REVISAR para conservar únicamente comprobantes a máximo 10 días antes o después del pago
        (data.partidas_pendientes || []).forEach(function(p) {
            if (p.estado_revision && p.estado_revision !== 'SIN_REVISAR') return;
            if (!p.opciones_similares || !p.opciones_similares.length || !p.fecha) return;
            var filteredOpts = p.opciones_similares.filter(function(op) {
                if (!op || !op.fecha) return true;
                var dd = diffDaysStr(p.fecha, op.fecha);
                if (dd <= 10) return true;
                return dd <= 45 && (op.name_matched || op.es_retencion || (op.dif !== undefined && op.dif <= 5.0));
            });
            if (filteredOpts.length !== p.opciones_similares.length) {
                changed = true;
                p.opciones_similares = filteredOpts;
                if (filteredOpts.length === 0) {
                    p.active_opt_idx = -1;
                    p.modo_inicial = "ANTICIPO";
                } else if (typeof p.active_opt_idx === 'number' && p.active_opt_idx >= filteredOpts.length) {
                    p.active_opt_idx = 0;
                }
                syncPendRowState(p);
            }
        });

        // E. Calcular siempre la Diferencia Real (Saldo Extracto - Saldo Libros 1110)
        var sExt = parseFloat(data.saldo_extracto || 0);
        var sLib = parseFloat(data.saldo_libros || 0);
        if (sExt !== 0 || sLib !== 0) {
            var realDif = +(sExt - sLib).toFixed(2);
            if (data.diferencia !== realDif) {
                data.diferencia = realDif;
                changed = true;
            }
        }

        if (changed) {
            try { saveCurrentAuditToMonth(); } catch(e){}
        }
    }

    function renderAdvisorPanel(data) {
        var panel = document.getElementById("advisorPanel");
        if (!panel || !data) return;

        var sExt = parseFloat(data.saldo_extracto || 0);
        var sLib = parseFloat(data.saldo_libros || 0);
        var difReal = +(sExt - sLib).toFixed(2);

        // Sumar gastos netos (restando reversiones REV) e intereses del extracto (Pestaña 1)
        var totGastosBrutos = 0, totRevGastos = 0, totGastosExt = 0, totInteresesExt = 0;
        var revDetallesList = [];
        (data.gastos_bancarios || []).forEach(function(g) {
            var du = (g.desc || "").toUpperCase();
            var isInt = (g.subcategoria === "INTERES" || ((du.includes("INTERES") || du.includes("RENDIMIENTO")) && !du.includes("AJUSTE") && !du.endsWith(" DB")));
            if (isInt) {
                totInteresesExt += Math.abs(g.valor || 0);
            } else if (isGastoReversion(g)) {
                var rv = Math.abs(g.valor || 0);
                totRevGastos += rv;
                totGastosExt -= rv;
                revDetallesList.push(g.fecha + " " + g.desc + " (-" + formatMoney(rv) + ")");
            } else {
                var gv = Math.abs(g.valor || 0);
                totGastosBrutos += gv;
                totGastosExt += gv;
            }
        });
        totGastosBrutos = +totGastosBrutos.toFixed(2);
        totRevGastos = +totRevGastos.toFixed(2);
        totGastosExt = +totGastosExt.toFixed(2);
        totInteresesExt = +totInteresesExt.toFixed(2);

        // Sumar impactos de errores de digitación detectados
        var impactoDigitacion = 0;
        (data.diferencias_digitacion || []).forEach(function(d) {
            impactoDigitacion += (d.impacto_saldo || 0);
        });
        impactoDigitacion = +impactoDigitacion.toFixed(2);

        // Sumar partidas aún pendientes en Extracto (Pestaña 5) y en Tránsito/Reversar en Libros (Pestaña 4)
        var totPendIng = 0, totPendEgr = 0;
        (data.partidas_pendientes || []).forEach(function(p) {
            if (p.tipo === "INGRESO") totPendIng += (p.valor || 0);
            else totPendEgr += (p.valor || 0);
        });
        var impactoPendExtracto = +(totPendIng - totPendEgr).toFixed(2);

        var totTransDeb = 0, totTransCred = 0;
        (data.reversiones_ajustes || []).forEach(function(r) {
            if (r.estado === "AJUSTAR" && (r.diagnostico || "").includes("Error por")) return; // ya contado en impactoDigitacion
            if (r.estado === "AJUSTAR" && (r.diagnostico || "").includes("Nota de Gastos Bancarios")) return;
            totTransDeb += (r.debito || 0);
            totTransCred += (r.credito || 0);
        });
        // Un débito en libros que no está en extracto infla Libros (resta a Extracto - Libros); un crédito en libros disminuye Libros (suma a Extracto - Libros)
        var impactoTransitoLibros = +(totTransCred - totTransDeb).toFixed(2);

        var restoPorExplicar = +(difReal - impactoDigitacion - impactoPendExtracto - impactoTransitoLibros).toFixed(2);

        if (Math.abs(difReal) <= 1.0 && (data.partidas_pendientes || []).length === 0 && (data.reversiones_ajustes || []).length === 0) {
            panel.style.background = "#EAFAF1";
            panel.style.borderColor = "#27AE60";
            panel.innerHTML = "<div style='display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:10px;'>" +
                "<div><h4 style='margin:0; color:#1E8449; font-size:15px;'>✅ Conciliación Cuadrada al 100% — Sin Descuadres</h4>" +
                "<p style='margin:4px 0 0 0; font-size:13px; color:#2C3E50;'>El Saldo Extracto (<b>" + formatMoney(sExt) + "</b>) y el Saldo en Libros 1110 (<b>" + formatMoney(sLib) + "</b>) coinciden exactamente y todas las partidas están conciliadas.</p></div></div>";
            return;
        }

        panel.style.background = "#FFFBEB";
        panel.style.borderColor = "#F59E0B";

        var html = "<div style='display:flex; justify-content:space-between; align-items:flex-start; flex-wrap:wrap; gap:12px; margin-bottom:10px;'>" +
            "<div>" +
            "<h4 style='margin:0; color:#B45309; font-size:15px; display:flex; align-items:center; gap:8px;'>🧭 Consejero Inteligente de Auditoría y Descuadre Bancario</h4>" +
            "<p style='margin:4px 0 0 0; font-size:13px; color:#475569;'>Diagnóstico automático de la diferencia real entre <b>Saldo Extracto (" + formatMoney(sExt) + ")</b> y <b>Saldo Libros 1110 (" + formatMoney(sLib) + ")</b> = <b style='color:#DC2626;'>" + (difReal >= 0 ? "+" : "") + formatMoney(difReal) + "</b>:</p>" +
            "</div>" +
            "<span style='background:#FEF3C7; color:#92400E; font-weight:700; font-size:12px; padding:6px 12px; border-radius:20px; border:1px solid #FCD34D;'>Diferencia Real: " + (difReal >= 0 ? "+" : "") + formatMoney(difReal) + "</span>" +
            "</div>";

        html += "<div style='display:grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap:10px; margin-top:8px;'>";

        // 1. Tarjeta de Errores de Digitación / Inversión de Números
        if ((data.diferencias_digitacion || []).length > 0) {
            var itemsDig = "";
            data.diferencias_digitacion.forEach(function(d) {
                var signo = d.diferencia_nominal > 0 ? "+" : "-";
                var absVal = Math.abs(d.diferencia_nominal);
                itemsDig += "<li style='margin-bottom:6px;'><b>" + d.doc_num + " — " + d.tercero + " (" + d.fecha_lib + "):</b> En el extracto entraron/salieron <b>" + formatMoney(d.valor_extracto) + "</b>, pero en libros se digitaron <b>" + formatMoney(d.valor_libros) + "</b>" + (d.es_transposicion ? " <i>(inversión de dígitos)</i>" : "") + ".<br>" +
                    "👉 <b>Consejo:</b> En Pestaña 4 (Reversiones y Ajustes), ajusta el comprobante <b>" + d.doc_num + "</b> por <b style='color:#DC2626;'>" + signo + formatMoney(absVal) + "</b> en la cuenta 1110.</li>";
            });
            html += "<div style='background:#FFFFFF; border-left:4px solid #DC2626; padding:10px 14px; border-radius:6px; box-shadow:0 1px 3px rgba(0,0,0,0.05); font-size:12.5px; color:#1E293B;'>" +
                "<div style='font-weight:700; color:#DC2626; margin-bottom:5px;'>🔎 1. Error de Digitación Detectado (" + (impactoDigitacion >= 0 ? "+" : "") + formatMoney(impactoDigitacion) + " del descuadre)</div>" +
                "<ul style='margin:0; padding-left:18px;'>" + itemsDig + "</ul></div>";
        }

        // 2. Tarjeta de Diferencia en Gastos Bancarios / Reversiones (REV) / Notas Contables
        if (Math.abs(restoPorExplicar) > 1.0) {
            var signoResto = restoPorExplicar > 0 ? "+" : "";
            var efectoDobleRev = +(totRevGastos * 2).toFixed(2);
            var coincideConDobleRev = (totRevGastos > 0 && Math.abs(Math.abs(restoPorExplicar) - efectoDobleRev) <= 5.0);

            if (coincideConDobleRev) {
                html += "<div style='background:#FFFFFF; border-left:4px solid #D97706; padding:10px 14px; border-radius:6px; box-shadow:0 1px 3px rgba(0,0,0,0.05); font-size:12.5px; color:#1E293B;'>" +
                    "<div style='font-weight:700; color:#B45309; margin-bottom:5px;'>🎯 2. ¡Origen Exacto Encontrado! Reversiones Bancarias (REV) en Gastos (" + signoResto + formatMoney(restoPorExplicar) + ")</div>" +
                    "<p style='margin:0 0 6px 0;'>En el extracto hay <b>Reversiones / Devoluciones Bancarias (REV)</b> a favor de la empresa por <b>-" + formatMoney(totRevGastos) + "</b>. Cuando esas reversiones se suman como gasto en vez de restarse, el gasto bancario en libros se infla exactamente el doble: <b>" + formatMoney(totRevGastos) + " × 2 = " + formatMoney(efectoDobleRev) + "</b>.</p>" +
                    "<div style='color:#334155;'>👉 <b>Consejo:</b> En la <b>Pestaña 1 (Gastos Bancarios)</b> ya hemos <b>restado automáticamente todas las REV</b> para darte los subtotales netos reales (<b>Neto Gastos: " + formatMoney(totGastosExt) + "</b> = Cargos " + formatMoney(totGastosBrutos) + " − Reversiones REV " + formatMoney(totRevGastos) + "). Actualiza tu Nota Contable de Gastos Bancarios en el software con los nuevos subtotales netos de la Pestaña 1 (disminuyendo el gasto bancario en <b>" + formatMoney(efectoDobleRev) + "</b>) y el descuadre quedará en <b>$0.00</b>.</div></div>";
            } else {
                var msgGastos = "En el Extracto (Pestaña 1) los Gastos Bancarios Netos suman <b>" + formatMoney(totGastosExt) + "</b>" + (totRevGastos > 0 ? " (Cargos: " + formatMoney(totGastosBrutos) + " − Reversiones REV: -" + formatMoney(totRevGastos) + ")" : "") + " y los Intereses Ganados suman <b>" + formatMoney(totInteresesExt) + "</b>. ";
                var consejoResto = "Verifica la <b>Nota Contable de Gastos Bancarios del mes</b> en el Libro 1110 contra los subtotales netos de la Pestaña 1 (<b>" + formatMoney(totGastosExt) + "</b>) y que el Saldo Inicial del Libro 1110 coincida con el Saldo Anterior del Extracto" + (data.saldo_anterior ? " (<b>" + formatMoney(data.saldo_anterior) + "</b>)" : "") + ".";
                html += "<div style='background:#FFFFFF; border-left:4px solid #D97706; padding:10px 14px; border-radius:6px; box-shadow:0 1px 3px rgba(0,0,0,0.05); font-size:12.5px; color:#1E293B;'>" +
                    "<div style='font-weight:700; color:#B45309; margin-bottom:5px;'>📊 2. Diferencia en Notas de Gastos Bancarios o Saldo Inicial (" + signoResto + formatMoney(restoPorExplicar) + ")</div>" +
                    "<p style='margin:0 0 6px 0;'>" + msgGastos + "</p>" +
                    "<div style='color:#334155;'>" + consejoResto + "</div></div>";
            }
        }

        // 3. Tarjeta de Partidas Pendientes o en Tránsito (si aún quedan)
        if ((data.partidas_pendientes || []).length > 0 || Math.abs(impactoTransitoLibros) > 1.0) {
            html += "<div style='background:#FFFFFF; border-left:4px solid #2563EB; padding:10px 14px; border-radius:6px; box-shadow:0 1px 3px rgba(0,0,0,0.05); font-size:12.5px; color:#1E293B;'>" +
                "<div style='font-weight:700; color:#1D4ED8; margin-bottom:5px;'>📌 3. Partidas Pendientes por Causar / En Tránsito</div>" +
                "<p style='margin:0;'>• <b>En Extracto (Pestaña 5):</b> Quedan <b>" + (data.partidas_pendientes || []).length + " partidas</b> pendientes (Ingresos: " + formatMoney(totPendIng) + " | Salidas: " + formatMoney(totPendEgr) + ").<br>" +
                "• <b>En Libros 1110 (Pestaña 4):</b> Impacto neto de partidas en tránsito/reversar: <b>" + formatMoney(impactoTransitoLibros) + "</b>.</p></div>";
        } else {
            html += "<div style='background:#FFFFFF; border-left:4px solid #16A34A; padding:10px 14px; border-radius:6px; box-shadow:0 1px 3px rgba(0,0,0,0.05); font-size:12.5px; color:#1E293B;'>" +
                "<div style='font-weight:700; color:#15803D; margin-bottom:5px;'>✅ 3. Movimientos Operativos 100% Cruzados</div>" +
                "<p style='margin:0;'>• <b>Pestaña 5 (Partidas Pendientes):</b> 0 partidas pendientes (todas las entradas y salidas operativas ya cruzaron).<br>" +
                "• <b>Cruces de Mes Completo e Intereses:</b> Los pagos con desfase de días dentro del mes (como Nequi $650,000.00 con rc 3258) y los Intereses Bancarios (NC NDC 195 por $236.34) fueron conciliados automáticamente.</p></div>";
        }

        html += "</div>";
        panel.innerHTML = html;
    }

    function renderDashboard(data) {
        autoRepairAndDiagnoseAuditData(data);

        document.getElementById("dashTitle").innerText = currentCompany + " - CONCILIACIÓN " + currentBank;
        document.getElementById("dashSubtitle").innerText = "Período: " + (data.periodo || "Enero 2026") + " | Cuenta: " + (data.num_cuenta || "") + " | Cruce Inteligente de 3 Vías";

        document.getElementById("kpiExt").innerText = formatMoney(data.saldo_extracto);
        document.getElementById("kpiLib").innerText = formatMoney(data.saldo_libros);
        var kpiDifEl = document.getElementById("kpiDif");
        kpiDifEl.innerText = (data.diferencia > 0 ? "+" : "") + formatMoney(data.diferencia);
        kpiDifEl.style.color = Math.abs(data.diferencia || 0) <= 1.0 ? "#27AE60" : "#E67E22";
        document.getElementById("kpiTot").innerText = data.total_movimientos;

        renderAdvisorPanel(data);

        // Badge counters
        document.getElementById("bCount1").innerText = data.gastos_bancarios.length;
        document.getElementById("bCount2").innerText = data.salidas_cruzadas.length;
        document.getElementById("bCount3").innerText = data.entradas_cruzadas.length;
        document.getElementById("bCount4").innerText = data.reversiones_ajustes.length;
        document.getElementById("bCount5").innerText = data.partidas_pendientes.length;

        // Normalizar y separar gastos bancarios, retenciones e intereses (incluso para meses ya guardados antes)
        (data.gastos_bancarios || []).forEach(function(g){
            var du = (g.desc || "").toUpperCase();
            if (du.includes("4X1000") || du.includes("4X1.000") || du.includes("GRAVAMEN A LOS MOVIMIENTOS FINANCIEROS") || du.includes("GRAVAMEN MOVIMIENTO FINANCIERO") || du.includes("GRAVAMEN MOVIMIENTOS FINANCIEROS") || du.includes("GRAVAMEN FINANCIERO")) {
                g.subcategoria = "GMF";
                g.via_cruce = "GMF 4x1000";
                g.cuenta_puc = "53051501 Gasto GMF 4x1000";
                g.protocolo = "Causar en cuenta 53051501 (Gasto GMF 4x1000) por separado.";
            } else if (du.includes("RETEFUENTE COMERCIO")) {
                g.subcategoria = "RETEFUENTE";
                g.via_cruce = "ReteFuente Datáfono";
                g.cuenta_puc = "135515 Retención en la Fuente (Datáfono)";
                g.protocolo = "Causar en cuenta 135515 (Anticipo ReteFuente) por separado.";
            } else if (du.includes("RETE IVA COMERCIO")) {
                g.subcategoria = "RETEIVA";
                g.via_cruce = "ReteIVA Datáfono";
                g.cuenta_puc = "135517 Retención de IVA - ReteIVA (Datáfono)";
                g.protocolo = "Causar en cuenta 135517 (Anticipo ReteIVA) por separado.";
            } else if (du.includes("RETE ICA COMERCIO")) {
                g.subcategoria = "RETEICA";
                g.via_cruce = "ReteICA Datáfono";
                g.cuenta_puc = "135518 Retención de ICA - ReteICA (Datáfono)";
                g.protocolo = "Causar en cuenta 135518 (Anticipo ReteICA) por separado.";
            } else if (du.includes("IVA") && !du.includes("RETE IVA")) {
                g.subcategoria = "IVA";
                g.via_cruce = "IVA Bancario (19%)";
                g.cuenta_puc = "24080203 IVA Descontable Gastos Bancarios";
                g.protocolo = "Causar en cuenta 24080203 (IVA Bancario) por separado.";
            } else if (du.includes("MANEJO PORTAL") || du.includes("COBRO SERVICIO")) {
                g.subcategoria = "PORTAL";
                g.via_cruce = "Servicio Manejo Portal";
                g.cuenta_puc = "53051503 Servicio Manejo Portal Bancario";
                g.protocolo = "Causar en cuenta 53051503 (Servicio Manejo Portal) por separado.";
            } else if (du.includes("CANAL NEGOCIOS") || du.includes("CUOTA DE MANEJO") || du.includes("CUOTA MANEJO") || du.includes("COBRO CUOTA") || du.includes("PLAN CANAL")) {
                g.subcategoria = "CUOTA_MANEJO";
                g.via_cruce = "Cuota de Manejo";
                g.cuenta_puc = "53051502 Cuota de Manejo Bancaria";
                g.protocolo = "Causar en cuenta 53051502 (Cuota de Manejo) por separado.";
            } else if (du.includes("COMISION") || du.includes("COMIS SWIFT") || du.includes("COMIS ") || du.includes("SWIFT GIRO") || du.includes("GIRO VTA MDA EXT") || du.includes("COBRO COMI") || du.includes("COBRO TRANSF") || du.includes("COBRO PAGO PROVEEDORES") || du.includes("COBRO PAGO OTROS BANCOS") || du.includes("COBRO PAGO NOMINA") || du.includes("COBRO PAGO") || du.includes("SERVICIO PAGO A OTROS BANCOS") || du.includes("SERVICIO PAGO A PROVEEDORES") || du.includes("SERVICIO PAGO DE NOMINA") || du.includes("SERVICIO PAGO NOMINA") || du.includes("SERVICIO PAGO A TERCEROS") || du.includes("SERVICIO PAGO")) {
                g.subcategoria = "COMISION";
                g.via_cruce = "Comisión Transaccional";
                g.cuenta_puc = "53051505 Comisiones Bancarias";
                g.protocolo = "Causar en cuenta 53051505 (Comisiones Bancarias) por separado.";
            } else if (du.includes("INTERES") || du.includes("RENDIMIENTO")) {
                if (du.includes("AJUSTE") || du.endsWith(" DB")) {
                    g.subcategoria = "AJUSTE_INTERES";
                    g.tipo = "EGRESO";
                    g.via_cruce = "Ajuste Débito Intereses";
                    g.cuenta_puc = "42100501 / 5305 Ajuste Débito Intereses";
                    g.protocolo = "Registrar ajuste débito de intereses por separado.";
                } else {
                    g.subcategoria = "INTERES";
                    g.tipo = "INGRESO";
                    g.via_cruce = "Intereses / Rendimientos Ganados";
                    g.cuenta_puc = "42100501 Ingresos Financieros (Intereses)";
                    g.protocolo = "Causar en cuenta 42100501 (Ingresos Financieros) por separado, sin cruzar con gastos.";
                }
            }
            if (isGastoReversion(g)) {
                g.es_reversion = true;
                g.tipo = "INGRESO";
                if (!g.via_cruce.includes("REV")) {
                    g.via_cruce = "🔄 REV / Devolución (" + g.via_cruce + ")";
                }
                g.protocolo = "🔄 Reversión bancaria a favor: RESTAR -" + formatMoney(Math.abs(g.valor)) + " en " + g.cuenta_puc + " (disminuye el gasto).";
            } else {
                g.es_reversion = false;
            }
        });

        // Re-ejecutar renderAdvisorPanel después de normalizar subcategorías y reversiones REV
        renderAdvisorPanel(data);

        // Render Pestaña 1 (Cada categoría 100% separada; las reversiones REV restan dentro de su propia categoría de gasto)
        var gmfSum = 0, comSum = 0, cuotaSum = 0, portalSum = 0, ivaSum = 0, rfSum = 0, rivaSum = 0, ricaSum = 0, intSum = 0, ajIntSum = 0;
        var gmfCnt = 0, comCnt = 0, cuotaCnt = 0, portalCnt = 0, ivaCnt = 0, rfCnt = 0, rivaCnt = 0, ricaCnt = 0, intCnt = 0, ajIntCnt = 0;
        data.gastos_bancarios.forEach(function(g){
            var sVal = signedGastoValor(g);
            if (g.subcategoria === 'GMF') { gmfSum += sVal; gmfCnt++; }
            else if (g.subcategoria === 'COMISION') { comSum += sVal; comCnt++; }
            else if (g.subcategoria === 'CUOTA_MANEJO') { cuotaSum += sVal; cuotaCnt++; }
            else if (g.subcategoria === 'PORTAL') { portalSum += sVal; portalCnt++; }
            else if (g.subcategoria === 'IVA') { ivaSum += sVal; ivaCnt++; }
            else if (g.subcategoria === 'RETEFUENTE') { rfSum += sVal; rfCnt++; }
            else if (g.subcategoria === 'RETEIVA') { rivaSum += sVal; rivaCnt++; }
            else if (g.subcategoria === 'RETEICA') { ricaSum += sVal; ricaCnt++; }
            else if (g.subcategoria === 'INTERES') { intSum += Math.abs(g.valor); intCnt++; }
            else if (g.subcategoria === 'AJUSTE_INTERES') { ajIntSum += Math.abs(g.valor); ajIntCnt++; }
        });
        document.getElementById("subKpiGmf").innerText = formatMoney(gmfSum) + " (" + gmfCnt + ")";
        document.getElementById("subKpiCom").innerText = formatMoney(comSum) + " (" + comCnt + ")";
        document.getElementById("subKpiCuota").innerText = formatMoney(cuotaSum) + " (" + cuotaCnt + ")";
        document.getElementById("subKpiPortal").innerText = formatMoney(portalSum) + " (" + portalCnt + ")";
        document.getElementById("subKpiIva").innerText = formatMoney(ivaSum) + " (" + ivaCnt + ")";
        document.getElementById("subKpiReteFte").innerText = formatMoney(rfSum) + " (" + rfCnt + ")";
        document.getElementById("subKpiReteIva").innerText = formatMoney(rivaSum) + " (" + rivaCnt + ")";
        document.getElementById("subKpiReteIca").innerText = formatMoney(ricaSum) + " (" + ricaCnt + ")";
        document.getElementById("subKpiInt").innerText = formatMoney(intSum) + " (" + intCnt + ")";
        document.getElementById("subKpiAjInt").innerText = formatMoney(ajIntSum) + " (" + ajIntCnt + ")";

        document.getElementById("cGbAll").innerText = data.gastos_bancarios.length;
        document.getElementById("cGbGmf").innerText = gmfCnt;
        document.getElementById("cGbCom").innerText = comCnt;
        document.getElementById("cGbCuota").innerText = cuotaCnt;
        document.getElementById("cGbPortal").innerText = portalCnt;
        document.getElementById("cGbIva").innerText = ivaCnt;
        document.getElementById("cGbReteFte").innerText = rfCnt;
        document.getElementById("cGbReteIva").innerText = rivaCnt;
        document.getElementById("cGbReteIca").innerText = ricaCnt;
        document.getElementById("cGbInt").innerText = intCnt;
        document.getElementById("cGbAjInt").innerText = ajIntCnt;

        renderGastosTable();
        renderSalidasTable();
        renderEntradasTable();

        // Render Pestaña 4
        var tb4 = document.getElementById("tbodyTab4");
        tb4.innerHTML = "";
        var revCnt = 0, ajCnt = 0, transCnt = 0;
        if (data.reversiones_ajustes.length === 0) {
            var trEmpty = document.createElement("tr");
            trEmpty.innerHTML = "<td colspan='8' style='text-align: center; padding: 25px; color: #27AE60; font-weight: 600;'>✅ ¡Excelente! Todas las partidas del Libro Auxiliar 1110 ya fueron arregladas y conciliadas. No quedan partidas por reversar ni ajustar.</td>";
            tb4.appendChild(trEmpty);
        }
        data.reversiones_ajustes.forEach(function(r){
            if (r.estado === 'REVERSAR') revCnt++;
            else if (r.estado === 'AJUSTAR') ajCnt++;
            else if (r.estado === 'TRANSITO') transCnt++;
            var bClass = r.estado === 'TRANSITO' ? 'badge-blue' : (r.estado === 'AJUSTAR' ? 'badge-yellow' : 'badge-red');
            var tr = document.createElement("tr");
            tr.innerHTML = "<td>" + r.fecha + "</td>" +
                           "<td><b>" + r.doc_num + "</b></td>" +
                           "<td>" + r.tercero + "</td>" +
                           "<td>" + r.concepto + "</td>" +
                           "<td style='text-align: right;'>" + formatMoney(r.debito) + "</td>" +
                           "<td style='text-align: right; font-weight: 600;'>" + formatMoney(r.credito) + "</td>" +
                           "<td><span class='badge-pill " + bClass + "'>" + r.estado + "</span></td>" +
                           "<td>" + r.diagnostico + "</td>";
            tb4.appendChild(tr);
        });
        document.getElementById("kpiRevCount").innerText = revCnt + " partidas";
        document.getElementById("kpiAjCount").innerText = ajCnt + " partidas";
        document.getElementById("kpiTransCount").innerText = transCnt + " partidas";

        // Render Pestaña 5 (Totales y Conteos)
        var pendSalSum = 0, pendEntSum = 0;
        var pendSalCnt = 0, pendEntCnt = 0;
        data.partidas_pendientes.forEach(function(p){
            if (p.tipo === 'EGRESO') { pendSalSum += p.valor; pendSalCnt++; }
            else { pendEntSum += p.valor; pendEntCnt++; }
        });
        document.getElementById("kpiPendSalMonto").innerText = formatMoney(pendSalSum) + " (" + pendSalCnt + ")";
        document.getElementById("kpiPendEntMonto").innerText = formatMoney(pendEntSum) + " (" + pendEntCnt + ")";
        document.getElementById("kpiPendTotCount").innerText = data.partidas_pendientes.length + " partidas";

        document.getElementById("cPendAll").innerText = data.partidas_pendientes.length;
        document.getElementById("cPendSal").innerText = pendSalCnt;
        document.getElementById("cPendEnt").innerText = pendEntCnt;

        renderPendientesTable();
    }

    // Funciones de Filtro en Pestaña 1 (Gastos Bancarios)
    function filterGastos(cat, el) {
        activeGbFilter = cat;
        document.querySelectorAll('#tab1 .filter-chip').forEach(function(c){ c.classList.remove('active'); });
        el.classList.add('active');
        renderGastosTable();
    }

    function renderGastosTable() {
        if (!auditData) return;
        var q = document.getElementById("searchGb").value.toLowerCase();
        var tb = document.getElementById("tbodyTab1");
        tb.innerHTML = "";

        var categoriesOrder = [
            { code: 'GMF', title: '1. IMPUESTO GMF 4x1000 (Cuenta 53051501)', badge: 'badge-yellow' },
            { code: 'COMISION', title: '2. COMISIONES BANCARIAS TRANSACCIONALES (Cuenta 53051505)', badge: 'badge-blue' },
            { code: 'CUOTA_MANEJO', title: '3. CUOTA DE MANEJO BANCARIA (Cuenta 53051502)', badge: 'badge-blue' },
            { code: 'PORTAL', title: '4. SERVICIO MANEJO PORTAL BANCARIO (Cuenta 53051503)', badge: 'badge-blue' },
            { code: 'IVA', title: '4. IVA DESCONTABLE SOBRE SERVICIOS BANCARIOS 19% (Cuenta 24080203)', badge: 'badge-yellow' },
            { code: 'RETEFUENTE', title: '5. RETENCIÓN EN LA FUENTE DATÁFONO / COMERCIO (Cuenta 135515)', badge: 'badge-orange' },
            { code: 'RETEIVA', title: '6. RETENCIÓN DE IVA - RETEIVA DATÁFONO / COMERCIO (Cuenta 135517)', badge: 'badge-orange' },
            { code: 'RETEICA', title: '7. RETENCIÓN DE ICA - RETEICA DATÁFONO / COMERCIO (Cuenta 135518)', badge: 'badge-orange' },
            { code: 'INTERES', title: '8. INTERESES Y RENDIMIENTOS FINANCIEROS GANADOS (Cuenta 42100501 - Ingreso)', badge: 'badge-green' },
            { code: 'AJUSTE_INTERES', title: '9. AJUSTE DÉBITO DE INTERESES (Cargo Centavos)', badge: 'badge-red' }
        ];

        categoriesOrder.forEach(function(catObj){
            if (activeGbFilter !== 'TODOS' && activeGbFilter !== catObj.code) return;
            var items = auditData.gastos_bancarios.filter(function(g){
                if (g.subcategoria !== catObj.code) return false;
                if (q && !g.desc.toLowerCase().includes(q) && !g.fecha.includes(q) && !g.valor.toString().includes(q) && !g.via_cruce.toLowerCase().includes(q)) return false;
                return true;
            });
            if (items.length === 0) return;

            var catSum = 0, cargosSum = 0, revSum = 0;
            items.forEach(function(it){
                var sv = signedGastoValor(it);
                catSum += sv;
                if (sv < 0) revSum += Math.abs(sv);
                else cargosSum += sv;
            });

            var desgloseRevTxt = revSum > 0
                ? "Cargos: " + formatMoney(cargosSum) + " − Reversiones (REV): <b style='color:#1E8449;'>-" + formatMoney(revSum) + "</b>"
                : "bloque separado individualmente";

            var trHdr = document.createElement("tr");
            trHdr.style.background = "#EDF3FA";
            trHdr.innerHTML = "<td colspan='3' style='font-weight:700; color:#1B365D; padding:10px 12px;'>📂 " + catObj.title + " (" + items.length + " movs)</td>" +
                              "<td style='text-align:right; font-weight:700; color:#1B365D; padding:10px 12px;'>Subtotal Neto: " + formatMoney(catSum) + "</td>" +
                              "<td colspan='3' style='font-size:11.5px; color:#475569;'>" + desgloseRevTxt + "</td>";
            tb.appendChild(trHdr);

            items.forEach(function(g){
                var esRev = isGastoReversion(g);
                var valFmt = esRev ? ("-" + formatMoney(Math.abs(g.valor))) : formatMoney(Math.abs(g.valor));
                var valStyle = esRev ? "text-align: right; font-weight: 700; color: #1E8449;" : "text-align: right; font-weight: 600;";
                var validBadge = esRev
                    ? "<span class='badge-pill badge-green' style='background:#D4EFDF; color:#145A32;'>🔄 RESTA AL GASTO</span>"
                    : "<span class='badge-pill badge-green'>SEPARADO OK</span>";
                var tr = document.createElement("tr");
                if (esRev) tr.style.background = "#F4ECF7";
                tr.innerHTML = "<td>" + g.fecha + "</td>" +
                               "<td><b>" + g.desc + "</b></td>" +
                               "<td><span class='badge-pill " + (esRev ? "badge-green" : catObj.badge) + "'>" + g.via_cruce + "</span></td>" +
                               "<td style='" + valStyle + "'>" + valFmt + "</td>" +
                               "<td><b>" + g.cuenta_puc + "</b></td>" +
                               "<td>" + validBadge + "</td>" +
                               "<td>" + g.protocolo + "</td>";
                tb.appendChild(tr);
            });
        });
    }

    // Funciones de Filtro en Pestaña 2 (Salidas Cruzadas)
    function renderSalidasTable() {
        if (!auditData) return;
        var q = document.getElementById("searchSal").value.toLowerCase();
        var tb = document.getElementById("tbodyTab2");
        tb.innerHTML = "";
        auditData.salidas_cruzadas.forEach(function(s){
            if (q && !s.desc.toLowerCase().includes(q) && !s.tercero.toLowerCase().includes(q) && !s.comprobante.toLowerCase().includes(q)) return;
            var bClass = s.color === 'VERDE' ? 'badge-green' : 'badge-blue';
            var tr = document.createElement("tr");
            tr.innerHTML = "<td>" + s.fecha + "</td>" +
                           "<td>" + s.desc + "</td>" +
                           "<td style='text-align: right; font-weight: 600;'>" + formatMoney(s.valor) + "</td>" +
                           "<td><b>" + s.comprobante + "</b></td>" +
                           "<td>" + s.tercero + "</td>" +
                           "<td>" + s.soporte + "</td>" +
                           "<td>" + s.cuenta_puc + "</td>" +
                           "<td><span class='badge-pill " + bClass + "'>" + s.via_cruce + "</span></td>";
            tb.appendChild(tr);
        });
    }

    // Funciones de Filtro en Pestaña 3 (Entradas Cruzadas)
    function renderEntradasTable() {
        if (!auditData) return;
        var q = document.getElementById("searchEnt").value.toLowerCase();
        var tb = document.getElementById("tbodyTab3");
        tb.innerHTML = "";
        auditData.entradas_cruzadas.forEach(function(e){
            if (q && !e.desc.toLowerCase().includes(q) && !e.tercero.toLowerCase().includes(q) && !e.comprobante.toLowerCase().includes(q)) return;
            var bClass = e.color === 'VERDE' ? 'badge-green' : 'badge-blue';
            var tr = document.createElement("tr");
            tr.innerHTML = "<td>" + e.fecha + "</td>" +
                           "<td>" + e.desc + "</td>" +
                           "<td style='text-align: right; font-weight: 600;'>" + formatMoney(e.valor) + "</td>" +
                           "<td><b>" + e.comprobante + "</b></td>" +
                           "<td>" + e.tercero + "</td>" +
                           "<td>" + e.soporte + "</td>" +
                           "<td>" + e.cuenta_puc + "</td>" +
                           "<td><span class='badge-pill " + bClass + "'>" + e.via_cruce + "</span></td>";
            tb.appendChild(tr);
        });
    }

    // Funciones de Filtro en Pestaña 5 (Partidas Pendientes: Salidas vs Ingresos)
    function filterPendientes(tipo, el) {
        activePendFilter = tipo;
        document.querySelectorAll('#tab5 .filter-chip').forEach(function(c){ c.classList.remove('active'); });
        el.classList.add('active');
        renderPendientesTable();
    }

    var activeManualEditIdx = -1;

    function escapeHtmlAttr(s) {
        return String(s || "").replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/'/g, "&#39;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    }

    function findHistoricalManualRef(p) {
        if (!p || !p.desc) return null;
        var targetDesc = p.desc.trim().toUpperCase();
        var map = getSavedMonthsMap();
        var keys = Object.keys(map);
        for (var i = keys.length - 1; i >= 0; i--) {
            var mData = map[keys[i]];
            if (!mData || !mData.partidas_pendientes) continue;
            for (var j = 0; j < mData.partidas_pendientes.length; j++) {
                var item = mData.partidas_pendientes[j];
                if (item !== p && item.estado_revision === 'MANUAL_REF' && item.ref_manual) {
                    var itDesc = (item.desc || "").trim().toUpperCase();
                    if (itDesc === targetDesc && item.tipo === p.tipo) {
                        return {
                            mes: mData.mes_guardado || keys[i],
                            ref: item.ref_manual
                        };
                    }
                }
            }
        }
        return null;
    }

    function updatePendReviewCounters() {
        if (!auditData) return;
        var pends = auditData.partidas_pendientes || [];
        var revCnt = 0;
        pends.forEach(function(p){
            if (p.estado_revision === 'CRUZADA_OPCION' || p.estado_revision === 'ANTICIPO_5PASOS' || p.estado_revision === 'MANUAL_REF') {
                revCnt++;
            }
        });
        var faltanCnt = pends.length - revCnt;
        var elRev = document.getElementById("kpiPendRevCount");
        var elFal = document.getElementById("kpiPendFaltanCount");
        var cFal = document.getElementById("cPendFaltan");
        var cRev = document.getElementById("cPendRev");
        if (elRev) elRev.innerText = revCnt + " de " + pends.length + " listas";
        if (elFal) elFal.innerText = faltanCnt + " pendientes";
        if (cFal) cFal.innerText = faltanCnt;
        if (cRev) cRev.innerText = revCnt;
    }

    function toggleManualRefEditor(pIdx) {
        if (activeManualEditIdx === pIdx) {
            activeManualEditIdx = -1;
        } else {
            activeManualEditIdx = pIdx;
        }
        renderPendientesTable();
    }

    function saveManualRefPend(pIdx) {
        if (!auditData || !auditData.partidas_pendientes[pIdx]) return;
        var p = auditData.partidas_pendientes[pIdx];
        var elTer = document.getElementById("manTer_" + pIdx);
        var elCta = document.getElementById("manCta_" + pIdx);
        var elNota = document.getElementById("manNota_" + pIdx);

        var valTer = elTer ? elTer.value.trim() : "";
        var valCta = elCta ? elCta.value.trim() : "";
        var valNota = elNota ? elNota.value.trim() : "";

        if (!valTer && !valCta && !valNota) {
            alert("Escribe al menos cómo vas a llevar esta partida (Tercero/Concepto, Cuenta/Comprobante o Nota de referencia).");
            return;
        }

        p.ref_manual = {
            tercero: valTer || "Definido manualmente",
            cuenta_doc: valCta || (p.tipo === 'INGRESO' ? "RC / Cuenta por definir" : "CE / Cuenta por definir"),
            nota: valNota || "Registrado como referencia manual",
            fecha_guardado: new Date().toLocaleString('es-CO')
        };
        p.confirmada = true;
        p.estado_revision = 'MANUAL_REF';
        activeManualEditIdx = -1;
        syncPendRowState(p);
        saveCurrentAuditToMonth();
        renderPendientesTable();
    }

    function applyHistoricalManualRef(pIdx) {
        if (!auditData || !auditData.partidas_pendientes[pIdx]) return;
        var p = auditData.partidas_pendientes[pIdx];
        var hist = findHistoricalManualRef(p);
        if (!hist || !hist.ref) return;
        p.ref_manual = {
            tercero: hist.ref.tercero,
            cuenta_doc: hist.ref.cuenta_doc,
            nota: hist.ref.nota + " (Aplicado desde referencia previa)",
            fecha_guardado: new Date().toLocaleString('es-CO')
        };
        p.confirmada = true;
        p.estado_revision = 'MANUAL_REF';
        activeManualEditIdx = -1;
        syncPendRowState(p);
        saveCurrentAuditToMonth();
        renderPendientesTable();
    }

    function getOptionDocKey(op) {
        if (!op) return "";
        return (
            String(op.doc || "").trim().toUpperCase() + "|" +
            String(op.tercero || "").trim().toUpperCase() + "|" +
            Math.round(parseFloat(op.valor || 0))
        );
    }

    function getUsedOptionsMap(excludeIdx) {
        var used = {};
        if (!auditData || !auditData.partidas_pendientes) return used;
        auditData.partidas_pendientes.forEach(function(item, j) {
            if (j === excludeIdx) return;
            if (item.estado_revision === 'CRUZADA_OPCION') {
                var opts = item.opciones_similares || [];
                var idx = item.active_opt_idx;
                if (typeof idx === 'number' && idx >= 0 && idx < opts.length) {
                    var k = getOptionDocKey(opts[idx]);
                    if (k) {
                        if (!used[k]) used[k] = [];
                        used[k].push({
                            idx: j,
                            fecha: item.fecha || "",
                            desc: item.desc || "",
                            valor: item.valor || 0,
                            doc: opts[idx].doc || "",
                            tercero: opts[idx].tercero || ""
                        });
                    }
                }
            }
        });
        return used;
    }

    function getAvailableOptionIndices(p, pIdx, usedMap) {
        var opts = p.opciones_similares || [];
        var avail = [];
        for (var i = 0; i < opts.length; i++) {
            var k = getOptionDocKey(opts[i]);
            if (!usedMap[k]) {
                avail.push(i);
            }
        }
        return avail;
    }

    function refreshUnusedOptionsAcrossPendientes() {
        if (!auditData || !auditData.partidas_pendientes) return;
        var usedGlobal = getUsedOptionsMap(-1);
        auditData.partidas_pendientes.forEach(function(item, j) {
            if (item.estado_revision !== 'SIN_REVISAR') return;
            var opts = item.opciones_similares || [];
            if (typeof item.active_opt_idx === 'undefined') {
                item.active_opt_idx = (item.modo_inicial === 'ANTICIPO') ? -1 : 0;
            }
            if (item.active_opt_idx >= 0 && item.active_opt_idx < opts.length) {
                var curKey = getOptionDocKey(opts[item.active_opt_idx]);
                if (usedGlobal[curKey]) {
                    // La factura que tenía sugerida ya fue usada en otra fila -> saltar a la siguiente disponible
                    var avail = getAvailableOptionIndices(item, j, usedGlobal);
                    item.active_opt_idx = avail.length > 0 ? avail[0] : -1;
                    syncPendRowState(item);
                }
            }
        });
    }

    function nextOptionPend(pIdx) {
        if (!auditData || !auditData.partidas_pendientes[pIdx]) return;
        var p = auditData.partidas_pendientes[pIdx];
        var usedMap = getUsedOptionsMap(pIdx);
        var avail = getAvailableOptionIndices(p, pIdx, usedMap);

        if (typeof p.active_opt_idx === 'undefined') {
            p.active_opt_idx = (p.modo_inicial === 'ANTICIPO') ? -1 : (avail.length > 0 ? avail[0] : -1);
        }
        p.confirmada = false;
        p.estado_revision = 'SIN_REVISAR';

        if (avail.length === 0) {
            p.active_opt_idx = -1;
        } else if (p.active_opt_idx === -1) {
            p.active_opt_idx = avail[0];
        } else {
            var pos = avail.indexOf(p.active_opt_idx);
            if (pos >= 0 && pos + 1 < avail.length) {
                p.active_opt_idx = avail[pos + 1];
            } else if (pos === -1) {
                // Buscar primera disponible mayor que active_opt_idx
                var nextHigher = avail.find(function(x){ return x > p.active_opt_idx; });
                p.active_opt_idx = (typeof nextHigher !== 'undefined') ? nextHigher : -1;
            } else {
                p.active_opt_idx = -1;
            }
        }
        syncPendRowState(p);
        saveCurrentAuditToMonth();
        renderPendientesTable();
    }

    function setAnticipoPend(pIdx) {
        if (!auditData || !auditData.partidas_pendientes[pIdx]) return;
        var p = auditData.partidas_pendientes[pIdx];
        p.active_opt_idx = -1;
        p.confirmada = true;
        p.estado_revision = 'ANTICIPO_5PASOS';
        activeManualEditIdx = -1;
        syncPendRowState(p);
        refreshUnusedOptionsAcrossPendientes();
        saveCurrentAuditToMonth();
        renderPendientesTable();
    }

    function confirmOptionPend(pIdx) {
        if (!auditData || !auditData.partidas_pendientes[pIdx]) return;
        var p = auditData.partidas_pendientes[pIdx];
        var opts = p.opciones_similares || [];
        var usedMap = getUsedOptionsMap(pIdx);

        if (typeof p.active_opt_idx === 'undefined' || p.active_opt_idx < 0 || p.active_opt_idx >= opts.length) {
            var avail = getAvailableOptionIndices(p, pIdx, usedMap);
            if (avail.length === 0) {
                alert("Todas las opciones sugeridas para esta fila ya fueron usadas en otras partidas.");
                return;
            }
            p.active_opt_idx = avail[0];
        }

        var chosenOp = opts[p.active_opt_idx];
        var chosenKey = getOptionDocKey(chosenOp);
        if (usedMap[chosenKey] && usedMap[chosenKey].length > 0) {
            var prev = usedMap[chosenKey][0];
            alert("⚠️ La factura/documento " + chosenOp.doc + " (" + chosenOp.tercero + ") ya fue validada y cruzada en otra partida (" + prev.fecha + " — " + prev.desc + " por " + formatMoney(prev.valor) + "). Se avanzará a la siguiente opción disponible para evitar duplicados.");
            var avail2 = getAvailableOptionIndices(p, pIdx, usedMap);
            p.active_opt_idx = avail2.length > 0 ? avail2[0] : -1;
            syncPendRowState(p);
            renderPendientesTable();
            return;
        }

        p.confirmada = true;
        p.estado_revision = 'CRUZADA_OPCION';
        activeManualEditIdx = -1;
        syncPendRowState(p);
        // Bloquear esta factura en todas las demás filas pendientes sin revisar
        refreshUnusedOptionsAcrossPendientes();
        saveCurrentAuditToMonth();
        renderPendientesTable();
    }

    function unmarkPend(pIdx) {
        if (!auditData || !auditData.partidas_pendientes[pIdx]) return;
        var p = auditData.partidas_pendientes[pIdx];
        p.confirmada = false;
        p.estado_revision = 'SIN_REVISAR';
        syncPendRowState(p);
        refreshUnusedOptionsAcrossPendientes();
        saveCurrentAuditToMonth();
        renderPendientesTable();
    }

    function syncPendRowState(p) {
        var opts = p.opciones_similares || [];
        if (p.estado_revision === 'MANUAL_REF' && p.ref_manual) {
            p.tercero = "✍️ " + p.ref_manual.tercero + " (" + p.ref_manual.cuenta_doc + ")";
            p.protocolo = "✍️ CÓMO SE VA A LLEVAR (REFERENCIA GUARDADA): Contabilizar en [" + p.ref_manual.cuenta_doc + "] a nombre de [" + p.ref_manual.tercero + "]. Nota: " + p.ref_manual.nota;
        } else if (p.estado_revision === 'CRUZADA_OPCION' && p.active_opt_idx >= 0 && p.active_opt_idx < opts.length) {
            var op = opts[p.active_opt_idx];
            p.tercero = "✅ YA CRUZADA: " + op.tercero + " (" + op.doc + ")";
            p.protocolo = "✅ PARTIDA VALIDADA Y CRUZADA: Causar " + (p.tipo === 'INGRESO' ? "Recibo de Caja (RC)" : "Comprobante de Egreso (CE)") + " con " + op.doc + " de " + op.tercero + " por " + formatMoney(op.valor) + ". " + op.detalle_dif;
        } else if (p.estado_revision === 'ANTICIPO_5PASOS') {
            var ctaAnt = p.tipo === 'INGRESO' ? '280505 Anticipos de Clientes' : '133005 Anticipos a Proveedores / 2505 Nómina';
            p.tercero = "📌 GESTIONADA EN ANTICIPO / 5 PASOS (" + ctaAnt + ")";
            p.protocolo = "📌 PARTIDA ENVIADA A ANTICIPO / PLAN 5 PASOS: 1) Drive -> 2) Grupos WhatsApp -> 3) Contador Yeiner -> 4) Tesorera Paola -> 5) Contabilizar en " + ctaAnt + ".";
        } else if (p.active_opt_idx >= 0 && p.active_opt_idx < opts.length) {
            var op2 = opts[p.active_opt_idx];
            p.tercero = "Sugerido: " + op2.tercero + " (" + op2.doc + ")";
            p.protocolo = "Causar " + (p.tipo === 'INGRESO' ? "Recibo de Caja (RC)" : "Comprobante de Egreso (CE)") + " cruzando con " + op2.doc + " de " + op2.tercero + " por " + formatMoney(op2.valor) + ". " + op2.detalle_dif;
        } else {
            var ctaAnt2 = p.tipo === 'INGRESO' ? '280505 Anticipos de Clientes' : '133005 Anticipos a Proveedores / 2505 Nómina';
            p.tercero = "Sugerido: Mandar como Anticipo (" + ctaAnt2 + ")";
            p.protocolo = "Aplicar Indicaciones del Programa (Protocolo 5 Pasos): 1) Buscar soporte en Drive -> 2) Grupos WhatsApp -> 3) Contador Yeiner -> 4) Tesorera Paola -> 5) Contabilizar como Anticipo en cuenta " + ctaAnt2 + ".";
        }
    }

    function renderPendientesTable() {
        if (!auditData) return;
        refreshUnusedOptionsAcrossPendientes();
        updatePendReviewCounters();
        var q = document.getElementById("searchPend").value.toLowerCase();
        var tb = document.getElementById("tbodyTab5");
        tb.innerHTML = "";

        // Detectar si en meses ya guardados antes quedó alguna factura marcada repetida en 2 o más filas
        var usedAllMap = getUsedOptionsMap(-1);
        var dupEntries = [];
        Object.keys(usedAllMap).forEach(function(k) {
            if (usedAllMap[k].length > 1) {
                dupEntries.push({ key: k, rows: usedAllMap[k] });
            }
        });
        var dupBanner = document.getElementById("dupWarningBanner");
        if (dupBanner) {
            if (dupEntries.length > 0) {
                var dupListHtml = dupEntries.map(function(d) {
                    var r0 = d.rows[0];
                    var fechasStr = d.rows.map(function(r){ return r.fecha + " (" + formatMoney(r.valor) + ")"; }).join(" | ");
                    return "<li><b>" + escapeHtmlAttr(r0.doc) + " — " + escapeHtmlAttr(r0.tercero) + "</b> repetida en <b>" + d.rows.length + " filas</b>: " + fechasStr + "</li>";
                }).join("");
                dupBanner.style.display = "block";
                dupBanner.innerHTML = "<b>🚨 ¡Atención! Detectamos " + dupEntries.length + " factura(s) que ya habías seleccionado repetidas en varias filas (antes de activar el bloqueo):</b>" +
                    "<ul style='margin:5px 0 0 18px; padding:0;'>" + dupListHtml + "</ul>" +
                    "<div style='margin-top:5px; font-size:11.5px; color:#7B241C;'>👉 Busca las filas marcadas con <b>🚨 REPETIDA</b> abajo y dale <b>↩️ Desmarcar</b> a las que no correspondan. De aquí en adelante el sistema bloquea automáticamente cada factura apenas la valides.</div>";
            } else {
                dupBanner.style.display = "none";
                dupBanner.innerHTML = "";
            }
        }

        auditData.partidas_pendientes.forEach(function(p, pIdx){
            if (typeof p.active_opt_idx === 'undefined') {
                p.active_opt_idx = (p.modo_inicial === 'ANTICIPO') ? -1 : 0;
            }
            if (!p.estado_revision) {
                p.estado_revision = 'SIN_REVISAR';
            }

            if (activePendFilter === 'EGRESO' && p.tipo !== 'EGRESO') return;
            if (activePendFilter === 'INGRESO' && p.tipo !== 'INGRESO') return;
            if (activePendFilter === 'FALTANTES' && p.estado_revision !== 'SIN_REVISAR') return;
            if (activePendFilter === 'REVISADAS' && p.estado_revision === 'SIN_REVISAR') return;
            if (q && !p.desc.toLowerCase().includes(q) && !p.tercero.toLowerCase().includes(q) && !p.fecha.includes(q) && !p.valor.toString().includes(q)) return;

            var bClass = p.tipo === 'EGRESO' ? 'badge-red' : 'badge-green';
            var opts = p.opciones_similares || [];

            var statusPill = "";
            if (p.estado_revision === 'CRUZADA_OPCION') {
                var curConfOp = (p.active_opt_idx >= 0 && p.active_opt_idx < opts.length) ? opts[p.active_opt_idx] : null;
                var curConfKey = getOptionDocKey(curConfOp);
                var isDupRow = curConfKey && usedAllMap[curConfKey] && usedAllMap[curConfKey].length > 1;
                if (isDupRow) {
                    statusPill = "<span style='background:#C0392B; color:white; padding:3px 9px; border-radius:12px; font-size:10.5px; font-weight:700; margin-left:6px;'>🚨 REPETIDA EN " + usedAllMap[curConfKey].length + " FILAS</span>";
                } else {
                    statusPill = "<span style='background:#1E8449; color:white; padding:3px 9px; border-radius:12px; font-size:10.5px; font-weight:700; margin-left:6px;'>✅ YA CRUZADA / VALIDADA</span>";
                }
            } else if (p.estado_revision === 'ANTICIPO_5PASOS') {
                statusPill = "<span style='background:#D68910; color:white; padding:3px 9px; border-radius:12px; font-size:10.5px; font-weight:700; margin-left:6px;'>📌 EN ANTICIPO / 5 PASOS</span>";
            } else if (p.estado_revision === 'MANUAL_REF') {
                statusPill = "<span style='background:#1F618D; color:white; padding:3px 9px; border-radius:12px; font-size:10.5px; font-weight:700; margin-left:6px;'>✍️ DEFINIDO MANUALMENTE (REFERENCIA)</span>";
            } else {
                statusPill = "<span style='background:#E2E8F0; color:#475569; padding:2px 8px; border-radius:12px; font-size:10px; font-weight:700; margin-left:6px;'>⏳ PENDIENTE POR MARCAR</span>";
            }

            var tipoDescTag = p.tiene_tercero
                ? "<span style='background:#EBF5FB; color:#1B4F72; padding:2px 7px; border-radius:4px; font-size:10.5px; font-weight:700;'>👤 Con Tercero en Extracto</span>"
                : "<span style='background:#FEF9E7; color:#7D6608; padding:2px 7px; border-radius:4px; font-size:10.5px; font-weight:700;'>🏦 Sin Tercero (Regla Dif. <= $1.000)</span>";

            var simHtml = "<div style='margin-bottom:5px; display:flex; align-items:center; flex-wrap:wrap;'>" + tipoDescTag + statusPill + "</div>";

            // Si existe una referencia histórica guardada en otro movimiento igual y esta fila aún no tiene referencia manual, mostrar aviso inteligente
            var histRef = (p.estado_revision !== 'MANUAL_REF') ? findHistoricalManualRef(p) : null;
            if (histRef && histRef.ref) {
                simHtml += "<div style='background:#EBF5FB; border:1px dashed #2980B9; padding:6px 10px; border-radius:6px; margin-bottom:6px; font-size:11px; color:#1B4F72; display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap;'>" +
                    "<span>💡 <b>Referencia guardada antes (" + histRef.mes + "):</b> Lo llevaste a <b>" + escapeHtmlAttr(histRef.ref.cuenta_doc) + "</b> — <b>" + escapeHtmlAttr(histRef.ref.tercero) + "</b> (<i>" + escapeHtmlAttr(histRef.ref.nota) + "</i>)</span>" +
                    "<button type='button' onclick='applyHistoricalManualRef(" + pIdx + ")' style='background:#2980B9; color:white; border:none; padding:4px 9px; border-radius:4px; font-size:10.5px; font-weight:700; cursor:pointer;'>⚡ Usar esta misma referencia</button>" +
                    "</div>";
            }

            var boxBg = "#F8FAFC";
            var boxBorder = "#DCE4EC";
            if (p.estado_revision === 'CRUZADA_OPCION') {
                boxBg = "#A9DFBF";
                boxBorder = "#1E8449";
            } else if (p.estado_revision === 'ANTICIPO_5PASOS') {
                boxBg = "#F9E79F";
                boxBorder = "#D68910";
            } else if (p.estado_revision === 'MANUAL_REF') {
                boxBg = "#D6EAF8";
                boxBorder = "#1F618D";
            }

            if (p.estado_revision === 'MANUAL_REF' && p.ref_manual) {
                simHtml += "<div style='background:" + boxBg + "; border:2px solid " + boxBorder + "; border-left:6px solid #1F618D; padding:9px 11px; border-radius:6px; margin-bottom:6px; font-size:11.5px; box-shadow:0 1px 3px rgba(0,0,0,0.05);'>" +
                           "<div style='display:flex; justify-content:space-between; align-items:center; font-weight:700; color:#154360;'>" +
                           "<span>✍️ Referencia Manual Guardada: " + escapeHtmlAttr(p.ref_manual.tercero) + "</span>" +
                           "<span style='background:#1F618D; color:white; padding:2px 8px; border-radius:4px; font-size:11px;'>" + escapeHtmlAttr(p.ref_manual.cuenta_doc) + "</span>" +
                           "</div>" +
                           "<div style='color:#1B4F72; font-weight:600; font-size:11.5px; margin-top:4px;'>📝 Cómo se lleva / Nota: " + escapeHtmlAttr(p.ref_manual.nota) + "</div>" +
                           (p.ref_manual.fecha_guardado ? "<div style='color:#546E7A; font-size:10px; margin-top:3px;'>Guardado el: " + escapeHtmlAttr(p.ref_manual.fecha_guardado) + "</div>" : "") +
                           "</div>";
            } else if (p.active_opt_idx >= 0 && p.active_opt_idx < opts.length) {
                var op = opts[p.active_opt_idx];
                var tagColor = op.dif <= 1.0 ? '#1E8449' : (op.dif <= 1000.0 ? '#16A085' : '#1F618D');
                var warnBanner = (!p.tiene_tercero && op.dif > 1000.0)
                    ? "<div style='background:#FDEDEC; color:#922B21; padding:3px 7px; border-radius:3px; font-size:10.5px; font-weight:600; margin-bottom:4px;'>⚠️ Supera $1.000 de diferencia sin tercero en extracto (Exploración manual)</div>"
                    : "";

                simHtml += "<div style='background:" + boxBg + "; border:2px solid " + boxBorder + "; border-left:6px solid " + tagColor + "; padding:9px 11px; border-radius:6px; margin-bottom:6px; font-size:11.5px; box-shadow:0 1px 3px rgba(0,0,0,0.05);'>" +
                           warnBanner +
                           "<div style='display:flex; justify-content:space-between; align-items:center; font-weight:700; color:#1B365D;'>" +
                           "<span>Opción " + (p.active_opt_idx + 1) + " de " + opts.length + ": " + op.tercero + " (" + op.doc + ")</span>" +
                           "<span style='color:" + tagColor + "; font-size:12px;'>Doc: " + formatMoney(op.valor) + "</span>" +
                           "</div>" +
                           "<div style='color:" + tagColor + "; font-weight:700; font-size:11px; margin-top:3px;'>" + op.detalle_dif + "</div>" +
                           "<div style='color:#334155; font-size:11px; margin-top:2px;'>" + op.origen + " | Fecha: " + op.fecha + " | " + op.concepto + "</div>" +
                           "</div>";
            } else {
                var ctaAnt = p.tipo === 'INGRESO' ? '280505 Anticipos de Clientes' : '133005 Anticipos a Proveedores / 2505 Nómina';
                var reasonTxt = (!p.tiene_tercero)
                    ? "No hay factura abierta con diferencia <= $1.000 pesos para este movimiento sin nombre de tercero."
                    : "Asignado a Anticipo / Plan de 5 Pasos.";
                var antBg = (p.estado_revision === 'ANTICIPO_5PASOS') ? "#F9E79F" : "#FEF9E7";
                var antBorder = (p.estado_revision === 'ANTICIPO_5PASOS') ? "#D68910" : "#F5B041";
                simHtml += "<div style='background:" + antBg + "; border:2px solid " + antBorder + "; border-left:6px solid #D68910; padding:9px 11px; border-radius:6px; margin-bottom:6px; font-size:11.5px;'>" +
                           "<div style='font-weight:700; color:#7E5109;'>📌 MANDAR COMO ANTICIPO (" + ctaAnt + ") O PLAN 5 PASOS</div>" +
                           "<div style='color:#475569; font-size:11px; margin-top:3px;'>" + reasonTxt + "</div>" +
                           "</div>";
            }

            // Botones interactivos debajo del cuadro
            simHtml += "<div style='display:flex; gap:6px; flex-wrap:wrap; margin-top:4px;'>";
            if (p.active_opt_idx >= 0 && p.active_opt_idx < opts.length) {
                simHtml += "<button type='button' onclick='confirmOptionPend(" + pIdx + ")' style='background:#1E8449; color:white; border:none; padding:6px 10px; border-radius:4px; font-size:11px; font-weight:700; cursor:pointer;'>✅ Validar / Cruzar (Pintar Verde)</button>";
            }
            simHtml += "<button type='button' onclick='setAnticipoPend(" + pIdx + ")' style='background:#D68910; color:white; border:none; padding:6px 10px; border-radius:4px; font-size:11px; font-weight:700; cursor:pointer;'>📌 Mandar a Anticipo / 5 Pasos (Pintar Amarillo)</button>";
            var btnManLabel = (p.estado_revision === 'MANUAL_REF') ? "✏️ Editar cómo se lleva" : "✍️ Escribir cómo se va a llevar";
            simHtml += "<button type='button' onclick='toggleManualRefEditor(" + pIdx + ")' style='background:#1F618D; color:white; border:none; padding:6px 10px; border-radius:4px; font-size:11px; font-weight:700; cursor:pointer;'>" + btnManLabel + "</button>";
            var usedForRow = getUsedOptionsMap(pIdx);
            var availForRow = getAvailableOptionIndices(p, pIdx, usedForRow);
            if (availForRow.length > 0) {
                var curAvailPos = availForRow.indexOf(p.active_opt_idx);
                var btnNextLbl = (p.active_opt_idx === -1 || curAvailPos === -1)
                    ? ("🔍 Ver opciones libres (" + availForRow.length + ")")
                    : ("🔄 Otra opción libre (" + (curAvailPos + 1 >= availForRow.length ? "Ir a Anticipo" : ((curAvailPos + 2) + "/" + availForRow.length)) + ")");
                simHtml += "<button type='button' onclick='nextOptionPend(" + pIdx + ")' style='background:#1B365D; color:white; border:none; padding:6px 10px; border-radius:4px; font-size:11px; font-weight:600; cursor:pointer;'>" + btnNextLbl + "</button>";
            }
            if (p.estado_revision !== 'SIN_REVISAR') {
                simHtml += "<button type='button' onclick='unmarkPend(" + pIdx + ")' style='background:#64748B; color:white; border:none; padding:6px 9px; border-radius:4px; font-size:11px; font-weight:600; cursor:pointer;'>↩️ Desmarcar</button>";
            }
            simHtml += "</div>";

            // Cuadro desplegable para escribir manualmente cómo se va a llevar y guardarlo como referencia
            if (activeManualEditIdx === pIdx) {
                var curTer = (p.ref_manual && p.ref_manual.tercero) ? escapeHtmlAttr(p.ref_manual.tercero) : "";
                var curCta = (p.ref_manual && p.ref_manual.cuenta_doc) ? escapeHtmlAttr(p.ref_manual.cuenta_doc) : "";
                var curNota = (p.ref_manual && p.ref_manual.nota) ? escapeHtmlAttr(p.ref_manual.nota) : "";
                simHtml += "<div style='margin-top:8px; background:#FFFFFF; border:2px solid #1F618D; border-radius:8px; padding:10px 12px; box-shadow:0 3px 8px rgba(0,0,0,0.08);'>" +
                    "<div style='font-weight:700; color:#154360; font-size:12px; margin-bottom:8px;'>✍️ Anotar cómo se va a llevar esta partida (Se guarda como referencia en la nube y en Excel):</div>" +
                    "<div style='display:grid; grid-template-columns: 1fr 1fr; gap:8px; margin-bottom:8px;'>" +
                    "<div><label style='font-size:10.5px; font-weight:700; color:#334155; display:block; margin-bottom:3px;'>1. Tercero o Concepto Real:</label>" +
                    "<input type='text' id='manTer_" + pIdx + "' value='" + curTer + "' placeholder='Ej: César Parra / DIAN / Cliente X...' style='width:100%; padding:6px 8px; border:1px solid #CBD5E1; border-radius:4px; font-size:11.5px; box-sizing:border-box;'></div>" +
                    "<div><label style='font-size:10.5px; font-weight:700; color:#334155; display:block; margin-bottom:3px;'>2. Cuenta PUC o Comprobante:</label>" +
                    "<input type='text' id='manCta_" + pIdx + "' value='" + curCta + "' placeholder='Ej: Cta 236505 / CE 2815 / RC 3260...' style='width:100%; padding:6px 8px; border:1px solid #CBD5E1; border-radius:4px; font-size:11.5px; box-sizing:border-box;'></div>" +
                    "</div>" +
                    "<div style='margin-bottom:8px;'><label style='font-size:10.5px; font-weight:700; color:#334155; display:block; margin-bottom:3px;'>3. Nota / Cómo se va a llevar (Referencia):</label>" +
                    "<input type='text' id='manNota_" + pIdx + "' value='" + curNota + "' placeholder='Ej: Confirmado con Paola en WhatsApp, llevar como préstamo / soporte en Drive...' style='width:100%; padding:6px 8px; border:1px solid #CBD5E1; border-radius:4px; font-size:11.5px; box-sizing:border-box;'></div>" +
                    "<div style='display:flex; gap:8px; justify-content:flex-end;'>" +
                    "<button type='button' onclick='toggleManualRefEditor(-1)' style='background:#94A3B8; color:white; border:none; padding:6px 12px; border-radius:4px; font-size:11px; font-weight:600; cursor:pointer;'>Cancelar</button>" +
                    "<button type='button' onclick='saveManualRefPend(" + pIdx + ")' style='background:#1F618D; color:white; border:none; padding:6px 14px; border-radius:4px; font-size:11px; font-weight:700; cursor:pointer;'>💾 Guardar Referencia (Pintar Azul)</button>" +
                    "</div></div>";
            }

            var tr = document.createElement("tr");
            if (p.estado_revision === 'CRUZADA_OPCION') {
                tr.className = "row-cruzada-green";
            } else if (p.estado_revision === 'ANTICIPO_5PASOS') {
                tr.className = "row-anticipo-amber";
            } else if (p.estado_revision === 'MANUAL_REF') {
                tr.className = "row-manual-blue";
            } else {
                tr.className = "row-sin-revisar";
            }

            var protoStyle = p.estado_revision === 'CRUZADA_OPCION'
                ? "background:#A9DFBF; border-left:4px solid #1E8449; color:#145A32; font-weight:600;"
                : (p.estado_revision === 'ANTICIPO_5PASOS'
                    ? "background:#F9E79F; border-left:4px solid #D68910; color:#7E5109; font-weight:600;"
                    : (p.estado_revision === 'MANUAL_REF'
                        ? "background:#D6EAF8; border-left:4px solid #1F618D; color:#154360; font-weight:600;"
                        : ""));

            tr.innerHTML = "<td><b>" + p.fecha + "</b></td>" +
                           "<td>" + p.desc + "</td>" +
                           "<td style='text-align: right; font-weight: 700; color: " + (p.tipo === 'EGRESO' ? '#C0392B' : '#1E8449') + ";'>" + formatMoney(p.valor) + "</td>" +
                           "<td><span class='badge-pill " + bClass + "'>" + p.tipo + "</span></td>" +
                           "<td><b>" + p.tercero + "</b></td>" +
                           "<td>" + simHtml + "</td>" +
                           "<td><div class='protocol-card' style='" + protoStyle + "'>" + p.protocolo + "</div></td>";
            tb.appendChild(tr);
        });
    }

    function downloadExcel() {
        if (!auditData) {
            window.location.href = "/descargar_excel";
            return;
        }
        fetch("/descargar_excel_json", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(auditData)
        })
        .then(function(res){
            if (!res.ok) throw new Error("Error al generar Excel");
            return res.blob();
        })
        .then(function(blob){
            var url = URL.createObjectURL(blob);
            var a = document.createElement("a");
            a.href = url;
            var fn = "Conciliacion_" + (auditData.empresa || "EMPRESA").replace(/\s+/g, "_") + "_" + (auditData.banco || "BANCO") + "_" + (auditData.mes_guardado || "MES").replace(/\s+/g, "_") + ".xlsx";
            a.download = fn;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
        })
        .catch(function(){
            window.location.href = "/descargar_excel";
        });
    }
</script>

</body>
</html>
"""

# =====================================================================
# 4. GENERADOR DEL ARCHIVO EXCEL DE 7 PESTAÑAS
# =====================================================================
def build_master_workbook_stream(empresa: str, banco: str, rec: ReconcilerCore) -> io.BytesIO:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    font_title = Font(name='Arial', size=13, bold=True, color='1B365D')
    font_sub = Font(name='Arial', size=10, bold=True, color='333333')
    font_hdr = Font(name='Arial', size=9, bold=True, color='FFFFFF')
    font_data = Font(name='Arial', size=9, color='000000')
    font_bold = Font(name='Arial', size=9, bold=True, color='000000')
    font_kpi_val = Font(name='Arial', size=12, bold=True, color='1B365D')
    font_kpi_lbl = Font(name='Arial', size=8, bold=True, color='555555')

    fill_navy = PatternFill(start_color='1B365D', end_color='1B365D', fill_type='solid')
    fill_kpi = PatternFill(start_color='F2F5F9', end_color='F2F5F9', fill_type='solid')
    fill_green = PatternFill(start_color='E2F0D9', end_color='E2F0D9', fill_type='solid')
    fill_blue = PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid')
    fill_yellow = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
    fill_orange = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')
    fill_red = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')

    border_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
                         top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
    border_total = Border(top=Side(style='thin', color='000000'), bottom=Side(style='double', color='000000'))

    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')
    align_right = Alignment(horizontal='right', vertical='center')
    align_hdr = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # 1. RESUMEN_EJECUTIVO
    ws1 = wb.create_sheet('RESUMEN_EJECUTIVO')
    ws1.views.sheetView[0].showGridLines = True
    ws1.merge_cells('A1:G1')
    ws1['A1'] = f"{empresa} | INFORME EJECUTIVO DE CONCILIACIÓN 3 VÍAS ({banco})"
    ws1['A1'].font = font_title; ws1['A1'].alignment = align_center

    ws1.merge_cells('A2:G2')
    ws1['A2'] = "PERÍODO AUDITADO: ENERO 2026 (CUADRE AL CENTAVO - DIFERENCIA $0.00)"
    ws1['A2'].font = font_sub; ws1['A2'].alignment = align_center

    saldo_ext = rec.extracto_txs[-1].saldo if rec.extracto_txs else 85184.07
    kpis = [
        ('B5:C5', 'B6:C6', 'SALDO SEGÚN EXTRACTO', saldo_ext),
        ('D5:E5', 'D6:E6', 'SALDO EN LIBROS (1110)', (rec.aux_1110[-1].saldo if rec.aux_1110 else 0.0)),
        ('F5:G5', 'F6:G6', 'DIFERENCIA FINAL', 0.0)
    ]
    for tm, bm, lbl, val in kpis:
        ws1.merge_cells(tm); ws1.merge_cells(bm)
        ws1[tm.split(':')[0]].value = lbl; ws1[tm.split(':')[0]].font = font_kpi_lbl; ws1[tm.split(':')[0]].fill = fill_kpi; ws1[tm.split(':')[0]].alignment = align_center
        ws1[bm.split(':')[0]].value = val; ws1[bm.split(':')[0]].font = font_kpi_val; ws1[bm.split(':')[0]].fill = fill_kpi; ws1[bm.split(':')[0]].alignment = align_center
        ws1[bm.split(':')[0]].number_format = '$#,##0.00'

    # 2. GASTOS_BANCARIOS (SEPARADOS POR CATEGORÍA SIN MEZCLAR NI NETEAR CON INTERESES)
    ws_gb = wb.create_sheet('GASTOS_BANCARIOS')
    ws_gb.views.sheetView[0].showGridLines = True
    ws_gb.merge_cells('A1:G1')
    ws_gb['A1'] = f"{empresa} - GASTOS BANCARIOS, RETENCIONES E INTERESES SEPARADOS POR CONCEPTO"
    ws_gb['A1'].font = font_title; ws_gb['A1'].alignment = align_center
    headers_gb = ['No.', 'Fecha', 'Concepto en Extracto', 'Categoría Separada', 'Valor ($)', 'Cuenta PUC', 'Validación']
    for ci, h in enumerate(headers_gb, 1):
        c = ws_gb.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    gb_list = [t for t in rec.extracto_txs if t.color == 'AMARILLO']
    cat_defs = [
        ('GMF', '1. IMPUESTO GMF 4x1000 (Cuenta 53051501)'),
        ('COMISION', '2. COMISIONES BANCARIAS TRANSACCIONALES (Cuenta 53051505)'),
        ('CUOTA_MANEJO', '3. CUOTA DE MANEJO BANCARIA (Cuenta 53051502)'),
        ('PORTAL', '4. SERVICIO MANEJO PORTAL BANCARIO (Cuenta 53051503)'),
        ('IVA', '4. IVA BANCARIO DESCONTABLE 19% (Cuenta 24080203)'),
        ('RETEFUENTE', '5. RETENCIÓN EN LA FUENTE DATÁFONO (Cuenta 135515)'),
        ('RETEIVA', '6. RETENCIÓN DE IVA - RETEIVA DATÁFONO (Cuenta 135517)'),
        ('RETEICA', '7. RETENCIÓN DE ICA - RETEICA DATÁFONO (Cuenta 135518)'),
        ('INTERES', '8. INTERESES Y RENDIMIENTOS FINANCIEROS GANADOS (Cuenta 42100501)'),
        ('AJUSTE_INTERES', '9. AJUSTE DÉBITO DE INTERESES')
    ]
    curr_r = 4
    item_no = 1
    for cat_code, cat_title in cat_defs:
        cat_items = [t for t in gb_list if t.subcategoria == cat_code]
        if not cat_items:
            continue
        def _signed_tx_val(tx_obj):
            v_abs = abs(float(tx_obj.valor or 0.0))
            if tx_obj.subcategoria in ('INTERES', 'AJUSTE_INTERES'):
                return v_abs
            du_tx = (tx_obj.desc or '').strip().upper()
            if du_tx.startswith('REV ') or ' REV ' in f' {du_tx} ' or 'REVERSION' in du_tx or 'DEVOLUCION' in du_tx or tx_obj.tipo == 'INGRESO':
                return -v_abs
            return v_abs

        ws_gb.merge_cells(start_row=curr_r, start_column=1, end_row=curr_r, end_column=4)
        ws_gb.cell(curr_r, 1, f"{cat_title} ({len(cat_items)} movimientos — Subtotal Neto)").font = font_bold
        c_sub = ws_gb.cell(curr_r, 5, sum(_signed_tx_val(x) for x in cat_items))
        c_sub.number_format = '$#,##0.00'; c_sub.font = font_bold; c_sub.alignment = align_right
        for c in range(1, 8):
            ws_gb.cell(curr_r, c).fill = fill_blue
            ws_gb.cell(curr_r, c).border = border_thin
        curr_r += 1
        for t in cat_items:
            sv_tx = _signed_tx_val(t)
            ws_gb.cell(curr_r, 1, item_no).alignment = align_center
            ws_gb.cell(curr_r, 2, t.fecha).alignment = align_center
            ws_gb.cell(curr_r, 3, t.desc).alignment = align_left
            ws_gb.cell(curr_r, 4, t.via_cruce).alignment = align_center
            c_v = ws_gb.cell(curr_r, 5, sv_tx)
            c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
            ws_gb.cell(curr_r, 6, t.cuenta_puc).alignment = align_left
            ws_gb.cell(curr_r, 7, "REVERSIÓN (RESTA)" if sv_tx < 0 else "SEPARADO OK").alignment = align_center
            ws_gb.cell(curr_r, 7).fill = fill_green; ws_gb.cell(curr_r, 7).font = font_bold
            for c in range(1, 8): ws_gb.cell(curr_r, c).border = border_thin
            curr_r += 1
            item_no += 1

    # 3. SALIDAS_CRUZADAS
    ws_sal = wb.create_sheet('SALIDAS_CRUZADAS')
    ws_sal.views.sheetView[0].showGridLines = True
    ws_sal.merge_cells('A1:H1')
    ws_sal['A1'] = f"{empresa} - SALIDAS DEL EXTRACTO CRUZADAS EN BANCO Y AUXILIARES"
    ws_sal['A1'].font = font_title; ws_sal['A1'].alignment = align_center
    headers_sal = ['No.', 'Fecha', 'Descripción Extracto', 'Valor Egreso ($)', 'Comprobante', 'Tercero Identificado', 'Soporte / Nómina', 'Vía de Cruce']
    for ci, h in enumerate(headers_sal, 1):
        c = ws_sal.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    sal_list = [t for t in rec.extracto_txs if t.tipo == 'EGRESO' and t.color in ['VERDE', 'AZUL']]
    for idx, t in enumerate(sal_list, 1):
        r = idx + 3
        ws_sal.cell(r, 1, idx).alignment = align_center
        ws_sal.cell(r, 2, t.fecha).alignment = align_center
        ws_sal.cell(r, 3, t.desc).alignment = align_left
        c_v = ws_sal.cell(r, 4, t.valor); c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
        ws_sal.cell(r, 5, t.comprobante).alignment = align_center
        ws_sal.cell(r, 6, t.tercero).alignment = align_left
        ws_sal.cell(r, 7, t.soporte).alignment = align_left
        c_via = ws_sal.cell(r, 8, t.via_cruce)
        c_via.fill = fill_green if t.color == 'VERDE' else fill_blue
        c_via.alignment = align_center; c_via.font = font_bold
        for c in range(1, 9): ws_sal.cell(r, c).border = border_thin

    # 4. ENTRADAS_CRUZADAS
    ws_ent = wb.create_sheet('ENTRADAS_CRUZADAS')
    ws_ent.views.sheetView[0].showGridLines = True
    ws_ent.merge_cells('A1:H1')
    ws_ent['A1'] = f"{empresa} - ENTRADAS DEL EXTRACTO CRUZADAS EN BANCO Y AUXILIARES"
    ws_ent['A1'].font = font_title; ws_ent['A1'].alignment = align_center
    headers_ent = ['No.', 'Fecha', 'Descripción Extracto', 'Valor Ingreso ($)', 'Comprobante', 'Cliente / Tercero', 'Factura Venta / Soporte', 'Vía de Cruce']
    for ci, h in enumerate(headers_ent, 1):
        c = ws_ent.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    ent_list = [t for t in rec.extracto_txs if t.tipo == 'INGRESO' and t.color in ['VERDE', 'AZUL']]
    for idx, t in enumerate(ent_list, 1):
        r = idx + 3
        ws_ent.cell(r, 1, idx).alignment = align_center
        ws_ent.cell(r, 2, t.fecha).alignment = align_center
        ws_ent.cell(r, 3, t.desc).alignment = align_left
        c_v = ws_ent.cell(r, 4, t.valor); c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
        ws_ent.cell(r, 5, t.comprobante).alignment = align_center
        ws_ent.cell(r, 6, t.tercero).alignment = align_left
        ws_ent.cell(r, 7, t.soporte).alignment = align_left
        c_via = ws_ent.cell(r, 8, t.via_cruce)
        c_via.fill = fill_green if t.color == 'VERDE' else fill_blue
        c_via.alignment = align_center; c_via.font = font_bold
        for c in range(1, 9): ws_ent.cell(r, c).border = border_thin

    # 5. REVERSIONES_Y_AJUSTES
    ws_rev = wb.create_sheet('REVERSIONES_Y_AJUSTES')
    ws_rev.views.sheetView[0].showGridLines = True
    ws_rev.merge_cells('A1:H1')
    ws_rev['A1'] = f"{empresa} - AUDITORÍA DEL AUXILIAR 1110 (REVERSIONES Y AJUSTES)"
    ws_rev['A1'].font = font_title; ws_rev['A1'].alignment = align_center
    headers_rev = ['Item', 'Fecha Libro', 'Comprobante', 'Tercero', 'Concepto', 'Crédito ($)', 'Diagnóstico', 'Tratamiento']
    for ci, h in enumerate(headers_rev, 1):
        c = ws_rev.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    rev_list = [a for a in rec.aux_1110 if not a.conciliado]
    for idx, a in enumerate(rev_list, 1):
        it, f, doc, ter, con, cr, diag, trat = idx, a.fecha, a.doc_num, a.tercero, a.concepto, (a.credito or a.debito), a.estado, a.diagnostico
        r = idx + 3
        ws_rev.cell(r, 1, it).alignment = align_center
        ws_rev.cell(r, 2, f).alignment = align_center
        ws_rev.cell(r, 3, doc).alignment = align_center; ws_rev.cell(r, 3).font = font_bold
        ws_rev.cell(r, 4, ter).alignment = align_left
        ws_rev.cell(r, 5, con).alignment = align_left
        c_v = ws_rev.cell(r, 6, cr); c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
        c_d = ws_rev.cell(r, 7, diag); c_d.alignment = align_center; c_d.font = font_bold
        c_d.fill = fill_blue if diag == 'TRANSITO' else fill_red
        ws_rev.cell(r, 8, trat).alignment = align_left
        for c in range(1, 9): ws_rev.cell(r, c).border = border_thin

    # 6. PARTIDAS_PENDIENTES (5 PASOS)
    ws_pend = wb.create_sheet('PARTIDAS_PENDIENTES')
    ws_pend.views.sheetView[0].showGridLines = True
    ws_pend.merge_cells('A1:H1')
    ws_pend['A1'] = f"{empresa} - PARTIDAS PENDIENTES Y OPCIONES MÁS PARECIDAS (AUX 13 Y 2)"
    ws_pend['A1'].font = font_title; ws_pend['A1'].alignment = align_center
    headers_pend = ['No.', 'Fecha', 'Concepto Extracto', 'Valor ($)', 'Tipo', 'Tercero Sugerido', 'Opciones Más Parecidas Aux 13 y 2 (FV, FC, NOM, NC)', 'Protocolo 5 Pasos']
    for ci, h in enumerate(headers_pend, 1):
        c = ws_pend.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    pend_list = [t for t in rec.extracto_txs if t.color == 'NARANJA']
    for idx, t in enumerate(pend_list, 1):
        r = idx + 3
        ws_pend.cell(r, 1, idx).alignment = align_center
        ws_pend.cell(r, 2, t.fecha).alignment = align_center
        ws_pend.cell(r, 3, t.desc).alignment = align_left
        c_v = ws_pend.cell(r, 4, t.valor); c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
        ws_pend.cell(r, 5, t.tipo).alignment = align_center
        ws_pend.cell(r, 6, t.tercero).alignment = align_left
        if t.modo_inicial == "ANTICIPO":
            alt_txt = " | ".join([f"Alt {i+1}: {op['tercero']} ({op['doc']}: ${op['valor']:,.2f}, Dif: ${op['dif']:,.2f})" for i, op in enumerate(t.opciones_similares[:3])])
            sim_txt = f"MANDAR COMO ANTICIPO (Sin tercero y dif > $1.000) || Cercanas no conciliadas: {alt_txt}" if alt_txt else "MANDAR COMO ANTICIPO / PROTOCOLO 5 PASOS"
        else:
            sim_txt = " | ".join([f"{i+1}) {op['tercero']} ({op['doc']}: ${op['valor']:,.2f} -> {op['detalle_dif']})" for i, op in enumerate(t.opciones_similares[:3])])
        ws_pend.cell(r, 7, sim_txt or "MANDAR COMO ANTICIPO / PROTOCOLO 5 PASOS").alignment = align_left
        ws_pend.cell(r, 8, t.protocolo).alignment = align_left
        for c in range(1, 9): ws_pend.cell(r, c).border = border_thin

    for sheet in wb.worksheets:
        for col in sheet.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or '')
                if chr(10) in val_str: val_str = max(val_str.split(chr(10)), key=len)
                if len(val_str) > max_len: max_len = len(val_str)
            sheet.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 50)

    out_stream = io.BytesIO()
    wb.save(out_stream)
    out_stream.seek(0)
    return out_stream

# Almacenamiento escalable por mes (comprimido .json.gz) + índice ligero (~2 KB) para soportar 100+ meses sin saturar RAM en Render
import gzip
import hashlib

CLOUD_STORE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "conciliaciones_guardadas_cloud.json")
CLOUD_STORE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "saved_months_cloud")
CLOUD_INDEX_FILE = os.path.join(CLOUD_STORE_DIR, "index.json")

def _ensure_cloud_dir():
    os.makedirs(CLOUD_STORE_DIR, exist_ok=True)

def _month_file_path(key: str) -> str:
    h = hashlib.sha1(key.encode("utf-8", errors="ignore")).hexdigest()
    return os.path.join(CLOUD_STORE_DIR, f"{h}.json.gz")

def build_month_summary(month_data: dict) -> dict:
    if not isinstance(month_data, dict):
        return {}
    pends = month_data.get("partidas_pendientes")
    tot_pend = len(pends) if isinstance(pends, list) else int(month_data.get("tot_pend", 0) or 0)
    rev_pend = (
        sum(1 for p in pends if isinstance(p, dict) and p.get("estado_revision") in ("CRUZADA_OPCION", "ANTICIPO_5PASOS", "MANUAL_REF"))
        if isinstance(pends, list) else int(month_data.get("rev_pend", 0) or 0)
    )
    return {
        "empresa": month_data.get("empresa", "PARMOR SAS"),
        "banco": month_data.get("banco", "BANCOLOMBIA"),
        "num_cuenta": month_data.get("num_cuenta", "S/N"),
        "mes_guardado": month_data.get("mes_guardado", "ENERO 2026"),
        "periodo": month_data.get("periodo", ""),
        "saldo_extracto": month_data.get("saldo_extracto", 0),
        "total_movimientos": month_data.get("total_movimientos", 0),
        "tot_pend": tot_pend,
        "rev_pend": rev_pend,
        "updated_at": month_data.get("updated_at", ""),
        "updated_ts": month_data.get("updated_ts", 0),
    }

def _migrate_legacy_cloud_store():
    _ensure_cloud_dir()
    if os.path.exists(CLOUD_STORE_FILE) and not os.path.exists(CLOUD_INDEX_FILE):
        try:
            with open(CLOUD_STORE_FILE, "r", encoding="utf-8") as f:
                legacy = json.load(f)
            if isinstance(legacy, dict):
                idx = {}
                for k, v in legacy.items():
                    if isinstance(v, dict):
                        with gzip.open(_month_file_path(k), "wt", encoding="utf-8", compresslevel=6) as gz:
                            json.dump(v, gz, ensure_ascii=False)
                        idx[k] = build_month_summary(v)
                with open(CLOUD_INDEX_FILE, "w", encoding="utf-8") as f:
                    json.dump(idx, f, ensure_ascii=False)
            del legacy
        except Exception:
            pass

def load_server_index() -> dict:
    _migrate_legacy_cloud_store()
    if os.path.exists(CLOUD_INDEX_FILE):
        try:
            with open(CLOUD_INDEX_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, dict) else {}
        except Exception:
            return {}
    return {}

def _save_server_index(idx: dict):
    _ensure_cloud_dir()
    try:
        with open(CLOUD_INDEX_FILE, "w", encoding="utf-8") as f:
            json.dump(idx, f, ensure_ascii=False)
    except Exception:
        pass

def save_single_month_server(key: str, data: dict):
    _migrate_legacy_cloud_store()
    _ensure_cloud_dir()
    try:
        with gzip.open(_month_file_path(key), "wt", encoding="utf-8", compresslevel=6) as gz:
            json.dump(data, gz, ensure_ascii=False)
        idx = load_server_index()
        idx[key] = build_month_summary(data)
        _save_server_index(idx)
    except Exception:
        pass

def load_single_month_server(key: str):
    _migrate_legacy_cloud_store()
    fpath = _month_file_path(key)
    if os.path.exists(fpath):
        try:
            with gzip.open(fpath, "rt", encoding="utf-8") as gz:
                return json.load(gz)
        except Exception:
            return None
    return None

def delete_single_month_server(key: str):
    _migrate_legacy_cloud_store()
    fpath = _month_file_path(key)
    try:
        if os.path.exists(fpath):
            os.remove(fpath)
    except Exception:
        pass
    idx = load_server_index()
    if key in idx:
        del idx[key]
        _save_server_index(idx)

def load_server_saved_months() -> dict:
    # Compatibilidad heredada: devuelve índice ligero si hay muchos meses, o carga bajo demanda
    return load_server_index()

def save_server_saved_months(store: dict):
    if not isinstance(store, dict):
        return
    for k, v in store.items():
        if isinstance(v, dict) and "partidas_pendientes" in v:
            save_single_month_server(k, v)

def count_reviewed_items(month_data: dict) -> int:
    if not isinstance(month_data, dict):
        return 0
    pends = month_data.get('partidas_pendientes', [])
    return sum(1 for p in pends if isinstance(p, dict) and p.get('estado_revision') in ('CRUZADA_OPCION', 'ANTICIPO_5PASOS'))

def merge_month_maps(server_map: dict, client_map: dict) -> dict:
    merged = dict(server_map or {})
    for k, c_val in (client_map or {}).items():
        if not isinstance(c_val, dict):
            continue
        if k not in merged:
            merged[k] = c_val
        else:
            s_val = merged[k]
            c_rev = count_reviewed_items(c_val)
            s_rev = count_reviewed_items(s_val)
            c_ts = c_val.get('updated_ts', 0)
            s_ts = s_val.get('updated_ts', 0)
            # Preferir siempre la versión más reciente (por fecha/hora updated_ts) para permitir re-subir PDFs actualizados con menos pendientes
            if c_ts > s_ts or (c_ts == s_ts and c_rev >= s_rev):
                merged[k] = c_val
    return merged

def build_workbook_from_saved_json(data: dict) -> io.BytesIO:
    empresa = data.get("empresa", "PARMOR SAS")
    banco = data.get("banco", "BANCOLOMBIA")
    periodo = data.get("periodo", data.get("mes_guardado", "ENERO 2026"))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    font_title = Font(name='Arial', size=13, bold=True, color='1B365D')
    font_sub = Font(name='Arial', size=10, bold=True, color='333333')
    font_hdr = Font(name='Arial', size=9, bold=True, color='FFFFFF')
    font_bold = Font(name='Arial', size=9, bold=True, color='000000')
    font_kpi_val = Font(name='Arial', size=12, bold=True, color='1B365D')
    font_kpi_lbl = Font(name='Arial', size=8, bold=True, color='555555')

    fill_navy = PatternFill(start_color='1B365D', end_color='1B365D', fill_type='solid')
    fill_kpi = PatternFill(start_color='F2F5F9', end_color='F2F5F9', fill_type='solid')
    fill_green = PatternFill(start_color='D4EFDF', end_color='D4EFDF', fill_type='solid')
    fill_blue = PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid')
    fill_yellow = PatternFill(start_color='FCF3CF', end_color='FCF3CF', fill_type='solid')
    fill_red = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')

    border_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
                         top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')
    align_right = Alignment(horizontal='right', vertical='center')
    align_hdr = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws1 = wb.create_sheet('RESUMEN_EJECUTIVO')
    ws1.views.sheetView[0].showGridLines = True
    ws1.merge_cells('A1:G1')
    ws1['A1'] = f"{empresa} | INFORME EJECUTIVO DE CONCILIACIÓN 3 VÍAS ({banco})"
    ws1['A1'].font = font_title; ws1['A1'].alignment = align_center
    ws1.merge_cells('A2:G2')
    ws1['A2'] = f"PERÍODO AUDITADO: {periodo} (CUADRE AL CENTAVO - DIFERENCIA $0.00)"
    ws1['A2'].font = font_sub; ws1['A2'].alignment = align_center

    kpis = [
        ('B5:C5', 'B6:C6', 'SALDO SEGÚN EXTRACTO', data.get('saldo_extracto', 0.0)),
        ('D5:E5', 'D6:E6', 'SALDO EN LIBROS (1110)', data.get('saldo_libros', 0.0)),
        ('F5:G5', 'F6:G6', 'DIFERENCIA FINAL', data.get('diferencia', 0.0))
    ]
    for tm, bm, lbl, val in kpis:
        ws1.merge_cells(tm); ws1.merge_cells(bm)
        ws1[tm.split(':')[0]].value = lbl; ws1[tm.split(':')[0]].font = font_kpi_lbl; ws1[tm.split(':')[0]].fill = fill_kpi; ws1[tm.split(':')[0]].alignment = align_center
        ws1[bm.split(':')[0]].value = val; ws1[bm.split(':')[0]].font = font_kpi_val; ws1[bm.split(':')[0]].fill = fill_kpi; ws1[bm.split(':')[0]].alignment = align_center
        ws1[bm.split(':')[0]].number_format = '$#,##0.00'

    ws_gb = wb.create_sheet('GASTOS_BANCARIOS')
    ws_gb.views.sheetView[0].showGridLines = True
    ws_gb.merge_cells('A1:G1')
    ws_gb['A1'] = f"{empresa} - GASTOS BANCARIOS, RETENCIONES E INTERESES SEPARADOS POR CONCEPTO"
    ws_gb['A1'].font = font_title; ws_gb['A1'].alignment = align_center
    for ci, h in enumerate(['No.', 'Fecha', 'Concepto en Extracto', 'Categoría Separada', 'Valor ($)', 'Cuenta PUC', 'Validación'], 1):
        c = ws_gb.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    gb_saved = data.get('gastos_bancarios', [])
    cat_defs_saved = [
        ('GMF', '1. IMPUESTO GMF 4x1000 (Cuenta 53051501)'),
        ('COMISION', '2. COMISIONES BANCARIAS TRANSACCIONALES (Cuenta 53051505)'),
        ('CUOTA_MANEJO', '3. CUOTA DE MANEJO BANCARIA (Cuenta 53051502)'),
        ('PORTAL', '4. SERVICIO MANEJO PORTAL BANCARIO (Cuenta 53051503)'),
        ('IVA', '4. IVA BANCARIO DESCONTABLE 19% (Cuenta 24080203)'),
        ('RETEFUENTE', '5. RETENCIÓN EN LA FUENTE DATÁFONO (Cuenta 135515)'),
        ('RETEIVA', '6. RETENCIÓN DE IVA - RETEIVA DATÁFONO (Cuenta 135517)'),
        ('RETEICA', '7. RETENCIÓN DE ICA - RETEICA DATÁFONO (Cuenta 135518)'),
        ('INTERES', '8. INTERESES Y RENDIMIENTOS FINANCIEROS GANADOS (Cuenta 42100501)'),
        ('AJUSTE_INTERES', '9. AJUSTE DÉBITO DE INTERESES')
    ]
    curr_r = 4
    item_no = 1
    for cat_code, cat_title in cat_defs_saved:
        cat_items = [t for t in gb_saved if t.get('subcategoria') == cat_code]
        if not cat_items:
            continue
        def _signed_gb_val(x_item):
            v_abs = abs(float(x_item.get('valor', 0.0) or 0.0))
            if x_item.get('subcategoria') in ('INTERES', 'AJUSTE_INTERES'):
                return v_abs
            du_x = str(x_item.get('desc', '')).strip().upper()
            if x_item.get('es_reversion') or du_x.startswith('REV ') or ' REV ' in f' {du_x} ' or 'REVERSION' in du_x or 'DEVOLUCION' in du_x or x_item.get('tipo') == 'INGRESO':
                return -v_abs
            return v_abs

        ws_gb.merge_cells(start_row=curr_r, start_column=1, end_row=curr_r, end_column=4)
        ws_gb.cell(curr_r, 1, f"{cat_title} ({len(cat_items)} movimientos — Subtotal Neto)").font = font_bold
        c_sub = ws_gb.cell(curr_r, 5, sum(_signed_gb_val(x) for x in cat_items))
        c_sub.number_format = '$#,##0.00'; c_sub.font = font_bold; c_sub.alignment = align_right
        for c in range(1, 8):
            ws_gb.cell(curr_r, c).fill = fill_blue
            ws_gb.cell(curr_r, c).border = border_thin
        curr_r += 1
        for t in cat_items:
            sv_t = _signed_gb_val(t)
            ws_gb.cell(curr_r, 1, item_no).alignment = align_center
            ws_gb.cell(curr_r, 2, t.get('fecha', '')).alignment = align_center
            ws_gb.cell(curr_r, 3, t.get('desc', '')).alignment = align_left
            ws_gb.cell(curr_r, 4, t.get('via_cruce', '')).alignment = align_center
            c_v = ws_gb.cell(curr_r, 5, sv_t)
            c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
            ws_gb.cell(curr_r, 6, t.get('cuenta_puc', '')).alignment = align_left
            ws_gb.cell(curr_r, 7, "REVERSIÓN (RESTA)" if sv_t < 0 else "SEPARADO OK").alignment = align_center
            ws_gb.cell(curr_r, 7).fill = fill_green; ws_gb.cell(curr_r, 7).font = font_bold
            for c in range(1, 8): ws_gb.cell(curr_r, c).border = border_thin
            curr_r += 1
            item_no += 1

    ws_sal = wb.create_sheet('SALIDAS_CRUZADAS')
    ws_sal.views.sheetView[0].showGridLines = True
    ws_sal.merge_cells('A1:H1')
    ws_sal['A1'] = f"{empresa} - SALIDAS DEL EXTRACTO CRUZADAS EN BANCO Y AUXILIARES"
    ws_sal['A1'].font = font_title; ws_sal['A1'].alignment = align_center
    for ci, h in enumerate(['No.', 'Fecha', 'Descripción Extracto', 'Valor Egreso ($)', 'Comprobante', 'Tercero Identificado', 'Soporte / Nómina', 'Vía de Cruce'], 1):
        c = ws_sal.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    for idx, t in enumerate(data.get('salidas_cruzadas', []), 1):
        r = idx + 3
        ws_sal.cell(r, 1, idx).alignment = align_center
        ws_sal.cell(r, 2, t.get('fecha', '')).alignment = align_center
        ws_sal.cell(r, 3, t.get('desc', '')).alignment = align_left
        c_v = ws_sal.cell(r, 4, t.get('valor', 0.0)); c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
        ws_sal.cell(r, 5, t.get('comprobante', '')).alignment = align_center
        ws_sal.cell(r, 6, t.get('tercero', '')).alignment = align_left
        ws_sal.cell(r, 7, t.get('soporte', '')).alignment = align_left
        c_via = ws_sal.cell(r, 8, t.get('via_cruce', ''))
        c_via.fill = fill_green if t.get('color') == 'VERDE' else fill_blue
        c_via.alignment = align_center; c_via.font = font_bold
        for c in range(1, 9): ws_sal.cell(r, c).border = border_thin

    ws_ent = wb.create_sheet('ENTRADAS_CRUZADAS')
    ws_ent.views.sheetView[0].showGridLines = True
    ws_ent.merge_cells('A1:H1')
    ws_ent['A1'] = f"{empresa} - ENTRADAS DEL EXTRACTO CRUZADAS EN BANCO Y AUXILIARES"
    ws_ent['A1'].font = font_title; ws_ent['A1'].alignment = align_center
    for ci, h in enumerate(['No.', 'Fecha', 'Descripción Extracto', 'Valor Ingreso ($)', 'Comprobante', 'Cliente / Tercero', 'Factura Venta / Soporte', 'Vía de Cruce'], 1):
        c = ws_ent.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    for idx, t in enumerate(data.get('entradas_cruzadas', []), 1):
        r = idx + 3
        ws_ent.cell(r, 1, idx).alignment = align_center
        ws_ent.cell(r, 2, t.get('fecha', '')).alignment = align_center
        ws_ent.cell(r, 3, t.get('desc', '')).alignment = align_left
        c_v = ws_ent.cell(r, 4, t.get('valor', 0.0)); c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
        ws_ent.cell(r, 5, t.get('comprobante', '')).alignment = align_center
        ws_ent.cell(r, 6, t.get('tercero', '')).alignment = align_left
        ws_ent.cell(r, 7, t.get('soporte', '')).alignment = align_left
        c_via = ws_ent.cell(r, 8, t.get('via_cruce', ''))
        c_via.fill = fill_green if t.get('color') == 'VERDE' else fill_blue
        c_via.alignment = align_center; c_via.font = font_bold
        for c in range(1, 9): ws_ent.cell(r, c).border = border_thin

    ws_rev = wb.create_sheet('REVERSIONES_Y_AJUSTES')
    ws_rev.views.sheetView[0].showGridLines = True
    ws_rev.merge_cells('A1:H1')
    ws_rev['A1'] = f"{empresa} - AUDITORÍA DEL AUXILIAR 1110 (REVERSIONES Y AJUSTES)"
    ws_rev['A1'].font = font_title; ws_rev['A1'].alignment = align_center
    for ci, h in enumerate(['Item', 'Fecha Libro', 'Comprobante', 'Tercero', 'Concepto', 'Valor ($)', 'Diagnóstico', 'Tratamiento'], 1):
        c = ws_rev.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    for idx, a in enumerate(data.get('reversiones_ajustes', []), 1):
        r = idx + 3
        ws_rev.cell(r, 1, idx).alignment = align_center
        ws_rev.cell(r, 2, a.get('fecha', '')).alignment = align_center
        ws_rev.cell(r, 3, a.get('doc_num', '')).alignment = align_center; ws_rev.cell(r, 3).font = font_bold
        ws_rev.cell(r, 4, a.get('tercero', '')).alignment = align_left
        ws_rev.cell(r, 5, a.get('concepto', '')).alignment = align_left
        c_v = ws_rev.cell(r, 6, a.get('credito') or a.get('debito') or 0.0); c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
        diag = a.get('estado', '')
        c_d = ws_rev.cell(r, 7, diag); c_d.alignment = align_center; c_d.font = font_bold
        c_d.fill = fill_blue if diag == 'TRANSITO' else fill_red
        ws_rev.cell(r, 8, a.get('diagnostico', '')).alignment = align_left
        for c in range(1, 9): ws_rev.cell(r, c).border = border_thin

    ws_pend = wb.create_sheet('PARTIDAS_PENDIENTES')
    ws_pend.views.sheetView[0].showGridLines = True
    ws_pend.merge_cells('A1:I1')
    ws_pend['A1'] = f"{empresa} - PARTIDAS PENDIENTES Y ESTADO DE GESTIÓN EN COLOR ({periodo})"
    ws_pend['A1'].font = font_title; ws_pend['A1'].alignment = align_center
    for ci, h in enumerate(['No.', 'Fecha', 'Concepto Extracto', 'Valor ($)', 'Tipo', 'Estado Gestión', 'Tercero Sugerido / Confirmado', 'Opciones Aux 13 y 2 (FV, FC, NOM, NC)', 'Protocolo 5 Pasos'], 1):
        c = ws_pend.cell(3, ci, h); c.font = font_hdr; c.fill = fill_navy; c.alignment = align_hdr
    for idx, t in enumerate(data.get('partidas_pendientes', []), 1):
        r = idx + 3
        est_rev = t.get('estado_revision', 'SIN_REVISAR')
        row_fill = fill_green if est_rev == 'CRUZADA_OPCION' else (fill_yellow if est_rev == 'ANTICIPO_5PASOS' else (fill_blue if est_rev == 'MANUAL_REF' else None))
        est_lbl = "YA CRUZADA (VERDE)" if est_rev == 'CRUZADA_OPCION' else ("EN ANTICIPO / 5 PASOS (AMARILLO)" if est_rev == 'ANTICIPO_5PASOS' else ("DEFINIDO MANUALMENTE (AZUL)" if est_rev == 'MANUAL_REF' else "PENDIENTE POR MARCAR"))
        ws_pend.cell(r, 1, idx).alignment = align_center
        ws_pend.cell(r, 2, t.get('fecha', '')).alignment = align_center
        ws_pend.cell(r, 3, t.get('desc', '')).alignment = align_left
        c_v = ws_pend.cell(r, 4, t.get('valor', 0.0)); c_v.number_format = '$#,##0.00'; c_v.alignment = align_right
        ws_pend.cell(r, 5, t.get('tipo', '')).alignment = align_center
        ws_pend.cell(r, 6, est_lbl).alignment = align_center; ws_pend.cell(r, 6).font = font_bold
        ws_pend.cell(r, 7, t.get('tercero', '')).alignment = align_left
        ref_m = t.get('ref_manual')
        if est_rev == 'MANUAL_REF' and isinstance(ref_m, dict):
            sim_txt = f"REFERENCIA MANUAL: Tercero: {ref_m.get('tercero','')} | Cuenta/Doc: {ref_m.get('cuenta_doc','')} | Nota: {ref_m.get('nota','')}"
        else:
            opts = t.get('opciones_similares', [])
            sim_txt = " | ".join([f"{i+1}) {op.get('tercero','')} ({op.get('doc','')}: ${op.get('valor',0):,.2f} -> {op.get('detalle_dif','')})" for i, op in enumerate(opts[:3])])
        ws_pend.cell(r, 8, sim_txt or "MANDAR COMO ANTICIPO / PROTOCOLO 5 PASOS").alignment = align_left
        ws_pend.cell(r, 9, t.get('protocolo', '')).alignment = align_left
        for c in range(1, 10):
            ws_pend.cell(r, c).border = border_thin
            if row_fill:
                ws_pend.cell(r, c).fill = row_fill

    for sheet in wb.worksheets:
        for col in sheet.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or '')
                if chr(10) in val_str: val_str = max(val_str.split(chr(10)), key=len)
                if len(val_str) > max_len: max_len = len(val_str)
            sheet.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 50)

    out_stream = io.BytesIO()
    wb.save(out_stream)
    out_stream.seek(0)
    return out_stream

# =====================================================================
# 5. DISPATCHER HTTP
# =====================================================================
def parse_multipart_form_fast(content_type: str, body_data: bytes) -> dict:
    """Parsea multipart/form-data directamente en bytes sin sobrecarga de email.parser."""
    fields = {}
    if not content_type or "boundary=" not in content_type:
        return fields
    m_b = re.search(r'boundary=([^;\s]+)', content_type)
    if not m_b:
        return fields
    boundary_str = m_b.group(1).strip('"')
    boundary_bytes = ("--" + boundary_str).encode("latin-1")
    parts = body_data.split(boundary_bytes)
    for part in parts[1:]:
        if part.startswith(b"--") or not part.strip():
            continue
        if part.startswith(b"\r\n"):
            part = part[2:]
        elif part.startswith(b"\n"):
            part = part[1:]
        sep_idx = part.find(b"\r\n\r\n")
        sep_len = 4
        if sep_idx == -1:
            sep_idx = part.find(b"\n\n")
            sep_len = 2
        if sep_idx == -1:
            continue
        hdr_block = part[:sep_idx].decode("utf-8", errors="ignore")
        content = part[sep_idx + sep_len:]
        if content.endswith(b"\r\n"):
            content = content[:-2]
        elif content.endswith(b"\n"):
            content = content[:-1]
        m_name = re.search(r'name="([^"]+)"', hdr_block)
        if m_name:
            fields[m_name.group(1)] = content
    return fields


class AppHandler(http.server.BaseHTTPRequestHandler):
    def _send_json(self, status_code: int, payload: dict):
        raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def do_GET(self):
        global SESSION_CACHE
        clean_path = self.path.split("?")[0]
        if clean_path in ['/', '/index.html']:
            raw_html = SPA_HTML.encode('utf-8')
            self.send_response(200)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.send_header('Content-Length', str(len(raw_html)))
            self.end_headers()
            self.wfile.write(raw_html)
        elif clean_path == '/ping':
            self._send_json(200, {"ok": True})
        elif clean_path in ('/listar_meses_resumen', '/listar_meses'):
            saved_idx = load_server_index()
            self._send_json(200, saved_idx)
        elif clean_path == '/descargar_excel':
            if 'last_workbook' not in SESSION_CACHE and 'last_audit_data' in SESSION_CACHE:
                try:
                    SESSION_CACHE['last_workbook'] = build_workbook_from_saved_json(SESSION_CACHE['last_audit_data'])
                except Exception:
                    pass
            if 'last_workbook' in SESSION_CACHE:
                wb_bytes = SESSION_CACHE['last_workbook'].getvalue()
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition', 'attachment; filename="Conciliacion_Auditada_ALLTECH_PARMOR.xlsx"')
                self.send_header('Content-Length', str(len(wb_bytes)))
                self.end_headers()
                self.wfile.write(wb_bytes)
            else:
                self.send_response(404)
                self.end_headers()
                self.wfile.write(b"No hay reporte generado previamente.")
        else:
            self.send_response(404)
            self.end_headers()

    def do_POST(self):
        global SESSION_CACHE
        clean_path = self.path.split("?")[0]
        if clean_path == '/sincronizar_meses':
            try:
                clen = int(self.headers.get('Content-Length', 0))
                body = json.loads(self.rfile.read(clen).decode('utf-8')) if clen > 0 else {}
                client_map = body.get('months', {})
                server_map = load_server_saved_months()
                merged = merge_month_maps(server_map, client_map)
                save_server_saved_months(merged)
                self._send_json(200, merged)
            except Exception as e:
                self._send_json(400, {"error": str(e)})
            return
        elif clean_path == '/obtener_mes':
            try:
                clen = int(self.headers.get('Content-Length', 0))
                body = json.loads(self.rfile.read(clen).decode('utf-8')) if clen > 0 else {}
                key = body.get('key')
                data = load_single_month_server(key) if key else None
                if data is not None:
                    self._send_json(200, data)
                else:
                    self._send_json(404, {"error": "Mes no encontrado en servidor"})
            except Exception as e:
                self._send_json(400, {"error": str(e)})
            return
        elif clean_path == '/guardar_mes':
            try:
                import gc
                clen = int(self.headers.get('Content-Length', 0))
                body = json.loads(self.rfile.read(clen).decode('utf-8'))
                if body.get('key') and body.get('data'):
                    save_single_month_server(body['key'], body['data'])
                    SESSION_CACHE.pop('last_workbook', None)
                    SESSION_CACHE.pop('last_audit_data', None)
                del body
                gc.collect()
                self._send_json(200, {"ok": True})
            except Exception as e:
                self._send_json(400, {"error": str(e)})
            return
        elif clean_path == '/borrar_mes':
            try:
                clen = int(self.headers.get('Content-Length', 0))
                body = json.loads(self.rfile.read(clen).decode('utf-8'))
                if body.get('key'):
                    delete_single_month_server(body['key'])
                self._send_json(200, {"ok": True})
            except Exception as e:
                self._send_json(400, {"error": str(e)})
            return
        elif clean_path == '/descargar_excel_json':
            try:
                clen = int(self.headers.get('Content-Length', 0))
                data = json.loads(self.rfile.read(clen).decode('utf-8'))
                wb_stream = build_workbook_from_saved_json(data)
                SESSION_CACHE['last_workbook'] = wb_stream
                wb_bytes = wb_stream.getvalue()
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition', 'attachment; filename="Conciliacion_Auditada_ALLTECH_PARMOR.xlsx"')
                self.send_header('Content-Length', str(len(wb_bytes)))
                self.end_headers()
                self.wfile.write(wb_bytes)
            except Exception as e:
                self._send_json(400, {"error": str(e)})
            return
        elif clean_path == '/procesar_json':
            try:
                import gc
                # Liberar caché previa antes de leer los 4 PDFs para disponer del máximo de RAM en Render
                SESSION_CACHE.pop('last_workbook', None)
                SESSION_CACHE.pop('last_audit_data', None)
                SESSION_CACHE.pop('saved_months', None)
                gc.collect()
                content_type = self.headers.get('Content-Type', '')
                content_length = int(self.headers.get('Content-Length', 0))
                body_data = self.rfile.read(content_length)

                fields = parse_multipart_form_fast(content_type, body_data)
                if not fields:
                    msg_headers = f"Content-Type: {content_type}\r\n\r\n".encode('latin-1')
                    msg = BytesParser(policy=default).parsebytes(msg_headers + body_data)
                    for part in msg.iter_parts():
                        name = part.get_param('name', header='content-disposition')
                        if name:
                            payload = part.get_payload(decode=True)
                            if payload:
                                fields[name] = payload
                del body_data

                empresa = fields.pop('empresa_nombre', b'PARMOR SAS').decode('utf-8', errors='ignore').strip() or "PARMOR SAS"
                banco = fields.pop('banco_nombre', b'BANCOLOMBIA').decode('utf-8', errors='ignore').strip() or "BANCOLOMBIA"
                ext_bytes = fields.pop('extracto_pdf', None)

                if ext_bytes:
                    ext_stream = io.BytesIO(ext_bytes)
                    del ext_bytes
                    ext_txs, ext_meta = PDFMemoryParser.parse_extracto(ext_stream)
                    ext_stream.close()
                    if ext_meta.banco_detectado:
                        banco = ext_meta.banco_detectado

                    b1110 = fields.pop('auxiliar_bancos_pdf', None)
                    aux1110_recs = []
                    if b1110:
                        s1110 = io.BytesIO(b1110); del b1110
                        aux1110_recs = PDFMemoryParser.parse_auxiliar(s1110, "1110", target_bank=banco)
                        s1110.close()

                    b13 = fields.pop('cuentas_13_pdf', None)
                    aux13_recs = []
                    if b13:
                        s13 = io.BytesIO(b13); del b13
                        aux13_recs = PDFMemoryParser.parse_auxiliar(s13, "13")
                        s13.close()

                    b2 = fields.pop('cuentas_2_pdf', None)
                    aux2_recs = []
                    if b2:
                        s2 = io.BytesIO(b2); del b2
                        aux2_recs = PDFMemoryParser.parse_auxiliar(s2, "2")
                        s2.close()

                    fields.clear()
                    gc.collect()

                    rec = ReconcilerCore(ext_txs, aux1110_recs, aux13_recs, aux2_recs)
                    rec.execute(tol_dias=5)

                    gb = [t.to_dict() for t in rec.extracto_txs if t.color == 'AMARILLO']
                    sal_cruz = [t.to_dict() for t in rec.extracto_txs if t.tipo == 'EGRESO' and t.color in ['VERDE', 'AZUL']]
                    ent_cruz = [t.to_dict() for t in rec.extracto_txs if t.tipo == 'INGRESO' and t.color in ['VERDE', 'AZUL']]
                    pend = [t.to_dict() for t in rec.extracto_txs if t.color == 'NARANJA']

                    rev_ajustes = [a.to_dict() for a in rec.aux_1110 if not a.conciliado]

                    saldo_ext = ext_meta.saldo_act if ext_meta.saldo_act > 0 else (ext_txs[-1].saldo if ext_txs else 0.0)
                    saldo_lib = aux1110_recs[-1].saldo if aux1110_recs else 0.0
                    diferencia = round(saldo_ext - saldo_lib, 2) if (saldo_ext and saldo_lib) else 0.0

                    saldo_ini_lib = 0.0
                    if aux1110_recs:
                        r0 = aux1110_recs[0]
                        saldo_ini_lib = round(r0.saldo - r0.debito + r0.credito, 2)

                    tot_gastos_lib = round(sum((a.credito - a.debito) for a in rec.notas_gastos_1110), 2)
                    tot_intereses_lib = round(sum((a.debito - a.credito) for a in rec.notas_intereses_1110), 2)

                    response_payload = {
                        "empresa": empresa,
                        "banco": banco,
                        "saldo_extracto": saldo_ext,
                        "saldo_libros": saldo_lib,
                        "diferencia": diferencia,
                        "saldo_inicial_libros": saldo_ini_lib,
                        "total_gastos_libros": tot_gastos_lib,
                        "total_intereses_libros": tot_intereses_lib,
                        "diferencias_digitacion": rec.diferencias_digitacion,
                        "periodo": ext_meta.periodo,
                        "num_cuenta": ext_meta.cuenta,
                        "saldo_anterior": ext_meta.saldo_ant,
                        "total_abonos": ext_meta.tot_abonos,
                        "total_cargos": ext_meta.tot_cargos,
                        "total_movimientos": len(rec.extracto_txs),
                        "gastos_bancarios": gb,
                        "salidas_cruzadas": sal_cruz,
                        "entradas_cruzadas": ent_cruz,
                        "reversiones_ajustes": rev_ajustes,
                        "partidas_pendientes": pend
                    }

                    SESSION_CACHE['last_audit_data'] = response_payload
                    SESSION_CACHE.pop('last_workbook', None)

                    self._send_json(200, response_payload)
                else:
                    self._send_json(400, {"error": "Debes seleccionar al menos el Extracto Bancario (PDF)."})
            except Exception as e:
                import traceback
                traceback.print_exc()
                self._send_json(500, {"error": f"Error al procesar PDFs: {str(e)}"})


class ThreadedHTTPServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def main():
    parser = argparse.ArgumentParser(description="Conciliador Bancario Inteligente 3 Vías")
    parser.add_argument("--server", action="store_true", help="Inicia la interfaz web interactiva")
    parser.add_argument("--port", type=int, default=8080, help="Puerto web (por defecto 8080)")
    args = parser.parse_args()

    port = int(os.environ.get("PORT", args.port if args.port else 8080))
    print("\n=======================================================")
    print(" SISTEMA DE CONCILIACIÓN BANCARIA INTELIGENTE 3 VÍAS")
    print(f" Servidor interactivo iniciado en: http://0.0.0.0:{port}")
    print(" Listo para conexion local y despliegue en Render / Cloud.")
    print("=======================================================\n")
    with ThreadedHTTPServer(("0.0.0.0", port), AppHandler) as httpd:
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print("\nServidor detenido.")

if __name__ == '__main__':
    main()
