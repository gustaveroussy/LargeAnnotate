# -*- coding: utf-8 -*-
"""STARAGE: rotation de lots RayStation, sans transfert ni suppression de DICOM.

Python 3.9+ et openpyxl. Executer apres chaque arret/fin d'Extraction.py,
AVANT de relancer RayStation (son journal CSV est ecrase a chaque execution).
Le journal de la derniere execution doit correspondre au lot Excel courant.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import os
import re
import shutil
import sys
import tempfile
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

BASE = Path(r"\\nas-01\PHY_PROC\Radiotherapie\CQ IMRT-IMAT-STEREO\ANNOTATE")
MASTER_NAME = "260615 - Patients depuis le 05112023_X110X120.xlsx"
CURRENT_NAME = "Cohorte_STARAGE.xlsx"
RETRY_NAME = "Patients_A_Retraiter.xlsx"
LOG_NAME = "STARAGE_CT_RTSTRUCT_RTPLAN_log.csv"
BATCH_SIZE = 1000
FIRST_NEXT_ROW = 11  # fallback only when no previous cursor exists
MASTER_COLUMN = 2  # column B / NIGR
PATIENT_ID = re.compile(r"[0-9]{9}[A-Z]{2}")
STATE = "_Gestion_v3"
LEDGER = "_Patients_examines"
REVIEW = "Dossiers_A_Verifier"
TARGET = "_Lot_prevu"


def require(ok, message):
    if not ok:
        raise RuntimeError(message)


def normalise(value):
    return "" if value is None else str(value).replace(" ", "").strip().upper()


def valid(nip):
    return bool(PATIENT_ID.fullmatch(nip))


def signature(ids):
    return hashlib.sha256("\n".join(ids).encode("utf-8")).hexdigest()


def load_ids(path, column=1):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        values = [normalise(r[0]) for r in wb.active.iter_rows(
            min_row=2, min_col=column, max_col=column, values_only=True)]
        ids = list(dict.fromkeys(x for x in values if valid(x)))
        return ids, sum(bool(x) and not valid(x) for x in values), sum(valid(x) for x in values)-len(ids)
    finally:
        wb.close()


def load_master(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return [normalise(r[0]) for r in wb.active.iter_rows(
            min_row=2, min_col=MASTER_COLUMN, max_col=MASTER_COLUMN, values_only=True)]
    finally:
        wb.close()


def prefix_digest(master, cursor):
    return signature(master[:max(0, cursor-2)])


def read_journal(raw):
    """Only complete, flushed CSV records count. No patient IDs in diagnostics."""
    text = raw.decode("utf-8-sig")
    require(bool(text.strip()), "Journal vide: aucune rotation autorisee.")
    truncated = not text.endswith(("\n", "\r"))
    if truncated:
        text = text[:text.rfind("\n")+1]
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=";", strict=True)
    header = next(reader, [])
    require(all(x in header for x in ("PatientID", "Statut", "Message")),
            "Colonnes du journal RayStation non reconnues.")
    output = []
    try:
        for fields in reader:
            if not fields or not any(fields):
                continue
            require(len(fields) == len(header), "Ligne CSV incomplete ou malformee: journal a verifier.")
            record = dict(zip(header, fields))
            nip = normalise(record["PatientID"])
            status = record["Statut"].strip().upper()
            require(valid(nip) and status in {"EXPORT_APPELE", "ERREUR"},
                    "Identifiant ou statut non reconnu dans le journal.")
            output.append((nip, status, record["Message"]))
    except csv.Error as exc:
        # A quoted last record cut off by an interruption is not a completed export.
        if truncated and "unexpected end of data" in str(exc).lower():
            pass
        else:
            raise RuntimeError("Journal CSV illisible: aucune rotation.") from exc
    require(len({x[0] for x in output}) == len(output), "NIP repete dans un journal: verifier avant rotation.")
    return output, truncated


def classify(status, message):
    if status == "EXPORT_APPELE":
        return status
    text = message.lower()
    if "dossier deja existant" in text or "dossier déjà existant" in text:
        return "DOSSIER_EXISTANT_A_VERIFIER"
    if "locked" in text or "verrouill" in text:
        return "PATIENT_VERROUILLE"
    if "aucun plan" in text:
        return "AUCUN_PLAN_APPROUVE"
    if "correspondances patient" in text:
        return "CORRESPONDANCES_PATIENT"
    if "indexservice" in text or "index service" in text:
        return "ERREUR_INDEXSERVICE"
    return "ERREUR_EXTRACTION"
