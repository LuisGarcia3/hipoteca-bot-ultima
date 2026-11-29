"""Cuentas locales de demostración: NO autentican titulares de créditos del INVI."""
from __future__ import annotations
import hashlib
import hmac
import os
import re
import sqlite3
from pathlib import Path

BASE = Path(__file__).resolve().parent / 'datos' / 'usuarios_locales.sqlite3'
ITERACIONES = 350_000


def correo_valido(correo: str) -> bool:
    return bool(re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]{2,}", correo.strip())) and len(correo) <= 254


def conectar():
    BASE.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(BASE, timeout=10)
    conn.execute("""CREATE TABLE IF NOT EXISTS usuarios (
      correo TEXT PRIMARY KEY, sal BLOB NOT NULL, hash_clave BLOB NOT NULL,
      iteraciones INTEGER NOT NULL, aceptacion_terminos TEXT NOT NULL
    )""")
    return conn


def registrar(correo: str, clave: str, fecha_aceptacion: str) -> tuple[bool, str]:
    correo = correo.strip().lower()
    if not correo_valido(correo):
        return False, 'Introduzca un correo electrónico con formato válido.'
    if len(clave) < 10 or len(clave) > 128:
        return False, 'La contraseña debe tener entre 10 y 128 caracteres.'
    sal = os.urandom(16)
    clave_hash = hashlib.pbkdf2_hmac('sha256', clave.encode('utf-8'), sal, ITERACIONES)
    with conectar() as conn:
        try:
            conn.execute('INSERT INTO usuarios VALUES (?, ?, ?, ?, ?)',
                         (correo, sal, clave_hash, ITERACIONES, fecha_aceptacion))
            return True, 'Cuenta local creada.'
        except sqlite3.IntegrityError:
            return False, 'Este correo ya tiene una cuenta local. Seleccione Iniciar sesión.'


def verificar(correo: str, clave: str) -> bool:
    correo = correo.strip().lower()
    if not correo_valido(correo):
        return False
    with conectar() as conn:
        row = conn.execute('SELECT sal, hash_clave, iteraciones FROM usuarios WHERE correo=?', (correo,)).fetchone()
    if not row:
        # Evitar diferencias muy grandes en tiempo de respuesta entre cuentas existentes/inexistentes.
        hashlib.pbkdf2_hmac('sha256', clave.encode('utf-8'), b'0'*16, ITERACIONES)
        return False
    sal, esperado, rondas = row
    calculado = hashlib.pbkdf2_hmac('sha256', clave.encode('utf-8'), sal, rondas)
    return hmac.compare_digest(calculado, esperado)


def eliminar_cuenta(correo: str, clave: str) -> bool:
    """Elimina la cuenta local si la contraseña coincide (no elimina respaldos externos)."""
    correo = correo.strip().lower()
    if not verificar(correo, clave):
        return False
    with conectar() as conn:
        cur = conn.execute('DELETE FROM usuarios WHERE correo=?', (correo,))
        return cur.rowcount == 1
