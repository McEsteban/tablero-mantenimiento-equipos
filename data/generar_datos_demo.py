"""
Genera un reporte FICTICIO de órdenes de mantenimiento con el mismo formato que exporta un sistema de
gestión de mantenimiento (título en la primera fila, encabezados en la tercera y varias filas de
actividades por orden), para probar el tablero.

Ningún equipo, planta ni persona corresponde a empresas o personas reales.

Uso:  python data/generar_datos_demo.py              (crea data/mantenimiento_demo.xlsx)
      python data/generar_datos_demo.py --ordenes 6000 --semilla 7
"""
import argparse
import random
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

COLUMNAS = [
    "Código", "Equipo", "Tipo", "Centros de trabajo", "Proceso", "Propietario", "Nombre del mantenimiento",
    "Tipo de Mantenimiento", "Fecha programada de inicio", "Fecha programada de fin", "Estado",
    "Fecha real de inicio", "Fecha real de fin", "Tiempo de parada en días", "Tiempo de parada en horas", "Costo",
    "Recibido por", "Fecha de Recepción", "Generó Residuos", "Aprobado", "Hito Mantenimiento", "", " ",
    "Responsable de gestión de residuos", "Actividad", "Responsable", "Resultado", "Otros resultados",
]

# Catálogo ficticio de activos: (prefijo del código, nombre, tipo de activo, cantidad)
ACTIVOS = [
    ("INF", "Cuarto frío", "INSTALACIÓN", 12), ("INF", "Área de proceso", "INSTALACIÓN", 8),
    ("INF", "Sistema eléctrico", "INSTALACIÓN", 6), ("INF", "Red de vapor", "INSTALACIÓN", 3),
    ("AC", "Aire acondicionado", "EQUIPO", 14), ("CMP", "Compresor de aire", "EQUIPO", 4),
    ("CAL", "Caldera", "EQUIPO", 2), ("MON", "Montacargas", "EQUIPO", 5),
    ("PAS", "Pasteurizador", "MAQUINARIA", 2), ("MAR", "Marmita", "MAQUINARIA", 6),
    ("EMP", "Empacadora al vacío", "MAQUINARIA", 5), ("BAN", "Banda transportadora", "MAQUINARIA", 7),
    ("MOL", "Molino", "MAQUINARIA", 3), ("BAL", "Balanza", "MEDICIÓN", 14), ("TER", "Termómetro", "MEDICIÓN", 12),
    ("PHM", "pHmetro", "MEDICIÓN", 4),
]
CENTROS = [("Planta Central", 60), ("Planta Norte", 30), ("Oficinas", 10)]
TIPOS_MANT = [("Mantenimiento Preventivo Planificado", 41), ("Mantenimiento Correctivo Electromecanico", 22),
              ("Mantenimiento Instalación", 19), ("Verificación", 13), ("Mantenimiento Preventivo Paleativo", 3),
              ("Mantenimiento Correctivo Operativo", 1), ("Reparación Temporal", 1), ("Calibración", 1)]
ESTADOS = [("Aprobado", 44), ("Ejecutado sin aprobar", 39), ("Aprobado (Ejecutado fuera de la programación)", 10),
           ("Ejecutado sin aprobar (Ejecutado fuera de la programación)", 4), ("Vencido", 3), ("Programado", 1)]
TECNICOS = ["Técnico A. Ramírez", "Técnico B. Solano", "Técnico C. Mora", "Técnico D. Quesada", "Técnico E. Arias",
            "Técnico F. Brenes"]
PROPIETARIOS = ["Jefatura de Mantenimiento", "Jefatura de Producción", "Jefatura de Calidad", "Jefatura de Logística",
                "Administración"]
ACTIVIDADES = {
    "Preventivo": ["Inspección visual", "Limpieza general", "Lubricación", "Ajuste de tornillería",
                   "Revisión de conexiones eléctricas", "Prueba de funcionamiento"],
    "Correctivo": ["Diagnóstico de la falla", "Cambio de repuesto", "Reparación de motor", "Cambio de empaque",
                   "Prueba de funcionamiento"],
    "Verificación": ["Verificación con patrón", "Registro de lecturas", "Ajuste de lectura"],
}


def elegir(rnd, pares):
    valores, pesos = zip(*pares)
    return rnd.choices(valores, weights=pesos, k=1)[0]


def catalogo():
    equipos = []
    for prefijo, nombre, tipo, n in ACTIVOS:
        for k in range(1, n + 1):
            equipos.append((f"{prefijo}-{k:02d}", f"{nombre} #{k}", tipo))
    return equipos


def generar(ordenes: int, semilla: int) -> pd.DataFrame:
    rnd = random.Random(semilla)
    equipos = catalogo()
    hoy = datetime.now().replace(second=0, microsecond=0)
    inicio = hoy - timedelta(days=540)
    filas = []
    for _ in range(ordenes):
        codigo, equipo, tipo = rnd.choice(equipos)
        tipo_mant = elegir(rnd, TIPOS_MANT)
        if tipo == "MEDICIÓN" and rnd.random() < 0.7:
            tipo_mant = rnd.choice(["Verificación", "Calibración"])
        estado = elegir(rnd, ESTADOS)
        prog_ini = inicio + timedelta(days=rnd.randint(0, 560))
        prog_fin = prog_ini + timedelta(days=rnd.choice([0, 1, 2, 7, 14, 30]))
        ejecutado = estado not in ("Vencido", "Programado")
        fuera = "fuera de la programación" in estado
        real_ini = prog_ini + timedelta(days=rnd.randint(3, 25) if fuera else rnd.randint(-1, 2),
                                        hours=rnd.randint(7, 16), minutes=rnd.randint(0, 59))
        correctivo = "Correctivo" in tipo_mant or tipo_mant == "Reparación Temporal"
        horas = (rnd.choice([1, 2, 3, 4, 6, 8, 12, 24, 48, 72]) if correctivo else rnd.choice([0, 0, 1, 1, 2, 3])) if ejecutado else 0
        real_fin = real_ini + timedelta(hours=horas, minutes=rnd.randint(5, 50))
        costo = round(rnd.uniform(15, 400), 2) if correctivo and ejecutado and rnd.random() < 0.15 else 0
        clase = "Correctivo" if correctivo else ("Verificación" if tipo_mant in ("Verificación", "Calibración") else "Preventivo")
        acts = rnd.sample(ACTIVIDADES[clase], k=rnd.randint(2, min(4, len(ACTIVIDADES[clase]))))
        tecnico = rnd.choice(TECNICOS)
        cabecera = {
            "Código": codigo, "Equipo": equipo, "Tipo": tipo, "Centros de trabajo": elegir(rnd, CENTROS),
            "Proceso": "GESTIÓN DEL MANTENIMIENTO", "Propietario": rnd.choice(PROPIETARIOS),
            "Nombre del mantenimiento": f"{tipo_mant} - {equipo}", "Tipo de Mantenimiento": tipo_mant,
            "Fecha programada de inicio": prog_ini, "Fecha programada de fin": prog_fin, "Estado": estado,
            "Fecha real de inicio": real_ini if ejecutado else None, "Fecha real de fin": real_fin if ejecutado else None,
            "Tiempo de parada en días": horas // 24, "Tiempo de parada en horas": horas, "Costo": costo,
            "Recibido por": rnd.choice(PROPIETARIOS) if ejecutado else None,
            "Fecha de Recepción": (real_fin + timedelta(hours=rnd.randint(1, 48))) if ejecutado else None,
            "Generó Residuos": "SI" if rnd.random() < 0.01 else "NO", "Aprobado": "SI" if estado.startswith("Aprobado") else "NO",
            "Hito Mantenimiento": None, "Responsable de gestión de residuos": None,
        }
        for j, act in enumerate(acts):
            fila = dict(cabecera) if j == 0 else {}
            fila.update({"Actividad": act, "Responsable": tecnico,
                         "Resultado": ("Realizado" if ejecutado else "Pendiente"), "Otros resultados": None})
            filas.append(fila)
    return pd.DataFrame(filas, columns=COLUMNAS)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--ordenes", type=int, default=3500)
    ap.add_argument("--semilla", type=int, default=2026)
    a = ap.parse_args()
    destino = Path(__file__).parent / "mantenimiento_demo.xlsx"
    generar(a.ordenes, a.semilla).to_excel(destino, index=False, startrow=2)
    # Título en la primera fila, como el reporte original del sistema
    wb = load_workbook(destino)
    wb.active["B1"] = "R1 - REPORTE DE MANTENIMIENTO DE EQUIPOS (DATOS FICTICIOS)"
    wb.save(destino)
    print(f"{a.ordenes} órdenes ficticias guardadas en {destino}")
