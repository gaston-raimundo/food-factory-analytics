import json, random, math
from datetime import date, timedelta

random.seed(42)

LINEAS = {
    "L1": {"nombre": "Línea Frutilla",      "meta_turno_kg": 1400, "producto_base": "Prep. Frutilla"},
    "L2": {"nombre": "Línea Durazno",        "meta_turno_kg": 1200, "producto_base": "Prep. Durazno"},
    "L3": {"nombre": "Línea Frutos Rojos",   "meta_turno_kg": 1100, "producto_base": "Prep. Frutos Rojos"},
    "L4": {"nombre": "Línea Cítricos",       "meta_turno_kg": 1300, "producto_base": "Prep. Naranja/Mango"},
}

PRODUCTOS = {
    "L1": ["Prep. Frutilla 45%", "Prep. Frutilla 30%"],
    "L2": ["Prep. Durazno 45%", "Prep. Durazno Light"],
    "L3": ["Prep. Frutos Rojos Mix", "Prep. Arándano", "Prep. Frambuesa"],
    "L4": ["Prep. Naranja", "Prep. Mango", "Prep. Naranja-Mango Mix"],
}

TURNOS = ["Mañana", "Tarde"]

OPERARIOS = {
    "Mañana": ["García J.", "López M.", "Rodríguez P.", "Fernández A."],
    "Tarde":  ["Díaz R.", "Torres S.", "Méndez C.", "Suárez L."],
}

TIPOS_PARO = [
    ("Mecánico",    0.22),
    ("Eléctrico",   0.10),
    ("Calidad",     0.15),
    ("Limpieza CIP",0.20),
    ("Planificado", 0.18),
    ("Abastecimiento MP", 0.15),
]

DESC_PARO = {
    "Mecánico":           ["Falla bomba dosificadora", "Rotura correa transportadora", "Falla agitador", "Fuga en válvula"],
    "Eléctrico":          ["Falla sensor temperatura", "Corte de energía", "Falla tablero eléctrico"],
    "Calidad":            ["Rechazo por Brix fuera de spec", "Contaminación cruzada", "pH fuera de rango"],
    "Limpieza CIP":       ["CIP programado entre lotes", "CIP por cambio de producto", "CIP correctivo"],
    "Planificado":        ["Mantenimiento preventivo", "Cambio de formato", "Capacitación"],
    "Abastecimiento MP":  ["Espera de fruta procesada", "Falta de azúcar", "Demora en logística"],
}

registros = []
inicio = date(2026, 1, 1)
fin    = date(2026, 3, 31)
dia    = inicio

while dia <= fin:
    es_fin_semana = dia.weekday() >= 6  # solo domingo para dar algún paro
    for cod_linea, cfg in LINEAS.items():
        for turno in TURNOS:
            # ~5% de ausencia de turno (parada total)
            if random.random() < 0.04:
                continue

            meta = cfg["meta_turno_kg"]
            # Variación realista: eficiencia entre 72% y 105%
            efic = random.gauss(0.88, 0.07)
            efic = max(0.65, min(1.05, efic))
            producido = round(meta * efic, 1)

            # Paros: 0-3 eventos por turno
            n_paros = random.choices([0, 1, 2, 3], weights=[0.40, 0.35, 0.18, 0.07])[0]
            tiempo_paro = 0
            tipo_paro = "Sin Paro"
            desc_paro  = "-"
            if n_paros > 0:
                tipo_elegido = random.choices(
                    [t[0] for t in TIPOS_PARO],
                    weights=[t[1] for t in TIPOS_PARO]
                )[0]
                tipo_paro = tipo_elegido
                desc_paro = random.choice(DESC_PARO[tipo_elegido])
                # Duración realista según tipo
                duraciones = {
                    "Mecánico": (20, 90),
                    "Eléctrico": (15, 60),
                    "Calidad": (10, 45),
                    "Limpieza CIP": (30, 90),
                    "Planificado": (30, 120),
                    "Abastecimiento MP": (15, 60),
                }
                lo, hi = duraciones[tipo_elegido]
                tiempo_paro = sum(
                    random.randint(lo, hi) for _ in range(n_paros)
                )
                tiempo_paro = min(tiempo_paro, 300)

            tiempo_operacion = 480  # 8h turno en minutos
            tiempo_efectivo  = tiempo_operacion - tiempo_paro

            # Materia prima (ratio ~1.08 kg MP por kg producto)
            mp_ratio = random.uniform(1.06, 1.12)
            materia_prima = round(producido * mp_ratio, 1)

            # Merma (2-6% de MP)
            merma_pct = random.uniform(0.02, 0.06)
            merma = round(materia_prima * merma_pct, 1)

            # Lotes (~250 kg por lote estándar)
            lotes = max(1, round(producido / 250))

            producto = random.choice(PRODUCTOS[cod_linea])
            operario = random.choice(OPERARIOS[turno])

            registros.append({
                "Fecha":               dia.isoformat(),
                "Linea":               cod_linea,
                "Nombre_Linea":        cfg["nombre"],
                "Turno":               turno,
                "Producto":            producto,
                "Operario":            operario,
                "Cant_Producida_kg":   producido,
                "Meta_Turno_kg":       meta,
                "Tiempo_Operacion_min":tiempo_operacion,
                "Tiempo_Paro_min":     tiempo_paro,
                "Tiempo_Efectivo_min": tiempo_efectivo,
                "Tipo_Paro":           tipo_paro,
                "Desc_Paro":           desc_paro,
                "Materia_Prima_kg":    materia_prima,
                "Merma_kg":            merma,
                "Lotes_Completados":   lotes,
            })
        
    dia += timedelta(days=1)

print(f"Registros generados: {len(registros)}")
with open("/sessions/gallant-stoic-ptolemy/datos_produccion.json", "w", encoding="utf-8") as f:
    json.dump(registros, f, ensure_ascii=False, indent=2)
print("JSON guardado.")
