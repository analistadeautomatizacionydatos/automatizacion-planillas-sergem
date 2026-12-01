import json
import os
import re
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

import fitz  # PyMuPDF
import pandas as pd
from dotenv import load_dotenv
from google import genai
from google.genai import types
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from pydantic import BaseModel, Field

load_dotenv()

# Configuración por defecto del lote actual (1 de diciembre -> 2da quincena de noviembre)
MES_POR_DEFECTO = "NOVIEMBRE"
ANIO_POR_DEFECTO = 2026
CORTE_POR_DEFECTO = "16-30"

MES_MAPA = {
    "ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4,
    "MAYO": 5, "JUNIO": 6, "JULIO": 7, "AGOSTO": 8,
    "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10,
    "NOVIEMBRE": 11, "DICIEMBRE": 12,
}


# --- Esquema estructurado para la respuesta de Gemini ---
class FilaPlanilla(BaseModel):
    fila_origen: str = Field(description="Texto exacto de la columna día/fecha en la fila (ej. '3/18', '8/23', '16-11-26').")
    manana_inicio: str = Field(default="", description="Hora inicio mañana o hora entrada (ej. '08:00', '7:00'). Vacío si no hay.")
    manana_fin: str = Field(default="", description="Hora fin mañana o hora salida si es jornada única (ej. '12:00', '11:00').")
    tarde_inicio: str = Field(default="", description="Hora inicio tarde (ej. '1:00', '1:30'). Vacío si no aplica.")
    tarde_fin: str = Field(default="", description="Hora fin tarde (ej. '5:30', '5:20'). Vacío si no aplica.")
    horas_extras: str = Field(default="", description="Horas extras diligenciadas en la fila, si existen.")
    cant_domicilios_pedidos: str = Field(default="", description="Total domicilios o # pedidos entregados.")
    fuera_perimetro_valor: str = Field(default="", description="Valor o marca en Fuera de perímetro / Vr Domicilio.")
    categorias: str = Field(default="", description="Categorías (M, P, TR, AB) o Código/Almacén (ej. 'Pollo').")
    observaciones: str = Field(default="", description="Observaciones escritas en la fila (ej. 'Lunes festivo').")
    dudas: List[str] = Field(default_factory=list, description="Lista de dudas si algún dato de esta fila es borroso, tachado, tiene firma encima o es ambiguo.")


class PlanillaExtraida(BaseModel):
    tipo_formato: str = Field(description="SERGEM_FO03007, EXITO_P1234 u OTRO")
    cedula: str = Field(default="", description="Número de cédula del mensajero/conductor sin puntos ni espacios.")
    nombre: str = Field(default="", description="Nombre completo del mensajero/conductor.")
    cliente_sucursal_pdv: str = Field(default="", description="Cliente, sucursal, punto de venta o centro de costo (ej. 'C. Bolívar - Bogotá', 'CENCO', 'N6.DS').")
    placa: str = Field(default="", description="Placa del vehículo si aparece.")
    mes: str = Field(default="", description="Mes escrito en la planilla (en mayúsculas). Vacío si no está escrito.")
    anio: Optional[int] = Field(default=None, description="Año escrito en la planilla (ej. 2026). None si no está.")
    corte: str = Field(default="", description="Quincena o corte (ej. '01-15', '15-30', '16-30', '16-11-2026 a 30-11-2026'). Vacío si no está.")
    filas: List[FilaPlanilla] = Field(default_factory=list, description="Solo las filas que tienen algún dato diligenciado (ignorar filas totalmente en blanco).")
    dudas_globales: List[str] = Field(default_factory=list, description="Dudas sobre la cabecera, imagen muy borrosa/granulada o corte no marcado.")


PROMPT_EXTRACCION = """
Eres un analista experto digitalizando planillas físicas de mensajería para SERGEM Mensajería S.A.S.
Analiza la imagen de esta planilla y extrae con máxima precisión los datos manuscritos e impresos.

Reglas estrictas:
1. Identifica si es formato 'SERGEM_FO03007' (Registro de Prestación de Servicios SERGEM) o 'EXITO_P1234' (Planilla Control de Ingreso Grupo Éxito).
2. Extrae la CÉDULA (solo dígitos, clave para buscar en el sistema) y el NOMBRE completo del mensajero/conductor.
3. Extrae Cliente / Sucursal / Punto de Venta, Placa, Mes, Año y Corte/Quincena tal como aparezcan. Si el corte no está marcado en la cabecera, déjalo vacío y agrega una nota en 'dudas_globales'.
4. Extrae ÚNICAMENTE las filas de días que tengan registros escritos (horas, almacén, pedidos, observaciones). No devuelvas filas vacías.
5. En formato 'EXITO_P1234', coloca 'HORA ENTRADA' en 'manana_inicio', 'HORA DE SALIDA' en 'manana_fin' y el nombre/código de almacén en 'categorias'.
6. NO inventes números ni letras ilegibles. Si una hora o número está borroso, tachado o tapado por una firma, pon lo más probable o déjalo vacío y explica la duda en el campo 'dudas' de esa fila.
"""


def limpiar_cedula(texto: str) -> str:
    return re.sub(r"\D+", "", texto or "")


def normalizar_texto(texto: str) -> str:
    return re.sub(r"\s+", " ", texto or "").strip().upper()


def resolver_fecha_fila(fila_texto: str, mes_num: int, anio: int, corte: str) -> str:
    limpio = (fila_texto or "").strip()

    # Caso 1: Fecha explícita tipo 16-11-26 o 16/11/2026
    m_full = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$", limpio)
    if m_full:
        d, m, y = int(m_full.group(1)), int(m_full.group(2)), int(m_full.group(3))
        if y < 100:
            y += 2000
        try:
            return f"{y:04d}-{m:02d}-{d:02d}"
        except ValueError:
            return ""

    # Caso 2: Fila combinada tipo 3/18 o 8/23
    if "/" in limpio:
        partes = [p.strip() for p in limpio.split("/") if p.strip().isdigit()]
        if len(partes) == 2:
            d1, d2 = int(partes[0]), int(partes[1])
            es_segunda = any(tok in corte for tok in ("15-30", "16-30", "16-31", "16", "30", "31"))
            dia = d2 if es_segunda else d1
            if 1 <= dia <= 31:
                return f"{anio:04d}-{mes_num:02d}-{dia:02d}"

    # Caso 3: Solo número de día
    if limpio.isdigit():
        dia = int(limpio)
        if 1 <= dia <= 31:
            return f"{anio:04d}-{mes_num:02d}-{dia:02d}"

    return ""


def analizar_imagen_con_gemini(client: genai.Client, img_bytes: bytes, modelo: str = "gemini-2.5-flash") -> PlanillaExtraida:
    response = client.models.generate_content(
        model=modelo,
        contents=[
            types.Part.from_bytes(data=img_bytes, mime_type="image/png"),
            PROMPT_EXTRACCION,
        ],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=PlanillaExtraida,
            temperature=0.1,
        ),
    )
    return PlanillaExtraida.model_validate_json(response.text)


def procesar_pdf_a_excel(
    pdf_path: Path,
    salida_excel: Path,
    pagina_inicio: int = 1,
    pagina_fin: Optional[int] = None,
    dpi: int = 200,
) -> None:
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise RuntimeError("Falta GEMINI_API_KEY en el archivo .env")

    client = genai.Client(api_key=api_key)
    doc = fitz.open(pdf_path)
    total_paginas = len(doc)
    fin = min(pagina_fin or total_paginas, total_paginas)

    tmp_dir = salida_excel.parent / "_tmp_paginas"
    tmp_dir.mkdir(parents=True, exist_ok=True)

    filas_planillas: List[Dict[str, Any]] = []
    filas_detalle: List[Dict[str, Any]] = []

    for num_pag in range(pagina_inicio, fin + 1):
        print(f"Procesando página {num_pag}/{fin}...")
        page = doc[num_pag - 1]
        pix = page.get_pixmap(dpi=dpi)
        img_bytes = pix.tobytes("png")
        (tmp_dir / f"pag_{num_pag:04d}.png").write_bytes(img_bytes)

        try:
            planilla = analizar_imagen_con_gemini(client, img_bytes)
        except Exception as exc:
            filas_planillas.append({
                "Pagina_PDF": num_pag,
                "Tipo_Formato": "ERROR",
                "Cedula": "",
                "Nombre": "",
                "Busqueda_Portal": "",
                "Cliente_Sucursal_PDV": "",
                "Placa": "",
                "Mes": MES_POR_DEFECTO,
                "Corte": CORTE_POR_DEFECTO,
                "Estado_Revision": "REVISAR",
                "Motivo_Revision": f"Error al procesar imagen: {exc}",
            })
            continue

        cedula = limpiar_cedula(planilla.cedula)
        nombre = normalizar_texto(planilla.nombre)
        busqueda_portal = f"{cedula} / {nombre}".strip(" /")

        mes_txt = normalizar_texto(planilla.mes) or MES_POR_DEFECTO
        mes_num = MES_MAPA.get(mes_txt, MES_MAPA[MES_POR_DEFECTO])
        anio = planilla.anio or ANIO_POR_DEFECTO

        corte_raw = normalizar_texto(planilla.corte)
        dudas_cab = list(planilla.dudas_globales)
        if not corte_raw:
            corte_usado = CORTE_POR_DEFECTO
            dudas_cab.append(f"Corte no marcado; asumido {CORTE_POR_DEFECTO}")
        else:
            corte_usado = corte_raw

        if not cedula:
            dudas_cab.append("Cédula vacía o ilegible")
        if not nombre:
            dudas_cab.append("Nombre vacío o ilegible")
        if not planilla.filas:
            dudas_cab.append("No se detectaron filas diligenciadas")

        filas_planillas.append({
            "Pagina_PDF": num_pag,
            "Tipo_Formato": planilla.tipo_formato,
            "Cedula": cedula,
            "Nombre": nombre,
            "Busqueda_Portal": busqueda_portal,
            "Cliente_Sucursal_PDV": normalizar_texto(planilla.cliente_sucursal_pdv),
            "Placa": normalizar_texto(planilla.placa),
            "Mes": mes_txt,
            "Corte": corte_usado,
            "Estado_Revision": "REVISAR" if dudas_cab else "OK",
            "Motivo_Revision": " | ".join(dudas_cab),
        })

        for fila in planilla.filas:
            fecha_resuelta = resolver_fecha_fila(fila.fila_origen, mes_num, anio, corte_usado)
            dudas_fila = list(fila.dudas)
            if not fecha_resuelta:
                dudas_fila.append("Fecha no resuelta")

            filas_detalle.append({
                "Pagina_PDF": num_pag,
                "Cedula": cedula,
                "Nombre": nombre,
                "Busqueda_Portal": busqueda_portal,
                "Corte": corte_usado,
                "Fila_Origen": fila.fila_origen,
                "Fecha_Resuelta": fecha_resuelta,
                "Manana_Inicio": fila.manana_inicio,
                "Manana_Fin": fila.manana_fin,
                "Tarde_Inicio": fila.tarde_inicio,
                "Tarde_Fin": fila.tarde_fin,
                "Horas_Extras": fila.horas_extras,
                "Cant_Domicilios_Pedidos": fila.cant_domicilios_pedidos,
                "Fuera_Perimetro_Valor": fila.fuera_perimetro_valor,
                "Categorias": fila.categorias,
                "Observaciones": fila.observaciones,
                "Estado_Revision": "REVISAR" if dudas_fila else "OK",
                "Motivo_Revision": " | ".join(dudas_fila),
            })

        time.sleep(0.5)

    df_planillas = pd.DataFrame(filas_planillas)
    df_detalle = pd.DataFrame(filas_detalle)

    with pd.ExcelWriter(salida_excel, engine="openpyxl") as writer:
        df_planillas.to_excel(writer, sheet_name="Planillas", index=False)
        df_detalle.to_excel(writer, sheet_name="Detalle_Dias", index=False)

    # Resaltar en amarillo suave todas las filas que requieren revisión humana
    wb = load_workbook(salida_excel)
    fill_revisar = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    for hoja in ["Planillas", "Detalle_Dias"]:
        ws = wb[hoja]
        headers = {cell.value: idx for idx, cell in enumerate(ws[1], start=1)}
        col_estado = headers.get("Estado_Revision")
        if col_estado:
            for r in range(2, ws.max_row + 1):
                if ws.cell(row=r, column=col_estado).value == "REVISAR":
                    for c in range(1, ws.max_column + 1):
                        ws.cell(row=r, column=c).fill = fill_revisar
        ws.freeze_panes = "A2"
    wb.save(salida_excel)
    print(f"Proceso finalizado. Excel guardado en: {salida_excel.resolve()}")


if __name__ == "__main__":
    # Cambia el nombre al de tu PDF local y prueba primero con páginas 1 a 5
    pdf_entrada = Path("Planillas_SERGEM.pdf")
    excel_salida = Path("Extraccion_Planillas_SERGEM.xlsx")
    procesar_pdf_a_excel(pdf_entrada, excel_salida, pagina_inicio=1, pagina_fin=5)
