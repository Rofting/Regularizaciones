"""Comprueba la guía lateral en la ventana nativa, con un perfil aislado."""

import os
import subprocess
import sys
import tempfile
import unittest
from contextlib import closing
from datetime import date
from pathlib import Path
from unittest.mock import patch


@unittest.skipUnless(sys.platform == "win32", "Ventana nativa de Windows")
class MenuLateralWindowsTest(unittest.TestCase):
    def test_paso_y_accion_siguen_al_expediente_seleccionado(self):
        with tempfile.TemporaryDirectory() as perfil:
            salida = subprocess.run(
                [sys.executable, __file__], capture_output=True, text=True,
                encoding="utf-8", timeout=60,
                env={**os.environ, "REGULARIZACIONES_HOME": perfil, "PYTHONUTF8": "1"},
            )
        self.assertEqual(salida.returncode, 0, salida.stdout + salida.stderr)
        print(salida.stdout.strip(), flush=True)


def comprobar_ventana():
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "core"))
    import customtkinter as ctk
    from app import APP_PATHS, AppGestionFincas
    from case_readiness import CaseReadinessReport, ReadinessBlocker
    from expedient_service import create_case
    from expedient_ui import guided_workspace_state
    from gestor_bd import conectar, obtener_o_crear_comunidad

    with patch.object(AppGestionFincas, "_comprobar_datos_despacho", lambda self: None):
        ventana = AppGestionFincas()
    prueba = unittest.TestCase()

    def indicaciones():
        return ventana.menu_paso.cget("text"), ventana.menu_accion.cget("text")

    def mostrar(estado, paso, accion, incidencias=0, informe=None):
        guia = guided_workspace_state(has_case=True, document_count=2, open_issue_count=incidencias,
                                      case_status=estado, readiness_report=informe)
        ventana._actualizar_workspace(guia)
        ventana.update()
        prueba.assertEqual(indicaciones(), (paso, f"Siguiente: {accion}"))
        prueba.assertEqual(ventana.workspace_primary.cget("text"), accion)
        print(f"{paso} | {accion}")

    try:
        ventana.geometry("1020x680")
        ventana.update()
        prueba.assertEqual(indicaciones(), ("Sin expediente", "Elige una comunidad"))
        with closing(conectar(str(APP_PATHS.database))) as con:
            comunidad = obtener_o_crear_comunidad(con, "T01", "Finca Norte")
            obtener_o_crear_comunidad(con, "T02", "Sin expedientes")
            con.commit()
            caso = create_case(con, comunidad, name="Prueba", start_date=date(2026, 1, 1),
                               end_date=date(2026, 3, 31))
        ventana._cargar_comunidades()
        prueba.assertTrue(ventana.abrir_expediente(comunidad, caso.id_case))
        ventana.update()
        inicial = indicaciones()
        prueba.assertTrue(inicial[0].startswith("Paso "))
        prueba.assertEqual(inicial[1], "Siguiente: " + ventana.workspace_primary.cget("text"))
        mostrar("draft", "Paso 1 de 4 · Fuentes", "Añadir fuentes")
        mostrar("under_review", "Paso 2 de 4 · Validar", "Resolver incidencias", incidencias=1)
        mostrar("under_review", "Paso 2 de 4 · Validar", "Confirmar fuentes")
        mostrar("ready_for_calculation", "Paso 3 de 4 · Reparto", "Generar Excel oficial")
        mostrar("calculated", "Paso 3 de 4 · Reparto", "Calcular reparto")
        bloqueo = ReadinessBlocker("UNCONFIRMED_FIXED_COSTS", "excel", "Revisar B6", "review_fixed_costs")
        mostrar("ready_for_calculation", "Paso 3 de 4 · Reparto", "Revisar gastos fijos",
                informe=CaseReadinessReport(caso.id_case, (bloqueo,)))
        ventana._actualizar_etapa("fuentes")
        ventana.update()
        prueba.assertEqual(ventana.workflow_step_rows["fuentes"]._marker.cget("text"), "✓")
        prueba.assertEqual(ventana.workflow_step_rows["cartas"]._marker.cget("text"), "○")
        mostrar("reconciled", "Paso 4 de 4 · Cartas", "Generar cartas")
        for estado in ("deliveries_generated", "closed"):
            mostrar(estado, "4 de 4 · Completados", "Preparar correos")
            prueba.assertTrue(all(fila._status == "done" for fila in ventana.workflow_step_rows.values()))
        for tema in ("Dark", "Light"):
            ctk.set_appearance_mode(tema)
            ventana.update()
            for rotulo in (ventana.menu_paso, ventana.menu_accion):
                prueba.assertTrue(rotulo.winfo_viewable())
                prueba.assertLessEqual(rotulo.winfo_rootx() + rotulo.winfo_width(),
                                       ventana.workspace_headline.winfo_rootx())
        # Encolar un repintado del expediente anterior y cambiar antes de que se ejecute.
        ventana._refrescar_expediente()
        ventana.cb_comunidad.set("T02 — Sin expedientes")
        ventana._on_comunidad_seleccionada()
        ventana.update()
        prueba.assertIsNone(ventana.id_expediente)
        prueba.assertEqual(indicaciones(), ("Sin expediente", "Siguiente: Crear expediente"))
        prueba.assertTrue(all(fila._status == "pending" for fila in ventana.workflow_step_rows.values()))
        prueba.assertEqual(ventana.workspace_primary.cget("text"), "Crear expediente")
        prueba.assertTrue(ventana.abrir_expediente(comunidad, caso.id_case))
        ventana.update()
        prueba.assertEqual(indicaciones(), inicial)
        print("Cambio de comunidad: guía vacía y recuperación del expediente verificadas.")
    finally:
        ventana.destroy()


if __name__ == "__main__":
    comprobar_ventana()
