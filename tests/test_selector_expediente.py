"""Pruebas de interacción con la ventana de expedientes en Windows nativo."""

import os
import subprocess
import sys
import tempfile
import threading
import unittest
from contextlib import closing
from datetime import date
from pathlib import Path
from unittest.mock import patch


@unittest.skipUnless(sys.platform == "win32", "Interfaz nativa de Windows")
class SelectorExpedienteWindowsTest(unittest.TestCase):
    def ensayar(self, escenario):
        with tempfile.TemporaryDirectory() as perfil:
            resultado = subprocess.run(
                [sys.executable, __file__, escenario],
                env={**os.environ, "REGULARIZACIONES_HOME": perfil, "PYTHONUTF8": "1"},
                capture_output=True, text=True, encoding="utf-8", timeout=60,
            )
        self.assertEqual(resultado.returncode, 0, resultado.stdout + resultado.stderr)
        print(resultado.stdout.strip(), flush=True)

    def test_intro_ambiguo_conserva_el_expediente_e_intro_unico_lo_abre(self):
        self.ensayar("intro")

    def test_procesar_bloquea_ambos_selectores_y_al_terminar_se_recuperan(self):
        self.ensayar("bloqueo")


def ensayar_ventana(escenario):
    import tkinter as tk

    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "core"))
    from app import APP_PATHS, AppGestionFincas
    from expedient_service import create_case
    from gestor_bd import conectar, crear_bd, obtener_o_crear_comunidad

    APP_PATHS.prepare()
    crear_bd(str(APP_PATHS.database))
    with closing(conectar(str(APP_PATHS.database))) as con:
        comunidad = obtener_o_crear_comunidad(con, "T01", "Finca Norte")
        obtener_o_crear_comunidad(con, "T02", "Finca Sur")
        con.commit()
        casos = {
            nombre: create_case(con, comunidad, name=nombre, start_date=date(2026, 1, 1),
                                end_date=date(2026, 3, 31)).id_case
            for nombre in ("Base", "Verano Norte", "Verano Sur")
        }

    with patch.object(AppGestionFincas, "_comprobar_datos_despacho", lambda self: None):
        ventana = AppGestionFincas()
    comprobar = unittest.TestCase()
    liberar = threading.Event()
    try:
        comprobar.assertTrue(ventana.abrir_expediente(comunidad, casos["Base"]))
        ventana.update()
        selector = ventana.cb_expediente
        def clic(combo):
            combo._lbl._label.event_generate("<Button-1>", x=3, y=3)
            ventana.update()

        clic(selector)
        comprobar.assertIsNotNone(selector._panel, "El clic inicial debe abrir la lista")
        if escenario == "intro":
            def entradas(widget):
                if isinstance(widget, tk.Entry):
                    yield widget
                for hijo in widget.winfo_children():
                    yield from entradas(hijo)

            campos = list(entradas(selector._panel))
            comprobar.assertEqual(len(campos), 1, "Tres expedientes deben mostrar el buscador")
            campo = campos[0]
            def escribir_y_confirmar(texto):
                campo.delete(0, "end")
                campo.insert(0, texto)
                campo.focus_force()
                ventana.update()
                comprobar.assertEqual(ventana.focus_get(), campo)
                campo.event_generate("<KeyPress-Return>", when="tail")
                ventana.update()

            escribir_y_confirmar("Verano")
            comprobar.assertEqual(ventana.id_expediente, casos["Base"])
            comprobar.assertIsNotNone(selector._panel)
            escribir_y_confirmar("Verano Sur")
            comprobar.assertEqual(ventana.id_expediente, casos["Verano Sur"])
            comprobar.assertIsNone(selector._panel)
            print("Intro: dos coincidencias conservan Base; una coincidencia abre Verano Sur.")
        elif escenario == "bloqueo":
            selectores = (ventana.cb_comunidad, selector)
            anteriores = tuple(combo.get() for combo in selectores)
            iniciado = threading.Event()
            def trabajo():
                iniciado.set()
                liberar.wait(15)

            ventana._en_hilo(trabajo)
            comprobar.assertTrue(iniciado.wait(3))
            comprobar.assertTrue(ventana._procesando)
            comprobar.assertIsNone(selector._panel, "Al procesar debe cerrarse la lista abierta")
            for combo in selectores:
                clic(combo)
                comprobar.assertIsNone(combo._panel, "Un clic no debe abrir un selector bloqueado")
            comprobar.assertEqual(anteriores, tuple(combo.get() for combo in selectores))
            comprobar.assertEqual((ventana.id_comunidad, ventana.id_expediente), (comunidad, casos["Base"]))
            habilitados = threading.Event()
            habilitar = ventana._habilitar_botones
            def al_habilitar():
                habilitar()
                habilitados.set()
                ventana.after(30, ventana.quit)

            with patch.object(ventana, "_habilitar_botones", al_habilitar):
                ventana.after(10, liberar.set)
                limite = ventana.after(7000, ventana.quit)
                ventana.mainloop()
                ventana.after_cancel(limite)
            comprobar.assertTrue(habilitados.is_set(), "Los selectores deben recuperarse al terminar")
            for combo in selectores:
                clic(combo)
                comprobar.assertIsNotNone(combo._panel)
                combo._cerrar()
            print("Proceso: ambos selectores bloqueados, misma comunidad y expediente; ambos reabren al terminar.")
        else:
            raise ValueError(escenario)
    finally:
        liberar.set()
        ventana.destroy()


if __name__ == "__main__":
    ensayar_ventana(sys.argv[1])
