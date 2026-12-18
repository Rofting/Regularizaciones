"""Comprueba los filtros y el clic en las incoherencias con una ventana real."""
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import Mock


@unittest.skipUnless(sys.platform == "win32", "Ventana nativa de Windows")
class IncoherenciasWindowsTest(unittest.TestCase):
    def test_segunda_factura_con_cada_filtro(self):
        with tempfile.TemporaryDirectory() as perfil:
            salida = subprocess.run(
                [sys.executable, __file__], capture_output=True, text=True, encoding="utf-8",
                timeout=60, env={**os.environ, "REGULARIZACIONES_HOME": perfil, "PYTHONUTF8": "1"},
            )
        self.assertEqual(salida.returncode, 0, salida.stdout + salida.stderr)
        print(salida.stdout.strip(), flush=True)


def comprobar_ventana():
    import tkinter as tk

    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "core"))
    import customtkinter as ctk
    from case_coherence import CoherenceReport, Finding
    from expedient_ui import _coherence_findings

    prueba = unittest.TestCase()
    ventana = ctk.CTk()
    ventana.geometry("820x720")

    def hijos(parent):
        for child in parent.winfo_children():
            yield child
            yield from hijos(child)

    def unico(parent, clase, coincide, descripcion):
        encontrados = [w for w in hijos(parent) if isinstance(w, clase)
                       and w.winfo_viewable() and coincide(w)]
        prueba.assertEqual(len(encontrados), 1, descripcion)
        return encontrados[0]

    def boton(parent, texto):
        return unico(parent, ctk.CTkButton, lambda w: texto in w.cget("text"), texto)

    def pulsar(widget):
        ventana.update()
        x = widget.winfo_rootx() + widget.winfo_width() // 2
        y = widget.winfo_rooty() + widget.winfo_height() // 2
        destino = ventana.winfo_containing(x, y)
        prueba.assertIn(destino, [widget, *hijos(widget)], "La fila elegida debe recibir el clic")
        punto = {"x": x - destino.winfo_rootx(), "y": y - destino.winfo_rooty()}
        destino.event_generate("<ButtonPress-1>", **punto)
        # Aceptar destruye su propio botón al pulsarlo. Tk entrega la suelta al widget actual.
        receptor = ventana.winfo_containing(x, y)
        if receptor is not None:
            receptor.event_generate("<ButtonRelease-1>", x=x - receptor.winfo_rootx(),
                                    y=y - receptor.winfo_rooty())
        ventana.update()

    def comprobar_rotulo(button, estado):
        texto = button.cget("text")
        prueba.assertTrue(texto.startswith(estado + "\n"), texto)
        rotulo = unico(button, tk.Label, lambda w: w.cget("text") == texto, texto)
        prueba.assertGreaterEqual(rotulo.winfo_width(), rotulo.winfo_reqwidth(), texto)
        prueba.assertGreaterEqual(rotulo.winfo_height(), rotulo.winfo_reqheight(), texto)
        for inicio, longitud, borde, espacio in (
            (rotulo.winfo_rootx(), rotulo.winfo_width(), button.winfo_rootx(), button.winfo_width()),
            (rotulo.winfo_rooty(), rotulo.winfo_height(), button.winfo_rooty(), button.winfo_height()),
        ):
            prueba.assertGreaterEqual(inicio, borde, texto)
            prueba.assertLessEqual(inicio + longitud, borde + espacio, texto)

    prefijo = ("Posible solape de facturas para el mismo punto de suministro durante el "
               "período de revisión del expediente. Comprueba las referencias ")
    primera = Finding("overlap:1:2", prefijo + "SERIE000001 y SERIE000002")
    segunda = Finding("overlap:3:4", prefijo + "SERIE000003 y SERIE000004")
    historicas = [dict(id_factura=i, id_periodo=7, ejercicio="2025", num_factura="F-7",
                       tipo_suministro="GAS", fecha_factura="2025-01-03") for i in (21, 22)]
    aceptar, guardar = Mock(return_value=True), Mock()
    try:
        panel = ctk.CTkFrame(ventana)
        panel.pack(fill="both", expand=True, padx=16, pady=16)
        _coherence_findings(panel, CoherenceReport("firma", (primera, segunda), ()),
                            aceptar, historical=historicas, correct=guardar)
        ventana.update()
        selector = unico(panel, ctk.CTkSegmentedButton, lambda _: True, "Selector de filtros")
        historica = boton(panel, "ID 22")
        pulsar(boton(selector, "Excel del expediente"))
        prueba.assertFalse(historica.winfo_viewable())
        expediente = boton(panel, "SERIE000004")
        comprobar_rotulo(expediente, "Bloquea el Excel del expediente y el Excel histórico")
        pulsar(boton(panel, "SERIE000002"))
        pulsar(expediente)
        detalles = [w.cget("text") for w in hijos(panel)
                    if isinstance(w, ctk.CTkLabel) and w.winfo_viewable()]
        prueba.assertIn(segunda.message, detalles)
        prueba.assertNotIn(primera.message, detalles)
        motivo = unico(panel, ctk.CTkEntry, lambda _: True, "Motivo de la fila abierta")
        motivo.insert(0, "Original comprobado")
        pulsar(boton(panel, "Aceptar con motivo"))
        aceptar.assert_called_once_with("overlap:3:4", "Original comprobado")
        pendiente = boton(panel, "SERIE000002")
        pulsar(boton(selector, "Excel histórico"))
        prueba.assertTrue(pendiente.winfo_viewable())
        prueba.assertFalse(expediente.winfo_viewable())
        comprobar_rotulo(historica, "Bloquea el Excel histórico")
        pulsar(boton(panel, "ID 21"))
        pulsar(historica)
        proveedor = unico(panel, ctk.CTkEntry, lambda _: True, "Proveedor de la fila abierta")
        proveedor.insert(0, "Proveedor de prueba")
        pulsar(boton(panel, "Guardar proveedor y regenerar histórico"))
        guardar.assert_called_once_with(historicas[1], "Proveedor de prueba")
        print("Expediente: SERIE000003 y SERIE000004 (overlap:3:4). Histórico: F-7, ID 22.")
    finally:
        ventana.destroy()


if __name__ == "__main__":
    comprobar_ventana()
