"""Selección y filtrado de los avisos mostrados antes de generar el Excel."""
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, patch

from tests.test_expedient_ui import FakeWidget, expedient_ui
from case_coherence import CoherenceReport, Finding


class Widget(FakeWidget):
    def __init__(self, master=None, **options):
        super().__init__(master, **options)
        self.value = ""
        self.visible = False

    def pack(self, **kwargs):
        self.visible = True

    grid = pack

    def pack_forget(self):
        self.visible = False

    grid_remove = pack_forget

    def set(self, value):
        self.value = value

    def get(self):
        return self.value

    def insert(self, _index, value):
        self.value = value


class CoherenceFindingsUiTest(unittest.TestCase):
    filters = ["Pendientes", "Excel del expediente", "Excel histórico", "Justificados", "Todos"]

    def setUp(self):
        findings = (Finding("overlap:1:2", "Solape de facturas"),
                    Finding("overlap:3:4", "Solape de facturas"),
                    Finding("coefficients_invalid", "Corrige los coeficientes", False),
                    Finding("invoice_single_day:5", "Servicio puntual", True, True))
        self.dialog = Widget()
        self.connection = Mock()
        self.connection.execute.return_value.fetchall.return_value = []
        app = SimpleNamespace(id_expediente=3, id_comunidad=1, ruta_bd_expedientes="prueba",
                              _refrescar_expediente=Mock())
        def patched(target, **kwargs):
            return self.enterContext(patch(target, **kwargs))
        for name in ("CTkScrollableFrame", "CTkFrame", "CTkLabel", "CTkButton", "CTkEntry",
                     "CTkComboBox", "CTkSegmentedButton"):
            patched("expedient_ui.ctk." + name, new=Widget)
        patched("expedient_ui.UIM.fuente", return_value=("Arial", 12))
        patched("expedient_ui._dialog", return_value=self.dialog)
        patched("expedient_ui.gestor_bd.conectar", return_value=self.connection)
        patched("case_workflow_actions.resolve_case_profile", return_value="perfil")
        patched("case_coherence.load_settings", return_value=expedient_ui.case_coherence.validate_settings({}))
        patched("case_coherence.evaluate", return_value=CoherenceReport("firma", findings, ()))
        self.accept = patched("case_coherence.accept_finding")
        self.warning = patched("expedient_ui.messagebox.showwarning")
        patched('expedient_ui.case_ingestion.assert_case_belongs_to_community')
        patched('expedient_ui.document_review.list_open_issues', return_value=())
        expedient_ui.open_coherence_dialog(app)

    def control(self, parent, **options):
        return next(w for w in parent.descendants() if all(w.options.get(k) == v for k, v in options.items()))

    def controls(self):
        return [w for w in self.dialog.descendants() if "command" in w.options
                and w.options.get("text", "").startswith("Bloquea el Excel del expediente y el Excel histórico\nSolape de facturas\n")]

    def test_click_and_filter_keep_the_selected_reason_and_key(self):
        buttons = self.controls()
        self.assertEqual(2, len(buttons))
        self.assertNotEqual(buttons[0].options["text"], buttons[1].options["text"])
        buttons[0].options["command"]()
        first = self.control(buttons[0].master, placeholder_text="Motivo de la diferencia legítima; se conservará en el registro")
        first.insert(0, "Motivo de la primera pareja")
        buttons[1].options["command"]()
        second = self.control(buttons[1].master, placeholder_text="Motivo de la diferencia legítima; se conservará en el registro")
        second.insert(0, "Rectificación de la segunda pareja")
        selector = self.control(self.dialog, values=self.filters)
        selector.set("Justificados")
        selector.options["command"]("Justificados")
        self.assertFalse(buttons[1].master.visible)
        selector.set("Todos")
        selector.options["command"]("Todos")
        self.assertTrue(buttons[1].master.visible)
        self.assertEqual("Motivo de la primera pareja", first.get())
        self.accept.assert_not_called()
        buttons[1].options["command"]()
        self.control(buttons[1].master, text="Aceptar con motivo").options["command"]()
        self.accept.assert_called_once_with(self.connection, 3, "perfil", "overlap:3:4",
                                           "Rectificación de la segunda pareja", expected_signature="firma")
        self.assertEqual("Justificado\nSolape de facturas\nReferencia: overlap:3:4", buttons[1].options["text"])
        self.control(self.dialog, text="Incoherencias que bloquean el Excel del expediente: 2 · Excel histórico: 1")

    def test_correction_and_justified_rows_open_without_accepting(self):
        for label in ("Bloquea el Excel del expediente\nCorrige los coeficientes", "Justificado\nServicio puntual"):
            selector = self.control(self.dialog, values=self.filters)
            selector.set("Todos")
            selector.options["command"]("Todos")
            button = self.control(self.dialog, text=label)
            button.options["command"]()
            self.assertFalse(any(w.options.get("text") == "Aceptar con motivo" for w in button.master.descendants()))
        self.accept.assert_not_called()

    def test_selects_the_clicked_mixed_invoice(self):
        issues = [SimpleNamespace(id_issue=i, archived_path=f'F-{i}.pdf', code='ELIGIBILITY_REVIEW_REQUIRED',
                                  field_name='document.eligibility', detected_value='mixed_energy_supply') for i in (21, 22)]
        parent, split = Widget(), Mock()
        expedient_ui._coherence_findings(parent, CoherenceReport('', (), ()), self.accept, mixed=issues, split=split)
        card = self.control(parent, text='Bloquea el Excel del expediente\nSeparar luz, gas y servicios · F-22.pdf · ID 22')
        selector = self.control(parent, values=self.filters)
        selector.options['command']('Justificados')
        self.assertFalse(card.visible)
        selector.options['command']('Pendientes')
        self.assertTrue(card.visible)
        card.options['command']()
        split.assert_called_once_with(issues[1])
        with patch.object(expedient_ui, 'open_mixed_energy_dialog') as editor:
            expedient_ui.open_issue_dialog('app', issues[1])
        editor.assert_called_once_with('app', issues[1])

    def test_selected_historical_invoice_owns_the_provider_editor(self):
        rows = [dict(id_factura=i, id_periodo=7, ejercicio='2025', num_factura='F-7',
                     tipo_suministro='ELECTRICIDAD', fecha_factura='2025-05-07') for i in (21, 22)]
        parent = Widget()
        save = Mock()
        expedient_ui._coherence_findings(parent, CoherenceReport('', (), ()), self.accept,
                                         historical=rows, correct=save)
        card = self.control(parent, text='Bloquea el Excel histórico\nFalta el proveedor · 2025 · F-7 · ELECTRICIDAD · 2025-05-07 · ID 22')
        card.options['command']()
        entry = self.control(card.master, placeholder_text='Nombre del proveedor')
        entry.insert(0, 'IBERDROLA')
        self.control(card.master, text='Guardar proveedor y regenerar histórico').options['command']()
        save.assert_called_once_with(rows[1], 'IBERDROLA')
        self.accept.assert_not_called()

    def test_rejected_justification_preserves_reason_and_pending_state(self):
        self.accept.side_effect = ValueError("Los datos cambiaron")
        button = self.controls()[0]
        button.options["command"]()
        reason = self.control(button.master, placeholder_text="Motivo de la diferencia legítima; se conservará en el registro")
        reason.insert(0, "Revisar con el original")
        self.control(button.master, text="Aceptar con motivo").options["command"]()
        self.warning.assert_called_once()
        self.assertEqual("Revisar con el original", reason.get())
        self.assertEqual("Bloquea el Excel del expediente y el Excel histórico\nSolape de facturas\nReferencia: overlap:1:2", button.options["text"])
