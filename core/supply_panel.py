"""Inventario y revisión del gas de la comunidad seleccionada."""
from contextlib import closing
from pathlib import Path
import sqlite3
from tkinter import filedialog, messagebox
import customtkinter as ctk

import gas_recovery as gas
import gestor_bd
import supply_inventory as inventory


def show(app, content, dialog, community, refresh):
    db = str(app.ruta_bd_expedientes)
    title = 'Inventario de suministros'

    def current():
        if community != app.id_comunidad or db != str(app.ruta_bd_expedientes):
            messagebox.showwarning(title, 'Vuelve a abrir la comunidad.', parent=dialog)
            return False
        return True

    if not current():
        return
    with closing(gestor_bd.conectar(db)) as con:
        contracts = inventory.entries(con, community)
        invoices = gas.pending(con, community)
    for child in content.winfo_children():
        child.destroy()

    def button(text, fn):
        ctk.CTkButton(content, text=text, command=fn).pack(anchor='w', padx=12, pady=4)

    def label(text):
        ctk.CTkLabel(content, text=text, wraplength=720, justify='left').pack(anchor='w', padx=12, pady=4)

    def done():
        refresh()
        app._refrescar_expediente()

    button('Volver a Coherencia', refresh)
    label('Suministros de la comunidad · Indica la fecha de baja para cerrar un contrato.')
    form = ctk.CTkFrame(content)
    form.pack(fill='x', padx=12)
    widgets = {}
    original = None
    for i, (key, caption, options) in enumerate((
            ('kind', 'Suministro', inventory.KINDS), ('point', 'CUPS o referencia de agua', ()),
            ('provider', 'Proveedor', ()), ('cadence', 'Periodicidad', inventory.CADENCES),
            ('starts', 'Alta (dd/mm/aaaa)', ()), ('ends', 'Baja opcional (dd/mm/aaaa)', ()))):
        col = i % 3
        line = 2 * (i // 3)
        ctk.CTkLabel(form, text=caption).grid(row=line, column=col, padx=8)
        widget = ctk.CTkOptionMenu(form, values=list(options)) if options else ctk.CTkEntry(form, width=200)
        widget.grid(row=line + 1, column=col, padx=8, pady=6)
        widgets[key] = widget

    def edit(item=None):
        nonlocal original
        original = item
        for key, widget in widgets.items():
            value = (item or {}).get(key)
            if key in ('kind', 'cadence'):
                widget.set(value or ('GAS' if key == 'kind' else 'Mensual'))
            else:
                widget.delete(0, 'end')
                widget.insert(0, value or '')
        submit.configure(text='Guardar cambios' if item else 'Guardar alta')

    def save():
        if not current():
            return
        try:
            with closing(gestor_bd.conectar(db)) as con:
                inventory.save(con, community, original=original, **{k: w.get() for k, w in widgets.items()})
        except (ValueError, sqlite3.Error, OSError, RuntimeError) as error:
            messagebox.showerror(title, str(error), parent=dialog)
            return
        done()

    submit = ctk.CTkButton(form, text='Guardar alta', command=save)
    submit.grid(row=4, column=0, pady=8)
    ctk.CTkButton(form, text='Limpiar / nueva alta', command=edit).grid(row=4, column=1)
    label('Irregular comprueba que haya al menos una factura durante la vigencia en cada ejercicio.')
    for c in contracts:
        label(f"{c['kind']} · {c['point']} · {c['provider']} · {c['cadence']} · "
              f"{c['starts']} → {c['ends'] or 'en vigor'}")
        button('Editar suministro', lambda item=c: edit(item))

    def review(row):
        if not current():
            return
        try:
            with closing(gestor_bd.conectar(db)) as con:
                doc = gas.source(con, row)
        except (ValueError, sqlite3.Error) as error:
            messagebox.showerror(title, str(error), parent=dialog)
            return
        path = doc[0] if doc and Path(doc[0]).is_file() else filedialog.askopenfilename(
            parent=dialog, title='Selecciona la factura original', filetypes=[('PDF', '*.pdf')])
        if not path:
            return

        def finish(proposal, error):
            if not form.winfo_exists() or not current():
                return
            if error:
                messagebox.showerror(title, error, parent=dialog)
                return
            prompt = (f"{Path(path).name}\n{describe(row)}\n¿Confirmas {proposal.volume:g} m³ de gas?\n"
                      "Se conservarán los kWh y los importes. Después puedes regenerar el Excel histórico.")
            if messagebox.askyesno(title, prompt, parent=dialog) and current():
                try:
                    with closing(gestor_bd.conectar(db)) as con:
                        gas.confirm(con, community, proposal)
                except (ValueError, OSError, sqlite3.Error, RuntimeError) as exc:
                    messagebox.showerror(title, str(exc), parent=dialog)
                    return
                done()

        def run():
            try:
                with closing(gestor_bd.conectar(db)) as con:
                    proposal = gas.propose(con, row, path)
            except Exception as exc:
                app.after(0, lambda msg=str(exc): finish(None, msg))
            else:
                app.after(0, lambda: finish(proposal, None))

        app._en_hilo(run)

    def describe(row):
        return (f"{row['proveedor']} · {row['num_factura']} · ID {row['id_factura']} · "
                f"{row['fecha_inicio']} → {row['fecha_fin']} · {row['consumo_total']} kWh")

    label(f'Facturas de gas sin volumen confirmado · {len(invoices)}')
    for row in invoices:
        label(describe(row))
        button('Revisar m³ en el PDF', lambda item=row: review(item))
