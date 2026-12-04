"""Comprueba los borradores mediante el ejecutable construido y un buzón simulado."""
import hashlib
import json
import os
import subprocess
import sys
from pathlib import Path

import pdfplumber

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests"))
from test_mail_service import MailServiceTest, generate_case_letters


def pdf_digest(letters, amount):
    pdf = letters.output_path / "CARTA_A-1_ANA_VECINA.pdf"
    with pdfplumber.open(pdf) as document:
        assert len(document.pages) == 1
        assert amount in " ".join(document.pages[0].extract_text().split())
    return hashlib.sha256(pdf.read_bytes()).hexdigest()


def simulate(exe, fixture, run, label, expected=None, reason=""):
    report = fixture.root / (label + ".json")
    subprocess.run([str(exe), "--self-test-mail-draft", fixture.database_path,
                    str(run.id_mail_run), str(report)], check=True, timeout=90,
                   cwd=fixture.root, env={**os.environ, "REGULARIZACIONES_HOME": str(fixture.root)})
    data = json.loads(report.read_text(encoding="utf-8"))
    assert data["blocked"] == (expected is None), data
    assert data["sent"] == ([] if expected is None else [expected]), data
    assert reason in data["reason"].lower(), data
    print(label, json.dumps(data, ensure_ascii=False), flush=True)


def check(exe, change):
    suite = MailServiceTest("test_eml_records_missing_email_and_attaches_corresponding_pdf")
    try:
        suite.setUp()
        f = suite.fixture
        con = f.connection
        old = suite._prepare()
        digest = pdf_digest(suite.letters, "109,00 €")
        address = "ana@example.org"
        simulate(exe, f, old, change + "-control", {"to": address, "sha256": digest})
        if change == "saldo":
            con.executemany("""UPDATE owner_concept_results SET actual_cents=actual_cents+?,
                difference_cents=difference_cents+? WHERE id_propietario=? AND id_periodo=?
                AND concept_key='acs_variable'""",
                [(-1000, -1000, f.owner_one, f.period_id), (1000, 1000, f.owner_two, f.period_id)])
            con.commit()
            simulate(exe, f, old, "saldo-corregido-antes-de-regenerar", reason="saldo")
            con.execute("UPDATE regularization_cases SET estado='reconciled' WHERE id_case=?", (f.case_id,))
            f._refresh_validated_export()
            con.commit()
            current = generate_case_letters(f.database_path, id_case=f.case_id, project_root=f.root)
            assert not current.failures, current.failures
            assert current.id_letter_run != suite.letters.id_letter_run
            new_digest = pdf_digest(current, "99,00 €")
            assert new_digest != digest
            digest = new_digest
            con.execute("UPDATE regularization_cases SET estado='deliveries_generated' WHERE id_case=?", (f.case_id,))
            con.commit()
            simulate(exe, f, old, "saldo-regenerado-borrador-antiguo", reason="vigente")
            print("PDF de Ana comprobado: 109,00 € en la carta anterior y 99,00 € en la nueva.", flush=True)
        else:
            address = "ana.corregida@example.org"
            con.execute("UPDATE propietarios SET email=? WHERE id_propietario=?", (address, f.owner_one))
            con.commit()
            simulate(exe, f, old, "correo-corregido-borrador-antiguo", reason="correo")
        fresh = suite._prepare()
        assert old.id_mail_run != fresh.id_mail_run
        simulate(exe, f, fresh, change + "-borrador-nuevo", {"to": address, "sha256": digest})
        assert con.execute("SELECT COUNT(*) FROM mail_deliveries WHERE status='sent'").fetchone()[0] == 0
    finally:
        suite.doCleanups()


if __name__ == "__main__":
    exe = Path(sys.argv[1]).resolve(strict=True)
    for change in ("saldo", "correo"):
        check(exe, change)
