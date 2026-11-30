import json
import os

import fitz

import batch_extract as be
import sample_docs


def test_main_lee_reportes_ignora_otros_y_excluye(tmp_path, monkeypatch):
    reportes = tmp_path / 'reportes'
    work = tmp_path / 'work'
    reportes.mkdir()
    work.mkdir()
    monkeypatch.setattr(be, 'FOLDER', str(reportes))
    monkeypatch.setattr(be, 'OUT', str(work))
    monkeypatch.setattr(be, 'EXCLUDED_COMITENTES', {'CONSOLIDADO', '99999'})

    sample_docs.cartera_pdf(str(reportes / 'Cartera_12345_20260315.pdf'))
    sample_docs.cartera_pdf(str(reportes / 'Cartera_99999_20260315.pdf'), comitente='99999')
    # un PDF que llega por mail y no es un reporte de cartera: se ignora sin cortar nada
    otro = fitz.open()
    otro.new_page().insert_text((50, 50), 'Certificado de Retencion')
    otro.save(str(reportes / 'Certificado de Retencion.pdf'))
    # un archivo con nombre de reporte que no se puede leer: es un aviso
    (reportes / 'Cartera_55555_20260315.pdf').write_bytes(b'no es un pdf')

    be.main()

    data = json.loads((work / 'all_carteras.json').read_text(encoding='utf-8'))
    assert [d['comitente'] for d in data] == ['12345']
    assert data[0]['fecha_resolved'] == '2026-03-15'
    assert data[0]['fecha_source'] == 'pdf_text'

    warnings = json.loads((work / 'extract_warnings.json').read_text(encoding='utf-8'))
    assert warnings['ignored'] == ['Certificado de Retencion.pdf']
    assert [e['file'] for e in warnings['errors']] == ['Cartera_55555_20260315.pdf']
