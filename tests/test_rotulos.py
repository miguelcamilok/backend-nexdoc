"""
Rótulos self-check. Run from backend-nexdoc:  python tests/test_rotulos.py
Fragments are copied from real resolutions.
"""

import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook

from services import rotulos
from services.rotulos_parser import parse_resuelve


def test_persona_baldio():
    r = parse_resuelve(
        "RESUELVE:\nARTÍCULO PRIMERO: Adjudicar a la señora ANA LIGIA GUTIERREZ GUTIERREZ, identificada con\n"
        "cédula No. 1.060.867.093, el predio denominado “El Ceral”, ubicado en la Vereda Ortega Llanos,\n"
        "ARTÍCULO SEGUNDO: otra cosa"
    )
    assert r["kind"] == "principal" and r["tipo"] == "persona"
    assert r["titulares"] == ["ANA LIGIA GUTIERREZ GUTIERREZ"], r


def test_pareja_y_a():
    r = parse_resuelve(
        "RESUELVE:\nARTICULO PRIMERO: ADJUDICAR a MARIA VICTORIANA MARTINEZ DE CARVAJAL identificado (a) con cédula de\n"
        "ciudadanía número 25324853 y a JOSE MARIA CARVAJAL identificado (a) con cédula de ciudadanía 1442803, el predio\n"
        "denominado “MATA DE GUADUA”, ubicado en el corregimiento de LA CEJA, Municipio de SUCRE"
    )
    assert r["titulares"] == ["MARIA VICTORIANA MARTINEZ DE CARVAJAL", "JOSE MARIA CARVAJAL"], r


def test_pareja_en_favor_con_encabezado_intercalado():
    r = parse_resuelve(
        "RESUELVE\nPRIMERO: CERRAR la actuación administrativa en el marco del Procedimiento Único adelantado bajo el\n"
        "asunto agrario de Titulación de la Posesión, regulado por el Decreto Ley 902 de 2017, en favor de ARNULIO\n"
        "RESOLUCIÓN No.*202631000200516*HojaN°12\n"
        "“Porlacualsecierraeltrámiteadministrativo deTitulacióndelaPosesión,en\n"
        "elmarcodelProcedimientoÚnicoreguladoporelDecretoLey902del2017”\n"
        "RUIZ GALINDEZ, identificado con cédula de ciudadanía No. 10694057 de Patía - El Bordo, Cauca, y DEYA SOLANO\n"
        "LASSO, identificada con cédula de ciudadanía No. 34671707 de Patía, a quienes les fue asignado\n"
        "SEGUNDO: DECLARAR"
    )
    assert r["titulares"] == ["ARNULIO RUIZ GALINDEZ", "DEYA SOLANO LASSO"], r


def test_municipio_el_tambo():
    r = parse_resuelve(
        "RESUELVE\nPRIMERO: CERRAR la actuación administrativa en el marco del proceso administrativo de\n"
        "Titulación, regulado por el Decreto Ley\n902 de 2017, en favor de MUNICIPIO DE EL TAMBO, identificado con Nit No. 891500978-6,\n"
        "a quien le fue asignado solicitud No. EDP1515177. En relación con el predio rural denominado I.E.\n"
        "FUNDACION PARA LA EDUCACION AGROPECUARIA JOSE MARIA OBANDO SEDE\n"
        "LOMA LARGA SAN JOAQUIN Y SALON COMUNAL.\nSEGUNDO: DECLARAR"
    )
    assert r["tipo"] == "municipio" and r["municipio"] == "MUNICIPIO DEL TAMBO", r
    assert r["predio"] == "I.E. FUNDACION PARA LA EDUCACION AGROPECUARIA JOSE MARIA OBANDO SEDE LOMA LARGA SAN JOAQUIN Y SALON COMUNAL", r


def test_municipio_el_municipio_de():
    r = parse_resuelve(
        "RESUELVE\nPRIMERO: CERRAR la actuación, en favor de EL MUNICIPIO DE BALBOA identificado con NIT 891500869-1, a\n"
        "quien le fue asignado. En relación con el predio rural denominado CENTRO EDUCATIVO\n"
        "SANABRIA SEDE PEDRO ANTONIO GARCIA.\nSEGUNDO: DECLARAR"
    )
    assert r["municipio"] == "MUNICIPIO DE BALBOA", r
    assert r["predio"] == "CENTRO EDUCATIVO SANABRIA SEDE PEDRO ANTONIO GARCIA", r


def test_correccion():
    r = parse_resuelve("RESUELVE\nPRIMERO: CORREGIR la Resolución de cierre No. 20223100092916 del veintinueve (29)\nSEGUNDO: x")
    assert r["kind"] == "correccion"


def test_sin_resuelve():
    assert parse_resuelve("Certificado de tradición. Matrícula 120-263311") is None


def test_abreviacion_conserva_datos():
    rotulo, abreviado = rotulos.build_rotulo({
        "tipo": "municipio",
        "municipio": "MUNICIPIO DEL TAMBO",
        "predio": "I.E. FUNDACION PARA LA EDUCACION AGROPECUARIA JOSE MARIA OBANDO SEDE LOMA LARGA SAN JOAQUIN Y SALON COMUNAL",
    })
    assert abreviado
    assert rotulo == "MUNICIPIO DEL TAMBO/I.E. JOSE MARIA OBANDO SEDE LOMA LARGA SAN JOAQUIN Y SALON COMUNAL", rotulo
    short, abreviado = rotulos.build_rotulo({"tipo": "municipio", "municipio": "MUNICIPIO DE BALBOA", "predio": "ESCUELA RURAL MIXTA"})
    assert short == "MUNICIPIO DE BALBOA/ESCUELA RURAL MIXTA" and not abreviado


def test_nombres_nunca_se_recortan():
    largo = "JOSE AGDEL ROSERO MARTINEZ DE LA CRUZ/NERCY MARGARITA CARVAJAL MARTINEZ DE LOS RIOS"
    rotulo, _ = rotulos.build_rotulo({"tipo": "persona", "titulares": largo.split("/")})
    assert rotulo == largo
    assert rotulos.fit(largo) == (22, True)
    assert rotulos.fit("ANA LIGIA GUTIERREZ GUTIERREZ") == (26, False)


def test_carpetas_sin_resolucion_no_desaparecen():
    assert rotulos.analyze_folder("MARIA EIDELY BENAVIDES PERAFAN_LAGUNILLA", [], vacia=True)["observaciones"][0]["tipo"] == "VACIA"
    assert rotulos.analyze_folder("GAMALIER URREA SALINAS_LOS PINOS", [])["observaciones"][0]["tipo"] == "SIN_RESOLUCION"


def test_comparacion_con_carpeta():
    item = {"tipo": "persona", "titulares": ["MARIA VICTORIANA MARTINEZ DE CARVAJAL", "JOSE MARIA CARVAJAL"], "rotulo": "X"}
    assert rotulos.compare_with_folder(item, "MARIA VICTORIANA MARTINEZ CARVAJAL_MATA DE GUADUA")["nivel"] == "distinto"
    assert rotulos.compare_with_folder(item, "MARÍA VICTORIANA  MARTINEZ DE CARVAJAL_MATA DE GUADUA") is None
    muni = {"tipo": "municipio", "predio": "CENTRO EDUCATIVO SANABRIA SEDE PEDRO ANTONIO GARCIA", "rotulo": "MUNICIPIO DE BALBOA/..."}
    assert rotulos.compare_with_folder(muni, "ESCUELA RURAL MIXTA")["nivel"] == "archivo"


def test_excel_una_hoja_por_categoria():
    items = [
        {"categoria": "PRIVADOS", "responsable": "DORA", "carpeta": "B_X", "rotulo": "ARNULIO RUIZ GALINDEZ/DEYA SOLANO LASSO"},
        {"categoria": "BALDIOS", "responsable": "DORA", "carpeta": "Z_X", "rotulo": "zeta persona"},
        {"categoria": "BALDIOS", "responsable": "DORA", "carpeta": "A_X", "rotulo": "ANA LIGIA GUTIERREZ GUTIERREZ"},
    ]
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "r.xlsx")
        rotulos.build_excel(items, out)
        wb = load_workbook(out)
        assert wb.sheetnames == ["BALDIOS", "PRIVADOS"]
        ws = wb["BALDIOS"]
        assert ws["B3"].value == "ANA LIGIA GUTIERREZ GUTIERREZ" and ws["B4"].value == "ZETA PERSONA"
        assert ws["B3"].font.b and ws["B3"].font.sz == 26
        assert "B3:G3" in [str(r) for r in ws.merged_cells.ranges]
        wb.close()


def test_pdf_una_categoria_por_pagina():
    import pypdfium2

    items = [
        {"categoria": "PRIVADOS", "responsable": "DORA", "carpeta": "B_X", "rotulo": "ARNULIO RUIZ GALINDEZ/DEYA SOLANO LASSO"},
        {"categoria": "BALDIOS", "responsable": "DORA", "carpeta": "A_X", "rotulo": "ANA LIGIA GUTIERREZ GUTIERREZ"},
        {"categoria": "BALDIOS", "responsable": "DORA", "carpeta": "I_X",
         "rotulo": "MUNICIPIO DEL TAMBO/I.E. JOSE MARIA OBANDO SEDE LOMA LARGA SAN JOAQUIN Y SALON COMUNAL"},
    ] + [{"categoria": "BALDIOS", "responsable": "DORA", "carpeta": f"Z{i}", "rotulo": f"PERSONA {i}"} for i in range(20)]
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "r.pdf")
        rotulos.build_pdf(items, out)
        pdf = pypdfium2.PdfDocument(out)
        # 22 BALDIOS rows (one on two lines) overflow one page; PRIVADOS starts its own
        assert len(pdf) == 3, len(pdf)
        w, h = pdf[0].get_size()
        assert round(w) == 792 and round(h) == 612, (w, h)  # letter landscape, points
        pdf.close()


if __name__ == "__main__":
    tests = [(n, f) for n, f in sorted(globals().items()) if n.startswith("test_")]
    for name, fn in tests:
        fn()
        print("ok  ", name)
    print(f"{len(tests)} tests ok")
