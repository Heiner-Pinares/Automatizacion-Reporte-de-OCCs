import logging
import os
import unittest
from datetime import datetime
from unittest import mock

from automatizar_nintex import (
    NintexItem,
    canonical_url,
    coincide_item,
    es_reciente,
    fecha_desde_nombre,
    normalizar,
    obtener_pendientes,
    parsear_items,
    seleccionar_adjunto,
)


SAMPLE_QUERY = (
    "http://wfportalnintex/dir/operacionescomerciales/ServiciosFacturacion/"
    "_vti_bin/owssvr.dll?XMLDATA=1&List=%7BLIST%7D&View=%7BVIEW%7D&"
    "RootFolder=%2Fdir%2Foperacionescomerciales%2FServiciosFacturacion%2FServiciosFacturacion"
)

SAMPLE_XML = """<?xml version="1.0" encoding="utf-8"?>
<xml xmlns:s="uuid:BDC6E3F0-6DA3-11d1-A2A3-00AA00C14882"
     xmlns:rs="urn:schemas-microsoft-com:rowset"
     xmlns:z="#RowsetSchema">
  <s:Schema>
    <s:ElementType name="row">
      <s:AttributeType name="ows_FileLeafRef" rs:name="Nombre" />
      <s:AttributeType name="ows_VF_x0020_Estado" rs:name="VF Estado" />
      <s:AttributeType name="ows_CS_x0020_Servicio" rs:name="CS Servicio" />
    </s:ElementType>
  </s:Schema>
  <rs:data ItemCount="4">
    <z:row ows_FileLeafRef="123;#000123.xml" ows_VF_x0020_Estado="string;#Enviado"
           ows_CS_x0020_Servicio="string;#Falla en el servicio"
           ows_ServerUrl="/dir/operacionescomerciales/ServiciosFacturacion/ServiciosFacturacion/000123.xml" />
    <z:row ows_FileLeafRef="124;#000124.xml" ows_VF_x0020_Estado="string;#Aprobado"
           ows_CS_x0020_Servicio="string;#Falla en el servicio"
           ows_ServerUrl="/dir/operacionescomerciales/ServiciosFacturacion/ServiciosFacturacion/000124.xml" />
    <z:row ows_FileLeafRef="125;#000125.xml" ows_VF_x0020_Estado="string;#Enviado"
           ows_CS_x0020_Servicio="string;#Otro servicio"
           ows_ServerUrl="/dir/operacionescomerciales/ServiciosFacturacion/ServiciosFacturacion/000125.xml" />
    <z:row ows_FileLeafRef="126;#000126.xml" ows_VF_x0020_Estado="string;#Pendiente Cierre"
           ows_CS_x0020_Servicio="string;#Falla en el servicio"
           ows_ServerUrl="/dir/operacionescomerciales/ServiciosFacturacion/ServiciosFacturacion/000126.xml" />
  </rs:data>
</xml>
"""


class NintexHelpersTest(unittest.TestCase):
    def test_normalizar(self):
        self.assertEqual(normalizar("  ENVÍADO  "), "enviado")

    def test_parsear_items(self):
        rows, columns = parsear_items(SAMPLE_XML, SAMPLE_QUERY)
        self.assertEqual(columns, ["Nombre", "VF Estado", "CS Servicio"])
        self.assertEqual(rows[0]["Nombre"], "000123.xml")
        self.assertEqual(rows[0]["VF Estado"], "Enviado")
        self.assertEqual(rows[0]["CS Servicio"], "Falla en el servicio")
        self.assertTrue(rows[0]["__url__"].endswith("/000123.xml"))

    def test_obtener_pendientes_filtra_estado(self):
        class FakeDriver:
            @staticmethod
            def execute_async_script(*_args):
                return {"status": 200, "text": SAMPLE_XML}

        with mock.patch.dict(os.environ, {"NINTEX_MAX_AGE_DAYS": "0"}):
            items = obtener_pendientes(FakeDriver(), SAMPLE_QUERY, logging.getLogger("test"))
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].nombre, "000123.xml")
        self.assertEqual(items[0].servicio, "Falla en el servicio")

    def test_obtener_pendientes_permite_estado_cierre(self):
        class FakeDriver:
            @staticmethod
            def execute_async_script(*_args):
                return {"status": 200, "text": SAMPLE_XML}

        items = obtener_pendientes(
            FakeDriver(),
            SAMPLE_QUERY,
            logging.getLogger("test"),
            estados=["Pendiente Cierre"],
        )
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].nombre, "000126.xml")

    def test_seleccionar_adjunto_prioriza_control(self):
        selected = seleccionar_adjunto(
            [
                {"href": "http://server/otro.xlsx", "text": "otro.xlsx", "near": False},
                {"href": "http://server/base.xlsx", "text": "base.xlsx", "near": True},
            ]
        )
        self.assertEqual(selected["text"], "base.xlsx")

    def test_canonical_url_ignora_fragmento(self):
        self.assertEqual(
            canonical_url("HTTP://SERVER/ruta/#seccion"),
            "http://server/ruta",
        )



class CoincideItemTest(unittest.TestCase):
    def test_coincide_por_nombre_url_y_sin_extension(self):
        url = (
            "http://wfportalnintex/dir/operacionescomerciales/ServiciosFacturacion/"
            "ServiciosFacturacion/C19264-2026-07-13T14_35_31.xml"
        )
        item = NintexItem("C19264-2026-07-13T14_35_31.xml", url, "Enviado", "Falla en el servicio")
        self.assertTrue(coincide_item(item, "C19264-2026-07-13T14_35_31.xml"))
        self.assertTrue(coincide_item(item, "C19264-2026-07-13T14_35_31"))
        self.assertTrue(coincide_item(item, url))
        self.assertFalse(coincide_item(item, "C19264-2026-10-22T18_01_17.xml"))
        self.assertFalse(coincide_item(item, ""))


class AntiguedadTest(unittest.TestCase):
    AHORA = datetime(2026, 12, 10, 10, 0, 0)

    def test_fecha_desde_nombre(self):
        self.assertEqual(
            fecha_desde_nombre("C19264-2026-12-07T14_27_11.xml"),
            datetime(2026, 12, 7, 14, 27, 11),
        )
        self.assertIsNone(fecha_desde_nombre("000123.xml"))

    def test_es_reciente_7_dias(self):
        self.assertTrue(es_reciente("C19264-2026-12-07T14_27_11.xml", 7, self.AHORA)[0])
        self.assertFalse(es_reciente("C19264-2026-10-22T18_01_17.xml", 7, self.AHORA)[0])
        self.assertFalse(es_reciente("C19264-2026-07-13T14_35_31.xml", 7, self.AHORA)[0])
        self.assertFalse(es_reciente("000123.xml", 7, self.AHORA)[0])

    def test_cero_desactiva_filtro(self):
        self.assertTrue(es_reciente("C19264-2026-07-13T14_35_31.xml", 0, self.AHORA)[0])

if __name__ == "__main__":
    unittest.main()
