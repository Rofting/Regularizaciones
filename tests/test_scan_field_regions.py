from pathlib import Path
import sys
import unittest
from types import SimpleNamespace
from PIL import Image
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'core'))
from lector_pdf import _normalizar_decimales_ocr
from invoice_extractors import FieldEvidence
from scan_preprocessing import inspect_invoice_regions, apply_scan_evidence
from source_preview import Evidence, scanned_pdf_match

class ScanFieldRegionTests(unittest.TestCase):
    def setUp(self):
        self.image = Image.new('RGB',(300,240),'white')
        self.box = [[10,40],[260,40],[260,60],[10,60]]

    def read(self, text, score, again, repeat=False):
        texts, boxes = [text], [self.box]
        if repeat:
            texts, boxes = texts*2, boxes+[[[10,150],[200,150],[200,180],[10,180]]]
        raw = SimpleNamespace(txts=texts, scores=[score]*len(texts), boxes=boxes)
        return inspect_invoice_regions(self.image,raw,3,again)

    def evidence(self,name,value,regions):
        f=FieldEvidence(value=value,confidence='high',source='text',locator={'fragment':'x'},rule_id='test')
        return apply_scan_evidence({name:f},regions)[name]

    def test_decimals_stay_in_same_line_and_column(self):
        clean=_normalizar_decimales_ocr
        self.assertEqual(clean('Total: 6.279 49€'),'Total: 6.279,49€')
        for sep in ('\n','\r\n','\t','   '):
            value='15'+sep+'28 €'
            self.assertEqual(clean(value),value)

    def test_blurry_total_rechecks_only_its_crop(self):
        sizes=[]
        def again(im):
            sizes.append(im.size)
            return 'Importe total: 16,28 €'
        regions=self.read('Importe total: 15,28 €',.71,again)
        self.assertEqual(len(sizes),1)
        self.assertLess(sizes[0][1],self.image.height)
        field=self.evidence('importe_total','15.28',regions)
        self.assertEqual(field.confidence,'low')
        self.assertEqual(field.locator['recheck'],'16.28')

    def test_clean_consumption_has_page_and_coordinates_without_retry(self):
        r=self.read('Consumo de gas: 159 kWh',.98,lambda im:self.fail('unexpected reread'))
        f=self.evidence('consumo_kwh','159',r)
        self.assertEqual(f.locator['page'],3)
        ev=Evidence(value='159',page=3,bbox_norm=f.locator['bbox_norm'])
        hit=scanned_pdf_match(ev,600,480)
        self.assertEqual(hit.boxes,((20.,80.,520.,120.),))

    def test_ambiguous_location_is_not_highlighted(self):
        r=self.read('Consumo: 159 kWh',.99,lambda im:self.fail(),repeat=True)
        self.assertNotIn('bbox_norm',self.evidence('consumo_kwh','159',r).locator)

    def test_quantity_after_the_unit_in_a_water_table(self):
        regions = self.read('Consumo (m³) 36', .98, lambda image: self.fail('unexpected reread'))
        self.assertEqual('36', regions[0]['value'])
        self.assertFalse(regions[0]['conflict'])

    def test_empty_label_on_another_page_cannot_invalidate_a_printed_total(self):
        regions = self.read('Importe total', .70, lambda im: '')
        self.assertNotIn('recheck', self.evidence('importe_total','828.92',regions).locator)
