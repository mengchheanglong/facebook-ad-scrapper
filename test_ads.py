import json, os, unittest, tempfile
from unittest.mock import patch
from pathlib import Path
from openpyxl import load_workbook
import ads


class TestAds(unittest.TestCase):
    @patch.dict(os.environ, {}, clear=True)
    def test_no_credentials(self):
        with self.assertRaisesRegex(ValueError, 'META_ACCESS_TOKEN'):
            ads.pull('Restaurant')

    def test_mapping(self):
        # Unit fixture only, not a live API response.
        row = {'id':'001','creative':{'object_story_spec':{'link_data':{
            'message':'សួស្តី', 'call_to_action':{'type':'MESSAGE_PAGE'}}}}}
        result = ads.normalize(row,'Test')
        self.assertEqual((result['id'],result['caption'],result['cta']),('001','សួស្តី','MESSAGE_PAGE'))

    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.source = Path(folder.name)/'ads.json'
        self.out = self.source.with_suffix('.xlsx')

    def test_formula_is_text(self):
        self.source.write_text(json.dumps([dict(business='Test',caption='=1+1')]))
        ads.audit(self.source,self.out)
        self.assertEqual(load_workbook(self.out).active['B12'].data_type,'s')

    def test_no_path_escape(self):
        self.source.write_text(json.dumps([dict(business='Test',images=['../private.png'])]))
        with self.assertRaisesRegex(ValueError,'local'):
            ads.audit(self.source,self.out,True)

    def test_empty(self):
        self.source.write_text('[]')
        with self.assertRaises(ValueError): ads.audit(self.source,self.out)

    def test_offline_examples(self):
        ads.audit(Path('examples/ads.json'),self.out)
        sheets = load_workbook(self.out).worksheets
        self.assertEqual([len(s._images) for s in sheets],[2,1])
        self.assertEqual(sheets[0]['B4'].value,'2953840481625310')
