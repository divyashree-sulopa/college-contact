import csv, tempfile, unittest
from pathlib import Path
from unittest.mock import patch
import openpyxl
from recover_contacts import *
from update_input import load_recovery_data, preserve_existing, recovery_annotations

class RecoveryTests(unittest.TestCase):
    def test_role_emails_and_phones(self):
        self.assertEqual(institutional_emails('office@examplecollege.ac.in alice@examplecollege.ac.in'), {'office@examplecollege.ac.in'})
        self.assertEqual(office_phones('Fax: +91 9876543210\nAdmissions office: +91 9876543210\nStudent: 9988776655'),{'+91 9876543210'})
        self.assertEqual(office_phones('1234567890'),set())
    def test_identity(self):
        r={'college_name':'Aravalli Institute of Technology','district':'Mysuru','state':'Karnataka'}
        self.assertTrue(identity(r,'Aravalli Institute of Technology | Contact','Address: Mysuru'))
        self.assertFalse(identity(r,'Other college','Aravalli in Mysuru'))
        self.assertFalse(identity(r,'Aravalli Institute of Technology','Address: Kerala'))
    def test_csv_and_resume(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d); store=Store(p)
            store.add('C-1',[('email','office@college.ac.in')],'https://college.ac.in','directory_import','review')
            store.add('C-1',[('email','office@college.ac.in')],'https://college.ac.in','directory_import','review')
            store.mark('C-1','online_sources','candidate')
            self.assertEqual(store.coverage('C-1'),{'email'})
            self.assertEqual(store.attempted('C-1','online_sources'),('candidate',))
            self.assertEqual(store.db.execute('SELECT count(*) FROM contact').fetchone()[0],1)
            store.db.close()
            store=Store(p); self.assertEqual(store.coverage('C-1'),{'email'}); store.db.close()
    def test_mocked_public_fetch(self):
        with tempfile.TemporaryDirectory() as d:
            store=Store(Path(d))
            class Fake:
                def fetch(self,url,manual):
                    if url.endswith('/contact'):
                        return url,'text/html',b'<title>Aravalli Institute of Technology</title><p>Mysuru</p><p>Admissions office: +91 9876543210</p><p>office@aravalli.ac.in</p>'
                    return url,'text/html',b'<title>Aravalli Institute of Technology</title><p>Mysuru</p><a href="/contact">Contact</a>'
            r={'aishe_code':'C-1','college_name':'Aravalli Institute of Technology','district':'Mysuru','state':'Karnataka'}
            visit(r,'https://aravalli.ac.in/',Fake(),store)
            self.assertEqual(store.coverage('C-1'),{'email','phone'})
            store.db.close()
    def test_restricted(self):
        self.assertTrue(original_restricted({'original_result':'Website could not be read: HTTP 403'}))
        self.assertTrue(same_host('https://www.example.ac.in/x','http://example.ac.in/'))
        self.assertFalse(official_url('https://college.ac.in.bad.example'))
        self.assertFalse(official_url('not a url'))
    def test_robots_fail_closed(self):
        f=Fetcher()
        with patch.object(f,'request',return_value=(403,{},b'')):
            self.assertFalse(f.allowed('https://example.ac.in/contact'))
    def test_directory_import(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d); store=Store(p)
            path=p/'dir.csv'; path.write_text('aishe_code,official_email,office_phone,source_url\nC-1,office@college.ac.in,9876543210,https://college.ac.in\nC-2,office@other.ac.in,9876543210,https://other.ac.in\n')
            ingest_directory(path,{'C-1':{}},store)
            self.assertEqual(store.coverage('C-1'),{'email','phone'})
            self.assertEqual(store.coverage('C-2'),set()); store.db.close()
    def test_master_sync_is_source_marked_and_idempotent(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d); master=root/'India colleges state-wise.xlsx'
            w=openpyxl.Workbook(); s=w.active; s.title='All colleges'
            s.append(['AISHE code','Phone numbers (whose)','Emails (whose)','Result','Pages read'])
            s.append(['C-1','Manually entered phone','', 'Manually entered result','Manual source'])
            s['A2'].font=openpyxl.styles.Font(bold=True)
            w.create_sheet('Other sheet')['A1']='Keep this sheet'; w.save(master); w.close()
            store=Store(root/'recovery')
            store.add('C-1',[('phone','+91 9876543210'),('email','office@college.ac.in')],
                      'https://college.ac.in/contact','public_source','verify institution and contact')
            store.mark('C-1','online_sources','candidate')
            self.assertEqual(sync_master(master,store),4)
            w=openpyxl.load_workbook(master,data_only=True); s=w['All colleges']
            self.assertIn('Manually entered phone',s['B2'].value)
            self.assertIn('Candidate (unverified): +91 9876543210',s['B2'].value)
            self.assertIn('source: https://college.ac.in/contact',s['B2'].value)
            self.assertIn('Candidate (unverified): office@college.ac.in',s['C2'].value)
            self.assertIn('unverified',s['D2'].value)
            self.assertIn('https://college.ac.in/contact',s['E2'].value)
            self.assertEqual(s['A2'].font.bold,True)
            self.assertEqual(w['Other sheet']['A1'].value,'Keep this sheet')
            w.close()
            self.assertEqual(sync_master(master,store),0)
            store.db.close()
            self.assertTrue(list((root/'backup').glob('your version *.xlsx')))
    def test_collection_overlay_and_legacy_cleanup(self):
        entries=[('email','office@college.ac.in','https://college.ac.in/contact','public_source','verify')]
        attempts=[('online_sources','candidate','')]
        original={'Phone numbers (whose)':'Manual phone','Emails (whose)':'',
                  'Result':'Manual result','Pages read':'Manual page'}
        first=recovery_annotations(original,entries,attempts)
        second=recovery_annotations(first,entries,attempts)
        self.assertEqual(first,second)
        self.assertIn('Manual phone',first['Phone numbers (whose)'])
        self.assertIn('Candidate (unverified): office@college.ac.in',first['Emails (whose)'])
        self.assertIn('Manual result',first['Result'])
        self.assertIn('https://college.ac.in/contact',first['Pages read'])
        self.assertIsNone(recovery_annotations({'Phone numbers (whose)':None},[],[])['Phone numbers (whose)'])
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)
            for name in LEGACY_CSVS: (p/name).write_text('legacy')
            (p/'keep.csv').write_text('preserve')
            self.assertEqual(set(remove_legacy_csvs(p)),set(LEGACY_CSVS))
            self.assertTrue((p/'keep.csv').exists())
    def test_candidate_cells_remain_pending_for_resumed_recovery(self):
        self.assertFalse(has_verified_contact('Candidate (unverified): office@college.ac.in | source: page'))
        self.assertTrue(has_verified_contact('Manual contact\nCandidate (unverified): 9876543210'))
        self.assertIn('unresolved',recovery_annotations({'Result':'Original result'},[],[],pending=True)['Result'])
    def test_collection_rebuild_overlays_database_and_keeps_existing_text(self):
        with tempfile.TemporaryDirectory() as d:
            store=Store(Path(d))
            store.add('C-1',[('email','office@college.ac.in')],'https://college.ac.in','directory_import','verify')
            store.mark('C-1','online_sources','candidate')
            store.db.close()
            recovered=load_recovery_data(str(Path(d)/'recovery.sqlite3'))
            generated={'Phone numbers (whose)':'Site phone: 9876543210','Emails (whose)':'',
                       'Result':'OK','Pages read':'https://college.ac.in/home'}
            fields=recovery_annotations(generated,*recovered['C-1'])
            fields=preserve_existing(fields,{'Phone numbers (whose)':'Manual phone: 9123456789',
                                             'Emails (whose)':'Manual email: office2@college.ac.in',
                                             'Result':'Manual note','Pages read':'Manual page'})
            self.assertIn('Candidate (unverified): office@college.ac.in',fields['Emails (whose)'])
            self.assertIn('Manual email: office2@college.ac.in',fields['Emails (whose)'])
            self.assertIn('Manual phone: 9123456789',fields['Phone numbers (whose)'])
            self.assertIn('Manual note',fields['Result'])
            self.assertIn('Manual page',fields['Pages read'])
if __name__=='__main__': unittest.main()
