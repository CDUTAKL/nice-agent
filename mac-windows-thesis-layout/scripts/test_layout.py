from layout import *
import unittest

class TestPages(unittest.TestCase):
    def test_insert(self):
        pages=[f'start{i:08d}end' for i in range(96)]
        keys=dict(enumerate(pages))
        b=locate(pages,keys)
        changed=pages[:40]+['']+pages[40:]
        self.assertEqual(locate(changed,keys)[40],42)
        self.assertEqual(b[40],41)
        self.assertNotIn(0,locate(pages+pages,keys))
    def test_real_pdf(self):
        with tempfile.TemporaryDirectory() as t:
            f=Path(t)/'中文 test.pdf'
            with fitz.open() as pdf:
                pdf.new_page().insert_text((100,120),'Text123')
                pdf.save(f)
            self.assertEqual(read_pdf(f)[0],['text123'])
if __name__=='__main__':
    unittest.main()
