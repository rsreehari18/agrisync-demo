import unittest
from reconcile import norm, score, pack, number, match

def product(name,q=1,u='kg'):
    return {'parent_product_name':name,'quantity':q,'unit':u}
def farmer(name,q=1,u='kg'):
    return {'product name':name,'pack size':q,'unit':u}
class Tests(unittest.TestCase):
    def test_order(self): self.assertEqual(score('Fresh Tomato','Tomato Fresh'),100)
    def test_alias(self): self.assertEqual(score('Palak','Palak / Spinach - Natural'),100)
    def test_typo(self): self.assertGreaterEqual(score('Green Apple','Green Aple'),90)
    def test_pack(self): self.assertEqual(pack(.25,'kg'),pack(250,'gm'))
    def test_variant(self): self.assertEqual(match(farmer('Yellow Capsicum',.25),[product('Yellow Capsicum',500,'gm'),product('Yellow Capsicum',250,'gm')])[1][1],1)
    def test_ambiguous(self): self.assertEqual(match(farmer('Tomato'),[product('Tomato'),product('Tomato')])[0],'Review')
    def test_wrong_pack(self): self.assertEqual(match(farmer('Papaya'),[product('Papaya',1,'Piece')])[0],'Review')
    def test_unmatched(self): self.assertEqual(match(farmer('Mango'),[product('Carrot')])[0],'Unmatched')
    def test_missing(self): self.assertEqual(match(farmer(''),[product('Carrot')])[0],'Invalid')
    def test_invalid(self):
        for x in [None,-1,'NaN','abc',True]:
            with self.assertRaises(ValueError): number(x)
if __name__=='__main__': unittest.main()
