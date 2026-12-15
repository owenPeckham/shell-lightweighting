"""make_bil.py <runs_dir> <base_tag> -- D15 (Owen, 15 Dec): bilateral MBB feet support, beside the frictionless contact.

Copies the MBB deck of <base_tag> to <base_tag>_bil and replaces the frictionless floor contact by U3 = 0 on the feet
faces (node set FEET_FACES: the z = 0 faces with |x| < 100 mm, the region of D12), with no contact: removes the analytic
floor part/instance/reference node, the Floor_Contact property, the *Contact interaction and the contact output, and
puts 'FEET_FACES, 3, 3' where 'FLOOR_RP, ENCASTRE' was (model data and both Buckle load cases). Mesh, sets, couplings,
load and steps (Static -> Buckle, D2/D10) unchanged. Judged against lambda* = 12.63 (chapter4 D25, bilateral) and
c* = 63.05. Writes the deck, the mesh json (floor = 'bilateral'), links the lw npz and writes MESH_OK."""
import json, os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, 'vendor_ch4', 'a5'))
import a5_mesh as A5                                         # FLOOR_PART / FLOOR_INST text, exactly as written by lw_mesh

runs, base = sys.argv[1], sys.argv[2]
# D18 (Owen, 15 Dec evening): 'fix' = feet held in all three translations, no contact, Buckle first (redeck.py)
FIX = len(sys.argv) > 3 and sys.argv[3] == 'fix'
tag = base + ('_fix' if FIX else '_bil')
bd, od = os.path.join(runs, base), os.path.join(runs, tag)
M = json.load(open(os.path.join(bd, base + '_mesh.json')))
assert M['part'] == 'mbb', 'D15 is for MBB rows only'
txt = open(os.path.join(bd, base + '.inp')).read()
REMOVE = [A5.FLOOR_PART, A5.FLOOR_INST, '*Nset, nset=FLOOR_RP, instance=Floor-1\n 1,\n',
          '**\n** INTERACTION PROPERTIES\n**\n*Surface Interaction, name=Floor_Contact\n1.,\n*Friction\n 0.,\n'
          '*Surface Behavior, pressure-overclosure=HARD\n',
          '**\n** INTERACTIONS\n**\n*Contact\n*Contact Inclusions\nFEET_SURF, Floor-1.Floor_Surface\n'
          '*Contact Property Assignment\n ,  , Floor_Contact\n',
          '*Contact Output\nCDISP, CSTRESS, CFORCE, CSTATUS\n']
for r in REMOVE:
    assert txt.count(r) == 1, 'expected exactly one block: %r' % r[:60]
    txt = txt.replace(r, '')
n = txt.count('FLOOR_RP, ENCASTRE')
assert n == 3, 'expected FLOOR_RP, ENCASTRE in the model data and 2 Buckle load cases, found %d' % n
txt = txt.replace('FLOOR_RP, ENCASTRE', 'FEET_FACES, 1, 3' if FIX else 'FEET_FACES, 3, 3')
assert 'Floor' not in txt and 'FLOOR' not in txt, 'floor text left in the deck'
assert '*Nset, nset=FEET_FACES, instance=' in txt
txt = txt.replace('*Heading\n', '*Heading\n** %s, from %s\n' % ('D18 fixed feet (U1 = U2 = U3 = 0 on FEET_FACES, no contact)' if FIX else 'D15 bilateral feet (U3 = 0 on FEET_FACES, no contact)', base), 1)
os.makedirs(od, exist_ok=True)
open(os.path.join(od, tag + '.inp'), 'w').write(txt)
M2 = dict(M); M2.update(floor='fixed' if FIX else 'bilateral', d15_base=base)
json.dump(M2, open(os.path.join(od, tag + '_mesh.json'), 'w'), indent=1, default=float)
lw = os.path.join(bd, base + '_lw.npz')
if os.path.exists(lw) and not os.path.exists(os.path.join(od, tag + '_lw.npz')):
    os.symlink(lw, os.path.join(od, tag + '_lw.npz'))
open(os.path.join(od, 'MESH_OK'), 'w').close()
print(tag, 'fixed-feet deck written' if FIX else 'bilateral deck written')
