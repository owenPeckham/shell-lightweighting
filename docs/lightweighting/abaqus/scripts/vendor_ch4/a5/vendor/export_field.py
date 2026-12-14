# -*- coding: utf-8 -*-
"""export_field.py -- export the stress field of one static frame of an Abaqus ODB to a compact .npz.
Run with:  abaqus python export_field.py <job.odb> <out.npz> [<step name> [<frame index>]]

Default step: 'Static' if present, else the last step that has S (Buckle/Riks skipped); default frame: last.
Writes (units mm, N, MPa):
  node_labels (n,), X (n,3), elem_labels (ne,), conn (ne,nn) node labels, etype
  S_ip (ne,nip,6)  S11 S22 S33 S12 S13 S23 at integration points (global axes)
  C_ip (ne,nip,3)  integration-point coordinates (COORD; omitted if not in the ODB)
  evol (ne,)       element volumes (EVOL; omitted if not in the ODB)
  ALLWK, ALLSE     final values of the step energy histories (if present)
  set_<NAME>       node labels of every assembly node set
  meta             json string: odb, step, frame, description
Uses bulkDataBlocks (fast).  Python 2.7 (Abaqus 2023) compatible.
"""
from __future__ import print_function
import sys, json
import numpy as np
from odbAccess import openOdb
from abaqusConstants import INTEGRATION_POINT, CENTROID, WHOLE_ELEMENT

odbp, out = sys.argv[1], sys.argv[2]
stname = sys.argv[3] if len(sys.argv) > 3 else None
fidx = int(sys.argv[4]) if len(sys.argv) > 4 else -1
odb = openOdb(odbp, readOnly=True)
inst = None
for k in odb.rootAssembly.instances.keys():
    if len(odb.rootAssembly.instances[k].elements) > 0:
        inst = odb.rootAssembly.instances[k]
nl = np.array([n.label for n in inst.nodes])
X = np.array([n.coordinates for n in inst.nodes], dtype=float)
el = np.array([e.label for e in inst.elements])
eidx = np.full(el.max() + 1, -1, dtype=np.int64)
eidx[el] = np.arange(len(el))
nn = max(len(e.connectivity) for e in inst.elements)
conn = np.zeros((len(el), nn), dtype=np.int64)
for i, e in enumerate(inst.elements):
    conn[i, :len(e.connectivity)] = e.connectivity
R = dict(node_labels=nl, X=X, elem_labels=el, conn=conn, etype=np.array(str(inst.elements[0].type)))
for sname, sset in odb.rootAssembly.nodeSets.items():
    try:
        labs = []
        for arr in sset.nodes:
            labs += [n.label for n in arr]
        R['set_' + sname.replace(' ', '_')] = np.array(labs)
    except Exception:
        pass
steps = odb.steps
if stname is None:
    for cand in ['Static'] + list(steps.keys())[::-1]:
        if cand in steps.keys() and cand not in ('Buckle', 'Riks') and len(steps[cand].frames) and 'S' in steps[cand].frames[-1].fieldOutputs.keys():
            stname = cand
            break
st = steps[stname]
fr = st.frames[fidx]


def ip_field(name, ncomp):
    fo = fr.fieldOutputs[name].getSubset(region=inst, position=INTEGRATION_POINT)
    nip = 0
    blocks = []
    for b in fo.bulkDataBlocks:
        d = np.array(b.data, dtype=float)
        lab = np.array(b.elementLabels, dtype=np.int64)
        ip = np.array(b.integrationPoints, dtype=np.int64)
        blocks.append((d, lab, ip))
        nip = max(nip, ip.max())
    A = np.full((len(el), nip, ncomp), np.nan)
    for d, lab, ip in blocks:
        A[eidx[lab], ip - 1, :] = d[:, :ncomp]
    return A


R['S_ip'] = ip_field('S', 6)
if 'COORD' in fr.fieldOutputs.keys():
    try:
        R['C_ip'] = ip_field('COORD', 3)
    except Exception as ex:
        print('no IP COORD:', ex)
if 'EVOL' in fr.fieldOutputs.keys():
    fo = fr.fieldOutputs['EVOL'].getSubset(region=inst)
    ev = np.zeros(len(el))
    for b in fo.bulkDataBlocks:
        ev[eidx[np.array(b.elementLabels, dtype=np.int64)]] = np.array(b.data, dtype=float).ravel()
    R['evol'] = ev
for hr in st.historyRegions.values():
    for k in ('ALLWK', 'ALLSE'):
        if k in hr.historyOutputs.keys():
            R[k] = np.array(hr.historyOutputs[k].data)[-1, 1]
R['meta'] = np.array(json.dumps(dict(odb=odbp, step=stname, frame=fidx, description=fr.description)))
np.savez_compressed(out, **R)
odb.close()
print('EXPORTED', odbp, '->', out, 'S_ip', R['S_ip'].shape, 'nan', int(np.isnan(R['S_ip']).sum()), 'C_ip' in R, 'evol' in R)
