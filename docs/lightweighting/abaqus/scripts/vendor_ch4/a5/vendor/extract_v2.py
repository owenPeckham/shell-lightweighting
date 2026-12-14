# -*- coding: utf-8 -*-
"""
extract_v2.py -- (v2 copy of models/extract.py; adds contact fields, RF at RPs, step Pre) -- pull results from an Abaqus .odb into a compact .npz (run with `abaqus python`).

Usage: abaqus python extract.py <job> [<job> ...]     (in the run directory)
Writes <job>_res.npz with (where present):
  node_labels, X, elem_labels, conn (node labels), evol            -- mesh
  st_U (n,3), st_mises_ip (ne,nip), st_ALLWK, st_ALLSE, st_ALLIE    -- step 'Static'
  bk_eig (k,), bk_U (k,n,3)                                         -- step 'Buckle'
  rk_lpf, rk_arc, rk_padU3 (ninc,), rk_frames (frame ids with fields),
  rk_U_last (n,3), rk_peeq_last (ne,nip), rk_mises_last             -- step 'Riks'
  set_<NAME> : node labels of each assembly node set
Units: mm, N, MPa.
"""
from __future__ import print_function
import sys, re
import numpy as np
from odbAccess import openOdb
from abaqusConstants import *


def field_nodal(fo, inst, labels_index, ncomp=3):
    out = np.zeros((len(labels_index), ncomp))
    for v in fo.getSubset(region=inst).values:
        out[labels_index[v.nodeLabel]] = v.data[:ncomp]
    return out


def field_ip_scalar(fo, inst, elab_index, attr='mises'):
    vals = {}
    for v in fo.getSubset(region=inst, position=INTEGRATION_POINT).values:
        vals.setdefault(v.elementLabel, []).append(getattr(v, attr) if attr != 'data' else v.data)
    nip = max(len(x) for x in vals.values())
    out = np.full((len(elab_index), nip), np.nan)
    for e, x in vals.items():
        out[elab_index[e], :len(x)] = x
    return out


for job in sys.argv[1:]:
    odb = openOdb(job + '.odb', readOnly=True)
    inst = odb.rootAssembly.instances.values()[0]
    for k in odb.rootAssembly.instances.keys():
        if len(odb.rootAssembly.instances[k].elements) > 0:
            inst = odb.rootAssembly.instances[k]
    nl = np.array([n.label for n in inst.nodes])
    X = np.array([n.coordinates for n in inst.nodes])
    nidx = dict((l, i) for i, l in enumerate(nl))
    el = np.array([e.label for e in inst.elements])
    eidx = dict((l, i) for i, l in enumerate(el))
    nn = max(len(e.connectivity) for e in inst.elements)
    conn = np.zeros((len(el), nn), dtype=np.int64)
    for i, e in enumerate(inst.elements):
        conn[i, :len(e.connectivity)] = e.connectivity
    R = dict(node_labels=nl, X=X, elem_labels=el, conn=conn)
    for sname, sset in odb.rootAssembly.nodeSets.items():
        try:
            labs = []
            for arr in sset.nodes:
                labs += [n.label for n in arr]
            R['set_' + sname.replace(' ', '_')] = np.array(labs)
        except Exception:
            pass
    steps = odb.steps
    stname = None
    for cand in ['Static', 'Pre', 'Apply_Load', 'ApplyLoad'] + list(steps.keys()):
        if cand in steps.keys() and cand not in ('Buckle', 'Riks') and len(steps[cand].frames) and 'S' in steps[cand].frames[-1].fieldOutputs.keys():
            stname = cand
            break
    if stname:
        st = steps[stname]
        fr = st.frames[-1]
        R['st_U'] = field_nodal(fr.fieldOutputs['U'], inst, nidx)
        R['st_mises_ip'] = field_ip_scalar(fr.fieldOutputs['S'], inst, eidx, 'mises')
        if 'EVOL' in fr.fieldOutputs.keys():
            ev = np.zeros(len(el))
            for v in fr.fieldOutputs['EVOL'].getSubset(region=inst).values:
                ev[eidx[v.elementLabel]] = v.data
            R['evol'] = ev
        # v2: reactions at assembly-level RPs / rigid floor, nodal RF of the instance, contact fields
        RFa = {}
        for v in fr.fieldOutputs['RF'].values:
            if v.instance is None or v.instance.name != inst.name:
                RFa['%s:%d' % (v.instance.name if v.instance is not None else 'ASM', v.nodeLabel)] = np.array(v.data[:3])
        R['st_RF_other_keys'] = np.array(list(RFa.keys()))
        R['st_RF_other'] = np.array(list(RFa.values())) if RFa else np.zeros((0, 3))
        R['st_RF'] = field_nodal(fr.fieldOutputs['RF'], inst, nidx)
        for key in fr.fieldOutputs.keys():
            base = key.split()[0]
            if base in ('CPRESS', 'CSHEAR1', 'CSHEAR2', 'CSTATUS', 'CNORMF', 'CSHEARF', 'COPEN', 'CSLIP1', 'CSLIP2'):
                fo = fr.fieldOutputs[key]
                labs, dat = [], []
                for v in fo.values:
                    if v.instance is not None and v.instance.name == inst.name and v.nodeLabel is not None:
                        labs.append(v.nodeLabel); dat.append(np.atleast_1d(v.data)[:3])
                if labs:
                    R['ct_%s_labels' % base] = np.array(labs)
                    R['ct_%s' % base] = np.array(dat)
        R['st_nframes'] = len(st.frames)
        for hr in st.historyRegions.values():
            for k in ('ALLWK', 'ALLSE', 'ALLIE', 'ALLPD', 'ALLFD'):
                if k in hr.historyOutputs.keys():
                    R['st_' + k] = np.array(hr.historyOutputs[k].data)[-1, 1]
    if 'Buckle' in steps.keys():
        bk = steps['Buckle']
        eig, modes = [], []
        for fr in bk.frames:
            m = re.search(r'EigenValue\s*=\s*([-+0-9.Ee]+)', fr.description)
            if not m:
                continue
            eig.append(float(m.group(1)))
            modes.append(field_nodal(fr.fieldOutputs['U'], inst, nidx))
        R['bk_eig'] = np.array(eig)
        R['bk_U'] = np.array(modes)
    if 'Riks' in steps.keys():
        rk = steps['Riks']
        lpf, arc = [], []
        for hr in rk.historyRegions.values():
            if 'LPF' in hr.historyOutputs.keys():
                d = np.array(hr.historyOutputs['LPF'].data)
                R['rk_lpf_hist'] = d
        # pad-node U3 history -> mean over pad nodes
        u3 = []
        for name, hr in rk.historyRegions.items():
            if name.startswith('Node') and 'U3' in hr.historyOutputs.keys():
                u3.append(np.array(hr.historyOutputs['U3'].data)[:, 1])
        if u3:
            L = min(len(x) for x in u3)
            R['rk_padU3_mean'] = np.mean([x[:L] for x in u3], axis=0)
        fids = []
        for i, fr in enumerate(rk.frames):
            if 'U' in fr.fieldOutputs.keys():
                fids.append(i)
            arc.append(fr.frameValue)
        R['rk_arc'] = np.array(arc)
        R['rk_frames_all'] = np.array(fids)
        if len(fids) > 25:  # keep at most 25 field frames (evenly spaced, always the last)
            keep = sorted(set(np.linspace(0, len(fids) - 1, 25).round().astype(int).tolist()))
            fids = [fids[i] for i in keep]
        R['rk_frames'] = np.array(fids)
        # fields at every stored frame are large; keep U at all field frames, PEEQ/Mises at each
        Ulist, Plist, Mlist = [], [], []
        for i in fids:
            fr = rk.frames[i]
            Ulist.append(field_nodal(fr.fieldOutputs['U'], inst, nidx).astype(np.float32))
            if 'PEEQ' in fr.fieldOutputs.keys():
                Plist.append(np.nanmax(field_ip_scalar(fr.fieldOutputs['PEEQ'], inst, eidx, 'data'), axis=1))
            Mlist.append(np.nanmax(field_ip_scalar(fr.fieldOutputs['S'], inst, eidx, 'mises'), axis=1))
        R['rk_U'] = np.array(Ulist)
        if Plist:
            R['rk_peeq_emax'] = np.array(Plist)
        R['rk_mises_emax'] = np.array(Mlist)
    np.savez_compressed(job + '_res.npz', **R)
    odb.close()
    print('EXTRACTED', job, sorted(R.keys()))
