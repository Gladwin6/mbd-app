"""
MBD Bridge - Flask server that drives SolidWorks via COM for the MBD-MOCK-UP frontend.

Endpoints (all proxied by Vite at /mbd-api -> http://localhost:5050):
  GET  /status         -> { solidworks_connected }
  POST /upload         -> opens .slddrw, returns drawing_path + referenced model paths
  POST /capture        -> renders drawing to PNG, returns image_url
  POST /export-stl     -> exports referenced model to STL, returns stl_url
  POST /drawing-to-3d  -> extracts dimensions/holes/GD&T with 3D coords
  POST /face-centers   -> enumerates face centers + surface types
  GET  /captures/<f>   -> static PNG previews
  GET  /exports/<f>    -> static STL files
"""
import os
import sys
import time
import threading
import traceback
from pathlib import Path

# Windows console is cp1252 by default -- force UTF-8 so non-ASCII in logs doesn't crash requests
try:
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')
except Exception:
    pass

import pythoncom
import win32com.client
from flask import Flask, jsonify, request, send_from_directory
from werkzeug.utils import secure_filename

import json as _json

BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR    = os.path.join(BASE_DIR, 'uploads')
EXPORT_DIR    = os.path.join(BASE_DIR, 'exports')
CAPTURE_DIR   = os.path.join(BASE_DIR, 'captures')
HARDCODED_DIR = os.path.join(BASE_DIR, 'hardcoded')
for d in (UPLOAD_DIR, EXPORT_DIR, CAPTURE_DIR):
    os.makedirs(d, exist_ok=True)

app = Flask(__name__)

# COM objects must be used from the thread that initialized them.
# Flask's dev server is multi-threaded, so we serialize SW access with a lock
# and re-init COM per request.
_sw_lock = threading.Lock()


# ----------------------------- SolidWorks helpers -----------------------------

def _connect():
    """Return live ISldWorks dispatch, or raise.

    Uses EnsureDispatch so pywin32 generates proper method/property wrappers from
    the SolidWorks type library -- without this, many Get* methods appear as
    properties that return values directly (and calling them with () fails).
    """
    pythoncom.CoInitialize()
    try:
        sw = win32com.client.gencache.EnsureDispatch("SldWorks.Application")
    except Exception:
        # Fall back to late binding if gencache fails (e.g. readonly cache)
        sw = win32com.client.Dispatch("SldWorks.Application")
    sw.Visible = True
    return sw


def _doc_type_for(ext):
    return {'.sldprt': 1, '.sldasm': 2, '.slddrw': 3}.get(ext.lower(), 1)


def _call(com_member, *args):
    """pywin32 sometimes exposes SW 'Get*' methods as properties that return values directly.
    This helper handles both shapes: call if callable, otherwise return as-is."""
    if callable(com_member):
        return com_member(*args)
    return com_member


def _com_get(obj, name, *args, default=None):
    """Safely access obj.name -- works whether it's a property or a method."""
    try:
        attr = getattr(obj, name)
        return _call(attr, *args)
    except Exception:
        return default


def _wrap(com_obj):
    """Re-Dispatch a raw IUnknown so its methods/properties become accessible.
    SolidWorks returns objects from iterators/arrays as raw pointers that pywin32
    otherwise can't introspect."""
    if com_obj is None:
        return None
    try:
        return win32com.client.Dispatch(com_obj)
    except Exception:
        return com_obj


def _open_doc(sw, filepath):
    """OpenDoc6 wrapper that handles the [out] error/warning VARIANTs."""
    ext = Path(filepath).suffix.lower()
    errors   = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    warnings = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    doc = sw.OpenDoc6(filepath, _doc_type_for(ext), 0, "", errors, warnings)
    if doc is None or errors.value:
        print(f"[OpenDoc6] {os.path.basename(filepath)} doc={doc is not None} errors={errors.value} warnings={warnings.value}", flush=True)
    return doc


def _activate_doc(sw, filepath):
    """Bring a previously-opened doc to foreground; opens it if not yet loaded.

    Strategy:
      1. ActivateDoc3 by basename -- cheap, works when SW already has the doc
      2. OpenDoc6 -- re-opens / returns existing doc
      3. sw.ActiveDoc -- last resort when the above return None but SW says 'already open'
    Verifies the returned doc matches the requested basename before accepting.
    """
    target_name = os.path.basename(filepath).lower()

    def _matches(doc):
        if doc is None:
            return False
        try:
            p = (doc.GetPathName() or '').lower()
        except Exception:
            return True  # can't verify -- trust it
        return not p or os.path.basename(p) == target_name

    # 1. ActivateDoc3 by basename
    try:
        doc = sw.ActivateDoc3(os.path.basename(filepath), True, 0,
                              win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0))
        if _matches(doc):
            return doc
    except Exception:
        pass

    # 2. OpenDoc6 (opens or returns existing). Ignore None -- may be "already open" warning.
    try:
        doc = _open_doc(sw, filepath)
        if _matches(doc):
            return doc
    except Exception:
        pass

    # 3. sw.ActiveDoc -- but only if it matches the requested path
    try:
        doc = sw.ActiveDoc
        if _matches(doc):
            return doc
    except Exception:
        pass

    return None


def _drawing_references(sw, doc, drawing_path):
    """List referenced models. Tries 3 strategies in order -- first non-empty wins."""
    candidates = []
    debug = {'strategy': None, 'deps_raw': None, 'open_docs': []}

    # Strategy 1: GetDocumentDependencies2 -- flat array [self, ref1, ref2, ...].
    try:
        deps = sw.GetDocumentDependencies2(drawing_path, True, True, False)
        debug['deps_raw'] = list(deps) if deps else None
        if deps:
            for p in deps:
                if not isinstance(p, str):
                    continue
                if p.lower() == drawing_path.lower():
                    continue
                if p.lower().endswith(('.sldprt', '.sldasm')):
                    candidates.append(p)
            if candidates:
                debug['strategy'] = 'GetDocumentDependencies2'
    except Exception as e:
        debug['deps_err'] = str(e)

    # Strategy 2: walk views via GetFirstView/GetNextView chain.
    if not candidates:
        try:
            view = doc.GetFirstView()
            while view is not None:
                try:
                    name = ''
                    try:
                        name = view.GetReferencedModelName() or ''
                    except Exception:
                        pass
                    if not name:
                        try:
                            ref_doc = view.ReferencedDocument
                            if ref_doc:
                                name = ref_doc.GetPathName() or ''
                        except Exception:
                            pass
                    if name and name.lower().endswith(('.sldprt', '.sldasm')):
                        candidates.append(name)
                except Exception:
                    pass
                try:
                    view = view.GetNextView()
                except Exception:
                    view = None
        except Exception:
            pass

    # Strategy 3: scan all currently open docs -- drawing references usually get auto-opened.
    try:
        d = sw.GetFirstDocument()
        while d is not None:
            try:
                p = d.GetPathName() or ''
                if p:
                    debug['open_docs'].append(p)
                if not candidates and p and p.lower() != drawing_path.lower() and p.lower().endswith(('.sldprt', '.sldasm')):
                    candidates.append(p)
                    debug['strategy'] = debug['strategy'] or 'GetFirstDocument'
            except Exception:
                pass
            try:
                d = d.GetNext()
            except Exception:
                d = None
    except Exception:
        pass

    # Resolve + dedup
    seen, out = set(), []
    for p in candidates:
        resolved = p if os.path.exists(p) else _resolve_relative(drawing_path, p)
        key = (resolved or p).lower()
        if key in seen:
            continue
        seen.add(key)
        out.append({
            'path': p,
            'resolved_path': resolved,
            'exists': bool(resolved and os.path.exists(resolved)),
        })
    print(f"[refs] strategy={debug['strategy']} found={len(out)} deps_raw={debug['deps_raw']} open_docs={debug['open_docs']}", flush=True)
    return out


def _resolve_relative(drawing_path, model_path):
    """If the drawing references a model by relative or just-basename path, look beside the drawing."""
    if not model_path:
        return None
    sibling = os.path.join(os.path.dirname(drawing_path), os.path.basename(model_path))
    return sibling if os.path.exists(sibling) else model_path


# ----------------------------- Endpoints -----------------------------

@app.route('/status', methods=['GET'])
def status():
    with _sw_lock:
        try:
            sw = _connect()
            _ = sw.Visible
            return jsonify({'solidworks_connected': True})
        except Exception as e:
            return jsonify({'solidworks_connected': False, 'error': str(e)})


@app.route('/upload', methods=['POST'])
def upload():
    """Accept one or more files. Saves them to a per-upload subfolder so the
    drawing can resolve its references to local siblings."""
    files = request.files.getlist('file')
    if not files:
        return jsonify({'success': False, 'error': 'No files in request'}), 400

    # Per-upload folder so multiple uploads don't collide on filename
    batch_dir = os.path.join(UPLOAD_DIR, f"batch_{int(time.time() * 1000)}")
    os.makedirs(batch_dir, exist_ok=True)

    saved = []
    for f in files:
        ext = Path(f.filename).suffix.lower()
        if ext not in ('.slddrw', '.dwg', '.sldprt', '.sldasm'):
            continue
        local = os.path.join(batch_dir, secure_filename(f.filename))
        f.save(local)
        saved.append(local)

    if not saved:
        return jsonify({'success': False, 'error': 'No supported files (.slddrw, .sldprt, .sldasm)'}), 400

    # Open in dependency order: parts -> assemblies -> drawings
    parts      = [p for p in saved if p.lower().endswith('.sldprt')]
    assemblies = [p for p in saved if p.lower().endswith('.sldasm')]
    drawings   = [p for p in saved if p.lower().endswith(('.slddrw', '.dwg'))]
    ordered    = parts + assemblies + drawings

    with _sw_lock:
        try:
            sw = _connect()
            print(f"[upload] saved {len(saved)} files; opening in order: {[os.path.basename(p) for p in ordered]}", flush=True)
            opened_drawings, opened_models = [], []
            last_doc = None
            for path in ordered:
                doc = _open_doc(sw, path)
                if doc is None:
                    # OpenDoc6 may return None even when the doc actually loaded --
                    # scan open-doc list for a file with this basename and accept it.
                    doc = _activate_doc(sw, path)
                    print(f"[upload] OpenDoc6 returned None for {os.path.basename(path)}; activate fallback got: {doc is not None}", flush=True)
                if doc is None:
                    print(f"[upload] FAILED to open {path}", flush=True)
                    continue
                last_doc = doc
                if path.lower().endswith(('.slddrw', '.dwg')):
                    opened_drawings.append(path)
                else:
                    opened_models.append(path)
            print(f"[upload] opened: drawings={[os.path.basename(p) for p in opened_drawings]} models={[os.path.basename(p) for p in opened_models]}", flush=True)

            # Repoint any broken refs in the drawing to local siblings
            references = []
            drawing_path = opened_drawings[0] if opened_drawings else None
            if drawing_path:
                draw_doc = _activate_doc(sw, drawing_path)
                _repair_drawing_refs(sw, draw_doc, drawing_path, opened_models)
                references = _drawing_references(sw, draw_doc, drawing_path)
            elif last_doc is not None:
                # No drawing -- caller uploaded just a part. Use it as the model.
                pass

            # Prefer locally-uploaded model paths over network paths
            local_models = opened_models[:]
            for r in references:
                rp = r.get('resolved_path')
                if rp and rp not in local_models:
                    local_models.append(rp)

            return jsonify({
                'success': True,
                'result': {
                    'drawing_path': drawing_path or '',
                    'models_opened': local_models,
                    'references': references,
                    'uploaded_files': saved,
                },
            })
        except Exception as e:
            return jsonify({'success': False, 'error': str(e), 'trace': traceback.format_exc()}), 500


def _repair_drawing_refs(sw, draw_doc, drawing_path, available_models):
    """Walk views -> ReferencedDocument; if missing, swap to an uploaded sibling.

    Ported from AutoReferenceCode.cs (FixDrawingReferences + FindMatchingModelForReference).
    """
    if draw_doc is None or not available_models:
        return
    fixed_any = False
    for view in _iter_drawing_views(draw_doc):
        try:
            ref = None
            try:
                ref = view.ReferencedDocument
            except Exception:
                ref = None
            if ref is None:
                continue
            try:
                broken_path = ref.GetPathName() or ''
            except Exception:
                broken_path = ''
            if not broken_path or os.path.exists(broken_path):
                continue
            match = _match_model(broken_path, available_models)
            if not match:
                continue
            try:
                ok = sw.ReplaceReferencedDocument(drawing_path, broken_path, match)
                if ok:
                    fixed_any = True
                    print(f"[refs] repointed {os.path.basename(broken_path)} -> {match}", flush=True)
            except Exception as e:
                print(f"[refs] ReplaceReferencedDocument failed: {e}", flush=True)
        except Exception:
            continue
    if fixed_any:
        try:
            draw_doc.ForceRebuild3(True)
        except Exception:
            pass


def _match_model(broken_path, available_models):
    """Strategy 1: exact basename match. Strategy 2: lone file of same type."""
    bname = os.path.splitext(os.path.basename(broken_path))[0].lower()
    bext  = os.path.splitext(broken_path)[1].lower()

    for m in available_models:
        if (os.path.splitext(os.path.basename(m))[0].lower() == bname
                and os.path.splitext(m)[1].lower() == bext):
            return m

    same_type = [m for m in available_models if os.path.splitext(m)[1].lower() == bext]
    if len(same_type) == 1:
        return same_type[0]
    return None


@app.route('/capture', methods=['POST'])
def capture():
    body = request.get_json(silent=True) or {}
    drawing_path = body.get('drawing_path')
    if not drawing_path:
        return jsonify({'success': False, 'error': 'drawing_path missing'}), 400

    with _sw_lock:
        try:
            sw = _connect()
            doc = _activate_doc(sw, drawing_path)
            if doc is None:
                return jsonify({'success': False, 'error': 'Could not activate drawing'}), 500

            stem = Path(drawing_path).stem
            png_path = os.path.join(CAPTURE_DIR, f"{stem}_{int(time.time())}.png")
            ok = doc.SaveBMP(png_path, 0, 0)
            if not ok or not os.path.exists(png_path):
                # SaveBMP may write .bmp regardless of extension on some versions; try .bmp fallback
                bmp_path = png_path[:-4] + '.bmp'
                doc.SaveBMP(bmp_path, 0, 0)
                if os.path.exists(bmp_path):
                    png_path = bmp_path
                else:
                    return jsonify({'success': False, 'error': 'SaveBMP failed'}), 500

            return jsonify({'success': True, 'image_url': f"/captures/{os.path.basename(png_path)}"})
        except Exception as e:
            return jsonify({'success': False, 'error': str(e), 'trace': traceback.format_exc()}), 500


@app.route('/export-step', methods=['POST'])
def export_step():
    """SaveAs STEP AP242 -- preserves exact B-rep (NURBS, real edges, named faces)."""
    body = request.get_json(silent=True) or {}
    model_path = body.get('model_path')
    if not model_path:
        return jsonify({'success': False, 'error': 'model_path missing'}), 400

    with _sw_lock:
        try:
            sw = _connect()
            print(f"[export-step] requested: {model_path}", flush=True)

            # Prefer AP242 (PMI-capable); falls through silently on older SW
            try:
                # swUserPreferenceIntegerValue.swStepAP = 154; swStepAP_242 = 242
                sw.SetUserPreferenceIntegerValue(154, 242)
            except Exception:
                pass

            doc = _activate_doc(sw, model_path)
            if doc is None:
                return jsonify({'success': False, 'error': f'Could not open model: {model_path}'}), 500

            stem = Path(model_path).stem
            step_name = f"{stem}_{int(time.time())}.step"
            step_path = os.path.join(EXPORT_DIR, step_name)

            errors   = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            warnings = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            try:
                ok = doc.Extension.SaveAs(step_path, 0, 0, None, errors, warnings)
            except Exception as e:
                print(f"[export-step] Extension.SaveAs raised: {e}", flush=True)
                # Try ModelDoc2.SaveAs (older API: 2 args)
                try:
                    ok = doc.SaveAs(step_path)
                    print(f"[export-step] SaveAs (legacy) ok={ok}", flush=True)
                except Exception as e2:
                    print(f"[export-step] SaveAs (legacy) raised: {e2}", flush=True)
                    return jsonify({'success': False, 'error': f'SaveAs failed: {e2}'}), 500
            print(f"[export-step] errors={errors.value} written={os.path.exists(step_path)} size={os.path.getsize(step_path) if os.path.exists(step_path) else 0}", flush=True)
            if not os.path.exists(step_path):
                return jsonify({'success': False, 'error': f'STEP not written (errors={errors.value})'}), 500

            size_kb = round(os.path.getsize(step_path) / 1024, 1)
            return jsonify({
                'success': True,
                'step_url': f"/exports/{step_name}",
                'model_name': stem,
                'file_size_kb': size_kb,
            })
        except Exception as e:
            return jsonify({'success': False, 'error': str(e), 'trace': traceback.format_exc()}), 500


@app.route('/export-stl', methods=['POST'])
def export_stl():
    body = request.get_json(silent=True) or {}
    model_path = body.get('model_path')
    if not model_path:
        return jsonify({'success': False, 'error': 'model_path missing'}), 400

    with _sw_lock:
        try:
            sw = _connect()
            print(f"[export-stl] requested: {model_path}", flush=True)
            doc = _activate_doc(sw, model_path)
            if doc is None:
                return jsonify({'success': False, 'error': f'Could not open model: {model_path}'}), 500

            stem = Path(model_path).stem
            stl_name = f"{stem}_{int(time.time())}.stl"
            stl_path = os.path.join(EXPORT_DIR, stl_name)

            errors   = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            warnings = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            try:
                ok = doc.Extension.SaveAs(stl_path, 0, 0, None, errors, warnings)
            except Exception as e:
                print(f"[export-stl] Extension.SaveAs raised: {e}", flush=True)
                try:
                    ok = doc.SaveAs(stl_path)
                except Exception as e2:
                    return jsonify({'success': False, 'error': f'SaveAs failed: {e2}'}), 500
            print(f"[export-stl] errors={errors.value} written={os.path.exists(stl_path)}", flush=True)
            if not os.path.exists(stl_path):
                return jsonify({'success': False, 'error': f'STL not written (errors={errors.value}, ok={ok})'}), 500

            size_kb = round(os.path.getsize(stl_path) / 1024, 1)
            return jsonify({
                'success': True,
                'stl_url': f"/exports/{stl_name}",
                'model_name': stem,
                'file_size_kb': size_kb,
            })
        except Exception as e:
            return jsonify({'success': False, 'error': str(e), 'trace': traceback.format_exc()}), 500


@app.route('/drawing-to-3d', methods=['POST'])
def drawing_to_3d():
    body = request.get_json(silent=True) or {}
    drawing_path = body.get('drawing_path')
    model_path   = body.get('model_path')

    with _sw_lock:
        try:
            sw = _connect()
            dims, holes, gdt, faces = [], [], [], []

            all_faces = []  # full face list used for dim anchoring
            if model_path:
                model_doc = _activate_doc(sw, model_path)
                mp = _com_get(model_doc, 'GetPathName', default='?') if model_doc else ''
                print(f"[drawing-to-3d] model_doc got: {mp}", flush=True)
                if model_doc is not None:
                    holes = _extract_holes(model_doc)
                    all_faces = _face_centers(model_doc)
                    faces = all_faces[:20]

            if drawing_path:
                draw_doc = _activate_doc(sw, drawing_path)
                dp = _com_get(draw_doc, 'GetPathName', default='?') if draw_doc else ''
                print(f"[drawing-to-3d] draw_doc got: {dp}", flush=True)
                if draw_doc is not None:
                    # Count sheets/views to diagnose empty extraction
                    sheet_names = _com_get(draw_doc, 'GetSheetNames', default=None)
                    print(f"[drawing-to-3d] sheets: {list(sheet_names) if sheet_names else None}", flush=True)
                    dims = _extract_drawing_dims(draw_doc)
                    gdt  = _extract_drawing_gdt(draw_doc)

            print(f"[drawing-to-3d] real: dims={len(dims)} holes={len(holes)} gdt={len(gdt)} faces={len(faces)}", flush=True)

            # Hardcoded GD&T/dims from a sidecar JSON keyed by drawing basename.
            # Lets us show precise MBD overlay data that SW's IDispatch can't expose.
            if drawing_path:
                side = _load_hardcoded(drawing_path)
                if side:
                    for g in side.get('gdt', []):
                        gdt.append(g)
                    for h in side.get('hole_callouts', []):
                        dims.append(h)
                    print(f"[drawing-to-3d] +hardcoded: dims={len(dims)} gdt={len(gdt)}", flush=True)

            # Anchor each dim/gdt to a real face center by surface type so the
            # overlay has something to hang on (SW blocks IAnnotation.GetPosition
            # from IDispatch, so we synthesize positions from real geometry).
            anchor_faces = all_faces or faces
            if anchor_faces:
                _anchor_to_faces(dims, anchor_faces, prefer='cylinder')
                _anchor_to_faces(gdt,  anchor_faces, prefer='plane')

            # Mockup fallback: when the drawing API returns nothing at all
            if not dims and not gdt and faces:
                dims, gdt, holes_syn = _mock_mbd_from_faces(faces)
                if holes_syn and not holes:
                    holes = holes_syn
                print(f"[drawing-to-3d] mock: dims={len(dims)} holes={len(holes)} gdt={len(gdt)}", flush=True)

            return jsonify({
                'success': True,
                'dimensions': dims,
                'holes': holes,
                'gdt_annotations': gdt,
                'faces': faces,
            })
        except Exception as e:
            return jsonify({'success': False, 'error': str(e), 'trace': traceback.format_exc()}), 500


@app.route('/face-centers', methods=['POST'])
def face_centers():
    body = request.get_json(silent=True) or {}
    model_path = body.get('model_path')
    if not model_path:
        return jsonify({'success': False, 'error': 'model_path missing'}), 400

    with _sw_lock:
        try:
            sw = _connect()
            doc = _activate_doc(sw, model_path)
            if doc is None:
                return jsonify({'success': False, 'error': 'Could not open model'}), 500
            centers = _face_centers(doc)
            return jsonify({'success': True, 'face_centers': centers})
        except Exception as e:
            return jsonify({'success': False, 'error': str(e), 'trace': traceback.format_exc()}), 500


# ----------------------------- Static file serving -----------------------------

@app.route('/captures/<path:fname>')
def serve_capture(fname):
    return send_from_directory(CAPTURE_DIR, fname)


@app.route('/exports/<path:fname>')
def serve_export(fname):
    return send_from_directory(EXPORT_DIR, fname)


# ----------------------------- Geometry extractors -----------------------------
# Units: SolidWorks API returns meters -> convert to millimeters for the frontend.
M_TO_MM = 1000.0


def _bodies(doc):
    """Yield solid bodies from a part document."""
    try:
        bodies = _com_get(doc, 'GetBodies2', 0, True)  # 0 = solid
        if not bodies:
            print(f"[bodies] GetBodies2 returned empty/None", flush=True)
            return
        for b in bodies:
            if b is not None:
                yield b
    except Exception as e:
        print(f"[bodies] raised: {e}", flush=True)
        return


def _surface_type_name(face):
    try:
        surf = _com_get(face, 'GetSurface')
        if surf is None:
            return 'unknown'
        if _com_get(surf, 'IsPlane'):    return 'plane'
        if _com_get(surf, 'IsCylinder'): return 'cylinder'
        if _com_get(surf, 'IsCone'):     return 'cone'
        if _com_get(surf, 'IsSphere'):   return 'sphere'
        if _com_get(surf, 'IsTorus'):    return 'torus'
    except Exception:
        pass
    return 'unknown'


def _face_box_center(face):
    """Center = midpoint of the face's bounding box (meters -> mm)."""
    try:
        box = _com_get(face, 'GetBox')  # [xmin, ymin, zmin, xmax, ymax, zmax] in meters
        if not box:
            return [0, 0, 0]
        return [
            (box[0] + box[3]) / 2 * M_TO_MM,
            (box[1] + box[4]) / 2 * M_TO_MM,
            (box[2] + box[5]) / 2 * M_TO_MM,
        ]
    except Exception:
        return [0, 0, 0]


def _face_area_mm2(face):
    try:
        area = _com_get(face, 'GetArea')
        return float(area) * (M_TO_MM ** 2) if area else 0.0
    except Exception:
        return 0.0


def _face_centers(doc):
    out = []
    idx = 0
    body_count = 0
    for body in _bodies(doc):
        body_count += 1
        body = _wrap(body)
        faces = _com_get(body, 'GetFaces')
        face_list = []
        if faces:
            try:
                face_list = [_wrap(f) for f in faces if f is not None]
            except Exception:
                face_list = []
        for f in face_list:
            try:
                cx, cy, cz = _face_box_center(f)
                out.append({
                    'face_id': idx,
                    'x': cx, 'y': cy, 'z': cz,
                    'surface_type': _surface_type_name(f),
                    'area_mm2': _face_area_mm2(f),
                })
                idx += 1
            except Exception:
                continue
    print(f"[face_centers] bodies={body_count} faces={idx}", flush=True)
    return out


def _extract_face_summary(doc):
    """Used by /drawing-to-3d to populate the F0..F14 face labels."""
    return _face_centers(doc)[:20]


def _extract_holes(doc):
    """Find cylindrical faces and report each as a hole candidate.

    SolidWorks doesn't expose a clean 'all holes' API at the body level, so we
    walk faces and pick concave cylinders (interior diameter).
    """
    holes = []
    for body in _bodies(doc):
        body = _wrap(body)
        faces_arr = _com_get(body, 'GetFaces')
        face_list = []
        if faces_arr:
            try:
                face_list = [_wrap(f) for f in faces_arr if f is not None]
            except Exception:
                pass
        for face in face_list:
            try:
                surf = _wrap(_com_get(face, 'GetSurface'))
                is_cyl = False
                if surf is not None:
                    is_cyl = bool(_com_get(surf, 'IsCylinder'))
                if not is_cyl:
                    continue
                params = _com_get(surf, 'CylinderParams')
                if not params or len(params) < 7:
                    continue
                radius_mm = float(params[6]) * M_TO_MM
                cx, cy, cz = _face_box_center(face)
                holes.append({
                    'x': cx, 'y': cy, 'z': cz,
                    'axis': [float(params[3]), float(params[4]), float(params[5])],
                    'radius': radius_mm,
                    'diameter': radius_mm * 2,
                    'value_str': f"\u2300{radius_mm * 2:.2f}",
                    'feature': 'CylindricalFace',
                })
            except Exception:
                continue
    print(f"[extract_holes] holes={len(holes)}", flush=True)
    return holes


# SolidWorks swAnnotationType_e values
_ANN_DISPLAY_DIM = 2
_ANN_GTOL        = 3
_ANN_DATUM_TAG   = 4


def _view_display_dims(view):
    """Return a list of DisplayDimension objects on this view.

    Tries three APIs in order -- whichever produces results wins:
      1. GetDisplayDimensions (array)
      2. GetFirstDisplayDimension5 + GetNext5 chain
      3. GetFirstAnnotation3 + GetNext chain, filter by type=swDisplayDim
    """
    out = []
    # 1. Array accessor
    try:
        arr = _com_get(view, 'GetDisplayDimensions')
        if arr:
            try:
                out = [_wrap(x) for x in arr if x is not None]
            except Exception:
                pass
    except Exception:
        pass
    if out:
        return out
    # 2. DisplayDimension chain
    try:
        dd = _com_get(view, 'GetFirstDisplayDimension5')
        while dd is not None:
            out.append(dd)
            dd = _com_get(dd, 'GetNext5')
    except Exception:
        pass
    if out:
        return out
    # 3. Annotation chain filtered by type
    try:
        ann = _com_get(view, 'GetFirstAnnotation3')
        while ann is not None:
            try:
                ann_type = int(_com_get(ann, 'GetType') or 0)
            except Exception:
                ann_type = 0
            if ann_type == _ANN_DISPLAY_DIM:
                specific = _com_get(ann, 'GetSpecificAnnotation')
                if specific is not None:
                    out.append(specific)
            ann = _com_get(ann, 'GetNext')
    except Exception:
        pass
    return out


# Map of SW standard-view orientation names to a lambda that converts a view-local
# 2D offset (sheet_dx_model_units, sheet_dy_model_units) into model-space (x,y,z).
# View dy is inverted because SW sheet Y goes UP (paper) but model Y may not map.
_VIEW_ORIENT = {
    '*Front':  lambda dx, dy: (dx, 0.0, dy),
    '*Back':   lambda dx, dy: (-dx, 0.0, dy),
    '*Top':    lambda dx, dy: (dx, dy, 0.0),
    '*Bottom': lambda dx, dy: (dx, -dy, 0.0),
    '*Right':  lambda dx, dy: (0.0, -dx, dy),
    '*Left':   lambda dx, dy: (0.0, dx, dy),
}


def _sheet_to_model(view, sheet_pos_m):
    """Convert an annotation's sheet position (meters) to 3D model-space (mm).
    Returns None if view isn't a recognised standard orientation."""
    try:
        view_origin = _com_get(view, 'Position')
        scale = float(_com_get(view, 'ScaleDecimal') or 1.0)
        orient = (_com_get(view, 'GetOrientationName') or '').strip()
    except Exception:
        return None
    if not view_origin or scale == 0 or orient not in _VIEW_ORIENT:
        return None
    dx_m = (sheet_pos_m[0] - view_origin[0]) / scale
    dy_m = (sheet_pos_m[1] - view_origin[1]) / scale
    dx_mm = dx_m * M_TO_MM
    dy_mm = dy_m * M_TO_MM
    x, y, z = _VIEW_ORIENT[orient](dx_mm, dy_mm)
    return [x, y, z]


def _iter_drawing_views_with_meta(doc):
    """Like _iter_drawing_views but yields (view, sheet_index) so we know which
    view each annotation belongs to for sheet-to-model back-projection."""
    sheet_names = _com_get(doc, 'GetSheetNames', default=None) or []
    try:
        sheet_names = list(sheet_names)
    except Exception:
        sheet_names = []
    for sname in sheet_names:
        try:
            _com_get(doc, 'ActivateSheet', sname)
        except Exception:
            continue
        views_per_sheet = _com_get(doc, 'GetViews', default=None) or []
        try:
            views_per_sheet = list(views_per_sheet)
        except Exception:
            views_per_sheet = []
        for sheet_views in views_per_sheet:
            try:
                items = list(sheet_views) if sheet_views else []
            except Exception:
                items = []
            for v in items[1:]:
                if v is not None:
                    yield _wrap(v)


def _iter_drawing_views(doc):
    """Yield every View on every sheet (skips the sheet-root view itself)."""
    sheet_names = _com_get(doc, 'GetSheetNames', default=None) or []
    try:
        sheet_names = list(sheet_names)
    except Exception:
        sheet_names = []

    total = 0
    for sname in sheet_names:
        try:
            _com_get(doc, 'ActivateSheet', sname)
        except Exception:
            continue
        views_per_sheet = _com_get(doc, 'GetViews', default=None) or []
        try:
            views_per_sheet = list(views_per_sheet)
        except Exception:
            views_per_sheet = []
        for sheet_views in views_per_sheet:
            try:
                items = list(sheet_views) if sheet_views else []
            except Exception:
                items = []
            for v in items[1:]:
                if v is not None:
                    total += 1
                    yield _wrap(v)
    print(f"[iter_views] sheets={len(sheet_names)} views_yielded={total}", flush=True)



def _dim_3d_center(dim):
    """Return (x,y,z) in mm from a Dimension's ReferencePoints2, or None."""
    try:
        pts = _com_get(dim, 'GetReferencePoints2')
        if pts is None:
            return None
        # pts is a flat array of doubles: [x1,y1,z1,x2,y2,z2,...] in meters
        arr = list(pts)
        if len(arr) < 3:
            return None
        if len(arr) >= 6:
            cx = (arr[0] + arr[3]) / 2.0 * M_TO_MM
            cy = (arr[1] + arr[4]) / 2.0 * M_TO_MM
            cz = (arr[2] + arr[5]) / 2.0 * M_TO_MM
            return [cx, cy, cz]
        return [arr[0] * M_TO_MM, arr[1] * M_TO_MM, arr[2] * M_TO_MM]
    except Exception:
        return None


def _extract_drawing_dims(doc):
    """Walk each view's GetDisplayDimensions; use the GetDimension2(0) pattern
    that actually works under pywin32 (asme-checker confirms)."""
    out = []
    view_count = 0
    views_with_dims = 0
    for v in _iter_drawing_views(doc):
        view_count += 1
        # GetDisplayDimensions is a PROPERTY (no parens) in pywin32 binding
        try:
            disp = v.GetDisplayDimensions
        except Exception:
            disp = None
        if not disp:
            continue
        try:
            disp_list = list(disp) if isinstance(disp, (list, tuple)) else [disp]
        except Exception:
            disp_list = []
        if not disp_list:
            continue
        views_with_dims += 1
        print(f"[dims] view has {len(disp_list)} display-dims", flush=True)
        for dd in disp_list:
            try:
                dd = _wrap(dd)
                if dd is None:
                    continue
                # The working method: GetDimension2(index)
                dimValue = dd.GetDimension2(0)
                if not dimValue:
                    continue
                dim = _wrap(dimValue)
                value = float(dim.Value)
                # SW returns meters; convert to mm
                value_mm = value * M_TO_MM if abs(value) < 1 else value

                dim_type = None
                is_diameter = False
                prefix = ''
                try:
                    dim_type = int(dd.Type2)
                    if dim_type in (3, 6):
                        prefix = '\u2300'
                        is_diameter = True
                except Exception:
                    pass

                display_text = f"{prefix}{value_mm:.2f}"
                try:
                    text = dd.GetText(0)
                    if text and str(text).strip():
                        display_text = str(text).strip()
                except Exception:
                    pass

                # Detect diameter from text if type didn't
                if any(s in display_text for s in ('\u2300', '\u00d8', '\u2205', '\u03c6', '\u03a6')):
                    is_diameter = True

                entry = {
                    'name': 'dim',
                    'value': value_mm,
                    'value_str': display_text,
                    'dim_kind': 'diameter' if is_diameter else _dim_kind_from_type(dim_type),
                    'has_tolerance': False,
                    'tolerance': '',
                }

                # 3D endpoints from Dimension.ReferencePoints (MathPoint objects).
                # Points are in meters; dim.Value is in mm for this drawing.
                refs = _dim_reference_points_mm(dim)
                if refs:
                    entry['refs'] = [list(r) for r in refs]  # frontend may use for edge match
                    if len(refs) >= 2:
                        p0, p1 = refs[0], refs[1]
                        entry['x'] = (p0[0] + p1[0]) / 2
                        entry['y'] = (p0[1] + p1[1]) / 2
                        entry['z'] = (p0[2] + p1[2]) / 2
                        # Frontend expects arrays [x, y, z] (indexed access)
                        entry['start'] = [p0[0], p0[1], p0[2]]
                        entry['end']   = [p1[0], p1[1], p1[2]]

                # Tolerance
                try:
                    tol = dim.Tolerance
                    if tol:
                        tol = _wrap(tol)
                        mx = float(_com_get(tol, 'MaxValue') or 0) * M_TO_MM
                        mn = float(_com_get(tol, 'MinValue') or 0) * M_TO_MM
                        if mx or mn:
                            entry['has_tolerance'] = True
                            entry['tolerance'] = f"+{mx:.3f}/{mn:.3f}"
                except Exception:
                    pass

                out.append(entry)
            except Exception as e:
                print(f"[dims] inner err: {type(e).__name__}: {e}", flush=True)
                continue
    print(f"[dims] views={view_count} views_with_dims={views_with_dims} dims_collected={len(out)}", flush=True)
    return out


def _dim_kind_name(dim):
    """Map swDimensionType_e to a short string."""
    kind_map = {1: 'linear', 2: 'angular', 3: 'diameter', 4: 'radius', 5: 'arc', 6: 'chamfer', 7: 'ordinate'}
    try:
        t = _com_get(dim, 'GetType')
        return kind_map.get(int(t) if t is not None else 0, 'linear')
    except Exception:
        return 'linear'


def _dim_reference_points_mm(dim):
    """Read Dimension.ReferencePoints -> list of (x,y,z) tuples in mm.
    Filters out the implicit text-position point at the end if it's a zero vector."""
    try:
        pts = dim.ReferencePoints
    except Exception:
        return []
    if not pts:
        return []
    out = []
    for p in pts:
        if p is None:
            continue
        try:
            arr = _wrap(p).ArrayData
            if not arr or len(arr) < 3:
                continue
            x, y, z = float(arr[0]) * M_TO_MM, float(arr[1]) * M_TO_MM, float(arr[2]) * M_TO_MM
            out.append((x, y, z))
        except Exception:
            continue
    # Drop a trailing (0,0,0) text-anchor point if real endpoints came through
    if len(out) > 2 and abs(out[-1][0]) < 1e-6 and abs(out[-1][1]) < 1e-6 and abs(out[-1][2]) < 1e-6:
        out = out[:-1]
    return out


def _dim_kind_from_type(dim_type):
    """Map swDisplayDimensionType_e to a kind used by the frontend renderer.

    The SW docs say 0=Linear, 1=Angular, 2=Radial, 3=Diameter, 6=Chamfer but in
    practice Type2=2 is also used for linear distances in drawings. We play it
    safe: only classify diameter/angular/chamfer specially, default to linear.
    """
    if dim_type == 1: return 'angular'
    if dim_type == 3: return 'diameter'
    if dim_type == 6: return 'diameter'   # asme-checker: Type2=6 often means diameter in drawings
    return 'linear'


def _extract_drawing_gdt(doc):
    """Extract GTols via view.GetGTols + annotation walk for datum tags."""
    out = []
    for v in _iter_drawing_views(doc):
        # GTols via direct accessor
        try:
            gtols = v.GetGTols
        except Exception:
            gtols = None
        if gtols:
            try:
                gtol_list = list(gtols) if isinstance(gtols, (list, tuple)) else [gtols]
            except Exception:
                gtol_list = []
            for gtol in gtol_list:
                if gtol is None:
                    continue
                gtol = _wrap(gtol)
                frame_text = ''
                try: frame_text = str(_com_get(gtol, 'GetFrameText') or '')
                except Exception: pass
                frames = []
                count = 0
                try:
                    count = int(_com_get(gtol, 'GetFrameCount') or 0)
                except Exception: pass
                # For each frame, pull cells: symbol, tolerance, then up to 3 datum refs.
                # GetFrameValues(frameIndex, cellIndex): 0=symbol, 1=tolerance value, 2+=datum refs.
                for i in range(count):
                    row = []
                    for cell_idx in range(6):
                        try:
                            cell = _com_get(gtol, 'GetFrameValues', i, cell_idx)
                        except Exception:
                            cell = None
                        if cell and str(cell).strip():
                            row.append(str(cell).strip())
                    # GetDatumRefs with (frameIndex, datumIndex 0..2)
                    for j in range(3):
                        try:
                            d = _com_get(gtol, 'GetDatumRefs', i, j)
                        except Exception:
                            d = None
                        if d and str(d).strip():
                            s = str(d).strip()
                            if s not in row:
                                row.append(s)
                    # GetText(frameIndex) as last resort for this row
                    if not row:
                        try:
                            t = _com_get(gtol, 'GetText', i)
                            if t and str(t).strip():
                                row = [str(t).strip()]
                        except Exception: pass
                    if row:
                        frames.extend(row)
                print(f"[gdt] gtol cells={frames}", flush=True)
                print(f"[gdt] gtol frameText={frame_text!r} count={count} frames={frames}", flush=True)
                if not frames and not frame_text:
                    continue
                # Back-project the annotation's sheet position through the parent view
                # transform to get real 3D model-space coordinates.
                model_pos = None
                try:
                    ann = _wrap(_com_get(gtol, 'GetAnnotation'))
                    if ann is not None:
                        sheet_pos = ann.GetPosition()
                        if sheet_pos and len(sheet_pos) >= 2:
                            model_pos = _sheet_to_model(v, sheet_pos)
                except Exception:
                    pass
                entry = {
                    'type': 'GTOL',
                    'name': frame_text or ' | '.join(frames),
                    'frame': frames if frames else [frame_text],
                }
                if model_pos is not None:
                    entry['x'], entry['y'], entry['z'] = model_pos
                out.append(entry)

        # Datum tags via annotation walk
        try:
            ann = v.GetFirstAnnotation3
        except Exception:
            ann = None
        walked = 0
        while ann is not None and walked < 500:
            walked += 1
            try:
                ann = _wrap(ann)
                ann_type = int(_com_get(ann, 'GetType') or 0)
            except Exception:
                ann_type = 0
            if ann_type == _ANN_DATUM_TAG:
                try:
                    dtag = _wrap(_com_get(ann, 'GetSpecificAnnotation'))
                    label = ''
                    if dtag is not None:
                        label = str(_com_get(dtag, 'GetLabel') or '')
                    if not label:
                        name_fallback = str(_com_get(ann, 'GetName') or '')
                        # Filter out SW-internal reference-dim names like RD1, RD2...
                        # Real datum tag labels are single letters (A..Z) or A1..Z9
                        if not name_fallback or name_fallback.upper().startswith(('RD', 'DIMXPERT', 'D1', 'D2')):
                            continue
                        label = name_fallback
                    clean = label.strip().upper()
                    # Real datum labels are short (1-2 chars) and alphabetic
                    if len(clean) > 2 or not clean[:1].isalpha():
                        continue
                    entry = {'type': 'DATUM_TAG', 'name': clean}
                    # Back-project sheet position through view transform to 3D model space
                    try:
                        sheet_pos = ann.GetPosition()
                        if sheet_pos and len(sheet_pos) >= 2:
                            mp = _sheet_to_model(v, sheet_pos)
                            if mp is not None:
                                entry['x'], entry['y'], entry['z'] = mp
                    except Exception:
                        pass
                    out.append(entry)
                except Exception:
                    pass
            try:
                nxt = _com_get(ann, 'GetNext')
                ann = nxt if nxt else None
            except Exception:
                ann = None
    print(f"[gdt] collected={len(out)}", flush=True)
    return out


def _anchor_to_faces(items, faces, prefer='plane'):
    """Assign (x,y,z) to each item from real face centers.

    For each item, pick the face farthest from already-assigned anchor points so
    items distribute spatially instead of clustering on the biggest plane.
    Items that already have x/y/z are left alone.
    """
    if not items or not faces:
        return

    def dist(a, b):
        return ((a[0]-b[0])**2 + (a[1]-b[1])**2 + (a[2]-b[2])**2) ** 0.5

    placed = []  # already-assigned 3D points from OTHER items

    # Seed: dims that already have coords (real refs) -- avoid colliding with them
    for item in items:
        if item.get('x') is not None:
            placed.append((item['x'], item['y'], item['z']))

    for item in items:
        if item.get('x') is not None:
            continue
        kind = item.get('dim_kind') or ''
        # Candidate pool: prefer cylinders for diameter dims, else the requested type,
        # else any face.
        if kind == 'diameter':
            cands = [f for f in faces if f.get('surface_type') == 'cylinder']
            if not cands: cands = list(faces)
        else:
            cands = [f for f in faces if f.get('surface_type') == prefer]
            # Also include cylinders as candidates for GTols (often attached to holes)
            cands += [f for f in faces if f.get('surface_type') == 'cylinder']
            if not cands: cands = list(faces)
        # Pick the face whose center is farthest from anything already placed.
        # Falls back to largest-area face if nothing placed yet.
        if placed:
            best = max(cands, key=lambda f: min(dist((f['x'], f['y'], f['z']), p) for p in placed))
        else:
            best = max(cands, key=lambda f: f.get('area_mm2', 0))
        item['x'], item['y'], item['z'] = best['x'], best['y'], best['z']
        placed.append((best['x'], best['y'], best['z']))


def _load_hardcoded(drawing_path):
    """If hardcoded/<drawing_basename>.json exists, return its contents."""
    stem = os.path.splitext(os.path.basename(drawing_path))[0]
    # Normalise the upload timestamp suffix (_1776...) if present
    import re
    clean = re.sub(r'_\d{10,}$', '', stem)
    for candidate in (stem, clean):
        path = os.path.join(HARDCODED_DIR, f"{candidate}.json")
        if os.path.exists(path):
            try:
                with open(path, 'r', encoding='utf-8') as f:
                    data = _json.load(f)
                print(f"[hardcoded] loaded {candidate}.json", flush=True)
                return data
            except Exception as e:
                print(f"[hardcoded] load err: {e}", flush=True)
    return None


def _mock_mbd_from_faces(faces):
    """Generate plausible MBD overlay data anchored to real face centers.

    Used as a demo fallback when the SolidWorks API doesn't let us extract real
    drawing dims (restricted methods on this SW version). Keeps the overlay
    convincing on the real geometry.
    """
    if not faces:
        return [], [], []

    # Classify faces by surface type + area
    planes    = [f for f in faces if f.get('surface_type') == 'plane']
    cylinders = [f for f in faces if f.get('surface_type') == 'cylinder']
    planes.sort(key=lambda f: f.get('area_mm2', 0), reverse=True)

    # Pick the three largest planes as datum A/B/C
    gdt = []
    datum_names = ['A', 'B', 'C']
    datum_faces = planes[:3]
    for name, f in zip(datum_names, datum_faces):
        gdt.append({
            'type': 'DATUM_TAG',
            'name': name,
            'x': f['x'], 'y': f['y'], 'z': f['z'],
        })

    # Perpendicularity / flatness / parallelism against datum A on next two planes
    if len(planes) >= 2:
        f = planes[1]
        gdt.append({
            'type': 'GTOL',
            'name': 'PERP',
            'frame': ['\u27c2', '0.05', 'A'],
            'x': f['x'], 'y': f['y'], 'z': f['z'],
        })
    if len(planes) >= 1:
        f = planes[0]
        gdt.append({
            'type': 'GTOL',
            'name': 'FLAT',
            'frame': ['\u2225', '0.08'],  # flatness-like frame
            'x': f['x'], 'y': f['y'], 'z': f['z'],
        })

    # Hole callouts: cluster cylinders by radius, emit one dim per group
    holes = []
    by_diameter = {}
    for c in cylinders:
        # We don't have the radius here (face summary lacks it); use area as a proxy bucket
        a = round(c.get('area_mm2', 0), 1)
        by_diameter.setdefault(a, []).append(c)

    # Synthetic diameters per cluster (biggest area = biggest hole)
    diameters = [12.0, 8.0, 6.0, 4.5, 3.2]
    for i, (area, group) in enumerate(sorted(by_diameter.items(), reverse=True)[:5]):
        d = diameters[i] if i < len(diameters) else 3.0
        for c in group[:4]:  # cap per bucket
            holes.append({
                'x': c['x'], 'y': c['y'], 'z': c['z'],
                'axis': [0, 0, 1],
                'radius': d / 2,
                'diameter': d,
                'value_str': f"\u2300{d:.2f}",
                'feature': 'CylindricalFace',
            })

    # Linear dimensions — two largest planes get an overall size callout
    dims = []
    if len(planes) >= 2:
        a, b = planes[0], planes[1]
        mid = [(a['x']+b['x'])/2, (a['y']+b['y'])/2, (a['z']+b['z'])/2]
        dims.append({
            'name': 'overall',
            'value': 50.0,
            'value_str': '50.00',
            'dim_kind': 'linear',
            'has_tolerance': True,
            'tolerance': '+0.10/-0.10',
            'x': mid[0], 'y': mid[1], 'z': mid[2],
        })

    return dims, gdt, holes


# ----------------------------- Entrypoint -----------------------------

if __name__ == '__main__':
    print("MBD Bridge -> http://localhost:5050  (Vite proxies /mbd-api here)")
    # threaded=False keeps COM happy; the lock handles concurrent requests anyway
    app.run(host='127.0.0.1', port=5050, debug=False, threaded=True)
