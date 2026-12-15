# -*- coding: UTF-8 -*-
# DRAFT. Items marked [CONFIRM] need a test in Revit (copy of the model) before field use.
"""In-Revit clash detection with one settings and review window.

Set A: active model or a linked model (structure, walls, etc).
Set B: active model (Fabrication pipework, ductwork, hangers, etc).
The window stays open (modeless). Every Revit API call runs through an ExternalEvent.
IronPython 2.7, Revit 2022 to 2027, units are decimal feet.
"""

__persistentengine__ = True     # [CONFIRM] keeps the engine alive for the modeless window


# Everything below lives inside one function. In Revit 2025 the script's top-level names are
# cleared once the script finishes, so button clicks that ran later could not find them
# (NameError). Names inside a function are kept alive by the functions and classes that use them.
def _clash_tool():

    import os
    import math
    import json
    import csv
    import datetime

    import clr
    clr.AddReference("PresentationFramework")
    clr.AddReference("PresentationCore")
    clr.AddReference("WindowsBase")

    from System.Collections.Generic import List
    from System import Action
    from System.Windows import Visibility
    from System.Windows.Threading import DispatcherPriority
    from System.Windows.Controls import CheckBox, ListBoxItem, ContextMenu, MenuItem
    from System.Windows.Media import VisualTreeHelper
    from System.Windows.Markup import XamlReader

    from Autodesk.Revit import DB
    from Autodesk.Revit.DB import (
        BoundingBoxIntersectsFilter,
        BoundingBoxXYZ,
        Color,
        ElementId,
        ElementIntersectsSolidFilter,
        ElementMulticategoryFilter,
        FillPatternElement,
        FillPatternTarget,
        FilteredElementCollector,
        GeometryElement,
        GeometryInstance,
        Level,
        OverrideGraphicSettings,
        Outline,
        RevitLinkInstance,
        Solid,
        SolidUtils,
        View3D,
        ViewFamily,
        ViewFamilyType,
        XYZ,
    )
    from Autodesk.Revit.UI import IExternalEventHandler, ExternalEvent
    from pyrevit import revit, forms

    doc = revit.doc
    uidoc = revit.uidoc

    # ---- settings (feet) -------------------------------------------------------
    MIN_SOLID_VOLUME = 1e-6      # ignore slivers (cu ft)
    BBOX_TOL = 0.01              # bounding box pre-filter padding
    GRID_CELL = 10.0             # ft, plan-view grid cell used to find Set B candidates quickly
    SECTION_BOX_PAD = 3.0        # padding around the clash zone in 3D views
    DIM_TRANSPARENCY = 80        # transparency for everything that is not a clash
    DEFAULT_A_NAMES = ["Structural Framing", "Structural Columns", "Walls", "Floors"]   # [CONFIRM] names are localized
    DEFAULT_B_NAMES = ["Fabrication Pipework", "Fabrication Ductwork"]                  # [CONFIRM] names are localized
    ENGINES = ["both", "filter", "boolean"]
    RESULTS_PATH = r"C:\temp\Ribbon_Clash-Results.json"
    CONFIG_PATH = os.path.join(os.environ.get("APPDATA", os.environ.get("TEMP", ".")), "MurrayClashDetect.json")


    # ---- helpers ---------------------------------------------------------------
    def get_id_value(eid):
        try:
            return int(eid.Value)           # Revit 2024+ (System.Int64, converted so json can store it)
        except AttributeError:
            return int(eid.IntegerValue)    # older


    def make_id(val):
        import System
        try:
            return ElementId(System.Int64(val))     # Revit 2024+
        except Exception:
            return ElementId(System.Int32(val))     # older


    READ_STATE = {"error": None}


    def _read_results():
        """The one saved run, or None. Also accepts the older per-model file layout."""
        READ_STATE["error"] = None
        if not os.path.exists(RESULTS_PATH):
            return None
        try:
            with open(RESULTS_PATH, "r") as fh:
                data = json.load(fh)
        except Exception as ex:
            READ_STATE["error"] = str(ex)
            return None
        if "clashes" in data:
            return data
        models = data.get("models")
        if models:       # older layout: {"models": {title: entry}}; use the most recently saved entry
            title = sorted(models.keys(), key=lambda k: models[k].get("saved", ""))[-1]
            entry = models[title]
            entry["model"] = title
            return entry
        READ_STATE["error"] = "file has no results in it"
        return None


    def _write_results(data):
        """Overwrite the results file. Returns None on success, or an error message."""
        try:
            folder = os.path.dirname(RESULTS_PATH)
            if not os.path.isdir(folder):
                os.makedirs(folder)
            text = json.dumps(data)         # serialize first so a failure never leaves a half-written file
            with open(RESULTS_PATH, "w") as fh:
                fh.write(text)
            return None
        except Exception as ex:
            return str(ex)


    def to_id_list(values):
        out = List[ElementId]()
        for v in values:
            out.Add(v)
        return out


    def _s(x):
        if isinstance(x, unicode):
            return x.encode("utf-8")
        return str(x)


    class Tx(object):
        """Transaction context manager using the current document."""

        def __init__(self, name):
            self.t = DB.Transaction(doc, name)

        def __enter__(self):
            self.t.Start()
            return self

        def __exit__(self, et, ev, tb):
            if et is None:
                self.t.Commit()
            else:
                self.t.RollBack()
            return False


    # ---- geometry --------------------------------------------------------------
    def get_solid_pattern_id(document):
        for pat in FilteredElementCollector(document).OfClass(FillPatternElement):
            fp = pat.GetFillPattern()
            if fp.Target == FillPatternTarget.Drafting and fp.IsSolidFill:
                return pat.Id
        return ElementId.InvalidElementId


    def _raw_geometry(element, opt, link_tf, tally):
        """Solids and meshes for one Options set. tally counts raw geometry type names."""
        solids, meshes = [], []

        def _collect(geom_obj):
            for item in geom_obj:
                if tally is not None:
                    nm = item.GetType().Name
                    tally[nm] = tally.get(nm, 0) + 1
                if isinstance(item, Solid):
                    if item.Volume > MIN_SOLID_VOLUME and item.Faces.Size > 0:
                        solids.append(item)
                elif isinstance(item, DB.Mesh):
                    if item.NumTriangles > 0:
                        meshes.append(item)
                elif isinstance(item, GeometryInstance):
                    _collect(item.GetInstanceGeometry())   # already includes the instance transform
                elif isinstance(item, GeometryElement):
                    _collect(item)

        geom = element.get_Geometry(opt)
        if geom is not None:
            _collect(geom)

        if link_tf is not None and not link_tf.IsIdentity:
            moved = []
            for sol in solids:
                try:
                    moved.append(SolidUtils.CreateTransformed(sol, link_tf))
                except Exception:
                    pass
            solids = moved
            meshes = [m.get_Transformed(link_tf) for m in meshes]
        return solids, meshes


    def get_element_geometry(element, link_tf=None, tally=None):
        """(solids, meshes) in host coordinates. Tries Fine, then Medium, then the active view."""
        attempts = []
        o1 = DB.Options()
        o1.DetailLevel = DB.ViewDetailLevel.Fine
        attempts.append(o1)
        o2 = DB.Options()
        o2.DetailLevel = DB.ViewDetailLevel.Medium
        attempts.append(o2)
        if doc.ActiveView is not None:
            o3 = DB.Options()
            o3.View = doc.ActiveView
            attempts.append(o3)

        for opt in attempts:
            solids, meshes = _raw_geometry(element, opt, link_tf, None)
            if solids or meshes:
                if tally is not None:
                    _raw_geometry(element, opt, None, tally)
                return solids, meshes
        if tally is not None:
            _raw_geometry(element, attempts[0], None, tally)
        return [], []


    def mesh_hits_solid(mesh, solid):
        """True if any mesh triangle edge passes through the solid (edge test, not a volume test)."""
        opts = DB.SolidCurveIntersectionOptions()
        for i in range(mesh.NumTriangles):
            tri = mesh.get_Triangle(i)
            pts = [tri.get_Vertex(0), tri.get_Vertex(1), tri.get_Vertex(2)]
            for j in range(3):
                p, q = pts[j], pts[(j + 1) % 3]
                if p.DistanceTo(q) < 1e-4:
                    continue
                try:
                    res = solid.IntersectWithCurve(DB.Line.CreateBound(p, q), opts)
                except Exception:
                    continue
                if res is not None and res.SegmentCount > 0:
                    return True
        return False


    def _mesh_tris(mesh, lo, hi):
        """Triangles of a mesh as float tuples, keeping only those whose box touches [lo, hi]."""
        out = []
        for i in range(mesh.NumTriangles):
            t = mesh.get_Triangle(i)
            pts = []
            for j in range(3):
                v = t.get_Vertex(j)
                pts.append((v.X, v.Y, v.Z))
            if (max(p[0] for p in pts) < lo[0] or min(p[0] for p in pts) > hi[0] or
                    max(p[1] for p in pts) < lo[1] or min(p[1] for p in pts) > hi[1] or
                    max(p[2] for p in pts) < lo[2] or min(p[2] for p in pts) > hi[2]):
                continue
            out.append(pts)
        return out


    def _seg_hits_tri(p, q, tri):
        """Segment p-q against a triangle (Moller-Trumbore on the segment)."""
        a, b, c = tri
        e1 = (b[0] - a[0], b[1] - a[1], b[2] - a[2])
        e2 = (c[0] - a[0], c[1] - a[1], c[2] - a[2])
        d = (q[0] - p[0], q[1] - p[1], q[2] - p[2])
        h = (d[1] * e2[2] - d[2] * e2[1], d[2] * e2[0] - d[0] * e2[2], d[0] * e2[1] - d[1] * e2[0])
        det = e1[0] * h[0] + e1[1] * h[1] + e1[2] * h[2]
        if abs(det) < 1e-12:
            return False
        inv = 1.0 / det
        sv = (p[0] - a[0], p[1] - a[1], p[2] - a[2])
        u = inv * (sv[0] * h[0] + sv[1] * h[1] + sv[2] * h[2])
        if u < 0.0 or u > 1.0:
            return False
        qv = (sv[1] * e1[2] - sv[2] * e1[1], sv[2] * e1[0] - sv[0] * e1[2], sv[0] * e1[1] - sv[1] * e1[0])
        v = inv * (d[0] * qv[0] + d[1] * qv[1] + d[2] * qv[2])
        if v < 0.0 or u + v > 1.0:
            return False
        t = inv * (e2[0] * qv[0] + e2[1] * qv[1] + e2[2] * qv[2])
        return 0.0 <= t <= 1.0


    def meshes_cross(meshes_a, meshes_b, lo, hi):
        """True if any triangle edge of one mesh passes through a triangle of the other.
        Only triangles inside the overlap box [lo, hi] are tested. Finds crossing surfaces,
        not one body sitting completely inside another [CONFIRM on your parts]."""
        ta, tb = [], []
        for m in meshes_a:
            ta.extend(_mesh_tris(m, lo, hi))
        for m in meshes_b:
            tb.extend(_mesh_tris(m, lo, hi))
        if not ta or not tb:
            return False
        for t1 in ta:
            x1, x2 = min(p[0] for p in t1), max(p[0] for p in t1)
            y1, y2 = min(p[1] for p in t1), max(p[1] for p in t1)
            z1, z2 = min(p[2] for p in t1), max(p[2] for p in t1)
            for t2 in tb:
                if (max(p[0] for p in t2) < x1 or min(p[0] for p in t2) > x2 or
                        max(p[1] for p in t2) < y1 or min(p[1] for p in t2) > y2 or
                        max(p[2] for p in t2) < z1 or min(p[2] for p in t2) > z2):
                    continue
                for k in range(3):
                    if _seg_hits_tri(t1[k], t1[(k + 1) % 3], t2) or _seg_hits_tri(t2[k], t2[(k + 1) % 3], t1):
                        return True
        return False


    def get_host_outline(element, tf=None):
        """Axis-aligned Outline in host coordinates. Transforms all 8 corners for links."""
        bb = element.get_BoundingBox(None)
        if bb is None:
            return None
        corners = []
        for x in (bb.Min.X, bb.Max.X):
            for y in (bb.Min.Y, bb.Max.Y):
                for z in (bb.Min.Z, bb.Max.Z):
                    p = XYZ(x, y, z)
                    corners.append(tf.OfPoint(p) if tf is not None else p)
        mn = XYZ(min(c.X for c in corners), min(c.Y for c in corners), min(c.Z for c in corners))
        mx = XYZ(max(c.X for c in corners), max(c.Y for c in corners), max(c.Z for c in corners))
        return Outline(mn, mx)


    def connected_owner_ids(element, cache):
        key = get_id_value(element.Id)
        if key in cache:
            return cache[key]
        ids = set()
        try:
            cm = element.ConnectorManager
            if cm is not None:
                for c in cm.Connectors:
                    for ref in c.AllRefs:
                        if ref.Owner is not None:
                            ids.add(get_id_value(ref.Owner.Id))
        except Exception:
            pass
        cache[key] = ids
        return ids


    def elements_on_level(elems, level):
        """Keep elements associated with the selected level if possible."""
        if not level:
            return elems
        kept = []
        for el in elems:
            if el.LevelId == level.Id:
                kept.append(el)
                continue
            p_lv = el.get_Parameter(DB.BuiltInParameter.INSTANCE_SCHEDULE_ONLY_LEVEL_PARAM)
            if p_lv and p_lv.AsElementId() == level.Id:
                kept.append(el)
                continue
            p_ref = el.get_Parameter(DB.BuiltInParameter.INSTANCE_REFERENCE_LEVEL_PARAM)
            if p_ref and p_ref.AsElementId() == level.Id:
                kept.append(el)
                continue
            bb = el.get_BoundingBox(None)
            if bb and (bb.Min.Z - 0.5) <= level.Elevation <= (bb.Max.Z + 0.5):
                kept.append(el)
        return kept


    def collect_by_categories(document, cat_ids):
        flt = ElementMulticategoryFilter(to_id_list(cat_ids))
        return list(FilteredElementCollector(document).WhereElementIsNotElementType().WherePasses(flt).ToElements())


    def category_counts(document, cat_ids):
        """Element count per category, for the Diagnostics box. Read-only."""
        out = []
        for cid in cat_ids:
            try:
                n = FilteredElementCollector(document).WhereElementIsNotElementType().OfCategoryId(cid).GetElementCount()
                nm = DB.Category.GetCategory(document, cid).Name
            except Exception:
                n, nm = -1, "?"
            out.append("{} = {}".format(nm, n))
        return ", ".join(out)


    def link_report(source_tf):
        if source_tf is None:
            return "Set A source: active model"
        o = source_tf.Origin
        return "Link position: {:.2f}, {:.2f}, {:.2f} ft, rotation basis {:.3f}, {:.3f}".format(
            o.X, o.Y, o.Z, source_tf.BasisX.X, source_tf.BasisX.Y)


    # ---- clash engine ----------------------------------------------------------
    class Clash(object):
        """One A/B pair."""

        def __init__(self, a_el, b_el, a_is_link, mn, mx):
            self.a_id = a_el.Id
            self.b_id = b_el.Id
            self.a_val = get_id_value(a_el.Id)
            self.b_val = get_id_value(b_el.Id)
            self.a_is_link = a_is_link
            self.mn = mn
            self.mx = mx
            self.reviewed = False
            self.a_cat = a_el.Category.Name if a_el.Category else "?"
            self.b_cat = b_el.Category.Name if b_el.Category else "?"
            try:
                self.a_name = a_el.Name
            except Exception:
                self.a_name = ""
            self.b_service = ""
            try:
                p = b_el.LookupParameter("Fabrication Service")
                if p is not None and p.HasValue:
                    self.b_service = p.AsString() or ""
            except Exception:
                pass

        def label(self):
            a = "{}{} {} [{}]".format("(Link) " if self.a_is_link else "", self.a_cat, self.a_name, self.a_val)
            b = "{} {} [{}]".format(self.b_cat, self.b_service, self.b_val)
            return "{}{}   x   {}".format("[reviewed] " if self.reviewed else "", a, b)

        def to_dict(self):
            return {"a": self.a_val, "b": self.b_val, "link": self.a_is_link,
                    "mn": [round(self.mn.X, 4), round(self.mn.Y, 4), round(self.mn.Z, 4)],
                    "mx": [round(self.mx.X, 4), round(self.mx.Y, 4), round(self.mx.Z, 4)],
                    "rev": self.reviewed, "a_cat": self.a_cat, "a_name": self.a_name,
                    "b_cat": self.b_cat, "b_svc": self.b_service}

        @staticmethod
        def from_dict(d):
            c = Clash.__new__(Clash)
            c.a_val, c.b_val = d["a"], d["b"]
            c.a_id, c.b_id = make_id(d["a"]), make_id(d["b"])
            c.a_is_link = d["link"]
            c.mn = XYZ(*d["mn"])
            c.mx = XYZ(*d["mx"])
            c.reviewed = d.get("rev", False)
            c.a_cat, c.a_name = d.get("a_cat", "?"), d.get("a_name", "")
            c.b_cat, c.b_service = d.get("b_cat", "?"), d.get("b_svc", "")
            return c

        def center(self):
            return XYZ((self.mn.X + self.mx.X) / 2, (self.mn.Y + self.mx.Y) / 2, (self.mn.Z + self.mx.Z) / 2)


    class _Progress(object):
        """Context manager that forwards progress to a callback. cancelled is True after a cancel."""

        def __init__(self, callback):
            self.callback = callback
            self.cancelled = False

        def __enter__(self):
            return self

        def __exit__(self, et, ev, tb):
            return False

        def update_progress(self, i, total):
            if self.callback is not None:
                self.cancelled = bool(self.callback(i, total))


    def find_clashes(set_a_elems, set_a_tf, set_b_elems, same_doc, engine, ignore_connected, progress=None):
        """Return (clashes, stats). Bounding boxes narrow the candidates, then the engine decides.

        engine: "filter" (ElementIntersectsSolidFilter), "boolean" (solid Boolean, mesh edge test
        when a part has only meshes), or "both" (filter first, fallback when it found nothing).
        """
        b_by_id = {}
        for b in set_b_elems:
            b_by_id[get_id_value(b.Id)] = b
        b_id_list = to_id_list([b.Id for b in set_b_elems])
        b_cache = {}

        stats = {"a_total": len(set_a_elems), "a_no_bbox": 0, "a_no_solids": 0, "a_with_cands": 0,
                 "cand_pairs": 0, "filter_errors": 0, "filter_hits": 0,
                 "bool_errors": 0, "bool_hits": 0, "mesh_hits": 0, "a_mesh_only": 0,
                 "b_solid": 0, "b_mesh_only": 0, "b_no_geom": 0, "b_types": {}}
        clashes = []
        seen = set()
        conn_cache = {}

        def b_geom(b_val):
            if b_val not in b_cache:
                sol, msh = get_element_geometry(b_by_id[b_val], None, stats["b_types"])
                if sol:
                    stats["b_solid"] += 1
                elif msh:
                    stats["b_mesh_only"] += 1
                else:
                    stats["b_no_geom"] += 1
                b_cache[b_val] = (sol, msh)
            return b_cache[b_val]

        # Plan-view grid of Set B bounding boxes, built once. Looking up candidates in it replaces a
        # collector call per Set A element, and lets us skip geometry work for the elements with no neighbours.
        b_boxes = {}
        grid = {}
        for b_val, b in b_by_id.items():
            ol = get_host_outline(b, None)
            if ol is None:
                continue
            mn, mx = ol.MinimumPoint, ol.MaximumPoint
            b_boxes[b_val] = (mn.X, mn.Y, mn.Z, mx.X, mx.Y, mx.Z)
            for cx in range(int(math.floor(mn.X / GRID_CELL)), int(math.floor(mx.X / GRID_CELL)) + 1):
                for cy in range(int(math.floor(mn.Y / GRID_CELL)), int(math.floor(mx.Y / GRID_CELL)) + 1):
                    grid.setdefault((cx, cy), []).append(b_val)

        def candidates_for(ol):
            mn, mx = ol.MinimumPoint, ol.MaximumPoint
            found = set()
            for cx in range(int(math.floor((mn.X - BBOX_TOL) / GRID_CELL)), int(math.floor((mx.X + BBOX_TOL) / GRID_CELL)) + 1):
                for cy in range(int(math.floor((mn.Y - BBOX_TOL) / GRID_CELL)), int(math.floor((mx.Y + BBOX_TOL) / GRID_CELL)) + 1):
                    for b_val in grid.get((cx, cy), ()):
                        found.add(b_val)
            out = []
            for b_val in found:
                bx = b_boxes[b_val]
                if (mn.X - BBOX_TOL <= bx[3] and mx.X + BBOX_TOL >= bx[0] and
                        mn.Y - BBOX_TOL <= bx[4] and mx.Y + BBOX_TOL >= bx[1] and
                        mn.Z - BBOX_TOL <= bx[5] and mx.Z + BBOX_TOL >= bx[2]):
                    out.append(b_val)
            return out

        with _Progress(progress) as pb:
            total = len(set_a_elems)
            for i, a_el in enumerate(set_a_elems):
                if pb.cancelled:
                    break
                pb.update_progress(i, total)

                a_outline = get_host_outline(a_el, set_a_tf)
                if a_outline is None:
                    stats["a_no_bbox"] += 1
                    continue
                cand_vals = candidates_for(a_outline)
                if not cand_vals:
                    continue            # no Set B neighbour: no geometry work needed, result is unchanged
                stats["a_with_cands"] += 1
                stats["cand_pairs"] += len(cand_vals)

                a_solids, a_meshes = get_element_geometry(a_el, set_a_tf)
                if not a_solids and not a_meshes:
                    stats["a_no_solids"] += 1
                    continue
                if not a_solids:
                    stats["a_mesh_only"] += 1
                cand_ids = to_id_list([b_by_id[v].Id for v in cand_vals])

                a_val = get_id_value(a_el.Id)
                hit_values = set()
                if engine in ("filter", "both"):
                    for s in a_solids:
                        try:
                            hits = (
                                FilteredElementCollector(doc, cand_ids)
                                .WherePasses(ElementIntersectsSolidFilter(s))
                                .ToElementIds()
                            )
                        except Exception:
                            stats["filter_errors"] += 1
                            continue
                        for eid in hits:
                            hit_values.add(get_id_value(eid))
                    stats["filter_hits"] += len(hit_values)

                if engine == "boolean" or (engine == "both" and not (hit_values - set([a_val]))):
                    for eid in cand_ids:
                        b_val = get_id_value(eid)
                        if same_doc and b_val == a_val:
                            continue            # an element never clashes with itself
                        found = False
                        b_sol, b_msh = b_geom(b_val)
                        for s_b in b_sol:
                            for s_a in a_solids:
                                try:
                                    inter = DB.BooleanOperationsUtils.ExecuteBooleanOperation(
                                        s_a, s_b, DB.BooleanOperationsType.Intersect)
                                    if inter is not None and inter.Volume > MIN_SOLID_VOLUME:
                                        found = True
                                        break
                                except Exception:
                                    stats["bool_errors"] += 1
                            if found:
                                break
                        if not found and not b_sol:
                            for m in b_msh:
                                for s_a in a_solids:
                                    if mesh_hits_solid(m, s_a):
                                        found = True
                                        stats["mesh_hits"] += 1
                                        break
                                if found:
                                    break
                        if not found and not a_solids and a_meshes:
                            if b_sol:
                                for s_b in b_sol:
                                    for m_a in a_meshes:
                                        if mesh_hits_solid(m_a, s_b):
                                            found = True
                                            stats["mesh_hits"] += 1
                                            break
                                    if found:
                                        break
                            elif b_msh:
                                bb = b_boxes[b_val]
                                lo = (max(a_outline.MinimumPoint.X, bb[0]), max(a_outline.MinimumPoint.Y, bb[1]),
                                      max(a_outline.MinimumPoint.Z, bb[2]))
                                hi = (min(a_outline.MaximumPoint.X, bb[3]), min(a_outline.MaximumPoint.Y, bb[4]),
                                      min(a_outline.MaximumPoint.Z, bb[5]))
                                if meshes_cross(a_meshes, b_msh, lo, hi):
                                    found = True
                                    stats["mesh_hits"] += 1
                        if found:
                            hit_values.add(b_val)
                            stats["bool_hits"] += 1

                a_val = get_id_value(a_el.Id)
                for b_val in hit_values:
                    b_el = b_by_id[b_val]
                    if same_doc:
                        if a_val == b_val:
                            continue
                        key = (min(a_val, b_val), max(a_val, b_val))
                        if key in seen:
                            continue
                        seen.add(key)
                        if ignore_connected and b_val in connected_owner_ids(a_el, conn_cache):
                            continue

                    b_bb = b_el.get_BoundingBox(None)
                    if b_bb is None:
                        continue
                    mn = XYZ(max(a_outline.MinimumPoint.X, b_bb.Min.X),
                             max(a_outline.MinimumPoint.Y, b_bb.Min.Y),
                             max(a_outline.MinimumPoint.Z, b_bb.Min.Z))
                    mx = XYZ(min(a_outline.MaximumPoint.X, b_bb.Max.X),
                             min(a_outline.MaximumPoint.Y, b_bb.Max.Y),
                             min(a_outline.MaximumPoint.Z, b_bb.Max.Z))
                    if mx.X < mn.X or mx.Y < mn.Y or mx.Z < mn.Z:
                        mn = mx = XYZ((mn.X + mx.X) / 2, (mn.Y + mx.Y) / 2, (mn.Z + mx.Z) / 2)
                    clashes.append(Clash(a_el, b_el, set_a_tf is not None, mn, mx))
        return clashes, stats


    def pair_clash_test(a_el, a_tf, b_el):
        """Re-test one A/B pair. Returns (still_clashes, overlap_min, overlap_max)."""
        a_ol = get_host_outline(a_el, a_tf)
        b_ol = get_host_outline(b_el, None)
        if a_ol is None or b_ol is None:
            return False, None, None
        amn, amx, bmn, bmx = a_ol.MinimumPoint, a_ol.MaximumPoint, b_ol.MinimumPoint, b_ol.MaximumPoint
        if (amx.X + BBOX_TOL < bmn.X or bmx.X + BBOX_TOL < amn.X or amx.Y + BBOX_TOL < bmn.Y or
                bmx.Y + BBOX_TOL < amn.Y or amx.Z + BBOX_TOL < bmn.Z or bmx.Z + BBOX_TOL < amn.Z):
            return False, None, None
        lo = (max(amn.X, bmn.X), max(amn.Y, bmn.Y), max(amn.Z, bmn.Z))
        hi = (min(amx.X, bmx.X), min(amx.Y, bmx.Y), min(amx.Z, bmx.Z))
        a_sol, a_msh = get_element_geometry(a_el, a_tf)
        b_sol, b_msh = get_element_geometry(b_el, None)
        hit = False
        b_ids = to_id_list([b_el.Id])
        for s_a in a_sol:                                   # 1. Revit's own solid filter
            try:
                if FilteredElementCollector(doc, b_ids).WherePasses(ElementIntersectsSolidFilter(s_a)).ToElementIds().Count > 0:
                    hit = True
                    break
            except Exception:
                pass
        if not hit:                                         # 2. solid against solid
            for s_a in a_sol:
                for s_b in b_sol:
                    try:
                        inter = DB.BooleanOperationsUtils.ExecuteBooleanOperation(
                            s_a, s_b, DB.BooleanOperationsType.Intersect)
                        if inter is not None and inter.Volume > MIN_SOLID_VOLUME:
                            hit = True
                            break
                    except Exception:
                        pass
                if hit:
                    break
        if not hit and a_sol and not b_sol:                 # 3. B is mesh only
            for m in b_msh:
                for s_a in a_sol:
                    if mesh_hits_solid(m, s_a):
                        hit = True
                        break
                if hit:
                    break
        if not hit and not a_sol and a_msh:                 # 4. A is mesh only
            if b_sol:
                for m in a_msh:
                    for s_b in b_sol:
                        if mesh_hits_solid(m, s_b):
                            hit = True
                            break
                    if hit:
                        break
            elif b_msh:
                hit = meshes_cross(a_msh, b_msh, lo, hi)
        if not hit:
            return False, None, None
        if hi[0] < lo[0] or hi[1] < lo[1] or hi[2] < lo[2]:
            lo = hi = ((lo[0] + hi[0]) / 2, (lo[1] + hi[1]) / 2, (lo[2] + hi[2]) / 2)
        return True, XYZ(*lo), XYZ(*hi)


    def stats_text(stats, n_b):
        return (
            "Set A elements: {a_total}\n"
            "  no bounding box: {a_no_bbox}\n"
            "  no solid geometry: {a_no_solids}   mesh only (tested by mesh): {a_mesh_only}\n"
            "  with Set B bounding box candidates: {a_with_cands} ({cand_pairs} pairs)\n"
            "Set B elements: {nb}\n"
            "ElementIntersectsSolidFilter: {filter_hits} hits, {filter_errors} errors\n"
            "Boolean fallback: {bool_hits} hits ({mesh_hits} via mesh edges), {bool_errors} errors\n"
            "Set B candidate geometry: {b_solid} with solids, {b_mesh_only} mesh only, {b_no_geom} none\n"
            "Raw Set B geometry types: {types}"
        ).format(nb=n_b, types=", ".join("{}={}".format(k, v) for k, v in sorted(stats["b_types"].items())) or "none",
                 **stats)


    # ---- 3D views --------------------------------------------------------------
    REVIEW_STATE = {}     # view name -> element ids this tool has overridden in that view


    def _find_view3d(name):
        for v in FilteredElementCollector(doc).OfClass(View3D):
            if not v.IsTemplate and v.Name == name:
                return v
        return None


    def _new_view3d(name):
        """Create an isometric 3D view with everything dimmed. Call inside a transaction."""
        vft = None
        for cand in FilteredElementCollector(doc).OfClass(ViewFamilyType):
            if cand.ViewFamily == ViewFamily.ThreeDimensional:
                vft = cand
                break
        if vft is None:
            return None
        view = View3D.CreateIsometric(doc, vft.Id)
        base, n, nm = name, 1, name
        while True:
            try:
                view.Name = nm
                break
            except Exception:
                nm = "{}_{}".format(base, n)
                n += 1
        view.DisplayStyle = DB.DisplayStyle.Shading
        view.DetailLevel = DB.ViewDetailLevel.Medium

        dim = OverrideGraphicSettings()
        dim.SetSurfaceTransparency(DIM_TRANSPARENCY)
        for cat in doc.Settings.Categories:
            if cat and cat.CategoryType == DB.CategoryType.Model and view.CanCategoryBeHidden(cat.Id):
                try:
                    view.SetCategoryOverrides(cat.Id, dim)
                except Exception:
                    pass
        return view


    def _red_overrides():
        red = Color(220, 30, 30)
        ogs = OverrideGraphicSettings()
        ogs.SetSurfaceForegroundPatternColor(red)
        ogs.SetCutForegroundPatternColor(red)
        pat = get_solid_pattern_id(doc)
        if pat != ElementId.InvalidElementId:
            ogs.SetSurfaceForegroundPatternId(pat)
            ogs.SetCutForegroundPatternId(pat)
        ogs.SetSurfaceTransparency(0)
        return ogs


    def apply_initial_visibility(view, keep_link_id):
        """Run once, when the view is first created. Hides scope boxes and every Revit link
        instance except the one used as Set A. Never run again on an existing view."""
        try:
            sb = ElementId(DB.BuiltInCategory.OST_VolumeOfInterest)
            if view.CanCategoryBeHidden(sb):
                view.SetCategoryHidden(sb, True)
        except Exception:
            pass
        hide = List[ElementId]()
        for link in FilteredElementCollector(doc).OfClass(RevitLinkInstance):
            if keep_link_id is not None and link.Id == keep_link_id:
                continue
            hide.Add(link.Id)
        if hide.Count > 0:
            try:
                view.HideElements(hide)
            except Exception:
                for eid in hide:        # fall back to one at a time if the batch is refused
                    try:
                        view.HideElements(to_id_list([eid]))
                    except Exception:
                        pass

    def build_view(name, clashes, reuse, keep_link_id=None):
        """Highlight clashes in the 3D view called name. reuse=True updates that view in place
        (created if missing); reuse=False always makes a new view with a numbered name."""
        ids = {}
        for c in clashes:
            ids[c.b_val] = c.b_id
            if not c.a_is_link:
                ids[c.a_val] = c.a_id
        red = _red_overrides()

        with Tx("Clash 3D view"):
            view = _find_view3d(name) if reuse else None
            created = False
            if view is None:
                view = _new_view3d(name)
                created = True
                REVIEW_STATE[name] = []
            if view is None:
                return None
            if created:
                apply_initial_visibility(view, keep_link_id)
            if reuse:
                blank = OverrideGraphicSettings()
                for eid in REVIEW_STATE.get(name, []):
                    try:
                        view.SetElementOverrides(eid, blank)
                    except Exception:
                        pass
            for eid in ids.values():
                try:
                    view.SetElementOverrides(eid, red)
                except Exception:
                    pass
            if reuse:
                REVIEW_STATE[name] = list(ids.values())

            box = BoundingBoxXYZ()
            box.Min = XYZ(min(c.mn.X for c in clashes) - SECTION_BOX_PAD,
                          min(c.mn.Y for c in clashes) - SECTION_BOX_PAD,
                          min(c.mn.Z for c in clashes) - SECTION_BOX_PAD)
            box.Max = XYZ(max(c.mx.X for c in clashes) + SECTION_BOX_PAD,
                          max(c.mx.Y for c in clashes) + SECTION_BOX_PAD,
                          max(c.mx.Z for c in clashes) + SECTION_BOX_PAD)
            view.IsSectionBoxActive = True
            view.SetSectionBox(box)
        return view


    def activate_and_zoom(view):
        if uidoc.ActiveView.Id != view.Id:
            uidoc.ActiveView = view
        for uiv in uidoc.GetOpenUIViews():
            if uiv.ViewId == view.Id:
                uiv.ZoomToFit()     # [CONFIRM] fits the section box region
                break


    # ---- window ----------------------------------------------------------------
    XAML = """
    <Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
            xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
            Title="In-Revit Clash Detection  [build K]" Width="1000" Height="700" MinWidth="840" MinHeight="560"
            FontFamily="Arial" FontSize="12" Background="White" WindowStartupLocation="CenterScreen">
      <Grid Margin="10">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="330"/>
          <ColumnDefinition Width="12"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>

        <Grid Grid.Column="0">
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>
          <StackPanel Grid.Row="0">
            <TextBlock Text="Set A source model" FontWeight="Bold"/>
            <ComboBox x:Name="SourceCombo" Margin="0,2,0,6"/>
            <TextBlock Text="Level (active model elements only)" FontWeight="Bold"/>
            <ComboBox x:Name="LevelCombo" Margin="0,2,0,8"/>
          </StackPanel>
          <DockPanel Grid.Row="1" Margin="0,0,0,2">
            <TextBox x:Name="FilterA" Width="110" DockPanel.Dock="Right"/>
            <TextBlock Text="Set A categories" FontWeight="Bold" VerticalAlignment="Center"/>
          </DockPanel>
          <ListBox x:Name="ListA" Grid.Row="2" BorderBrush="Black"/>
          <DockPanel Grid.Row="3" Margin="0,8,0,2">
            <TextBox x:Name="FilterB" Width="110" DockPanel.Dock="Right"/>
            <TextBlock Text="Set B categories (active model)" FontWeight="Bold" VerticalAlignment="Center"/>
          </DockPanel>
          <ListBox x:Name="ListB" Grid.Row="4" BorderBrush="Black"/>
          <StackPanel Grid.Row="5" Margin="0,8,0,0">
            <CheckBox x:Name="IgnoreConn" Content="Ignore directly connected parts" IsChecked="True"/>
            <TextBlock Text="Method" Margin="0,6,0,2"/>
            <ComboBox x:Name="MethodCombo" SelectedIndex="0">
              <ComboBoxItem Content="Auto (filter, then fallback)"/>
              <ComboBoxItem Content="Filter only"/>
              <ComboBoxItem Content="Boolean and mesh only"/>
            </ComboBox>
            <Button x:Name="RunBtn" Content="Run Clash Detection" Margin="0,10,0,0" Height="32"
                    Background="#FFE716" BorderBrush="Black" Foreground="Black" FontWeight="Bold"/>
            <Button x:Name="LoadBtn" Content="Load saved results" Margin="0,6,0,0" Height="26" IsEnabled="False"/>
          </StackPanel>
        </Grid>

        <Grid Grid.Column="2">
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>
          <StackPanel Grid.Row="0" Margin="0,0,0,4">
            <TextBlock x:Name="StatusText" Text="Pick sets and run." FontWeight="Bold" TextWrapping="Wrap"/>
            <DockPanel x:Name="ProgPanel" Visibility="Collapsed" Margin="0,4,0,0">
              <Button x:Name="CancelBtn" Content="Cancel" Padding="10,2" DockPanel.Dock="Right" Margin="8,0,0,0"/>
              <ProgressBar x:Name="Prog" Height="16" Minimum="0" Maximum="100" Foreground="#FFE716" BorderBrush="Black"/>
            </DockPanel>
          </StackPanel>
          <ListBox x:Name="Results" Grid.Row="1" SelectionMode="Extended" BorderBrush="Black"/>
          <WrapPanel Grid.Row="2" Margin="0,8,0,0">
            <Button x:Name="SelectBtn" Content="Select in model" Padding="10,4" Margin="0,0,6,0"/>
            <Button x:Name="ReviewedBtn" Content="Toggle reviewed" Padding="10,4" Margin="0,0,6,0"/>
            <Button x:Name="CsvBtn" Content="Export CSV" Padding="10,4" Margin="0,0,12,0"/>
            <CheckBox x:Name="AutoZoom" Content="Show selected clash in the named 3D view" IsChecked="True" VerticalAlignment="Center"/>
          </WrapPanel>
          <StackPanel Grid.Row="3" Orientation="Horizontal" Margin="0,8,0,0">
            <TextBlock Text="3D view name" VerticalAlignment="Center" Margin="0,0,6,0"/>
            <TextBox x:Name="ViewName" Text="Coordination_3D_Clashes" Width="200" Margin="0,0,6,0"/>
            <Button x:Name="ViewSelBtn" Content="Create 3D view (selected)" Padding="10,4" Margin="0,0,6,0"/>
            <Button x:Name="ViewAllBtn" Content="Create 3D view (all)" Padding="10,4"/>
          </StackPanel>
          <Expander Grid.Row="4" Header="Diagnostics" Margin="0,8,0,0">
            <TextBox x:Name="DiagText" IsReadOnly="True" Height="110" TextWrapping="Wrap"
                     VerticalScrollBarVisibility="Auto" BorderBrush="Black"/>
          </Expander>
        </Grid>
      </Grid>
    </Window>
    """


    def safe(fn):
        """Wrap a WPF event handler so an exception cannot escape into Revit."""
        def wrapper(*args):
            try:
                return fn(*args)
            except Exception as ex:
                try:
                    UI_REF[0].win.Title = "In-Revit Clash Detection  [build K]  ERROR: " + repr(ex)[:160]
                    UI_REF[0].set_status("Error: " + repr(ex)[:300])
                except Exception:
                    pass
        return wrapper


    UI_REF = [None]


    class Option(object):
        def __init__(self, name, cat_id, checked):
            self.name = name
            self.cat_id = cat_id
            self.checked = checked


    class ClashUI(object):
        def __init__(self):
            self.win = XamlReader.Parse(XAML)
            f = self.win.FindName
            self.source_combo = f("SourceCombo")
            self.level_combo = f("LevelCombo")
            self.list_a, self.list_b = f("ListA"), f("ListB")
            self.filter_a, self.filter_b = f("FilterA"), f("FilterB")
            self.ignore_cb = f("IgnoreConn")
            self.method_combo = f("MethodCombo")
            self.run_btn = f("RunBtn")
            self.status = f("StatusText")
            self.results = f("Results")
            self.select_btn, self.reviewed_btn, self.csv_btn = f("SelectBtn"), f("ReviewedBtn"), f("CsvBtn")
            self.auto_zoom = f("AutoZoom")
            self.view_name = f("ViewName")
            self.view_sel_btn, self.view_all_btn = f("ViewSelBtn"), f("ViewAllBtn")
            self.diag = f("DiagText")
            self.load_btn = f("LoadBtn")
            self.model_key = doc.Title
            self.last_source = "Active Model"
            self.last_index = 0
            self.prog_panel, self.prog, self.cancel_btn = f("ProgPanel"), f("Prog"), f("CancelBtn")
            self.busy = False
            self.cancel_flag = False

            self.clashes = []
            self._suppress = False
            self._cb_cache = {}
            self.sources = {}
            self.link_ids = {}      # source label -> RevitLinkInstance id
            self.levels = {}
            self.handler = Handler(self)
            self.ext_event = ExternalEvent.Create(self.handler)

            self._load_model_info()
            self._load_config()
            self._fill_list(self.list_a, self.opts_a, "")
            self._fill_list(self.list_b, self.opts_b, "")

            self.filter_a.TextChanged += safe(lambda s, e: self._fill_list(self.list_a, self.opts_a, self.filter_a.Text))
            self.filter_b.TextChanged += safe(lambda s, e: self._fill_list(self.list_b, self.opts_b, self.filter_b.Text))
            def run_clicked(s, e):
                self.win.Title = "In-Revit Clash Detection  [build K]  Run clicked"
                self.post("run")

            self.run_btn.Click += safe(run_clicked)
            self.select_btn.Click += safe(lambda s, e: self.post("select"))
            self.view_sel_btn.Click += safe(lambda s, e: self.post("view_selected"))
            self.view_all_btn.Click += safe(lambda s, e: self.post("view_all"))
            self.reviewed_btn.Click += safe(self.on_toggle_reviewed)
            self.csv_btn.Click += safe(self.on_export)
            self.load_btn.Click += safe(lambda s, e: self.post("load"))
            self.cancel_btn.Click += safe(lambda s, e: setattr(self, "cancel_flag", True))
            self.results.SelectionChanged += safe(self.on_selection_changed)

            def on_double_click(s, e):
                if self.selected_indices():
                    self.post("select_first")

            def on_right_down(s, e):
                """Right click selects the row under the pointer so the menu acts on it."""
                d = e.OriginalSource
                while d is not None and not isinstance(d, ListBoxItem):
                    try:
                        d = VisualTreeHelper.GetParent(d)
                    except Exception:
                        d = getattr(d, "Parent", None)
                if d is not None and not d.IsSelected:
                    self.results.UnselectAll()
                    d.IsSelected = True

            def on_recheck(s, e):
                if self.selected_indices():
                    self.post("recheck")
                else:
                    self.set_status("Right click a clash in the list first.")

            self.results.MouseDoubleClick += safe(on_double_click)
            self.results.PreviewMouseRightButtonDown += safe(on_right_down)
            menu = ContextMenu()
            item = MenuItem()
            item.Header = "Re-check selected clash(es)"
            item.Click += safe(on_recheck)
            menu.Items.Add(item)
            self.results.ContextMenu = menu
            self.win.Closing += safe(lambda s, e: (self._save_config(), self.save_results()))
            UI_REF[0] = self
            self.update_load_button(announce=True)

            try:
                clr.AddReference("WindowsFormsIntegration")
                from System.Windows.Forms.Integration import ElementHost
                ElementHost.EnableModelessKeyboardInterop(self.win)    # [CONFIRM] lets Revit pass keystrokes to the window
            except Exception:
                pass
            try:
                clr.AddReference("System")
                from System.Diagnostics import Process
                from System.Windows.Interop import WindowInteropHelper
                WindowInteropHelper(self.win).Owner = Process.GetCurrentProcess().MainWindowHandle   # [CONFIRM]
            except Exception:
                pass      # window still works, it just is not parented to Revit

        # -- model info and settings --
        def _load_model_info(self):
            self.sources["Active Model"] = (doc, None)
            for link in FilteredElementCollector(doc).OfClass(RevitLinkInstance):
                link_doc = link.GetLinkDocument()
                if link_doc:
                    self.sources["Link: {}".format(link.Name)] = (link_doc, link.GetTotalTransform())
                    self.link_ids["Link: {}".format(link.Name)] = link.Id
            for label in sorted(self.sources.keys()):
                self.source_combo.Items.Add(label)
            self.source_combo.SelectedItem = "Active Model"

            self.level_combo.Items.Add("<All Levels>")
            self.levels["<All Levels>"] = None
            for lv in sorted(FilteredElementCollector(doc).OfClass(Level), key=lambda x: x.Elevation):
                self.level_combo.Items.Add(lv.Name)
                self.levels[lv.Name] = lv
            self.level_combo.SelectedIndex = 0

            cats = []
            for cat in doc.Settings.Categories:
                if cat and cat.CategoryType == DB.CategoryType.Model and cat.AllowsBoundParameters:
                    cats.append(cat)
            cats.sort(key=lambda c: c.Name)
            self._cats = cats

        def _load_config(self):
            cfg = {}
            try:
                with open(CONFIG_PATH, "r") as fh:
                    cfg = json.load(fh)
            except Exception:
                pass
            a_names = set(cfg.get("a_names", DEFAULT_A_NAMES))
            b_names = set(cfg.get("b_names", DEFAULT_B_NAMES))
            self.opts_a = [Option(c.Name, c.Id, c.Name in a_names) for c in self._cats]
            self.opts_b = [Option(c.Name, c.Id, c.Name in b_names) for c in self._cats]
            self.ignore_cb.IsChecked = cfg.get("ignore_connected", True)
            self.method_combo.SelectedIndex = cfg.get("method", 0)

        def _save_config(self):
            try:
                cfg = {
                    "a_names": [o.name for o in self.opts_a if o.checked],
                    "b_names": [o.name for o in self.opts_b if o.checked],
                    "ignore_connected": bool(self.ignore_cb.IsChecked),
                    "method": self.method_combo.SelectedIndex,
                }
                with open(CONFIG_PATH, "w") as fh:
                    json.dump(cfg, fh)
            except Exception:
                pass

        def _fill_list(self, listbox, options, text):
            """Create each check box once and cache it. A filter re-adds only the matching ones,
            so no empty rows are left behind and checked state is kept."""
            key = id(listbox)
            if key not in self._cb_cache:
                cbs = []
                for opt in options:
                    cb = CheckBox()
                    cb.Content = opt.name
                    cb.IsChecked = opt.checked
                    cb.Tag = opt
                    cb.Checked += safe(self._on_check)
                    cb.Unchecked += safe(self._on_check)
                    cbs.append(cb)
                self._cb_cache[key] = cbs
            t = unicode(text or "").strip().lower()
            listbox.Items.Clear()
            for cb in self._cb_cache[key]:
                if not t or t in unicode(cb.Tag.name).lower():
                    listbox.Items.Add(cb)

        def _on_check(self, sender, args):
            sender.Tag.checked = bool(sender.IsChecked)

        def read_settings(self):
            T = "In-Revit Clash Detection  [build K]  settings failed at: "

            def step(name, fn):
                try:
                    return fn()
                except Exception as ex:
                    self.win.Title = T + name + " " + repr(ex)[:120]
                    raise

            step("save config", self._save_config)
            out = {}
            out["source"] = step("source", lambda: self.source_combo.SelectedItem)
            out["level"] = step("level", lambda: self.level_combo.SelectedItem)
            out["a_ids"] = step("set A categories", lambda: [o.cat_id for o in self.opts_a if o.checked])
            out["b_ids"] = step("set B categories", lambda: [o.cat_id for o in self.opts_b if o.checked])
            out["ignore"] = step("ignore connected", lambda: bool(self.ignore_cb.IsChecked))
            out["engine"] = step("method", lambda: ENGINES[max(0, self.method_combo.SelectedIndex)])
            out["view_name"] = step("view name", lambda: self.view_name.Text.strip() or "Coordination_3D_Clashes")
            return out

        # -- requests --
        def post(self, action):
            T = "In-Revit Clash Detection  [build K]  "
            if self.busy:
                self.win.Title = T + "post: busy flag is set, ignoring click"
                self.set_status("Still busy with the previous action. Close and reopen the tool.")
                return
            self.win.Title = T + "post: reading settings"
            self.handler.action = action
            self.handler.settings = self.read_settings() if action == "run" else None
            self.win.Title = T + "post: settings read"
            self.handler.indices = self.selected_indices()
            self.handler.view_name = self.view_name.Text.strip() or "Coordination_3D_Clashes"
            if action == "run":
                self.set_status("Step 1: Run clicked, request sent to Revit...")
            self.win.Title = T + "post: raising event"
            result = self.ext_event.Raise()
            if action == "run":
                self.win.Title = T + "Raise returned: {}".format(result)
            if action == "run" and str(result) not in ("Accepted", "Pending"):
                self.set_status("Revit did not accept the request ({}). Finish any active command and try again.".format(result))

        def selected_indices(self):
            out = []
            for i in range(self.results.Items.Count):
                if self.results.Items[i].IsSelected:
                    out.append(i)
            return out

        # -- results list --
        def refresh_results(self, keep=None):
            keep = keep or []
            self._suppress = True
            self.results.Items.Clear()
            for i, c in enumerate(self.clashes):
                it = ListBoxItem()
                it.Content = c.label()
                self.results.Items.Add(it)
                if i in keep:
                    it.IsSelected = True
            self._suppress = False

        def save_results(self, force=False):
            """Overwrite the results file with the current run. Called after every run and every change."""
            if not self.clashes and not force:
                return
            err = _write_results({
                "model": self.model_key,
                "saved": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
                "source": self.last_source,
                "last_index": self.last_index,
                "clashes": [c.to_dict() for c in self.clashes],
            })
            if err:
                self.set_status("Could not save results: {}".format(err))
            self.update_load_button()

        def update_load_button(self, announce=False):
            entry = _read_results()
            if entry:
                self.load_btn.IsEnabled = True
                self.load_btn.Content = "Load saved results ({} clashes, {})".format(len(entry["clashes"]), entry["saved"])
                if announce:
                    self.set_status("Saved results found ({}). Load them to pick up where you left off.".format(
                        entry.get("model", "unknown model")))
            else:
                self.load_btn.IsEnabled = False
                if READ_STATE["error"]:
                    self.load_btn.Content = "Load saved results (unreadable)"
                    self.load_btn.ToolTip = READ_STATE["error"]
                else:
                    self.load_btn.Content = "Load saved results (none saved)"

        def select_index(self, idx):
            if 0 <= idx < self.results.Items.Count:
                item = self.results.Items[idx]
                item.IsSelected = True
                self.results.ScrollIntoView(item)

        def pump(self):
            """Let the window repaint and handle the Cancel click during a long run."""
            self.win.Dispatcher.Invoke(DispatcherPriority.Background, Action(lambda: None))

        def begin_run(self):
            self.busy = True
            self.cancel_flag = False
            self.run_btn.IsEnabled = False
            self.prog.Value = 0
            self.prog_panel.Visibility = Visibility.Visible
            self.pump()

        def end_run(self):
            self.busy = False
            self.run_btn.IsEnabled = True
            self.prog_panel.Visibility = Visibility.Collapsed

        def progress(self, i, total):
            """Progress callback for find_clashes. Returns True when the user pressed Cancel."""
            if i % 25 == 0 or i + 1 >= total:       # repaint every 25 elements, not every one
                self.prog.Maximum = max(total, 1)
                self.prog.Value = i
                self.status.Text = "Checking {} of {}...".format(i + 1, total)
                self.pump()
            return self.cancel_flag

        def set_status(self, text):
            self.status.Text = text

        def on_selection_changed(self, sender, args):
            if self._suppress:
                return
            idx = self.selected_indices()
            if idx:
                self.last_index = idx[0]
                self.save_results()
            if idx and self.auto_zoom.IsChecked:
                self.post("review")

        def on_toggle_reviewed(self, sender, args):
            idx = self.selected_indices()
            for i in idx:
                self.clashes[i].reviewed = not self.clashes[i].reviewed
            self.refresh_results(idx)
            done = len([c for c in self.clashes if c.reviewed])
            self.set_status("{} clash pair(s), {} reviewed".format(len(self.clashes), done))
            self.save_results()

        def on_export(self, sender, args):
            if not self.clashes:
                return
            path = forms.save_file(file_ext="csv", default_name="Clashes.csv")
            if not path:
                return
            with open(path, "wb") as fh:
                w = csv.writer(fh)
                w.writerow(["A category", "A type", "A id", "A in link", "B category", "B service", "B id",
                            "X (ft)", "Y (ft)", "Z (ft)", "Reviewed"])
                for c in self.clashes:
                    p = c.center()
                    w.writerow([_s(x) for x in [c.a_cat, c.a_name, c.a_val, c.a_is_link, c.b_cat, c.b_service,
                                                c.b_val, round(p.X, 3), round(p.Y, 3), round(p.Z, 3), c.reviewed]])
            self.set_status("Exported {} clash pair(s) to {}".format(len(self.clashes), path))


    class Handler(IExternalEventHandler):
        """Runs every Revit API action requested by the window."""

        def __init__(self, ui):
            self.ui = ui
            self.action = None
            self.settings = None
            self.indices = []
            self.view_name = ""

        def GetName(self):
            return "MurrayClashDetect"

        def Execute(self, uiapp):
            ui = self.ui
            try:
                ui.win.Title = "In-Revit Clash Detection  [build K]  Execute entered ({})".format(self.action)
                active = uiapp.ActiveUIDocument
                if active is None or active.Document.Title != doc.Title:
                    ui.set_status("The active document changed. Close this window and reopen the tool.")
                    return
            except Exception as ex:
                ui.win.Title = "In-Revit Clash Detection  [build K]  Execute failed: " + repr(ex)[:120]
                return
            ui.model_key = doc.Title
            if self.action == "run":
                ui.set_status("Step 2: Revit received the request, collecting elements...")
            try:
                if self.action == "load":
                    self._load()
                elif self.action == "run":
                    self._run(self.settings)
                elif self.action == "select_first":
                    self._select_first()
                elif self.action == "recheck":
                    self._recheck()
                elif self.action in ("review", "select", "view_selected"):
                    clashes = [ui.clashes[i] for i in self.indices if i < len(ui.clashes)]
                    if not clashes:
                        ui.set_status("Select one or more clashes in the list first.")
                        return
                    if self.action == "review":
                        view = build_view(self.view_name, clashes, True, ui.link_ids.get(ui.last_source))
                        if view:
                            activate_and_zoom(view)
                    elif self.action == "select":
                        ids = {}
                        for c in clashes:
                            ids[c.b_val] = c.b_id
                            if not c.a_is_link:
                                ids[c.a_val] = c.a_id
                        uidoc.Selection.SetElementIds(to_id_list(ids.values()))
                    else:
                        view = build_view(self.view_name, clashes, True, ui.link_ids.get(ui.last_source))
                        if view:
                            activate_and_zoom(view)
                            ui.set_status("Created 3D view '{}' for {} clash pair(s)".format(view.Name, len(clashes)))
                elif self.action == "view_all":
                    if not ui.clashes:
                        ui.set_status("Run clash detection first.")
                        return
                    view = build_view(self.view_name, ui.clashes, True, ui.link_ids.get(ui.last_source))
                    if view:
                        activate_and_zoom(view)
                        ui.set_status("Created 3D view '{}' for {} clash pair(s)".format(view.Name, len(ui.clashes)))
            except Exception as ex:
                ui.set_status("Error: {}".format(ex))

        def _select_first(self):
            ui = self.ui
            picked = [ui.clashes[i] for i in self.indices if i < len(ui.clashes)]
            if not picked:
                return
            c = picked[0]
            if c.a_is_link:
                uidoc.Selection.SetElementIds(to_id_list([c.b_id]))
            else:
                uidoc.Selection.SetElementIds(to_id_list([c.a_id]))

        def _recheck(self):
            ui = self.ui
            idxs = [i for i in self.indices if i < len(ui.clashes)]
            if not idxs:
                ui.set_status("Select a clash in the list first.")
                return
            src_doc, src_tf = ui.sources.get(ui.last_source, (doc, None))
            remove, still, failed = set(), 0, 0
            ignore_connected = bool(ui.ignore_cb.IsChecked)     # same setting the full run uses
            for i in idxs:
                c = ui.clashes[i]
                try:
                    a_el = (src_doc if c.a_is_link else doc).GetElement(c.a_id)
                    b_el = doc.GetElement(c.b_id)
                    if a_el is None or b_el is None:
                        remove.add(i)               # an element was deleted, so the clash is gone
                        continue
                    if ignore_connected and not c.a_is_link and c.b_val in connected_owner_ids(a_el, {}):
                        remove.add(i)               # the two parts are now directly connected
                        continue
                    hit, mn, mx = pair_clash_test(a_el, src_tf if c.a_is_link else None, b_el)
                    if hit:
                        c.mn, c.mx = mn, mx
                        still += 1
                    else:
                        remove.add(i)
                except Exception:
                    failed += 1
            ui.clashes = [c for j, c in enumerate(ui.clashes) if j not in remove]
            ui.last_index = 0
            ui.refresh_results()
            ui.save_results(True)
            msg = "Re-checked {}: {} resolved and cleared, {} still clash.".format(len(idxs), len(remove), still)
            if failed:
                msg += " {} could not be re-checked.".format(failed)
            ui.set_status(msg)

        def _load(self):
            ui = self.ui
            entry = _read_results()
            if not entry:
                ui.set_status("No saved results found.")
                return
            if entry.get("model") != ui.model_key:
                ui.set_status("Saved results are for model '{}', not this one. Run clash detection to replace them.".format(
                    entry.get("model")))
                return
            src = entry.get("source", "Active Model")
            src_doc = ui.sources[src][0] if src in ui.sources else None
            loaded, dropped = [], 0
            for d in entry["clashes"]:
                if doc.GetElement(make_id(d["b"])) is None:
                    dropped += 1
                    continue
                if not d["link"]:
                    if doc.GetElement(make_id(d["a"])) is None:
                        dropped += 1
                        continue
                elif src_doc is not None and src_doc.GetElement(make_id(d["a"])) is None:
                    dropped += 1
                    continue
                loaded.append(Clash.from_dict(d))
            ui.clashes = loaded
            ui.last_source = src
            if src in ui.sources:
                ui.source_combo.SelectedItem = src
            ui.refresh_results()
            ui.diag.Text = "Loaded from {}\nSaved {}".format(RESULTS_PATH, entry["saved"])
            ui.set_status("Loaded {} saved clash pair(s) from {}. {} no longer exist and were dropped. "
                          "Re-run to refresh.".format(len(loaded), entry["saved"], dropped))
            ui.select_index(min(entry.get("last_index", 0), len(loaded) - 1))

        def _run(self, st):
            ui = self.ui
            source_doc, source_tf = ui.sources[st["source"]]
            same_doc = source_tf is None
            if not st["a_ids"] or not st["b_ids"]:
                ui.set_status("Check at least one Set A category and one Set B category.")
                return
            level = ui.levels.get(st["level"])

            set_a = collect_by_categories(source_doc, st["a_ids"])
            set_b = collect_by_categories(doc, st["b_ids"])
            pre = "Set A: {}\nSet B: {}\n{}\n".format(
                category_counts(source_doc, st["a_ids"]), category_counts(doc, st["b_ids"]), link_report(source_tf))
            if same_doc:
                set_a = elements_on_level(set_a, level)
            set_b = elements_on_level(set_b, level)
            if not set_a or not set_b:
                ui.diag.Text = pre + "After level filter: Set A {}, Set B {}".format(len(set_a), len(set_b))
                ui.set_status("No elements found in Set A or Set B for the selected criteria. See Diagnostics.")
                return

            ui.set_status("Checking {} Set A element(s) against {} Set B element(s)...".format(len(set_a), len(set_b)))
            ui.begin_run()
            try:
                clashes, stats = find_clashes(set_a, source_tf, set_b, same_doc, st["engine"], st["ignore"],
                                              ui.progress)
            finally:
                ui.end_run()
            cancelled = ui.cancel_flag
            ui.clashes = clashes
            ui.last_source = st["source"]
            ui.last_index = 0
            ui.refresh_results()
            ui.save_results()
            ui.diag.Text = pre + "\n" + stats_text(stats, len(set_b))
            if cancelled:
                ui.set_status("Cancelled. {} clash pair(s) found so far.".format(len(clashes)))
            elif clashes:
                ui.set_status("{} clash pair(s) found. Click one to review it.".format(len(clashes)))
            else:
                ui.set_status("No clashes found. See Diagnostics.")


    def main():
        ui = ClashUI()
        ui.win.Show()


    main()


_clash_tool()