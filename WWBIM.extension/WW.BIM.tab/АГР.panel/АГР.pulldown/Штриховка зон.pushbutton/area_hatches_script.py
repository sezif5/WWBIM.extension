# -*- coding: utf-8 -*-
from __future__ import print_function

import math
import itertools
import json
from decimal import Decimal, ROUND_HALF_UP
import clr

from pyrevit import revit, DB, forms, script
from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Entity, Schema, SchemaBuilder
from Autodesk.Revit.Exceptions import RegenerationFailedException
from System import Guid, String
from System.Collections.Generic import List


SCHEMA_ID = Guid("8706d765-839a-4307-92c8-4c9348f5c086")
FIELD_NAME = "SourceAreaUniqueId"
POINT_TOLERANCE = 1e-8
MAX_JOIN_DISTANCE_MM = 1000.0
MAX_JOIN_DISTANCE = MAX_JOIN_DISTANCE_MM / 304.8
SNAP_TOLERANCE = 0.001 / 304.8
SQ_METERS_PER_SQ_FOOT = 0.09290304
AREA_DECIMALS = 3
AREA_TOLERANCE_M2 = 0.001
AREA_TOLERANCE = AREA_TOLERANCE_M2 / SQ_METERS_PER_SQ_FOOT
MAX_LOCAL_VARIANTS = 64
MAX_ARC_DEVIATION_MM = 0.30
SCRIPT_VERSION = "2026.10.12.3"


class HatchTransactionError(RuntimeError):
    pass


def get_schema(create=False):
    schema = Schema.Lookup(SCHEMA_ID)
    if schema is not None or not create:
        return schema
    builder = SchemaBuilder(SCHEMA_ID)
    builder.SetSchemaName("WWBIM_AreaHatches_v1")
    builder.SetReadAccessLevel(AccessLevel.Public)
    builder.SetWriteAccessLevel(AccessLevel.Public)
    builder.AddSimpleField(FIELD_NAME, String)
    return builder.Finish()


def find_solid_type(doc):
    for region_type in DB.FilteredElementCollector(doc).OfClass(DB.FilledRegionType):
        try:
            pattern = doc.GetElement(region_type.ForegroundPatternId)
            if pattern is not None and pattern.GetFillPattern().IsSolidFill:
                return region_type
        except Exception:
            continue
    return None


def order_curves(curves):
    if len(curves) < 2:
        return curves

    try:
        remaining = list(curves[1:])
        ordered = [curves[0]]
        while remaining:
            current_end = ordered[-1].GetEndPoint(1)
            matches = []
            for index, curve in enumerate(remaining):
                for reverse in (False, True):
                    gap = current_end.DistanceTo(curve.GetEndPoint(1 if reverse else 0))
                    matches.append((gap, index, reverse))
            gap, index, reverse = min(matches)
            if gap > MAX_JOIN_DISTANCE:
                raise ValueError(u"Не удалось сопоставить сегменты: расстояние до ближайшего конца {0:.6f} мм.".format(gap * 304.8))
            curve = remaining.pop(index)
            ordered.append(curve.CreateReversed() if reverse else curve)
        return ordered
    except Exception:
        raise


def make_curve_loop(curves):
    if not curves:
        raise ValueError(u"Расчётная граница не содержит сегментов.")
    try:
        loop = DB.CurveLoop()
        if len(curves) == 1 and not curves[0].IsBound and curves[0].IsCyclic:
            loop.Append(curves[0])
        else:
            for curve in curves:
                if not curve.IsBound:
                    raise ValueError(u"Расчётная граница содержит незамкнутую бесконечную кривую.")
                loop.Append(curve)
        if loop.IsOpen() or not loop.HasPlane():
            raise ValueError(u"Расчётная граница не образует замкнутый плоский контур.")
        return loop
    except Exception:
        raise


def curve_parameter_at_joint(curve, point, anchor):
    try:
        projection = curve.Project(point)
        if projection is None or projection.XYZPoint.DistanceTo(point) > SNAP_TOLERANCE:
            extended = curve.Clone()
            extended.MakeUnbound()
            projection = extended.Project(point)
        if projection is None or projection.XYZPoint.DistanceTo(point) > SNAP_TOLERANCE:
            raise ValueError(u"Общий стык не лежит на исходной кривой.")
        parameter = projection.Parameter
        if isinstance(curve, DB.Arc) or curve.IsCyclic:
            period = 2.0 * math.pi if isinstance(curve, DB.Arc) else curve.Period
            parameter += round((anchor - parameter) / period) * period
        return parameter
    except Exception:
        raise


def short_curve_tolerance(document):
    try:
        value = document.Application.ShortCurveTolerance
        if math.isnan(value) or math.isinf(value) or value <= 0:
            raise ValueError(u"Revit вернул некорректный допуск длины кривой.")
        return value
    except Exception:
        raise


def curve_part(curve):
    try:
        closed = not curve.IsBound and curve.IsCyclic
        return {"curve": curve, "line": isinstance(curve, DB.Line), "closed": closed,
                "start": None if closed else curve.GetEndPoint(0),
                "end": None if closed else curve.GetEndPoint(1),
                "p0": None if closed or isinstance(curve, DB.Line) else curve.GetEndParameter(0),
                "p1": None if closed or isinstance(curve, DB.Line) else curve.GetEndParameter(1)}
    except Exception:
        raise


def line_part(start, end):
    return {"curve": None, "line": True, "closed": False, "start": start, "end": end, "p0": None, "p1": None}


def part_length(part):
    try:
        if part["line"]:
            return part["start"].DistanceTo(part["end"])
        curve = part["curve"]
        if part["closed"]:
            if isinstance(curve, DB.Arc):
                return curve.Radius * 2.0 * math.pi
            return curve.Length
        if isinstance(curve, DB.Arc):
            return curve.Radius * max(0.0, part["p1"] - part["p0"])
        if part["p0"] == curve.GetEndParameter(0) and part["p1"] == curve.GetEndParameter(1):
            return curve.Length
        if part["p1"] <= part["p0"]:
            return 0.0
        middle = (part["p0"] + part["p1"]) / 2.0
        half = (part["p1"] - part["p0"]) / 2.0
        samples = ((0.0, 0.568888888888889), (-0.538469310105683, 0.478628670499366),
                   (0.538469310105683, 0.478628670499366), (-0.906179845938664, 0.236926885056189),
                   (0.906179845938664, 0.236926885056189))
        return half * sum(weight * curve.ComputeDerivatives(middle + half * point, False).BasisX.GetLength()
                          for point, weight in samples)
    except Exception:
        raise


def set_part_joint(part, point, at_start):
    try:
        result = dict(part)
        key = "start" if at_start else "end"
        result[key] = point
        if not part["line"]:
            parameter_key = "p0" if at_start else "p1"
            parameter = curve_parameter_at_joint(part["curve"], point, part[parameter_key])
            result[parameter_key] = parameter
            result[key] = part["curve"].Evaluate(parameter, False)
        return result
    except Exception:
        raise


def part_intersections(first, second):
    try:
        if first["line"] and second["line"]:
            a, b, c, d = first["start"], first["end"], second["start"], second["end"]
            ax, ay, bx, by = b.X - a.X, b.Y - a.Y, d.X - c.X, d.Y - c.Y
            determinant = ax * by - ay * bx
            scale = math.sqrt((ax * ax + ay * ay) * (bx * bx + by * by))
            if scale == 0 or abs(determinant) <= scale * 1e-12:
                return []
            parameter = ((c.X - a.X) * by - (c.Y - a.Y) * bx) / determinant
            return [DB.XYZ(a.X + parameter * ax, a.Y + parameter * ay, (a.Z + c.Z) / 2.0)]
        extended = []
        for part in (first, second):
            if part["line"]:
                a, b = part["start"], part["end"]
                direction = DB.XYZ(b.X - a.X, b.Y - a.Y, b.Z - a.Z).Normalize()
                extended.append(DB.Line.CreateUnbound(a, direction))
            else:
                curve = part["curve"].Clone()
                curve.MakeUnbound()
                extended.append(curve)
        intersections = clr.Reference[DB.IntersectionResultArray]()
        extended[0].Intersect(extended[1], intersections)
        return [item.XYZPoint for item in intersections.Value] if intersections.Value is not None else []
    except Exception:
        return []


def part_joint(first, second, maximum_distance, allow_collapse=False):
    try:
        end, start = first["end"], second["start"]
        points = [point for point in part_intersections(first, second)
                  if point.DistanceTo(end) <= maximum_distance and point.DistanceTo(start) <= maximum_distance]
        if points:
            return min(points, key=lambda point: point.DistanceTo(end) + point.DistanceTo(start))
        gap = end.DistanceTo(start)
        if first["line"] and second["line"]:
            a, b = first["start"], second["end"]
            dx, dy = end.X - a.X, end.Y - a.Y
            length = math.sqrt(dx * dx + dy * dy)
            collinear = (length > 0 and abs(dx * (start.Y - a.Y) - dy * (start.X - a.X)) / length <= POINT_TOLERANCE and
                         dx * (b.X - start.X) + dy * (b.Y - start.Y) > 0)
            if allow_collapse or collinear or gap <= SNAP_TOLERANCE:
                return DB.XYZ((end.X + start.X) / 2.0, (end.Y + start.Y) / 2.0, (end.Z + start.Z) / 2.0)
        if allow_collapse or gap <= SNAP_TOLERANCE:
            if second["line"]:
                return end
            if first["line"]:
                return start
        raise ValueError(u"Кривые не имеют общего стыка; зазор {0:.6f} мм.".format(end.DistanceTo(start) * 304.8))
    except Exception:
        raise


def merge_parts(parts):
    result = list(parts)
    try:
        changed = True
        while changed and len(result) > 1:
            changed = False
            for index in range(len(result)):
                next_index = (index + 1) % len(result)
                first, second = result[index], result[next_index]
                if first["closed"] or second["closed"] or first["end"].DistanceTo(second["start"]) > POINT_TOLERANCE:
                    continue
                merged = None
                if first["line"] and second["line"]:
                    if len(result) <= 2:
                        continue
                    a, b, c, d = first["start"], first["end"], second["start"], second["end"]
                    ax, ay, bx, by = b.X - a.X, b.Y - a.Y, d.X - c.X, d.Y - c.Y
                    scale = math.sqrt((ax * ax + ay * ay) * (bx * bx + by * by))
                    if (scale > 0 and ax * bx + ay * by > 0 and abs(ax * by - ay * bx) <= scale * 1e-12 and
                            max(abs(point.Z - a.Z) for point in (b, c, d)) <= POINT_TOLERANCE):
                        merged = line_part(a, d)
                elif not first["line"] and not second["line"]:
                    a, b = first["curve"], second["curve"]
                    if (isinstance(a, DB.Arc) and isinstance(b, DB.Arc) and
                            a.Center.DistanceTo(b.Center) <= POINT_TOLERANCE and abs(a.Radius - b.Radius) <= POINT_TOLERANCE and
                            a.Normal.DotProduct(b.Normal) > 1.0 - 1e-12):
                        anchor = first["p1"] + (second["p1"] - second["p0"])
                        merged = dict(first)
                        merged["p1"] = curve_parameter_at_joint(a, second["end"], anchor)
                        merged["end"] = second["end"]
                        if merged["p1"] - merged["p0"] > 2.0 * math.pi + POINT_TOLERANCE:
                            continue
                        if abs(merged["p1"] - merged["p0"] - 2.0 * math.pi) <= POINT_TOLERANCE:
                            merged["closed"] = True
                if merged is None:
                    continue
                merged["sources"] = first.get("sources", []) + second.get("sources", [])
                if next_index == 0:
                    result = [merged] + result[1:index]
                else:
                    result[index:next_index + 1] = [merged]
                changed = True
                break
        return result
    except Exception:
        raise


def join_parts(parts, minimum_length, mode, diagnostic, overrides=None):
    result = [dict(part) for part in parts]
    connectors = {}
    try:
        for index, part in enumerate(parts):
            previous_index = (index - 1) % len(parts)
            previous = parts[previous_index]
            gap = previous["end"].DistanceTo(part["start"])
            diagnostic["max_join_gap_mm"] = max(gap * 304.8, diagnostic.get("max_join_gap_mm", 0.0))
            if gap == 0:
                continue
            if gap > MAX_JOIN_DISTANCE:
                raise ValueError(u"Разрыв контура {0:.6f} мм превышает предел соединения.".format(gap * 304.8))
            policy = (overrides or {}).get(index, mode)
            point = None
            if policy in ("start", "end", "midpoint"):
                # Only lines may be snapped off their supporting curve, and only
                # inside Revit's short-curve neighbourhood. Never straighten arcs.
                if gap > minimum_length * 2.0 or not (previous["line"] and part["line"]):
                    raise ValueError(u"Локальное замыкание недопустимо для этого стыка.")
                if policy == "start":
                    point = part["start"]
                elif policy == "end":
                    point = previous["end"]
                else:
                    point = (previous["end"] + part["start"]) * 0.5
                result[previous_index] = set_part_joint(result[previous_index], point, False)
                result[index] = set_part_joint(result[index], point, True)
            elif policy == "bridge" and gap >= minimum_length:
                connectors[index] = line_part(previous["end"], part["start"])
            else:
                try:
                    point = part_joint(previous, part, min(MAX_JOIN_DISTANCE,
                                       max(gap * 2.0, minimum_length * 2.0)))
                    result[previous_index] = set_part_joint(result[previous_index], point, False)
                    result[index] = set_part_joint(result[index], point, True)
                except Exception:
                    if gap < minimum_length:
                        try:
                            point = part_joint(previous, part, minimum_length * 2.0, True)
                            result[previous_index] = set_part_joint(result[previous_index], point, False)
                            result[index] = set_part_joint(result[index], point, True)
                        except Exception:
                            raise ValueError(u"Зазор {0:.6f} мм нельзя соединить исходными кривыми; минимальная длина Revit {1:.6f} мм.".format(
                                gap * 304.8, minimum_length * 304.8))
                    else:
                        connectors[index] = line_part(previous["end"], part["start"])
                        policy = "bridge-fallback"
            diagnostic.setdefault("joints", []).append({
                "contour": diagnostic.get("contour_number", 1), "joint": index + 1,
                "before": previous.get("sources", []), "after": part.get("sources", []),
                "xy_mm": math.hypot(previous["end"].X - part["start"].X,
                                    previous["end"].Y - part["start"].Y) * 304.8,
                "z_mm": abs(previous["end"].Z - part["start"].Z) * 304.8,
                "policy": policy,
                "move_before_mm": 0.0 if point is None else previous["end"].DistanceTo(point) * 304.8,
                "move_after_mm": 0.0 if point is None else part["start"].DistanceTo(point) * 304.8})
            diagnostic["boundary_repaired"] = True
        connected = []
        for index, part in enumerate(result):
            if index in connectors:
                connected.append(connectors[index])
            connected.append(part)
        diagnostic["added_connectors"] = diagnostic.get("added_connectors", 0) + len(connectors)
        return connected
    except Exception:
        raise


def simplify_short_parts(parts, minimum_length, strategy, diagnostic):
    result = merge_parts(parts)
    try:
        while True:
            short_index = next((index for index, part in enumerate(result) if part_length(part) < minimum_length), None)
            if short_index is None:
                return result
            part = result[short_index]
            length = part_length(part)
            if len(result) <= 2:
                raise ValueError(u"Контур нельзя упростить без удаления отверстия или замкнутой границы: сегмент {0:.6f} мм, минимум Revit {1:.6f} мм.".format(
                    length * 304.8, minimum_length * 304.8))
            previous_index, next_index = (short_index - 1) % len(result), (short_index + 1) % len(result)
            previous, following = result[previous_index], result[next_index]
            if strategy == "intersection":
                point = part_joint(previous, following, max(minimum_length * 2.0, length * 2.0), True)
            elif strategy == "start":
                point = part["start"]
            else:
                point = part["end"]
            if max(point.DistanceTo(part["start"]), point.DistanceTo(part["end"])) > minimum_length * 2.0:
                raise ValueError(u"Упрощение короткого сегмента потребовало бы значительного изменения контура.")
            result[previous_index] = set_part_joint(previous, point, False)
            result[next_index] = set_part_joint(following, point, True)
            del result[short_index]
            result = merge_parts(result)
            diagnostic["removed_short_segments"] = diagnostic.get("removed_short_segments", 0) + 1
            diagnostic["boundary_repaired"] = True
    except Exception:
        raise


def materialize_parts(parts, minimum_length):
    curves = []
    try:
        for index, part in enumerate(parts):
            length = part_length(part)
            if length < minimum_length:
                raise ValueError(u"Сегмент {0}: длина {1:.6f} мм меньше минимальной длины Revit {2:.6f} мм.".format(
                    index + 1, length * 304.8, minimum_length * 304.8))
            original = part["curve"]
            if part["closed"]:
                if original.IsBound:
                    closed_curve = original.Clone()
                    closed_curve.MakeUnbound()
                    curves.append(closed_curve)
                else:
                    curves.append(original)
            elif original is not None and part["start"].DistanceTo(original.GetEndPoint(0)) == 0 and part["end"].DistanceTo(original.GetEndPoint(1)) == 0:
                curves.append(original)
            elif part["line"]:
                curves.append(DB.Line.CreateBound(part["start"], part["end"]))
            else:
                curve = original.Clone()
                curve.MakeBound(part["p0"], part["p1"])
                curves.append(curve)
        return make_curve_loop(curves)
    except Exception:
        raise


def build_boundary_loop(curves, minimum_length, mode, strategy, diagnostic,
                        merge=True, overrides=None, rebuild=False, source_indices=None):
    try:
        parts = [curve_part(curve) for curve in curves]
        for index, part in enumerate(parts):
            part["sources"] = [(source_indices or list(range(1, len(curves) + 1)))[index]]
        stages = []
        diagnostic.setdefault("stages", []).append((diagnostic.get("contour_number", 1), stages))
        record_stage(stages, u"Исходный", parts)
        if any(part["closed"] for part in parts):
            if len(parts) != 1:
                raise ValueError(u"Замкнутая кривая должна образовывать отдельный контур.")
            return materialize_parts(parts, minimum_length)
        if merge:
            parts = merge_parts(parts)
        record_stage(stages, u"После объединения", parts)
        diagnostic["merged_segments"] = diagnostic.get("merged_segments", 0) + len(curves) - len(parts)
        if len(parts) != len(curves):
            diagnostic["boundary_repaired"] = True
        if len(parts) == 1 and parts[0]["closed"]:
            return materialize_parts(parts, minimum_length)
        if mode != "native":
            parts = join_parts(parts, minimum_length, mode, diagnostic, overrides)
            record_stage(stages, u"После соединения", parts)
            if strategy is not None:
                parts = simplify_short_parts(parts, minimum_length, strategy, diagnostic)
            else:
                parts = merge_parts(parts)
            record_stage(stages, u"После упрощения", parts)
        if rebuild:
            parts = [dict(part) for part in parts]
            for part in parts:
                if part["line"]:
                    part["curve"] = None
        return materialize_parts(parts, minimum_length)
    except Exception:
        raise


def boundary_loop(curves, diagnostic=None, minimum_length=None, mode="auto", strategy=None):
    if minimum_length is None:
        minimum_length = short_curve_tolerance(revit.doc)
    diagnostic = diagnostic if diagnostic is not None else {}
    attempts = (("native", None), ("bridge", "intersection"), ("intersect", "intersection")) if mode == "auto" else ((mode, strategy),)
    try:
        needs_ordering = len(curves) > 1 and any(curves[index - 1].GetEndPoint(1).DistanceTo(curve.GetEndPoint(0)) > MAX_JOIN_DISTANCE
                                               for index, curve in enumerate(curves))
    except Exception:
        needs_ordering = False
    last_error = None
    for attempt_mode, attempt_strategy in attempts:
        for ordered in ((False, True) if len(curves) > 1 else (False,)):
            candidate_diagnostic = dict(diagnostic)
            candidate_diagnostic["joints"] = list(diagnostic.get("joints", []))
            candidate_diagnostic["stages"] = list(diagnostic.get("stages", []))
            try:
                sequence = order_curves(curves) if ordered else curves
                loop = build_boundary_loop(sequence, minimum_length, attempt_mode, attempt_strategy, candidate_diagnostic)
                if ordered:
                    candidate_diagnostic["boundary_repaired"] = True
                diagnostic.update(candidate_diagnostic)
                return loop
            except Exception as error:
                last_error = error
    if last_error is not None:
        raise last_error
    raise ValueError(u"Не удалось подготовить замкнутый контур.")


def get_boundary_contours(area, boundary_location, diagnostic=None):
    options = DB.SpatialElementBoundaryOptions()
    try:
        if boundary_location is not None:
            options.SpatialElementBoundaryLocation = boundary_location
        segments = area.GetBoundarySegments(options)
        if not segments:
            raise ValueError(u"Нет расчётного контура.")
        contours = []
        for contour_index, contour in enumerate(segments):
            curves = []
            for segment_index, segment in enumerate(contour):
                try:
                    curves.append(segment.GetCurve())
                    if diagnostic is not None:
                        diagnostic.setdefault("source_segments", []).append([
                            contour_index + 1, segment_index + 1,
                            curves[-1].GetType().Name, element_id_value(segment.ElementId),
                            curves[-1].Length * 304.8])
                        diagnostic.setdefault("source_geometry", []).append({
                            "contour": contour_index + 1, "segment": segment_index + 1,
                            "boundary_element_id": element_id_value(segment.ElementId),
                            "curve": curve_geometry_data(curves[-1])})
                except Exception as error:
                    raise ValueError(u"Revit не выдал исходную кривую: контур {0}, сегмент {1}. {2}".format(
                        contour_index + 1, segment_index + 1, error))
            if not curves or any(curve is None for curve in curves):
                raise ValueError(u"Расчётная граница содержит пустой контур или сегмент.")
            contours.append(curves)
        if not contours:
            raise ValueError(u"Нет замкнутых расчётных контуров.")
        return contours
    finally:
        options.Dispose()


def get_area_loops(area, boundary_location=None, diagnostic=None):
    minimum_length = short_curve_tolerance(area.Document)
    contours = get_boundary_contours(area, boundary_location)
    loops = List[DB.CurveLoop]()
    for curves in contours:
        loops.Add(boundary_loop(curves, diagnostic, minimum_length))
    return loops


def area_loop_candidates(area, boundary_location, diagnostic):
    minimum_length = short_curve_tolerance(area.Document)
    diagnostic["short_curve_tolerance_mm"] = minimum_length * 304.8
    diagnostic["boundary_location"] = str(boundary_location) if boundary_location is not None else "Revit default"
    contours = get_boundary_contours(area, boundary_location, diagnostic)
    try:
        diagnostic["input_xy_area_m2"] = contours_xy_area(contours) * SQ_METERS_PER_SQ_FOOT
    except Exception as error:
        diagnostic.setdefault("preparation_errors", []).append(u"Диагностика XY: {}".format(error))
    seen, bases = set(), []
    attempts = (("native", None, False, False), ("native", None, True, False),
                ("native", None, False, True), ("bridge", "intersection", True, False),
                ("intersect", "intersection", True, False),
                ("bridge", "start", True, False), ("bridge", "end", True, False),
                ("intersect", "start", True, False), ("intersect", "end", True, False))
    for mode, strategy, merge, rebuild in attempts:
        candidate_diagnostic = {"short_curve_tolerance_mm": minimum_length * 304.8,
                                "mode": mode, "strategy": strategy, "rebuilt_lines": rebuild}
        try:
            loops = List[DB.CurveLoop]()
            for index, curves in enumerate(contours):
                candidate_diagnostic["contour_number"] = index + 1
                loops.Add(build_boundary_loop(curves, minimum_length, mode, strategy,
                                              candidate_diagnostic, merge, rebuild=rebuild))
            signature = loops_signature(loops) + (("rebuilt", rebuild),)
            if signature in seen:
                continue
            seen.add(signature)
            if len(bases) < 3 and all(loops_signature(base[0]) != loops_signature(loops) for base in bases):
                bases.append((loops, candidate_diagnostic))
            yield loops, candidate_diagnostic
        except Exception as error:
            diagnostic.setdefault("preparation_errors", []).append(
                u"{0}/{1}, контур {2}: {3}".format(mode, strategy,
                    candidate_diagnostic.get("contour_number", 1), error))
    # This code is resumed only after every ordinary candidate was rejected.
    for overrides in local_joint_variants(contours, minimum_length):
        for strategy in ("intersection", "start", "end"):
            candidate_diagnostic = {"short_curve_tolerance_mm": minimum_length * 304.8,
                                    "mode": "local-mixed", "strategy": strategy,
                                    "local_joints": sum(len(value) for value in overrides.values())}
            try:
                loops = List[DB.CurveLoop]()
                for index, curves in enumerate(contours):
                    candidate_diagnostic["contour_number"] = index + 1
                    loops.Add(build_boundary_loop(curves, minimum_length, "intersect", strategy,
                                                  candidate_diagnostic, overrides=overrides.get(index)))
                signature = loops_signature(loops)
                if signature in seen:
                    continue
                seen.add(signature)
                if len(bases) < 3:
                    bases.append((loops, candidate_diagnostic))
                yield loops, candidate_diagnostic
            except Exception as error:
                diagnostic.setdefault("preparation_errors", []).append(u"local-mixed: {}".format(error))
    # Reordering is a fallback, never the first operation on the API sequence.
    for mode in ("bridge", "intersect"):
        candidate_diagnostic = {"short_curve_tolerance_mm": minimum_length * 304.8,
                                "mode": "ordered-" + mode, "strategy": "intersection"}
        try:
            loops = List[DB.CurveLoop]()
            for index, curves in enumerate(contours):
                candidate_diagnostic["contour_number"] = index + 1
                ordered = order_curves(curves)
                source_indices = [next((i + 1 for i, original in enumerate(curves)
                    if original.GetEndPoint(0).DistanceTo(curve.GetEndPoint(0)) <= POINT_TOLERANCE and
                       original.GetEndPoint(1).DistanceTo(curve.GetEndPoint(1)) <= POINT_TOLERANCE or
                       original.GetEndPoint(1).DistanceTo(curve.GetEndPoint(0)) <= POINT_TOLERANCE and
                       original.GetEndPoint(0).DistanceTo(curve.GetEndPoint(1)) <= POINT_TOLERANCE), 0)
                    for curve in ordered]
                loops.Add(build_boundary_loop(ordered, minimum_length, mode,
                                              "intersection", candidate_diagnostic, source_indices=source_indices))
            signature = loops_signature(loops)
            if signature not in seen:
                seen.add(signature)
                if len(bases) < 3:
                    bases.append((loops, candidate_diagnostic))
                yield loops, candidate_diagnostic
        except Exception as error:
            diagnostic.setdefault("preparation_errors", []).append(u"ordered: {}".format(error))
    for base_loops, base_diagnostic in bases:
        for kind, value in (("exact", 2), ("exact", 4), ("exact", 8),
                            ("chords", 0.005), ("chords", 0.05), ("chords", 0.15),
                            ("chords", MAX_ARC_DEVIATION_MM)):
            try:
                loops = arc_variant(base_loops, minimum_length, kind, value)
                if loops is None:
                    break
                signature = loops_signature(loops)
                if signature in seen:
                    continue
                seen.add(signature)
                candidate_diagnostic = dict(base_diagnostic)
                candidate_diagnostic["mode"] = "arc-{}-{}".format(kind, value)
                candidate_diagnostic["arc_deviation_mm"] = value if kind == "chords" else 0.0
                yield loops, candidate_diagnostic
            except Exception as error:
                diagnostic.setdefault("preparation_errors", []).append(u"arc-{}: {}".format(kind, error))


def xyz_geometry_data(point):
    return [float(point.X), float(point.Y), float(point.Z)]


def curve_geometry_data(curve):
    # This is a diagnostic snapshot, not a new geometric approximation used
    # for FilledRegion creation. Internal units and arc axes are preserved.
    data = {"type": curve.GetType().Name, "bound": bool(curve.IsBound)}
    try:
        data["length_ft"] = float(curve.Length)
        if curve.IsBound:
            data["start_ft"] = xyz_geometry_data(curve.GetEndPoint(0))
            data["end_ft"] = xyz_geometry_data(curve.GetEndPoint(1))
        if isinstance(curve, DB.Arc):
            data.update({"center_ft": xyz_geometry_data(curve.Center),
                         "radius_ft": float(curve.Radius),
                         "x_direction": xyz_geometry_data(curve.XDirection),
                         "y_direction": xyz_geometry_data(curve.YDirection),
                         "normal": xyz_geometry_data(curve.Normal),
                         "p0_rad": float(curve.GetEndParameter(0)) if curve.IsBound else 0.0,
                         "p1_rad": float(curve.GetEndParameter(1)) if curve.IsBound else 2.0 * math.pi})
        elif not isinstance(curve, DB.Line):
            p0 = curve.GetEndParameter(0) if curve.IsBound else 0.0
            p1 = curve.GetEndParameter(1) if curve.IsBound else curve.Period
            data["sample_points_ft"] = [xyz_geometry_data(curve.Evaluate(p0 + (p1 - p0) * i / 256.0, False))
                                        for i in range(257)]
    except Exception as error:
        data["diagnostic_error"] = str(error)
    return data


def loops_geometry_data(loops):
    return [[curve_geometry_data(curve) for curve in loop] for loop in loops]


def cross_xy(first, second, origin):
    return ((first.X - origin.X) * (second.Y - origin.Y) -
            (second.X - origin.X) * (first.Y - origin.Y)) * 0.5


def signed_parts_area(parts):
    """Green's integral with a local origin; gaps are virtually bridged.

    Line and circular arc contributions are analytical. Other curves use a
    sampled diagnostic integral only; acceptance always uses Revit geometry.
    """
    if not parts:
        return 0.0
    first = parts[0]
    origin = first["curve"].Center if first["closed"] and isinstance(first["curve"], DB.Arc) else first["start"]
    if origin is None:
        origin = first["curve"].Evaluate(0.0, False)
    contributions = []
    for index, part in enumerate(parts):
        curve = part["curve"]
        if part["line"]:
            contributions.append(cross_xy(part["start"], part["end"], origin))
        elif isinstance(curve, DB.Arc):
            p0, p1 = (0.0, 2.0 * math.pi) if part["closed"] else (part["p0"], part["p1"])
            a, b = curve.Evaluate(p0, False), curve.Evaluate(p1, False)
            center, x, y = curve.Center, curve.XDirection, curve.YDirection
            contributions.append(0.5 * ((center.X - origin.X) * (b.Y - a.Y) -
                (center.Y - origin.Y) * (b.X - a.X) +
                curve.Radius ** 2 * (x.X * y.Y - x.Y * y.X) * (p1 - p0)))
        else:
            p0, p1 = (0.0, curve.Period) if part["closed"] else (part["p0"], part["p1"])
            points = [curve.Evaluate(p0 + (p1 - p0) * i / 256.0, False) for i in range(257)]
            contributions.extend(cross_xy(a, b, origin) for a, b in zip(points[:-1], points[1:]))
        following = parts[(index + 1) % len(parts)]
        if not part["closed"] and not following["closed"]:
            contributions.append(cross_xy(part["end"], following["start"], origin))
    return math.fsum(contributions)


def contours_xy_area(contours):
    # Do not assume winding from GetBoundarySegments. Determine containment
    # parity with an interior point away from the boundary, including islands.
    values = [abs(signed_parts_area([curve_part(c) for c in curves])) for curves in contours]
    polygons = []
    for curves in contours:
        points = []
        for curve in curves:
            if isinstance(curve, DB.Line):
                points.append(curve.GetEndPoint(0))
            else:
                p0 = curve.GetEndParameter(0) if curve.IsBound else 0.0
                p1 = curve.GetEndParameter(1) if curve.IsBound else curve.Period
                points.extend(curve.Evaluate(p0 + (p1 - p0) * i / 64.0, False) for i in range(64))
        polygons.append(points)
    contributions = []
    for index, points in enumerate(polygons):
        point = points[0]
        depth = sum(1 for other, polygon in enumerate(polygons)
                    if other != index and values[other] > values[index] and point_in_polygon(point, polygon))
        contributions.append(values[index] * (-1 if depth % 2 else 1))
    return math.fsum(contributions)


def point_in_polygon(point, polygon):
    inside = False
    for index, a in enumerate(polygon):
        b = polygon[(index + 1) % len(polygon)]
        if (a.Y > point.Y) != (b.Y > point.Y):
            x = a.X + (point.Y - a.Y) * (b.X - a.X) / (b.Y - a.Y)
            if point.X < x:
                inside = not inside
    return inside


def record_stage(stages, label, parts):
    try:
        stages.append((label, abs(signed_parts_area(parts)) * SQ_METERS_PER_SQ_FOOT))
    except Exception as error:
        stages.append((label, None))


def loops_signature(loops):
    signatures = []
    for loop in loops:
        segments = []
        for curve in loop:
            points = [curve.Evaluate(t, True) for t in (0.0, 0.5, 1.0)] if curve.IsBound else [
                curve.Evaluate(t, False) for t in (0.0, curve.Period * 0.25, curve.Period * 0.5)]
            segments.append((curve.GetType().Name,) + tuple(round(v, 10) for point in points for v in (point.X, point.Y, point.Z)))
        signatures.append(tuple(segments))
    return tuple(signatures)


def local_joint_variants(contours, minimum_length):
    joints = []
    for contour_index, curves in enumerate(contours):
        parts = merge_parts([curve_part(curve) for curve in curves])
        if any(part["closed"] for part in parts):
            continue
        for index, part in enumerate(parts):
            previous = parts[index - 1]
            gap = previous["end"].DistanceTo(part["start"])
            if gap <= POINT_TOLERANCE or gap > MAX_JOIN_DISTANCE:
                continue
            policies = ["bridge"] if gap >= minimum_length else []
            if gap <= minimum_length * 2.0 and previous["line"] and part["line"]:
                policies.extend(("start", "end", "midpoint"))
            if policies:
                joints.append((gap, contour_index, index, policies))
    joints.sort(key=lambda item: item[0], reverse=True)
    joints = joints[:16]
    count = 0
    for gap, contour, joint, policies in joints:
        for policy in policies:
            yield {contour: {joint: policy}}
            count += 1
            if count >= MAX_LOCAL_VARIANTS // 2:
                break
        if count >= MAX_LOCAL_VARIANTS // 2:
            break
    for first, second in itertools.combinations(joints[:8], 2):
        for policy_a, policy_b in itertools.product(first[3], second[3]):
            overrides = {}
            overrides.setdefault(first[1], {})[first[2]] = policy_a
            overrides.setdefault(second[1], {})[second[2]] = policy_b
            yield overrides
            count += 1
            if count >= MAX_LOCAL_VARIANTS:
                return


def arc_variant(loops, minimum_length, kind, value):
    result = List[DB.CurveLoop]()
    changed = False
    total = 0
    for loop in loops:
        curves = []
        for curve in loop:
            if not isinstance(curve, DB.Arc):
                curves.append(curve)
                continue
            changed = True
            p0 = curve.GetEndParameter(0) if curve.IsBound else 0.0
            p1 = curve.GetEndParameter(1) if curve.IsBound else 2.0 * math.pi
            sweep = p1 - p0
            if kind == "exact":
                count = int(value)
            else:
                deviation = value / 304.8
                angle = 2.0 * math.acos(max(-1.0, min(1.0, 1.0 - deviation / curve.Radius)))
                if angle <= 0:
                    raise ValueError(u"Слишком малый шаг аппроксимации дуги.")
                count = max(2, int(math.ceil(sweep / min(angle, math.pi / 2.0))))
            if count > 2048:
                raise ValueError(u"Превышен предел числа сегментов дуги.")
            if curve.Radius * sweep / count < minimum_length:
                raise ValueError(u"Разделение дуги создаёт слишком короткие сегменты.")
            for index in range(count):
                start, end = p0 + sweep * index / count, p0 + sweep * (index + 1) / count
                if kind == "exact":
                    segment = curve.Clone()
                    segment.MakeBound(start, end)
                else:
                    a, b = curve.Evaluate(start, False), curve.Evaluate(end, False)
                    if a.DistanceTo(b) < minimum_length:
                        raise ValueError(u"Хорда дуги короче минимальной длины Revit.")
                    segment = DB.Line.CreateBound(a, b)
                curves.append(segment)
        total += len(curves)
        if total > 10000:
            raise ValueError(u"Превышен предел числа сегментов контура.")
        result.Add(make_curve_loop(curves))
    return result if changed else None


def element_id_value(element_id):
    try:
        return int(element_id.Value)
    except Exception:
        try:
            return int(element_id.IntegerValue)
        except Exception:
            return None


def checked_area(value):
    if math.isnan(value) or math.isinf(value) or value <= 0:
        raise ValueError(u"Revit не рассчитал положительную конечную площадь.")
    return value


def rounded_area(value):
    value = checked_area(value) * SQ_METERS_PER_SQ_FOOT
    # Decimal(str()) gives identical half-up behaviour in CPython and IronPython.
    return Decimal(str(value)).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)


def areas_match(source_area, region_area):
    return rounded_area(source_area) == rounded_area(region_area)


def get_region_geometry_area(region):
    solid = None
    try:
        boundaries = region.GetBoundaries()
        if boundaries is None or boundaries.Count == 0:
            raise ValueError(u"У созданной штриховки нет расчётных границ.")
        loops = List[DB.CurveLoop]()
        for boundary in boundaries:
            curves = list(boundary)
            if len(curves) == 1:
                curve = curves[0]
                start = curve.GetEndParameter(0) if curve.IsBound else 0.0
                end = curve.GetEndParameter(1) if curve.IsBound else curve.Period
                middle = (start + end) / 2.0
                minimum_length = short_curve_tolerance(region.Document)
                if isinstance(curve, DB.Arc) and curve.Radius * (end - start) / 2.0 < minimum_length:
                    if boundaries.Count == 1 and abs(end - start - 2.0 * math.pi) <= POINT_TOLERANCE:
                        return checked_area(math.pi * curve.Radius * curve.Radius)
                    raise ValueError(u"Полукривая для расчёта площади короче минимальной длины Revit {0:.6f} мм.".format(minimum_length * 304.8))
                first, second = curve.Clone(), curve.Clone()
                first.MakeBound(start, middle)
                second.MakeBound(middle, end)
                boundary = DB.CurveLoop()
                boundary.Append(first)
                boundary.Append(second)
            loops.Add(boundary)
        # Translation improves the numerical conditioning at large survey
        # coordinates without changing lengths, angles, areas or the document.
        origin = list(loops[0])[0].Evaluate(0.0, True) if list(loops[0])[0].IsBound else list(loops[0])[0].Evaluate(0.0, False)
        translation = DB.Transform.CreateTranslation(DB.XYZ(-origin.X, -origin.Y, -origin.Z))
        local_loops = List[DB.CurveLoop]()
        for loop in loops:
            local_loops.Add(make_curve_loop([curve.CreateTransformed(translation) for curve in loop]))
        solid = DB.GeometryCreationUtilities.CreateExtrusionGeometry(local_loops, boundaries[0].GetPlane().Normal, 1.0)
        return checked_area(solid.Volume)
    except Exception as error:
        raise ValueError(u"Не удалось рассчитать площадь фактических контуров штриховки: {}".format(error))
    finally:
        if solid is not None:
            try:
                solid.Dispose()
            except Exception:
                pass


def get_region_area(region, diagnostic=None):
    try:
        parameter = region.get_Parameter(DB.BuiltInParameter.HOST_AREA_COMPUTED)
        if parameter is not None and parameter.HasValue and parameter.StorageType == DB.StorageType.Double:
            value = checked_area(parameter.AsDouble())
            if diagnostic is not None:
                diagnostic.update({"parameter_area": value, "area_method": u"Параметр Revit"})
            return value
        candidates = []
        for parameter in region.Parameters:
            parameter_id = element_id_value(parameter.Id)
            if (parameter_id is not None and parameter_id < 0 and parameter.IsReadOnly and parameter.HasValue and
                    parameter.StorageType == DB.StorageType.Double and
                    parameter.Definition.GetDataType() == DB.SpecTypeId.Area):
                candidates.append(parameter)
        if len(candidates) == 1:
            value = checked_area(candidates[0].AsDouble())
            if diagnostic is not None:
                diagnostic.update({"parameter_area": value, "area_method": u"Параметр Revit"})
            return value
        value = get_region_geometry_area(region)
        if diagnostic is not None:
            diagnostic.update({"geometry_area": value, "area_method": u"Геометрия (параметр недоступен)"})
        return value
    except Exception:
        raise


def spatial_label(area, spatial_name):
    try:
        return u"{0} {1} (ID {2})".format(spatial_name, area.Name, element_id_value(area.Id))
    except Exception:
        return u"{0} (ID {1})".format(spatial_name, element_id_value(area.Id))


def spatial_elements(doc, view, category):
    result = []
    for element in DB.FilteredElementCollector(doc, view.Id).OfCategory(category).WhereElementIsNotElementType():
        try:
            if element.Area > 0:
                result.append(element)
        except Exception:
            continue
    return result


def existing_regions(doc, view, category):
    schema = get_schema()
    if schema is None:
        return []
    field = schema.GetField(FIELD_NAME)
    result = []
    for region in DB.FilteredElementCollector(doc).OfClass(DB.FilledRegion):
        try:
            if region.OwnerViewId != view.Id:
                continue
            entity = region.GetEntity(schema)
            if not entity.IsValid():
                continue
            source_id = entity.Get[String](field)
            if not source_id:
                continue
            source = doc.GetElement(source_id)
            if source is None or (source.Category is not None and source.Category.Id == DB.ElementId(category)):
                result.append(region.Id)
        except Exception:
            continue
    return result


def create_verified_region(doc, view, region_type, source, loops, schema, field, result,
                           allow_geometry=False):
    subtransaction = DB.SubTransaction(doc)
    try:
        if subtransaction.Start() != DB.TransactionStatus.Started:
            raise RuntimeError(u"Не удалось начать создание штриховки.")
        region = DB.FilledRegion.Create(doc, region_type.Id, view.Id, loops)
        doc.Regenerate()
        result["source_area"] = checked_area(source.Area)
        result["region_area"] = get_region_area(region, result)
        result["difference"] = result["region_area"] - result["source_area"]
        if not areas_match(result["source_area"], result["region_area"]):
            try:
                if result.get("geometry_area") is None:
                    result["geometry_area"] = get_region_geometry_area(region)
            except Exception as error:
                result["geometry_error"] = str(error)
            if result.get("geometry_area") is not None and areas_match(result["source_area"], result["geometry_area"]):
                result["geometry_match"] = True
                if allow_geometry:
                    result["region_area"] = result["geometry_area"]
                    result["difference"] = result["region_area"] - result["source_area"]
                    result["area_method"] = u"Фактическая геометрия; параметр не совпал"
                else:
                    raise ValueError(u"Геометрия совпала, но параметр площади не совпал. Вариант отложен до проверки остальных контуров.")
            else:
                raise ValueError(u"Площади после округления: {0} ≠ {1} м²; расхождение {2:+.9f} м².".format(
                    rounded_area(result["source_area"]), rounded_area(result["region_area"]),
                    result["difference"] * SQ_METERS_PER_SQ_FOOT))
        entity = Entity(schema)
        entity.Set[String](field, source.UniqueId)
        region.SetEntity(entity)
        region_id = region.Id
        if subtransaction.Commit() != DB.TransactionStatus.Committed:
            raise RuntimeError(u"Revit не подтвердил создание штриховки.")
        result["region_id"] = region_id
    except Exception as error:
        try:
            if subtransaction.GetStatus() == DB.TransactionStatus.Started:
                if subtransaction.RollBack() != DB.TransactionStatus.RolledBack:
                    raise RuntimeError(u"Revit не подтвердил отмену некорректной штриховки.")
        except Exception as rollback_error:
            raise HatchTransactionError(u"Не удалось отменить создание штриховки: {}".format(rollback_error))
        if isinstance(error, RegenerationFailedException):
            raise HatchTransactionError(u"Revit не смог пересчитать документ: {}".format(error))
        raise


def create_matching_region(doc, view, region_type, source, candidates, schema, field, result):
    best_result, best_error, last_error = None, None, None
    geometry_candidate, geometry_rank = None, None
    count = 0
    history = result.setdefault("attempt_history", [])
    for index, (loops, diagnostic) in enumerate(candidates):
        count = index + 1
        attempt = {"source_id": result["source_id"], "label": result["label"],
                   "source_area": result["source_area"]}
        attempt.update(diagnostic)
        attempt["tested_variants"] = index + 1
        try:
            create_verified_region(doc, view, region_type, source, loops, schema, field, attempt)
            history.append(attempt_summary(attempt, None))
            result.update(attempt)
            return
        except HatchTransactionError:
            raise
        except Exception as error:
            last_error = error
            history.append(attempt_summary(attempt, error))
            if attempt.get("geometry_match"):
                # Prefer exact geometry and fewer repairs for the reserve route.
                rank = (bool(diagnostic.get("arc_deviation_mm")),
                        bool(diagnostic.get("boundary_repaired")),
                        abs(attempt["geometry_area"] - attempt["source_area"]))
                if geometry_rank is None or rank < geometry_rank:
                    geometry_candidate, geometry_rank = (loops, diagnostic), rank
            if attempt.get("difference") is not None and (best_result is None or abs(attempt["difference"]) < abs(best_result["difference"])):
                attempt["candidate_geometry"] = loops_geometry_data(loops)
                best_result, best_error = attempt, error
    if geometry_candidate is not None:
        loops, diagnostic = geometry_candidate
        attempt = {"source_id": result["source_id"], "label": result["label"],
                   "source_area": result["source_area"], "tested_variants": count + 1}
        attempt.update(diagnostic)
        count += 1
        try:
            create_verified_region(doc, view, region_type, source, loops, schema, field,
                                   attempt, allow_geometry=True)
            if attempt.get("area_method") == u"Фактическая геометрия; параметр не совпал":
                attempt["candidate_geometry"] = loops_geometry_data(loops)
            history.append(attempt_summary(attempt, None))
            result.update(attempt)
            return
        except HatchTransactionError:
            raise
        except Exception as error:
            last_error = error
            history.append(attempt_summary(attempt, error))
            if attempt.get("difference") is not None and (best_result is None or
                    abs(attempt["difference"]) < abs(best_result["difference"])):
                best_result, best_error = attempt, error
    result["tested_variants"] = count
    if best_result is not None and best_error is not None:
        result.update(best_result)
        result["tested_variants"] = count
        raise best_error
    if last_error is not None:
        raise last_error
    errors = result.get("preparation_errors", [])
    raise ValueError(u"Нет подготовленных вариантов контура. {}".format(errors[-1] if errors else u""))


def attempt_summary(attempt, error):
    return {"number": attempt["tested_variants"], "mode": attempt.get("mode", u"—"),
            "strategy": attempt.get("strategy"), "local": attempt.get("local_joints", 0),
            "parameter_area": attempt.get("parameter_area"), "geometry_area": attempt.get("geometry_area"),
            "result": (u"Принят только по геометрии" if attempt.get("area_method") == u"Фактическая геометрия; параметр не совпал"
                       else u"Принят") if error is None else (u"Отложен: совпала геометрия" if attempt.get("geometry_match") else u"Отклонён"),
            "error": str(error) if error is not None else u"", "geometry_error": attempt.get("geometry_error")}


def boundary_details(result):
    details = []
    if result.get("short_curve_tolerance_mm") is not None:
        details.append(u"мин. Revit {0:.6f} мм".format(result["short_curve_tolerance_mm"]))
    if result.get("max_join_gap_mm"):
        details.append(u"исходный зазор до {0:.6f} мм".format(result["max_join_gap_mm"]))
    for key, label in (("merged_segments", u"объединено"), ("removed_short_segments", u"упрощено коротких"),
                       ("added_connectors", u"соединительных отрезков"), ("tested_variants", u"проверено вариантов"),
                       ("local_joints", u"локальных стыков")):
        if result.get(key):
            details.append(u"{}: {}".format(label, result[key]))
    if result.get("mode"):
        details.append(u"вариант: {}".format(result["mode"]))
    if result.get("arc_deviation_mm"):
        details.append(u"отклонение хорд ≤ {:.3f} мм".format(result["arc_deviation_mm"]))
    if result.get("old_preserved"):
        details.append(u"прежняя штриховка сохранена")
    return u"; ".join(details) if details else u"исходные кривые"


def print_results(results, spatial_name, deleted_count):
    output = script.get_output()
    output.print_md(u"## Проверка площади штриховок: {}".format(spatial_name.lower()))
    output.print_md(u"Версия **{}**. Удалено прежних штриховок команды: **{}**. Правило принятия: обе площади в м² округляются до **3 знаков** (ROUND_HALF_UP), затем сравниваются. Это не допуск ±0,001 м².".format(
        SCRIPT_VERSION, deleted_count))
    output.print_md(u"Сначала подбирается совпадение встроенного параметра площади. Резервное принятие по геометрии допускается только после отказа всех вариантов по параметру и явно отмечается. Параметр штриховки в таблице показывается отдельно от выбранного контрольного значения.")
    rows = []
    for result in results:
        source_area = result.get("source_area")
        region_area = result.get("region_area")
        difference = result.get("difference")
        region_id = result.get("region_id")
        try:
            source_link = output.linkify(result["source_id"], title=result["label"])
            region_link = output.linkify(region_id) if region_id is not None else u"—"
        except Exception:
            source_link = result["label"]
            region_link = str(element_id_value(region_id)) if region_id is not None else u"—"
        rows.append([
            source_link,
            u"{:.9f}".format(source_area * SQ_METERS_PER_SQ_FOOT) if source_area is not None else u"—",
            u"{:.9f}".format(result["parameter_area"] * SQ_METERS_PER_SQ_FOOT) if result.get("parameter_area") is not None else u"—",
            u"{:.9f}".format(region_area * SQ_METERS_PER_SQ_FOOT) if region_area is not None else u"—",
            u"{:+.9f}".format(difference * SQ_METERS_PER_SQ_FOOT) if difference is not None else u"—",
            region_link,
            boundary_details(result),
            result.get("error") or (u"Принято только по геометрии; параметр не совпал" if
                result.get("area_method") == u"Фактическая геометрия; параметр не совпал" else
                u"Совпадает; {}".format(result.get("area_method", u""))),
        ])
    if rows:
        output.print_table(table_data=rows, columns=[u"Источник", u"Площадь Revit, м²", u"Параметр штриховки, м²", u"Контрольная площадь, м²",
                                                    u"Разница, м²", u"Штриховка", u"Обработка контура", u"Результат"])
    print_diagnostics(output, results)


def print_diagnostics(output, results):
    failed = [result for result in results if result.get("error") or
              result.get("area_method") == u"Фактическая геометрия; параметр не совпал"]
    if not failed:
        return
    output.print_md(u"## Диагностика проблемных контуров")
    output.print_md(u"Этапы: интеграл в XY с локальным началом координат. Разрывы виртуально замкнуты отрезками. Для линий и дуг расчёт аналитический; для остальных кривых — приближённый. Это диагностика, окончательное принятие проверяется на созданной FilledRegion.")
    for result in failed:
        output.print_md(u"### {}".format(result["label"]))
        value = result.get("input_xy_area_m2")
        if value is not None:
            source_value = result["source_area"] * SQ_METERS_PER_SQ_FOOT
            output.print_md(u"Исходная площадь по границам XY: **{:.9f} м²**, разница относительно источника **{:+.9f} м²**.".format(value, value - source_value))
            if value > 0 and not areas_match(result["source_area"], value / SQ_METERS_PER_SQ_FOOT):
                output.print_md(u"Исходные границы API уже отличаются от площади источника. Подбор стыков и разделение дуг могут не устранить это расхождение. Геометрия не масштабируется под нужное число.")
        errors = result.get("preparation_errors", [])
        if errors:
            output.print_md(u"Ошибки подготовки (до 12): {}".format(u"; ".join(errors[:12])))
        history = result.get("attempt_history", [])
        def area_text(value):
            return u"—" if value is None else u"{:.9f}".format(value * SQ_METERS_PER_SQ_FOOT)
        if history:
            rows = [[item["number"], item["mode"], item["strategy"] or u"—", item["local"],
                     area_text(item["parameter_area"]), area_text(item["geometry_area"]),
                     item["result"], item["error"] + (u"; геометрия: " + item["geometry_error"] if item.get("geometry_error") else u"")]
                    for item in history]
            output.print_table(table_data=rows, columns=[u"№", u"Вариант", u"Короткие", u"Локальные",
                                u"Параметр, м²", u"Геометрия, м²", u"Результат", u"Причина"])
        stage_rows = []
        for contour, stages in result.get("stages", []):
            previous = None
            for label, value in stages:
                stage_rows.append([contour, label, u"—" if value is None else u"{:.9f}".format(value),
                                   u"—" if previous is None or value is None else u"{:+.9f}".format(value - previous)])
                previous = value
        if stage_rows:
            output.print_table(table_data=stage_rows, columns=[u"Контур", u"Этап", u"Площадь XY, м²", u"Изменение, м²"])
        joints = result.get("joints", [])
        if joints:
            def source_text(contour, indices):
                rows = result.get("source_segments", [])
                return u", ".join(u"{} / ID {}".format(index, next((row[3] for row in rows
                    if row[0] == contour and row[1] == index), u"—")) for index in indices)
            output.print_table(table_data=[[
                item["contour"], item["joint"], source_text(item["contour"], item["before"]),
                source_text(item["contour"], item["after"]), u"{:.6f}".format(item["xy_mm"]),
                u"{:.6f}".format(item["z_mm"]), item["policy"], u"{:.6f}".format(item["move_before_mm"]),
                u"{:.6f}".format(item["move_after_mm"])] for item in joints],
                columns=[u"Контур", u"Стык", u"До: сегмент / ID", u"После: сегмент / ID", u"XY, мм", u"Z, мм",
                         u"Способ", u"Сдвиг до, мм", u"Сдвиг после, мм"])
        if result.get("source_segments"):
            output.print_table(table_data=result["source_segments"], columns=[u"Контур", u"Сегмент", u"Кривая", u"ID границы", u"Длина, мм"])
        if result.get("source_geometry"):
            payload = {"format": "WWBIM_AreaHatches_Geometry_v1", "script_version": SCRIPT_VERSION,
                       "source_id": element_id_value(result["source_id"]), "label": result["label"],
                       "source_unique_id": result.get("source_unique_id"),
                       "level_id": result.get("level_id"),
                       "source_area_m2": result["source_area"] * SQ_METERS_PER_SQ_FOOT,
                       "input_xy_area_m2": result.get("input_xy_area_m2"),
                       "boundary_location": result.get("boundary_location"),
                       "units": "coordinates and lengths: feet; arc parameters: radians; directions: unit vectors",
                       "short_curve_tolerance_mm": result.get("short_curve_tolerance_mm"),
                       "source_segments": result["source_geometry"],
                       "candidate_mode": result.get("mode"),
                       "candidate_contours": result.get("candidate_geometry"),
                       "parameter_area_m2": result["parameter_area"] * SQ_METERS_PER_SQ_FOOT if result.get("parameter_area") is not None else None,
                       "geometry_area_m2": result["geometry_area"] * SQ_METERS_PER_SQ_FOOT if result.get("geometry_area") is not None else None}
            encoded = json.dumps(payload, ensure_ascii=True, sort_keys=True, indent=2)
            escaped = encoded.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            output.print_html(u"<details><summary>Точные данные геометрии (JSON, входят в сохранённый HTML)</summary><pre style='max-height:400px;overflow:auto;white-space:pre-wrap;'>{}</pre></details>".format(escaped))


def main():
    doc = revit.doc
    view = revit.active_view
    try:
        supported_views = (DB.ViewType.AreaPlan, DB.ViewType.FloorPlan,
                           DB.ViewType.CeilingPlan, DB.ViewType.EngineeringPlan)
        if doc is None or view is None or view.ViewType not in supported_views or view.IsTemplate:
            view_description = u"нет активного вида"
            if view is not None:
                view_description = u"«{}» ({})".format(view.Name, view.ViewType)
                if view.IsTemplate:
                    view_description += u", шаблон вида"
            forms.alert(u"Откройте план площадей, план этажа, конструктивный план или план потолка.\nТекущий вид: {}.".format(
                view_description), title=u"Штриховка зон и помещений")
            return
        if doc.IsReadOnly:
            forms.alert(u"Документ доступен только для чтения.", title=u"Штриховка зон")
            return
        region_type = find_solid_type(doc)
        if region_type is None:
            forms.alert(u"В проекте нет типа закрашенной области со сплошным узором переднего плана. Создайте его в Revit и повторите команду.",
                        title=u"Штриховка зон")
            return

        areas = spatial_elements(doc, view, DB.BuiltInCategory.OST_Areas)
        rooms = spatial_elements(doc, view, DB.BuiltInCategory.OST_Rooms)
        if areas and rooms:
            choice = forms.CommandSwitchWindow.show(
                [u"Зоны", u"Помещения"],
                message=u"На виде есть и зоны, и помещения. Что обработать?"
            )
            if choice == u"Зоны":
                elements = areas
                spatial_name = u"Зона"
                category = DB.BuiltInCategory.OST_Areas
            elif choice == u"Помещения":
                elements = rooms
                spatial_name = u"Помещение"
                category = DB.BuiltInCategory.OST_Rooms
            else:
                return
        elif areas or (not rooms and view.ViewType == DB.ViewType.AreaPlan):
            elements = areas
            spatial_name = u"Зона"
            category = DB.BuiltInCategory.OST_Areas
        else:
            elements = rooms
            spatial_name = u"Помещение"
            category = DB.BuiltInCategory.OST_Rooms

        boundary_location = None
        if category == DB.BuiltInCategory.OST_Rooms and elements:
            settings = DB.AreaVolumeSettings.GetAreaVolumeSettings(doc)
            boundary_location = settings.GetSpatialElementBoundaryLocation(DB.SpatialElementType.Room)
        boundaries = []
        results = []
        for area in elements:
            result = {"source_id": area.Id, "source_unique_id": area.UniqueId,
                      "level_id": element_id_value(area.LevelId), "label": spatial_label(area, spatial_name)}
            results.append(result)
            try:
                result["source_area"] = checked_area(area.Area)
                boundaries.append((area, area_loop_candidates(area, boundary_location, result), result))
            except Exception as error:
                result["error"] = u"Штриховка не создана: {}".format(error)

        old_ids = existing_regions(doc, view, category)
        deleted_count = 0
        transaction = DB.Transaction(doc, u"Обновить штриховку зон")
        try:
            if transaction.Start() != DB.TransactionStatus.Started:
                raise RuntimeError(u"Не удалось начать обновление штриховок.")
            schema = get_schema(True)
            field = schema.GetField(FIELD_NAME)
            doc.Regenerate()
            old_by_source = {}
            for old_id in old_ids:
                old_region = doc.GetElement(old_id)
                source_uid = old_region.GetEntity(schema).Get[String](field)
                old_by_source.setdefault(source_uid, []).append(old_id)
            created = 0
            for source, candidates, result in boundaries:
                replacement = DB.SubTransaction(doc)
                try:
                    if replacement.Start() != DB.TransactionStatus.Started:
                        raise HatchTransactionError(u"Не удалось начать замену штриховки.")
                    result["source_area"] = checked_area(source.Area)
                    create_matching_region(doc, view, region_type, source, candidates, schema, field, result)
                    previous = old_by_source.get(source.UniqueId, [])
                    if previous:
                        ids = List[DB.ElementId]()
                        for old_id in previous:
                            ids.Add(old_id)
                        doc.Delete(ids)
                    if replacement.Commit() != DB.TransactionStatus.Committed:
                        raise HatchTransactionError(u"Revit не подтвердил замену штриховки.")
                    deleted_count += len(previous)
                    created += 1
                except HatchTransactionError:
                    if replacement.GetStatus() == DB.TransactionStatus.Started:
                        replacement.RollBack()
                    raise
                except Exception as error:
                    if replacement.GetStatus() == DB.TransactionStatus.Started:
                        if replacement.RollBack() != DB.TransactionStatus.RolledBack:
                            raise HatchTransactionError(u"Не удалось отменить замену штриховки.")
                    result.pop("region_id", None)
                    result["old_preserved"] = bool(old_by_source.get(source.UniqueId))
                    result["error"] = u"Штриховка не создана: {}".format(error)
                finally:
                    replacement.Dispose()
            if transaction.Commit() != DB.TransactionStatus.Committed:
                raise RuntimeError(u"Revit не подтвердил изменения.")
        except Exception:
            if transaction.GetStatus() == DB.TransactionStatus.Started:
                transaction.RollBack()
            raise
        print_results(results, spatial_name, deleted_count)
        failed = sum(1 for result in results if result.get("error"))
        message = u"Обработаны: {0}. Источников: {1}. Создано штриховок с проверенной площадью: {2}. Удалено прежних: {3}.\nПлощади должны совпасть после округления до 3 знаков в м².\nПодробное сравнение площадей — в отчёте pyRevit.".format(
            spatial_name.lower(), len(elements), created, deleted_count)
        if failed:
            message += u"\nНе удалось создать корректную штриховку для {0} элементов; причины указаны в отчёте.".format(failed)
        if not elements:
            message += u"\nНа виде нет источников с положительной рассчитанной площадью."
        forms.alert(message, title=u"Штриховка зон")
    except Exception as error:
        forms.alert(u"Не удалось завершить обновление штриховок.\n{0}".format(error),
                    title=u"Штриховка зон")


if __name__ == u"__main__":
    main()
