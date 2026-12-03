# -*- coding: utf-8 -*-
from __future__ import print_function

import math

from pyrevit import revit, DB, forms
from Autodesk.Revit.DB import BuiltInCategory, LocationCurve, Plane, SketchPlane
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType


POINT_TOLERANCE = 0.01
LENGTH_TOLERANCE = 0.01
ANGLE_TOLERANCE = 1e-6


class AreaBoundaryFilter(ISelectionFilter):
    def __init__(self, doc):
        self.doc = doc

    def AllowElement(self, element):
        try:
            return is_supported_line(element)
        except Exception:
            return False

    def AllowReference(self, reference, position):
        return False


def area_boundary_lines(doc, uidoc):
    result = []
    for element_id in uidoc.Selection.GetElementIds():
        try:
            element = doc.GetElement(element_id)
            if element is not None and is_supported_line(element):
                if isinstance(element.Location, LocationCurve) and element.Location.Curve is not None:
                    result.append(element)
        except Exception:
            continue
    return result


def line_category(element):
    try:
        category_id = element.Category.Id.IntegerValue
        if category_id == int(BuiltInCategory.OST_AreaSchemeLines):
            return u"area"
        if category_id == int(BuiltInCategory.OST_RoomSeparationLines):
            return u"room"
        if category_id == int(BuiltInCategory.OST_Lines) and element.ViewSpecific:
            return u"detail"
    except Exception:
        pass
    return None


def is_supported_line(element):
    return line_category(element) is not None


def curve_data(element):
    try:
        curve = element.Location.Curve
        if curve is None or not curve.IsBound:
            return None
        start = curve.GetEndPoint(0)
        end = curve.GetEndPoint(1)
        return curve, start, end, curve.Length
    except Exception:
        return None


def point_distance_xy(first, second):
    return math.sqrt((first.X - second.X) ** 2 + (first.Y - second.Y) ** 2)


def points_equal(first, second):
    return point_distance_xy(first, second) <= POINT_TOLERANCE and abs(first.Z - second.Z) <= POINT_TOLERANCE


def make_rigid_transform(from_start, from_end, to_start, to_end, require_length=True):
    from_dx = from_end.X - from_start.X
    from_dy = from_end.Y - from_start.Y
    to_dx = to_end.X - to_start.X
    to_dy = to_end.Y - to_start.Y
    from_length = math.sqrt(from_dx ** 2 + from_dy ** 2)
    to_length = math.sqrt(to_dx ** 2 + to_dy ** 2)
    if from_length <= POINT_TOLERANCE or (require_length and abs(from_length - to_length) > LENGTH_TOLERANCE):
        return None

    from_angle = math.atan2(from_dy, from_dx)
    to_angle = math.atan2(to_dy, to_dx)
    angle = to_angle - from_angle
    cos_angle = math.cos(angle)
    sin_angle = math.sin(angle)
    transform = DB.Transform.Identity
    transform.BasisX = DB.XYZ(cos_angle, sin_angle, 0)
    transform.BasisY = DB.XYZ(-sin_angle, cos_angle, 0)
    rotated_start = DB.XYZ(
        cos_angle * from_start.X - sin_angle * from_start.Y,
        sin_angle * from_start.X + cos_angle * from_start.Y,
        from_start.Z)
    transform.Origin = DB.XYZ(
        to_start.X - rotated_start.X,
        to_start.Y - rotated_start.Y,
        to_start.Z - rotated_start.Z)
    return transform


def transformed_curve(curve, transform):
    try:
        return curve.CreateTransformed(transform)
    except Exception:
        return None


def curves_match(first, second):
    first_data = curve_data(first)
    second_data = curve_data(second)
    if first_data is None or second_data is None:
        return False
    return abs(first_data[3] - second_data[3]) <= LENGTH_TOLERANCE and (
        (points_equal(first_data[1], second_data[1]) and points_equal(first_data[2], second_data[2])) or
        (points_equal(first_data[1], second_data[2]) and points_equal(first_data[2], second_data[1]))
    )


def find_anchor(element_list):
    return max(element_list, key=lambda item: curve_data(item)[3])


def transform_signature(transform):
    return (
        round(transform.BasisX.X, 6), round(transform.BasisX.Y, 6),
        round(transform.Origin.X, 4), round(transform.Origin.Y, 4))


def matching_line_count(source_lines, target_lines, transform):
    matched_source = set()
    count = 0
    for target_line in target_lines:
        target_curve = curve_data(target_line)[0]
        transformed = transformed_curve(target_curve, transform)
        if transformed is None:
            continue
        target_category = line_category(target_line)
        for index, source_line in enumerate(source_lines):
            if index in matched_source or line_category(source_line) != target_category:
                continue
            if curves_match(source_line, _CurveProxy(transformed)):
                matched_source.add(index)
                count += 1
                break
    return count


def find_pattern_transform(source_lines, target_lines):
    candidates = {}
    for source_line in source_lines:
        source_data = curve_data(source_line)
        if source_data is None:
            continue
        for target_line in target_lines:
            if line_category(source_line) != line_category(target_line):
                continue
            target_data = curve_data(target_line)
            if target_data is None:
                continue
            for reverse in (False, True):
                target_start = target_data[1]
                target_end = target_data[2]
                if reverse:
                    target_start, target_end = target_end, target_start
                transform = make_rigid_transform(
                    target_start, target_end,
                    source_data[1], source_data[2])
                if transform is None:
                    continue
                candidates[transform_signature(transform)] = transform

    scored = []
    for transform in candidates.values():
        scored.append((matching_line_count(source_lines, target_lines, transform), transform))
    if not scored:
        raise ValueError(u"Не найдено линий-кандидатов для совмещения узоров.")
    best_count = max(item[0] for item in scored)
    if best_count == 0:
        raise ValueError(u"В исходном и новом узорах нет совпадающих ориентировочных линий.")
    best = [item[1] for item in scored if item[0] == best_count]
    if len(best) > 1:
        raise ValueError(u"Не удалось однозначно определить ориентир: найдено вариантов совмещения {0}. Оставьте в узоре минимум две неизменяемые линии.".format(len(best)))
    return best[0], best_count


def find_occurrences(source_lines, all_lines, protected_ids):
    source_anchor = find_anchor(source_lines)
    source_anchor_data = curve_data(source_anchor)
    occurrences = {}

    for candidate in all_lines:
        if line_category(candidate) != line_category(source_anchor):
            continue
        candidate_data = curve_data(candidate)
        if candidate_data is None:
            continue
        for reverse in (False, True):
            target_start = candidate_data[1]
            target_end = candidate_data[2]
            if reverse:
                target_start, target_end = target_end, target_start
            transform = make_rigid_transform(
                source_anchor_data[1], source_anchor_data[2], target_start, target_end)
            if transform is None:
                continue

            matched = []
            used = set()
            valid = True
            for source_line in source_lines:
                source_curve = curve_data(source_line)[0]
                source_category = line_category(source_line)
                transformed = transformed_curve(source_curve, transform)
                if transformed is None:
                    valid = False
                    break
                match = None
                for target_line in all_lines:
                    target_id = target_line.Id.IntegerValue
                    if target_id in used or line_category(target_line) != source_category:
                        continue
                    if curves_match(target_line, _CurveProxy(transformed)):
                        match = target_line
                        break
                if match is None:
                    valid = False
                    break
                matched.append(match)
                used.add(match.Id.IntegerValue)
            if not valid:
                continue
            matched_ids = frozenset(item.Id.IntegerValue for item in matched)
            if matched_ids & protected_ids:
                continue
            occurrences[matched_ids] = (matched, transform)
    result = []
    claimed_ids = set()
    for matched_ids, occurrence in sorted(occurrences.items(), key=lambda item: sorted(item[0])):
        if matched_ids & claimed_ids:
            continue
        result.append(occurrence)
        claimed_ids.update(matched_ids)
    return result


class _CurveProxy(object):
    def __init__(self, curve):
        self.Location = _LocationProxy(curve)


class _LocationProxy(object):
    def __init__(self, curve):
        self.Curve = curve


def create_replacement_curves(target_lines, target_to_source, occurrence_transform):
    result = []
    for target_line in target_lines:
        curve = curve_data(target_line)[0]
        curve = transformed_curve(curve, target_to_source)
        curve = transformed_curve(curve, occurrence_transform)
        if curve is None:
            raise ValueError(u"Не удалось преобразовать кривую нового узора.")
        result.append((curve, line_category(target_line)))
    return result


def main():
    doc = revit.doc
    uidoc = revit.uidoc
    view = revit.active_view
    try:
        supported_views = (DB.ViewType.AreaPlan, DB.ViewType.FloorPlan,
                           DB.ViewType.CeilingPlan, DB.ViewType.EngineeringPlan)
        if view is None or view.ViewType not in supported_views or view.IsTemplate:
            forms.alert(u"Откройте план этажа, потолка или зонирования и повторите команду.",
                        title=u"Замена узора границ зон")
            return

        source_lines = area_boundary_lines(doc, uidoc)
        if not source_lines:
            forms.alert(u"Сначала выделите исходный набор границ зон, разделителей помещений и/или линий детализации.",
                        title=u"Замена узора границ зон")
            return

        try:
            references = uidoc.Selection.PickObjects(
                ObjectType.Element,
                AreaBoundaryFilter(doc),
                u"Выделите новый набор границ зон, разделителей помещений и/или линий детализации и нажмите Готово")
        except Exception:
            return
        target_lines = [doc.GetElement(reference.ElementId) for reference in references]
        target_lines = [item for item in target_lines if item is not None]
        if not target_lines:
            forms.alert(u"Новый набор линий не выбран.", title=u"Замена узора границ зон")
            return

        target_categories = set(line_category(item) for item in target_lines)
        if u"area" in target_categories and view.ViewType != DB.ViewType.AreaPlan:
            forms.alert(u"Создание границ зон возможно только на плане зонирования.",
                        title=u"Замена узора границ зон")
            return

        all_lines = []
        for category in (BuiltInCategory.OST_AreaSchemeLines,
                         BuiltInCategory.OST_RoomSeparationLines, BuiltInCategory.OST_Lines):
            for element in DB.FilteredElementCollector(doc, view.Id).OfCategory(category).WhereElementIsNotElementType():
                try:
                    if is_supported_line(element) and isinstance(element.Location, LocationCurve) and element.Location.Curve is not None:
                        all_lines.append(element)
                except Exception:
                    continue

        protected_ids = set(item.Id.IntegerValue for item in source_lines)
        protected_ids.update(item.Id.IntegerValue for item in target_lines)
        occurrences = find_occurrences(source_lines, all_lines, protected_ids)
        if not occurrences:
            forms.alert(u"Повторений исходного узора на активном плане не найдено.",
                        title=u"Замена узора границ зон")
            return

        target_to_source, orientation_count = find_pattern_transform(source_lines, target_lines)
        replacement_sets = []
        delete_ids = set()
        for matched, occurrence_transform in occurrences:
            replacement_sets.append(create_replacement_curves(
                target_lines, target_to_source, occurrence_transform))
            for element in matched:
                delete_ids.add(element.Id)

        transaction = DB.Transaction(doc, u"Заменить повторяющийся узор границ зон")
        created = 0
        try:
            transaction.Start()
            for element_id in delete_ids:
                doc.Delete(element_id)
            sketch_plane = None
            if u"area" in target_categories or u"room" in target_categories:
                sketch_plane = SketchPlane.Create(
                    doc, Plane.CreateByNormalAndOrigin(DB.XYZ.BasisZ, DB.XYZ(0, 0, view.GenLevel.Elevation)))
            for curves in replacement_sets:
                for curve, category_name in curves:
                    if category_name == u"area":
                        created_element = doc.Create.NewAreaBoundaryLine(sketch_plane, curve, view)
                    elif category_name == u"room":
                        curve_array = DB.CurveArray()
                        curve_array.Append(curve)
                        room_lines = doc.Create.NewRoomBoundaryLines(sketch_plane, curve_array, view)
                        created_element = room_lines.get_Item(0) if room_lines.Size else None
                    else:
                        created_element = doc.Create.NewDetailCurve(view, curve)
                    if created_element is None:
                        raise ValueError(u"Revit не создал линию нового узора.")
                    created += 1
            if transaction.Commit() != DB.TransactionStatus.Committed:
                raise RuntimeError(u"Revit не подтвердил замену узоров.")
        except Exception:
            if transaction.GetStatus() == DB.TransactionStatus.Started:
                transaction.RollBack()
            raise

        forms.alert(u"Заменено повторений: {0}.\nУдалено линий: {1}.\nСоздано линий: {2}.".format(
            len(occurrences), len(delete_ids), created), title=u"Замена узора границ зон")
    except Exception as error:
        forms.alert(u"Ошибка замены узора границ зон:\n{0}".format(error),
                    title=u"Замена узора границ зон")


if __name__ == u"__main__":
    main()
