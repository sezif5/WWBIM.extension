# -*- coding: utf-8 -*-
from __future__ import print_function

from pyrevit import revit, DB, forms
from Autodesk.Revit.DB import BuiltInCategory, Plane, SketchPlane


def selected_detail_lines(doc, uidoc):
    result = []
    for element_id in uidoc.Selection.GetElementIds():
        try:
            element = doc.GetElement(element_id)
            if element is None or element.Category is None:
                continue
            if element.Category.Id.IntegerValue != int(BuiltInCategory.OST_Lines):
                continue
            if not element.ViewSpecific:
                continue
            location = element.Location
            if location is None or location.Curve is None:
                continue
            result.append(element)
        except Exception:
            continue
    return result


def target_elevation(view, fallback):
    try:
        if view.GenLevel is not None:
            return view.GenLevel.Elevation
    except Exception:
        pass
    return fallback


def move_curve_to_level(curve, elevation):
    try:
        if curve is None or not curve.IsBound:
            return None
        start = curve.GetEndPoint(0)
        return curve.CreateTransformed(
            DB.Transform.CreateTranslation(DB.XYZ(0, 0, elevation - start.Z)))
    except Exception:
        return None


def main():
    doc = revit.doc
    uidoc = revit.uidoc
    view = revit.active_view
    try:
        if view is None or view.ViewType != DB.ViewType.AreaPlan or view.IsTemplate:
            forms.alert(u"Откройте план зонирования и повторите команду.",
                        title=u"Линии детализации в границы зон")
            return

        detail_lines = selected_detail_lines(doc, uidoc)
        if not detail_lines:
            forms.alert(u"Выделите на текущем плане линии детализации и повторите команду.",
                        title=u"Линии детализации в границы зон")
            return

        first_curve = detail_lines[0].Location.Curve
        try:
            source_z = first_curve.GetEndPoint(0).Z
        except Exception:
            source_z = 0.0
        elevation = target_elevation(view, source_z)

        transaction = DB.Transaction(doc, u"Создать границы зон по линиям детализации")
        created = 0
        failed = []
        try:
            transaction.Start()
            sketch_plane = SketchPlane.Create(
                doc,
                Plane.CreateByNormalAndOrigin(DB.XYZ.BasisZ, DB.XYZ(0, 0, elevation)))
            for detail_line in detail_lines:
                try:
                    source_curve = detail_line.Location.Curve
                    curve = move_curve_to_level(source_curve, elevation)
                    if curve is None:
                        failed.append(detail_line.Id.IntegerValue)
                        continue
                    boundary = doc.Create.NewAreaBoundaryLine(sketch_plane, curve, view)
                    if boundary is None:
                        failed.append(detail_line.Id.IntegerValue)
                    else:
                        created += 1
                except Exception:
                    failed.append(detail_line.Id.IntegerValue)

            if created == 0:
                transaction.RollBack()
                forms.alert(u"Не удалось создать ни одной границы зон. Исходные линии не изменены.",
                            title=u"Линии детализации в границы зон")
                return
            transaction.Commit()
        except Exception:
            if transaction.GetStatus() == DB.TransactionStatus.Started:
                transaction.RollBack()
            raise

        message = u"Создано границ зон: {0}.\nИсходные линии детализации не удалялись.".format(created)
        if failed:
            message += u"\nНе удалось преобразовать линий: {0}.".format(len(failed))
        forms.alert(message, title=u"Линии детализации в границы зон")
    except Exception as error:
        forms.alert(u"Ошибка создания границ зон:\n{0}".format(error),
                    title=u"Линии детализации в границы зон")


if __name__ == u"__main__":
    main()
