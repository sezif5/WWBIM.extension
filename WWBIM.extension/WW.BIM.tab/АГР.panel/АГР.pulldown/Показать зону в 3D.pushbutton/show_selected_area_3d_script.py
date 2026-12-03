# -*- coding: utf-8 -*-
from __future__ import print_function

from pyrevit import revit, DB
from Autodesk.Revit.DB import BuiltInCategory
from Autodesk.Revit.UI import ExternalEvent, IExternalEventHandler
from System.Collections.Generic import List
from System.Drawing import Point, Size
from System.Windows.Forms import Button, Form, FormStartPosition, Label


__persistentengine__ = True

JOIN_TOLERANCE = 0.05
POINT_TOLERANCE = 1e-8
DEFAULT_HEIGHT = 10.0
PREVIEW_CATEGORY = DB.BuiltInCategory.OST_GenericModel

_preview_form = None
_preview_handler = None
_preview_event = None


def selected_area(doc, uidoc):
    result = []
    for element_id in uidoc.Selection.GetElementIds():
        try:
            element = doc.GetElement(element_id)
            if element is not None and element.Category is not None and \
                    element.Category.Id.IntegerValue == int(BuiltInCategory.OST_Areas):
                result.append(element)
        except Exception:
            continue
    if len(result) != 1:
        return None, len(result)
    return result[0], 1


def order_curves(curves):
    if len(curves) < 2:
        return curves

    def find_cycle(first_index, reverse_first):
        first = curves[first_index]
        if reverse_first:
            first = first.CreateReversed()
        remaining = set(index for index in range(len(curves)) if index != first_index)
        ordered = [first]

        def visit(current_end, available):
            if not available:
                closing_gap = current_end.DistanceTo(ordered[0].GetEndPoint(0))
                if closing_gap <= JOIN_TOLERANCE:
                    return True
                return False

            candidates = []
            for index in available:
                candidate = curves[index]
                gap_start = current_end.DistanceTo(candidate.GetEndPoint(0))
                gap_end = current_end.DistanceTo(candidate.GetEndPoint(1))
                if gap_start <= JOIN_TOLERANCE:
                    candidates.append((gap_start, index, False))
                if gap_end <= JOIN_TOLERANCE:
                    candidates.append((gap_end, index, True))
            candidates.sort(key=lambda item: item[0])

            used_indexes = set()
            for gap, index, reverse in candidates:
                if index in used_indexes:
                    continue
                used_indexes.add(index)
                candidate = curves[index]
                if reverse:
                    candidate = candidate.CreateReversed()
                ordered.append(candidate)
                next_available = set(available)
                next_available.remove(index)
                if visit(candidate.GetEndPoint(1), next_available):
                    return True
                ordered.pop()
            return False

        if visit(first.GetEndPoint(1), remaining):
            return list(ordered)
        return None

    attempts = [(0, False), (0, True)]
    if len(curves) > 2:
        attempts += [(index, False) for index in range(1, len(curves))]
        attempts += [(index, True) for index in range(1, len(curves))]
    for first_index, reverse_first in attempts:
        result = find_cycle(first_index, reverse_first)
        if result is not None:
            return result
    raise ValueError(u"Не удалось упорядочить сегменты замкнутого контура в пределах допуска {0:.3f} футов.".format(
        JOIN_TOLERANCE))


def curve_lines(curve):
    points = curve.Tessellate()
    result = []
    for index in range(len(points) - 1):
        if points[index].DistanceTo(points[index + 1]) > POINT_TOLERANCE:
            result.append(DB.Line.CreateBound(points[index], points[index + 1]))
    return result


def make_loop(curves, tessellate=False):
    source_curves = []
    for curve in curves:
        if tessellate:
            source_curves.extend(curve_lines(curve))
        else:
            source_curves.append(curve)

    loop = DB.CurveLoop()
    previous_end = None
    for curve in source_curves:
        start = curve.GetEndPoint(0)
        if previous_end is not None:
            gap = previous_end.DistanceTo(start)
            if gap > JOIN_TOLERANCE:
                raise ValueError(u"Разрыв контура: {0:.6f} футов.".format(gap))
            if gap > POINT_TOLERANCE:
                loop.Append(DB.Line.CreateBound(previous_end, start))
        loop.Append(curve)
        previous_end = curve.GetEndPoint(1)

    if not source_curves:
        raise ValueError(u"Контур зоны пустой.")
    closing_gap = previous_end.DistanceTo(source_curves[0].GetEndPoint(0))
    if closing_gap > JOIN_TOLERANCE:
        raise ValueError(u"Разрыв контура при замыкании: {0:.6f} футов.".format(closing_gap))
    if closing_gap > POINT_TOLERANCE:
        loop.Append(DB.Line.CreateBound(previous_end, source_curves[0].GetEndPoint(0)))
    if loop.IsOpen():
        raise ValueError(u"Контур зоны не замкнут.")
    return loop


def area_loops(area):
    segments = area.GetBoundarySegments(DB.SpatialElementBoundaryOptions())
    if not segments:
        raise ValueError(u"У зоны нет расчётного контура.")
    result = List[DB.CurveLoop]()
    for contour in segments:
        curves = []
        for segment in contour:
            curve = segment.GetCurve()
            if curve is None or not curve.IsBound:
                raise ValueError(u"Контур зоны содержит незамкнутый сегмент.")
            curves.append(curve)
        if not curves:
            continue
        ordered = order_curves(curves)
        try:
            loop = make_loop(ordered)
        except Exception as native_error:
            try:
                loop = make_loop(ordered, tessellate=True)
            except Exception:
                raise native_error
        result.Add(loop)
    if result.Count == 0:
        raise ValueError(u"У зоны нет замкнутого контура.")
    return result


def level_elevation(doc, area):
    try:
        level = doc.GetElement(area.LevelId)
        if level is not None:
            return level.Elevation, level
    except Exception:
        pass
    try:
        return area.Location.Point.Z, None
    except Exception:
        return 0.0, None


def next_level_elevation(doc, base_elevation):
    levels = []
    for level in DB.FilteredElementCollector(doc).OfClass(DB.Level):
        try:
            if level.Elevation > base_elevation + POINT_TOLERANCE:
                levels.append(level.Elevation)
        except Exception:
            continue
    if levels:
        return min(levels)
    return base_elevation + DEFAULT_HEIGHT


def create_preview_shape(doc, area, view):
    loops = area_loops(area)
    base_elevation, source_level = level_elevation(doc, area)
    top_elevation = next_level_elevation(doc, base_elevation)
    height = top_elevation - base_elevation
    if height <= POINT_TOLERANCE:
        raise ValueError(u"Не удалось определить высоту до следующего уровня.")

    shape = DB.GeometryCreationUtilities.CreateExtrusionGeometry(
        loops, DB.XYZ.BasisZ, height)
    category = DB.Category.GetCategory(doc, PREVIEW_CATEGORY)
    if category is None:
        raise ValueError(u"Категория обобщённых моделей недоступна.")
    direct_shape = DB.DirectShape.CreateElement(doc, category.Id)
    direct_shape.ApplicationId = u"WWBIM.AreaPreview"
    direct_shape.ApplicationDataId = area.UniqueId
    shapes = List[DB.GeometryObject]()
    shapes.Add(shape)
    direct_shape.SetShape(shapes)
    graphic_settings = DB.OverrideGraphicSettings()
    graphic_settings.SetSurfaceTransparency(50)
    graphic_settings.SetProjectionLineColor(DB.Color(255, 0, 255))
    graphic_settings.SetCutLineColor(DB.Color(255, 0, 255))
    view.SetElementOverrides(direct_shape.Id, graphic_settings)
    return direct_shape.Id, base_elevation, top_elevation, source_level


class PreviewActionHandler(IExternalEventHandler):
    def __init__(self, form, doc, element_id):
        self.form = form
        self.doc = doc
        self.element_id = element_id
        self.action = None

    def request_close(self):
        self.action = u"close"

    def Execute(self, uiapp):
        if self.action != u"close":
            return
        self.action = None
        try:
            transaction = DB.Transaction(self.doc, u"Удалить временный объём зоны")
            transaction.Start()
            if self.doc.GetElement(self.element_id) is not None:
                self.doc.Delete(self.element_id)
            transaction.Commit()
        except Exception as error:
            try:
                from System.Windows.Forms import MessageBox, MessageBoxButtons, MessageBoxIcon
                MessageBox.Show(u"Не удалось удалить временный объём:\n{0}".format(error),
                                u"Предпросмотр зоны", MessageBoxButtons.OK, MessageBoxIcon.Error)
            except Exception:
                pass
        try:
            self.form._closing_from_handler = True
            self.form.Close()
        except Exception:
            pass

    def GetName(self):
        return "WWBIMAreaPreviewHandler"


class PreviewForm(Form):
    def __init__(self, handler, area, base_elevation, top_elevation):
        Form.__init__(self)
        self.handler = handler
        self._closing_from_handler = False
        self.Text = u"Предпросмотр зоны"
        self.Size = Size(370, 145)
        self.StartPosition = FormStartPosition.CenterScreen
        self.TopMost = False

        label = Label()
        label.AutoSize = True
        label.Location = Point(15, 15)
        label.Text = u"Зона ID {0}\nОтметка: {1:.3f}\nВерх: {2:.3f}\n\nОсмотрите объём на 3D-виде.".format(
            area.Id.IntegerValue, base_elevation, top_elevation)
        self.Controls.Add(label)

        button = Button()
        button.Text = u"Закрыть и удалить"
        button.Size = Size(145, 28)
        button.Location = Point(205, 67)
        button.Click += self.close_click
        self.Controls.Add(button)

    def close_click(self, sender, args):
        self.handler.request_close()
        raise_close_event()

    def OnFormClosing(self, args):
        if not self._closing_from_handler:
            try:
                args.Cancel = True
            except Exception:
                pass
            self.handler.request_close()
            raise_close_event()
            return
        Form.OnFormClosing(self, args)

    def OnFormClosed(self, args):
        global _preview_form, _preview_handler, _preview_event
        _preview_form = None
        _preview_handler = None
        _preview_event = None
        Form.OnFormClosed(self, args)


def raise_close_event():
    try:
        if _preview_event is not None:
            _preview_event.Raise()
    except Exception:
        pass


_raise_close_event = raise_close_event


def main():
    global _preview_form, _preview_handler, _preview_event
    doc = revit.doc
    uidoc = revit.uidoc
    view = revit.active_view
    element_id = None
    cleanup_transaction = None
    try:
        if view is None or view.ViewType != DB.ViewType.ThreeD:
            from pyrevit import forms
            forms.alert(u"Сначала откройте 3D-вид и повторите команду.", title=u"Показать зону в 3D")
            return
        if _preview_form is not None and not _preview_form.IsDisposed:
            from pyrevit import forms
            forms.alert(u"Предпросмотр уже открыт. Закройте его перед новым запуском.",
                        title=u"Показать зону в 3D")
            return

        area, count = selected_area(doc, uidoc)
        if area is None:
            from pyrevit import forms
            forms.alert(u"Выделите ровно одну зону перед переходом на 3D-вид.",
                        title=u"Показать зону в 3D")
            return

        transaction = DB.Transaction(doc, u"Создать временный объём зоны")
        transaction.Start()
        try:
            element_id, base_elevation, top_elevation, source_level = create_preview_shape(doc, area, view)
            transaction.Commit()
        except Exception:
            if transaction.GetStatus() == DB.TransactionStatus.Started:
                transaction.RollBack()
            raise

        _preview_handler = PreviewActionHandler(None, doc, element_id)
        _preview_event = ExternalEvent.Create(_preview_handler)
        _preview_form = PreviewForm(_preview_handler, area, base_elevation, top_elevation)
        _preview_handler.form = _preview_form
        _preview_form.Show()
    except Exception as error:
        if element_id is not None:
            try:
                cleanup_transaction = DB.Transaction(doc, u"Удалить временный объём зоны")
                cleanup_transaction.Start()
                if doc.GetElement(element_id) is not None:
                    doc.Delete(element_id)
                cleanup_transaction.Commit()
            except Exception:
                try:
                    if cleanup_transaction is not None and \
                            cleanup_transaction.GetStatus() == DB.TransactionStatus.Started:
                        cleanup_transaction.RollBack()
                except Exception:
                    pass
        try:
            from pyrevit import forms
            forms.alert(u"Не удалось показать объём зоны:\n{0}".format(error),
                        title=u"Показать зону в 3D")
        except Exception:
            pass


if __name__ == u"__main__":
    main()
