# -*- coding: utf-8 -*-
from __future__ import print_function

__title__ = u"Размеры\nна осях"
__doc__ = u"""Проставляет цепочки размеров на осях вида:
- Расстояния между каждой соседней парой осей
- Один общий размер между крайними осями"""

import clr
clr.AddReference("RevitAPI")
clr.AddReference("RevitAPIUI")

from Autodesk.Revit.DB import (
    FilteredElementCollector, Grid, Line, XYZ, ReferenceArray, Reference,
    ViewPlan, ViewSection, Dimension
)
from Autodesk.Revit.UI import TaskDialog
from pyrevit import revit, forms


def get_grid_direction(grid):
    u"""Определяет направление оси (вертикальная или горизонтальная)"""
    curve = grid.Curve
    start = curve.GetEndPoint(0)
    end = curve.GetEndPoint(1)

    dx = abs(end.X - start.X)
    dy = abs(end.Y - start.Y)

    if dx > dy * 10:
        return u"horizontal"
    if dy > dx * 10:
        return u"vertical"
    return None


def get_grid_position(grid):
    u"""Получает координату оси для сортировки"""
    curve = grid.Curve
    start = curve.GetEndPoint(0)
    end = curve.GetEndPoint(1)
    mid = (start + end) * 0.5
    direction = get_grid_direction(grid)

    if direction == u"horizontal":
        return mid.Y
    else:
        return mid.X


def get_common_coordinate(grids, direction):
    u"""Находит диапазон, общий для всех осей вдоль их направления."""
    starts = []
    ends = []
    for grid in grids:
        curve = grid.Curve
        start = curve.GetEndPoint(0)
        end = curve.GetEndPoint(1)
        if direction == u"horizontal":
            coords = (start.X, end.X)
        else:
            coords = (start.Y, end.Y)
        starts.append(min(coords))
        ends.append(max(coords))
    return max(starts), min(ends)


def dimension_coordinate(view, grids, direction, offset):
    low, high = get_common_coordinate(grids, direction)
    if high <= low:
        return None
    try:
        if view.CropBoxActive:
            box = view.CropBox
            corners = [box.Transform.OfPoint(XYZ(x, y, box.Min.Z))
                       for x in (box.Min.X, box.Max.X)
                       for y in (box.Min.Y, box.Max.Y)]
            index = 0 if direction == u"horizontal" else 1
            crop_min = min((point.X, point.Y)[index] for point in corners)
            crop_max = max((point.X, point.Y)[index] for point in corners)
            low = max(low, crop_min + 0.1)
            high = min(high, crop_max - 0.1)
    except Exception:
        pass
    if high <= low:
        return None
    return low + min(offset, (high - low) * 0.5)


def get_dimension_elevation(view, grids):
    try:
        if view.GenLevel is not None:
            return view.GenLevel.Elevation
    except Exception:
        pass
    return grids[0].Curve.GetEndPoint(0).Z


def existing_grid_dimensions(doc, view):
    measured_pairs = set()
    total_pairs = set()
    for dimension in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            ids = [ref.ElementId.IntegerValue for ref in dimension.References]
            if len(ids) < 2:
                continue
            for first, second in zip(ids, ids[1:]):
                measured_pairs.add(frozenset((first, second)))
            if len(ids) == 2:
                total_pairs.add(frozenset(ids))
        except Exception:
            continue
    return measured_pairs, total_pairs


def reference_array(grids):
    references = ReferenceArray()
    for grid in grids:
        references.Append(Reference(grid))
    return references


def dimension_line(grids, direction, coordinate, elevation):
    first_pos = get_grid_position(grids[0])
    last_pos = get_grid_position(grids[-1])
    if direction == u"vertical":
        return Line.CreateBound(XYZ(first_pos, coordinate, elevation),
                                XYZ(last_pos, coordinate, elevation))
    return Line.CreateBound(XYZ(coordinate, first_pos, elevation),
                            XYZ(coordinate, last_pos, elevation))


def create_dimension_line(doc, view, references, line):
    u"""Создает размерную линию"""
    try:
        dimension = doc.Create.NewDimension(view, line, references)
        return dimension
    except Exception as e:
        print(u"Ошибка создания размера: {}".format(e))
        return None


def place_dimensions_on_grids(doc, view, direction, measured_pairs, total_pairs,
                              offset1=5, offset2=10):
    u"""Размещает размеры на осях заданного направления"""
    # Собираем все оси на виде
    grids = FilteredElementCollector(doc, view.Id)\
        .OfClass(Grid)\
        .ToElements()

    if not grids:
        return 0

    # Фильтруем оси по направлению
    filtered_grids = [g for g in grids if isinstance(g.Curve, Line) and
                      get_grid_direction(g) == direction]

    if len(filtered_grids) < 2:
        return 0

    # Сортируем оси по позиции
    sorted_grids = sorted(filtered_grids, key=lambda g: get_grid_position(g))
    sorted_grids = [grid for index, grid in enumerate(sorted_grids)
                    if index == 0 or abs(get_grid_position(grid) - get_grid_position(sorted_grids[index - 1])) > 1e-6]
    if len(sorted_grids) < 2:
        return 0
    elevation = get_dimension_elevation(view, sorted_grids)
    chain_coord = dimension_coordinate(view, sorted_grids, direction, offset1)
    total_coord = dimension_coordinate(view, sorted_grids, direction, offset2)
    if chain_coord is None:
        return 0
    if total_coord is not None and abs(total_coord - chain_coord) < 0.5:
        low, high = get_common_coordinate(sorted_grids, direction)
        if high - low >= 1.0:
            total_coord = high - 0.25
        else:
            total_coord = None

    dimensions_created = 0

    run = []
    for first, second in zip(sorted_grids, sorted_grids[1:]):
        pair = frozenset((first.Id.IntegerValue, second.Id.IntegerValue))
        if pair in measured_pairs:
            if len(run) >= 2:
                line = dimension_line(run, direction, chain_coord, elevation)
                if create_dimension_line(doc, view, reference_array(run), line):
                    dimensions_created += 1
                    for a, b in zip(run, run[1:]):
                        measured_pairs.add(frozenset((a.Id.IntegerValue, b.Id.IntegerValue)))
            run = []
        else:
            if not run:
                run = [first]
            run.append(second)
    if len(run) >= 2:
        line = dimension_line(run, direction, chain_coord, elevation)
        if create_dimension_line(doc, view, reference_array(run), line):
            dimensions_created += 1
            for a, b in zip(run, run[1:]):
                measured_pairs.add(frozenset((a.Id.IntegerValue, b.Id.IntegerValue)))

    if len(sorted_grids) > 2 and total_coord is not None:
        extremes = (sorted_grids[0], sorted_grids[-1])
        total_pair = frozenset((extremes[0].Id.IntegerValue,
                               extremes[1].Id.IntegerValue))
        if total_pair not in total_pairs:
            line = dimension_line(extremes, direction, total_coord, elevation)
            if create_dimension_line(doc, view, reference_array(extremes), line):
                dimensions_created += 1
                total_pairs.add(total_pair)

    return dimensions_created


# Основной код
doc = revit.doc
uidoc = revit.uidoc
view = doc.ActiveView

# Проверяем, что текущий вид подходит для размеров
if not isinstance(view, ViewPlan) and not isinstance(view, ViewSection):
    TaskDialog.Show(u"Ошибка", u"Скрипт работает только на планах и разрезах")
else:
    # Спрашиваем направление осей
    options = [u"Вертикальные оси", u"Горизонтальные оси", u"Обе"]
    selected = forms.CommandSwitchWindow.show(
        options,
        message=u"Выберите направление осей для простановки размеров:"
    )

    if selected:
        with revit.Transaction(u"Размеры на осях"):
            total_dimensions = 0
            measured_pairs, total_pairs = existing_grid_dimensions(doc, view)

            if selected == u"Вертикальные оси" or selected == u"Обе":
                total_dimensions += place_dimensions_on_grids(doc, view, u"vertical",
                                                              measured_pairs, total_pairs)

            if selected == u"Горизонтальные оси" or selected == u"Обе":
                total_dimensions += place_dimensions_on_grids(doc, view, u"horizontal",
                                                              measured_pairs, total_pairs)

        if total_dimensions > 0:
            TaskDialog.Show(u"Готово",
                u"Создано размеров: {}".format(total_dimensions))
        else:
            TaskDialog.Show(u"Внимание",
                u"Новые размеры не созданы: они уже есть или подходящие оси не найдены на виде.")
