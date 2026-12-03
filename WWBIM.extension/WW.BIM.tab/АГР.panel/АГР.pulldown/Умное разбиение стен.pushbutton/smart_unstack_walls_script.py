# -*- coding: utf-8 -*-
import traceback

from pyrevit import revit, DB, forms, script
from System.Collections.Generic import List


POSITION_TOLERANCE = 1e-5
ORIENTATION_TOLERANCE = 1e-6
RESTORE_WALL_JOINS = False
def id_value(element_id):
    return element_id.IntegerValue


def net_ids(values):
    result = List[DB.ElementId]()
    for value in values:
        result.Add(DB.ElementId(value))
    return result


def type_name(doc, element):
    element_type = doc.GetElement(element.GetTypeId())
    parameter = element_type.get_Parameter(DB.BuiltInParameter.SYMBOL_NAME_PARAM)
    return parameter.AsString() if parameter else u"ID {}".format(id_value(element_type.Id))


def bounds(element):
    box = element.get_BoundingBox(None)
    if box is None:
        return None
    corners = [box.Transform.OfPoint(DB.XYZ(x, y, z))
               for x in (box.Min.X, box.Max.X)
               for y in (box.Min.Y, box.Max.Y)
               for z in (box.Min.Z, box.Max.Z)]
    return (DB.XYZ(min(p.X for p in corners), min(p.Y for p in corners), min(p.Z for p in corners)),
            DB.XYZ(max(p.X for p in corners), max(p.Y for p in corners), max(p.Z for p in corners)))


def boxes_overlap(first, second):
    if first is None or second is None:
        return True
    for name in ("X", "Y", "Z"):
        if (getattr(first[1], name) < getattr(second[0], name) - POSITION_TOLERANCE
                or getattr(second[1], name) < getattr(first[0], name) - POSITION_TOLERANCE):
            return False
    return True


def likely_cut_host(parent, host):
    """Только геометрический кандидат, НЕ доказательство связи Cut Geometry.

    Поддерживаются прямые, параллельные стены. Отсечение проверяет более
    узкое условие, чем пересечение AABB: составная целиком внутри основной
    по длине и совпадает по плоскости в пределах толщин стен.
    """
    if (not isinstance(host, DB.Wall) or host.IsStackedWall
            or not isinstance(parent.Location, DB.LocationCurve)
            or not isinstance(host.Location, DB.LocationCurve)
            or not isinstance(parent.Location.Curve, DB.Line)
            or not isinstance(host.Location.Curve, DB.Line)):
        return False
    if not boxes_overlap(bounds(parent), bounds(host)):
        return False
    a, b = parent.Location.Curve.GetEndPoint(0), parent.Location.Curve.GetEndPoint(1)
    c, d = host.Location.Curve.GetEndPoint(0), host.Location.Curve.GetEndPoint(1)
    axis = DB.XYZ(d.X - c.X, d.Y - c.Y, 0)
    host_length = axis.GetLength()
    diff = DB.XYZ(b.X - a.X, b.Y - a.Y, 0)
    wall_length = diff.GetLength()
    if host_length < 0.01 or wall_length < 0.01 or wall_length >= host_length - 0.01:
        return False
    axis = axis.Normalize()
    if abs(diff.Normalize().DotProduct(axis)) < 0.99999:
        return False
    lateral = abs(DB.XYZ(a.X - c.X, a.Y - c.Y, 0).CrossProduct(axis).Z)
    if lateral > (host.Width + parent.Width) * 0.5 + 0.001:
        return False
    positions = [DB.XYZ(x.X - c.X, x.Y - c.Y, 0).DotProduct(axis) for x in (a, b)]
    if min(positions) < -0.001 or max(positions) > host_length + 0.001:
        return False
    return True


def wall_volume(wall):
    """Сумма объёмов Revit Solid без BooleanOperationsUtils."""
    options = DB.Options()
    options.DetailLevel = DB.ViewDetailLevel.Fine
    options.IncludeNonVisibleObjects = False
    geo = wall.get_Geometry(options)
    if geo is None:
        raise ValueError(u"Нет геометрии у стены ID {}.".format(id_value(wall.Id)))

    def volumes(objects):
        total = 0.0
        for obj in objects:
            if isinstance(obj, DB.Solid):
                if obj.Faces.Size:
                    total += max(0.0, obj.Volume)
            elif isinstance(obj, DB.GeometryInstance):
                total += volumes(obj.GetInstanceGeometry())
        return total

    try:
        result = volumes(geo)
    except Exception as error:
        raise ValueError(u"Не удалось вычислить объём стены ID {}: {}".format(
            id_value(wall.Id), error))
    return result


def volume_tolerance(left, right):
    """Внутренние единицы Revit: футы³. Строгий порог численного сравнения."""
    return max(0.0005, 0.000001 * max(abs(left), abs(right)))


def same_volume(left, right):
    return abs(left - right) <= volume_tolerance(left, right)


def neighbor_state(doc, value, known_volume=None):
    state = {u"volume": known_volume, u"joined": [], u"cutting": {},
             u"inserts": [], u"voids": [], u"opening_rects": {}, u"ends": {},
             u"name": u"—", u"axis_length": None, u"flipped": None, u"errors": []}
    wall = doc.GetElement(DB.ElementId(value))
    if wall is None:
        state[u"errors"].append(u"Элемент недоступен")
        return state
    if known_volume is None:
        try:
            state[u"volume"] = wall_volume(wall)
        except Exception as error:
            state[u"errors"].append(u"Объём: {}".format(error))
    try:
        state[u"name"] = type_name(doc, wall)
    except Exception:
        pass
    try:
        state[u"joined"] = sorted(id_value(item) for item in DB.JoinGeometryUtils.GetJoinedElements(doc, wall))
        for other_id in state[u"joined"]:
            other = doc.GetElement(DB.ElementId(other_id))
            if other is not None:
                state[u"cutting"][other_id] = DB.JoinGeometryUtils.IsCuttingElementInJoin(doc, wall, other)
    except Exception as error:
        state[u"errors"].append(u"Соединения: {}".format(error))
    try:
        state[u"inserts"] = sorted(id_value(item) for item in wall.FindInserts(True, False, True, True))
        for insert_id in state[u"inserts"]:
            insert = doc.GetElement(DB.ElementId(insert_id))
            if isinstance(insert, DB.Opening) and insert.IsRectBoundary:
                state[u"opening_rects"][insert_id] = [tuple((point.X, point.Y, point.Z))
                                                     for point in insert.BoundaryRect]
    except Exception as error:
        state[u"errors"].append(u"Вставки: {}".format(error))
    try:
        state[u"voids"] = sorted(id_value(item) for item in DB.InstanceVoidCutUtils.GetCuttingVoidInstances(wall))
    except Exception as error:
        state[u"errors"].append(u"Вырезающие семейства: {}".format(error))
    try:
        state[u"flipped"] = wall.Flipped
        if isinstance(wall.Location, DB.LocationCurve):
            state[u"axis_length"] = wall.Location.Curve.Length
            for end in (0, 1):
                point = wall.Location.Curve.GetEndPoint(end)
                state[u"ends"][end] = {
                    u"allowed": DB.WallUtils.IsWallJoinAllowedAtEnd(wall, end),
                    u"kind": str(wall.Location.get_JoinType(end)),
                    u"order": [id_value(item.Id) for item in wall.Location.get_ElementsAtJoin(end)],
                    u"point": (point.X, point.Y, point.Z),
                }
    except Exception as error:
        state[u"errors"].append(u"Размещение: {}".format(error))
    return state


def record_volume_stage(doc, data, stage, known_volumes=None):
    known_volumes = known_volumes or {}
    states = dict((value, neighbor_state(doc, value, known_volumes.get(value)))
                  for value in sorted(data[u"host_volumes"]))
    data.setdefault(u"volume_history", []).append({u"stage": stage, u"states": states})
    return states


def volume_transition(history, value):
    previous = None
    latest = None
    for entry in history:
        if u"проб" in entry[u"stage"].lower():
            continue
        state = entry[u"states"].get(value)
        if state is None or state[u"volume"] is None:
            continue
        if previous is not None and not same_volume(previous[1][u"volume"], state[u"volume"]):
            latest = (previous, (entry[u"stage"], state))
        previous = (entry[u"stage"], state)
    return latest


def print_volume_diagnostics(doc, output, data):
    for value in sorted(data.get(u"volume_mismatches", set())):
        history = data.get(u"volume_history", [])
        output.print_md(u"### Диагностика соседней стены {}".format(element_link(doc, output, value)))
        if history and value in history[0][u"states"]:
            output.print_md(u"Тип стены: **{}**.".format(history[0][u"states"][value][u"name"]))
        direct = any(second == value for first, second, cutting in data[u"joins"])
        candidates = [parent_id for host_id, parent_id in data[u"cut_candidates"] if host_id == value]
        output.print_md(u"Это контролируемая соседняя обычная стена. Сохранённое соединение с "
                        u"выбранными стенами: **{}**. Кандидаты на вырезание: **{}**.".format(
                            u"есть" if direct else u"не найдено",
                            u", ".join(str(item) for item in candidates) or u"нет; контроль по соседству/габаритам"))
        rows = []
        for entry in history:
            state = entry[u"states"].get(value)
            if state is None:
                continue
            rows.append([
                entry[u"stage"], u"{:.6f}".format(state[u"volume"]) if state[u"volume"] is not None else u"—",
                u", ".join(element_link(doc, output, item) for item in state[u"joined"]) or u"—",
                u", ".join(element_link(doc, output, item) for item, wall_cuts_other in sorted(state[u"cutting"].items())
                            if not wall_cuts_other) or u"—",
                u", ".join(element_link(doc, output, item) for item in state[u"inserts"]) or u"—",
                u", ".join(element_link(doc, output, item) for item in state[u"voids"]) or u"—",
                u"{:.3f}".format(state[u"axis_length"] * 304.8) if state[u"axis_length"] is not None else u"—",
                str(state[u"flipped"]), u"; ".join(state[u"errors"]),
            ])
        output.print_table(table_data=rows,
                           columns=[u"Этап", u"Объём, фут³", u"Соединённые ID", u"Кто режет эту стену (ID)",
                                    u"Вставки/проёмы ID", u"Вырезающие семейства ID",
                                    u"Длина оси, мм", u"Flipped", u"Ошибки чтения"])
        end_rows = []
        for entry in history:
            state = entry[u"states"].get(value)
            if state is None:
                continue
            for end, details in sorted(state[u"ends"].items()):
                end_rows.append([
                    entry[u"stage"], str(end), str(details[u"allowed"]), details[u"kind"],
                    u" → ".join(element_link(doc, output, item) for item in details[u"order"]) or u"—",
                    u"({:.3f}; {:.3f}; {:.3f})".format(*(coordinate * 304.8 for coordinate in details[u"point"])),
                ])
        if end_rows:
            output.print_md(u"Торцевые соединения (отдельный механизм, не список JoinGeometry):")
            output.print_table(table_data=end_rows,
                               columns=[u"Этап", u"Торец", u"Соединение разрешено", u"Тип",
                                        u"Порядок участников (ID)", u"Положение торца, мм"])
        transition = volume_transition(history, value)
        if transition:
            before, after = transition
            output.print_md(u"Последнее изменение объёма (без отменённых проб): "
                            u"**{} → {}**.".format(before[0], after[0]))
            for key, title in ((u"joined", u"Соединения"), (u"inserts", u"Вставки/проёмы"),
                               (u"voids", u"Вырезающие семейства")):
                removed = sorted(set(before[1][key]) - set(after[1][key]))
                added = sorted(set(after[1][key]) - set(before[1][key]))
                if removed or added:
                    output.print_md(u"{}: исчезли ID **{}**, появились ID **{}**.".format(
                        title, u", ".join(str(item) for item in removed) or u"—",
                        u", ".join(str(item) for item in added) or u"—"))
            for other_id in sorted(set(before[1][u"cutting"]) & set(after[1][u"cutting"])):
                old_order = before[1][u"cutting"][other_id]
                new_order = after[1][u"cutting"][other_id]
                if old_order != new_order:
                    output.print_md(u"**Изменился порядок вырезания пары {} / {}:** {} → {}.".format(
                        value, other_id, u"эта стена режет соседа" if old_order else u"сосед режет эту стену",
                        u"эта стена режет соседа" if new_order else u"сосед режет эту стену"))
            for end in sorted(set(before[1][u"ends"]) & set(after[1][u"ends"])):
                old_end, new_end = before[1][u"ends"][end], after[1][u"ends"][end]
                if old_end != new_end:
                    output.print_md(u"**Изменился торцевой узел {}:** порядок ID {} → {}; "
                                    u"тип {} → {}; разрешение {} → {}.".format(
                                        end, old_end[u"order"], new_end[u"order"], old_end[u"kind"],
                                        new_end[u"kind"], old_end[u"allowed"], new_end[u"allowed"]))
            old_length, new_length = before[1][u"axis_length"], after[1][u"axis_length"]
            if old_length is not None and new_length is not None and abs(old_length - new_length) > POSITION_TOLERANCE:
                output.print_md(u"**Изменилась длина оси стены:** {:.3f} → {:.3f} мм.".format(
                    old_length * 304.8, new_length * 304.8))
            if before[1][u"flipped"] != after[1][u"flipped"]:
                output.print_md(u"**Изменился Flipped соседней стены:** {} → {}.".format(
                    before[1][u"flipped"], after[1][u"flipped"]))
            if (all(before[1][key] == after[1][key] for key in (u"joined", u"inserts", u"voids", u"cutting"))
                    and before[1][u"opening_rects"] == after[1][u"opening_rects"]
                    and before[1][u"ends"] == after[1][u"ends"]):
                output.print_md(u"Наборы ID соединений и вставок не изменились. Это указывает на "
                                u"пересчёт геометрии существующих элементов, но само по себе не объясняет его причину.")
            for insert_id in sorted(set(before[1][u"opening_rects"]) | set(after[1][u"opening_rects"])):
                old_rect = before[1][u"opening_rects"].get(insert_id)
                new_rect = after[1][u"opening_rects"].get(insert_id)
                if old_rect != new_rect:
                    output.print_md(u"Границы Opening ID {} изменились: **{} → {}** (координаты в футах).".format(
                        insert_id, old_rect, new_rect))


def candidate_parents_by_host(data):
    result = {}
    for host_id, parent_id in data[u"cut_candidates"]:
        result.setdefault(host_id, set()).add(parent_id)
    return dict((host_id, sorted(parents)) for host_id, parents in result.items())


def ambiguous_lost_cut_hosts(data, probe_volumes):
    """Выполнять дополнительные пробы только там, где несколько кандидатов."""
    candidates = candidate_parents_by_host(data)
    return dict((host_id, candidates.get(host_id, []))
                for host_id, before in data[u"host_volumes"].items()
                if host_id in probe_volumes
                and probe_volumes[host_id] > before
                and not same_volume(before, probe_volumes[host_id])
                and len(candidates.get(host_id, [])) > 1)


def probe_individual_cut_volumes(doc, data, ambiguous_hosts):
    """По одному удаляем каждого возможного резчика и откатываем удаление.

    Результат: {parent_id: {host_id: объём основной стены после удаления parent_id}}.
    Каждая проба проводится при ВСЕХ остальных исходных составных стенах.
    """
    targets = {}
    for host_id, parents in ambiguous_hosts.items():
        for parent_id in parents:
            targets.setdefault(parent_id, set()).add(host_id)
    measured = {}
    for parent_id in sorted(targets):
        probe = DB.SubTransaction(doc)
        probe.Start()
        try:
            doc.Delete(net_ids([parent_id]))
            doc.Regenerate()
            individual = {}
            for host_id in sorted(targets[parent_id]):
                host = doc.GetElement(DB.ElementId(host_id))
                if host is None:
                    raise ValueError(u"Пробное удаление составной стены ID {} удалило "
                                     u"основную стену ID {}.".format(parent_id, host_id))
                individual[host_id] = wall_volume(host)
            measured[parent_id] = individual
        finally:
            if probe.GetStatus() == DB.TransactionStatus.Started:
                if probe.RollBack() != DB.TransactionStatus.RolledBack:
                    raise ValueError(u"Не удалось откатить пробное удаление "
                                     u"составной стены ID {}.".format(parent_id))
    doc.Regenerate()
    verify_neighbor_volumes(doc, data, stage=u"После отката индивидуальных проб")
    return measured


def detect_lost_cut_pairs(data, probe_volumes, individual_volumes=None):
    lost = []
    for host_id, before in sorted(data[u"host_volumes"].items()):
        if host_id not in probe_volumes:
            raise ValueError(u"Соседняя стена ID {} удаляется вместе с исходной.".format(host_id))
        host_data = dict(data)
        host_data[u"host_volumes"] = {host_id: before}
        try:
            lost.extend(detect_verified_cut_pairs(host_data, probe_volumes, individual_volumes))
        except ValueError as error:
            data.setdefault(u"cut_warnings", []).append(
                u"Стена ID {}: {} Участок не отменяется; автоматический проём для этой стены "
                u"не создаётся. Проверьте вырез вручную.".format(
                    host_id, u"{}".format(error).replace(u"Откат.", u"").strip()))
    return lost


def detect_verified_cut_pairs(data, probe_volumes, individual_volumes=None):
    """Восстанавливает пары для независимых вырезов, даже нескольких в одной основе.

    Если на одну основу претендуют несколько составных стен, индивидуальные пробы
    обязаны объяснить ВСЁ увеличение объёма при общем удалении. При перекрывающихся
    или неоднозначных вырезах результат не угадывается: вся операция откатится.
    """
    candidates = candidate_parents_by_host(data)
    individual_volumes = individual_volumes or {}
    lost = []
    for host_id, before in sorted(data[u"host_volumes"].items()):
        if host_id not in probe_volumes:
            raise ValueError(u"Соседняя стена ID {} удаляется вместе с исходной.".format(host_id))
        after = probe_volumes[host_id]
        if same_volume(before, after):
            continue
        if after < before:
            raise ValueError(u"При пробном удалении объём соседней стены ID {} УМЕНЬШИЛСЯ "
                             u"(было {:.6f}, стало {:.6f} фут³). Откат.".format(
                                 host_id, before, after))
        parents = candidates.get(host_id, [])
        if not parents:
            raise ValueError(u"После удаления объём основной стены ID {} вырос "
                             u"с {:.6f} до {:.6f} фут³, но нет ни одного геометрического "
                             u"кандидата на вырезание. Откат.".format(host_id, before, after))
        if len(parents) == 1:
            lost.append((host_id, parents[0]))
            continue
        contributors = []
        sum_deltas = 0.0
        for parent_id in parents:
            observed = individual_volumes.get(parent_id, {}).get(host_id)
            if observed is None:
                raise ValueError(u"Нет отдельной пробы для составной стены ID {} "
                                 u"и основной стены ID {}. Откат.".format(parent_id, host_id))
            delta = observed - before
            if same_volume(before, observed):
                continue  # Стена поблизости, но не влияет на этот вырез.
            if delta < 0:
                raise ValueError(u"При отдельном удалении составной стены ID {} "
                                 u"объём основной стены ID {} уменьшился; откат.".format(
                                     parent_id, host_id))
            contributors.append(parent_id)
            sum_deltas += delta
        actual_delta = after - before
        if not contributors or not same_volume(sum_deltas, actual_delta):
            raise ValueError(u"Основная стена ID {}: увеличение объёма от общего удаления "
                             u"{:.6f} фут³, сумма отдельных проб {:.6f} фут³. "
                             u"Нельзя однозначно восстановить независимые вырезы "
                             u"(возможны перекрывающиеся области). Откат.".format(
                                 host_id, actual_delta, sum_deltas))
        for parent_id in contributors:
            lost.append((host_id, parent_id))
    return lost


def end_snapshot(wall):
    ends = []
    for end in (0, 1):
        ends.append({
            u"allowed": DB.WallUtils.IsWallJoinAllowedAtEnd(wall, end),
            u"kind": wall.Location.get_JoinType(end),
            u"neighbors": [id_value(item.Id) for item in wall.Location.get_ElementsAtJoin(end)
                           if item.Id != wall.Id],
            u"order": [id_value(item.Id) for item in wall.Location.get_ElementsAtJoin(end)],
        })
    return ends


def wall_snapshot(doc, wall):
    if not isinstance(wall.Location, DB.LocationCurve):
        raise ValueError(u"Стена ID {} не имеет кривой размещения.".format(id_value(wall.Id)))
    curve = wall.Location.Curve
    if not curve.IsBound:
        raise ValueError(u"Стена ID {} имеет неограниченную кривую.".format(id_value(wall.Id)))
    return {
        u"id": id_value(wall.Id),
        u"type": id_value(wall.GetTypeId()),
        u"name": type_name(doc, wall),
        u"points": [curve.Evaluate(value, True) for value in (0.0, 0.25, 0.5, 0.75, 1.0)],
        u"bounds": bounds(wall),
        u"flipped": wall.Flipped,
        u"orientation": wall.Orientation,
        u"pinned": wall.Pinned,
        u"ends": end_snapshot(wall),
    }


def wall_curve_deviation(snapshot, wall):
    """Проверка геометрической оси независимо от направления её параметризации.

    Revit может обменять местами начало и конец LocationCurve при восстановлении
    торцевых соединений. Это не является смещением стены. Проверяем оба порядка.
    Возвращает (минимальный максимум отклонений в футах, обращён ли порядок).
    """
    if not isinstance(wall.Location, DB.LocationCurve):
        return float("inf"), False
    curve = wall.Location.Curve
    if curve is None or not curve.IsBound:
        return float("inf"), False
    current = [curve.Evaluate(value, True) for value in (0.0, 0.25, 0.5, 0.75, 1.0)]
    original = snapshot[u"points"]
    direct = max(a.DistanceTo(b) for a, b in zip(original, current))
    reverse = max(a.DistanceTo(b) for a, b in zip(original, reversed(current)))
    return (reverse, True) if reverse < direct else (direct, False)


def actual_wall_end(snapshot, wall, original_end):
    """При обращении оси Revit меняет местами торцы 0 и 1."""
    deviation, reversed_axis = wall_curve_deviation(snapshot, wall)
    if deviation <= POSITION_TOLERANCE and reversed_axis:
        return 1 - original_end
    return original_end


def wall_curve_matches(snapshot, wall):
    deviation, reversed_axis = wall_curve_deviation(snapshot, wall)
    return deviation <= POSITION_TOLERANCE


def wall_position_error(snapshot, wall):
    """Не допускает движения стены или переворота наружной стороны.

    Flipped сам по себе не эквивалентен фактической ориентации: при обращении
    LocationCurve Revit может одновременно изменить Flipped без поворота стены.
    """
    deviation, reversed_axis = wall_curve_deviation(snapshot, wall)
    if deviation > POSITION_TOLERANCE:
        return (u"изменена ось (максимальное отклонение {:.3f} мм; "
                u"допуск {:.3f} мм)".format(deviation * 304.8, POSITION_TOLERANCE * 304.8))
    orientation = snapshot.get(u"orientation")
    if orientation is not None:
        diff = orientation.DistanceTo(wall.Orientation)
        if diff > ORIENTATION_TOLERANCE:
            return (u"изменилась наружная ориентация стены "
                    u"(отклонение нормали {:.6f}, Flipped {} → {}, "
                    u"ось {})".format(diff, snapshot[u"flipped"], wall.Flipped,
                                   u"обращена" if reversed_axis else u"не обращена"))
    elif wall.Flipped != snapshot[u"flipped"]:
        return u"изменён Flipped без доступной исходной нормали"
    return None


def restore_copy_orientation(doc, snapshot, wall):
    deviation, reversed_axis = wall_curve_deviation(snapshot, wall)
    if deviation > POSITION_TOLERANCE:
        raise ValueError(u"Копия смещена относительно исходной оси; Wall.Flip это не исправляет: {}.".format(
            wall_position_error(snapshot, wall)))
    orientation = snapshot.get(u"orientation")
    if orientation is not None:
        current = wall.Orientation
        if orientation.DistanceTo(current) <= ORIENTATION_TOLERANCE:
            return False
        if orientation.DistanceTo(current.Negate()) > ORIENTATION_TOLERANCE:
            raise ValueError(u"Нормаль копии отличается от исходной не на 180 градусов; "
                             u"автоматический переворот не применяется: {}.".format(
                                 wall_position_error(snapshot, wall)))
    elif wall.Flipped == snapshot[u"flipped"]:
        return False
    pinned = wall.Pinned

    def flip_copy():
        if pinned:
            wall.Pinned = False
        wall.Flip()
        if pinned:
            wall.Pinned = True

    error = try_change(doc, flip_copy, lambda: wall_position_error(snapshot, wall))
    if error:
        raise ValueError(u"Не удалось восстановить наружную ориентацию копии через Wall.Flip: {}.".format(error))
    return True


def new_wall_position_error(doc, data, mapping):
    """Используется также для безопасных проб восстановления соединений."""
    for old_id, snapshot in sorted(data[u"members"].items()):
        if old_id not in mapping:
            continue
        new_id = mapping[old_id][0]
        wall = doc.GetElement(DB.ElementId(new_id))
        if not isinstance(wall, DB.Wall):
            return u"Новая стена ID {} недоступна.".format(new_id)
        error = wall_position_error(snapshot, wall)
        if error:
            return u"Стена ID {} → {}: {}".format(old_id, new_id, error)
    return None


def matches_wall(snapshot, wall):
    if id_value(wall.GetTypeId()) != snapshot[u"type"] or not wall_curve_matches(snapshot, wall):
        return False
    old_box, new_box = snapshot[u"bounds"], bounds(wall)
    if old_box and new_box:
        return (abs(old_box[0].Z - new_box[0].Z) <= POSITION_TOLERANCE
                and abs(old_box[1].Z - new_box[1].Z) <= POSITION_TOLERANCE)
    return old_box is None and new_box is None


def insert_snapshot(element):
    if isinstance(element, DB.FamilyInstance) and isinstance(element.Location, DB.LocationPoint):
        transform = element.GetTransform()
        return {
            u"kind": u"family", u"id": id_value(element.Id), u"type": id_value(element.GetTypeId()),
            u"host": id_value(element.Host.Id) if element.Host else -1,
            u"point": element.Location.Point,
            u"axes": [transform.BasisX, transform.BasisY, transform.BasisZ],
        }
    if isinstance(element, DB.Opening) and element.IsRectBoundary:
        return {
            u"kind": u"opening", u"id": id_value(element.Id),
            u"host": id_value(element.Host.Id), u"points": list(element.BoundaryRect),
        }
    raise ValueError(u"Неподдерживаемая вставка ID {}: {}. Разбиение отменено.".format(
        id_value(element.Id), element.GetType().Name))


def matches_insert(snapshot, element, host_ids):
    if snapshot[u"kind"] == u"family":
        if not isinstance(element, DB.FamilyInstance) or not isinstance(element.Location, DB.LocationPoint):
            return False
        if id_value(element.GetTypeId()) != snapshot[u"type"] or element.Host is None:
            return False
        if id_value(element.Host.Id) not in host_ids:
            return False
        if element.Location.Point.DistanceTo(snapshot[u"point"]) > POSITION_TOLERANCE:
            return False
        transform = element.GetTransform()
        return all(a.DistanceTo(b) <= POSITION_TOLERANCE
                   for a, b in zip(snapshot[u"axes"], [transform.BasisX, transform.BasisY, transform.BasisZ]))
    if not isinstance(element, DB.Opening) or not element.IsRectBoundary:
        return False
    if element.Host is None or id_value(element.Host.Id) not in host_ids:
        return False
    points = list(element.BoundaryRect)
    return (all(a.DistanceTo(b) <= POSITION_TOLERANCE for a, b in zip(snapshot[u"points"], points))
            or all(a.DistanceTo(b) <= POSITION_TOLERANCE
                   for a, b in zip(snapshot[u"points"], reversed(points))))


def capture(doc, parents, output):
    data = {u"members": {}, u"parents": {}, u"joins": [], u"voids": [],
            u"inserts": {}, u"neighbors": {}, u"owned": set(), u"labels": {},
            u"parent_bounds": {}, u"cut_candidates": [], u"lost_cuts": [],
            u"host_volumes": {}, u"created_openings": {},
            u"relation_results": []}
    owners = []
    for parent in parents:
        if parent.GroupId != DB.ElementId.InvalidElementId:
            raise ValueError(u"Составная стена ID {} находится в группе.".format(id_value(parent.Id)))
        member_ids = list(parent.GetStackedWallMemberIds())
        if not member_ids:
            raise ValueError(u"Не найдены подстены ID {}.".format(id_value(parent.Id)))
        data[u"parents"][id_value(parent.Id)] = [id_value(value) for value in member_ids]
        data[u"parent_bounds"][id_value(parent.Id)] = bounds(parent)
        owners.append(parent)
        for member_id in member_ids:
            member = doc.GetElement(member_id)
            data[u"members"][id_value(member_id)] = wall_snapshot(doc, member)
    owners.extend(doc.GetElement(DB.ElementId(value)) for value in data[u"members"])
    original_ids = set(data[u"parents"]) | set(data[u"members"])
    for owner in owners:
        value = id_value(owner.Id)
        data[u"labels"][value] = type_name(doc, owner)
        for other_id in DB.JoinGeometryUtils.GetJoinedElements(doc, owner):
            other = doc.GetElement(other_id)
            data[u"joins"].append((value, id_value(other_id),
                                    DB.JoinGeometryUtils.IsCuttingElementInJoin(doc, owner, other)))
        for cutter_id in DB.InstanceVoidCutUtils.GetCuttingVoidInstances(owner):
            data[u"voids"].append((value, id_value(cutter_id)))
        for insert_id in owner.FindInserts(True, False, False, True):
            insert = doc.GetElement(insert_id)
            host = insert.Host if isinstance(insert, (DB.FamilyInstance, DB.Opening)) else None
            if host is not None and id_value(host.Id) in original_ids:
                data[u"inserts"][id_value(insert_id)] = insert_snapshot(insert)
        for dependent_id in owner.GetDependentElements(None):
            dependent = doc.GetElement(dependent_id)
            if isinstance(dependent, DB.Sketch):
                data[u"owned"].add(id_value(dependent_id))
                data[u"owned"].update(id_value(value) for value in dependent.GetAllElements())
        if (hasattr(owner, "GetAnalyticalModelId")
                and owner.GetAnalyticalModelId() != DB.ElementId.InvalidElementId):
            data[u"owned"].add(id_value(owner.GetAnalyticalModelId()))
    neighbor_ids = set(other for first, other, cutting in data[u"joins"] if other not in original_ids)
    for snapshot in data[u"members"].values():
        for end in snapshot[u"ends"]:
            neighbor_ids.update(value for value in end[u"neighbors"] if value not in original_ids)
    for parent in parents:
        if isinstance(parent.Location, DB.LocationCurve):
            for end in end_snapshot(parent):
                neighbor_ids.update(value for value in end[u"neighbors"] if value not in original_ids)
        box = data[u"parent_bounds"][id_value(parent.Id)]
        if box is not None:
            spatial_filter = DB.BoundingBoxIntersectsFilter(DB.Outline(box[0], box[1]), POSITION_TOLERANCE)
            nearby = DB.FilteredElementCollector(doc).OfClass(DB.Wall).WherePasses(spatial_filter)
            neighbor_ids.update(id_value(wall.Id) for wall in nearby if id_value(wall.Id) not in original_ids)
    for value in sorted(neighbor_ids):
        neighbor = doc.GetElement(DB.ElementId(value))
        if neighbor is not None:
            for joined_id in DB.JoinGeometryUtils.GetJoinedElements(doc, neighbor):
                if id_value(joined_id) in original_ids:
                    source = doc.GetElement(joined_id)
                    data[u"joins"].append((id_value(joined_id), value,
                                            DB.JoinGeometryUtils.IsCuttingElementInJoin(doc, source, neighbor)))
            # FindInserts не является общим API-реестром операции Cut Geometry.
            # Связи будут проверены ПРОБНЫМ удалением и изменением объёма.
            data[u"neighbors"][value] = {
                u"ends": end_snapshot(neighbor)
                if isinstance(neighbor, DB.Wall) and isinstance(neighbor.Location, DB.LocationCurve) else None,
            }
    for value, snapshot in list(data[u"neighbors"].items()):
        if snapshot[u"ends"] is None:
            continue
        for state in snapshot[u"ends"]:
            for related_id in state[u"neighbors"]:
                if related_id in original_ids or related_id in data[u"neighbors"]:
                    continue
                related = doc.GetElement(DB.ElementId(related_id))
                if isinstance(related, DB.Wall) and isinstance(related.Location, DB.LocationCurve):
                    data[u"neighbors"][related_id] = {u"ends": end_snapshot(related)}
                    output.print_md(u"Дополнительный сосед по торцу: {} связан со стеной {}.".format(
                        output.linkify(related.Id), output.linkify(DB.ElementId(value))))
    for parent in parents:
        parent_id = id_value(parent.Id)
        for neighbor_id in sorted(data[u"neighbors"]):
            host = doc.GetElement(DB.ElementId(neighbor_id))
            if likely_cut_host(parent, host):
                data[u"cut_candidates"].append((neighbor_id, parent_id))
    data[u"cut_candidates"] = sorted(set(data[u"cut_candidates"]))
    # Снимок объёма всех соседних обычных стен позволяет заметить также
    # нераспознанные потери вырезов и откатить операцию.
    for host_id in sorted(data[u"neighbors"]):
        host = doc.GetElement(DB.ElementId(host_id))
        if isinstance(host, DB.Wall) and not host.IsStackedWall and not host.IsStackedWallMember:
            data[u"host_volumes"][host_id] = wall_volume(host)
            if data[u"host_volumes"][host_id] == 0:
                output.print_md(u"Предупреждение: у соседней стены {} суммарный объём Solid равен нулю. "
                                u"Это не отменяет разбиение; последующие изменения объёма "
                                u"будут проверяться относительно нуля.".format(
                                    element_link(doc, output, host_id)))
    record_volume_stage(doc, data, u"Исходное состояние", data[u"host_volumes"])
    output.print_md(u"Потенциальных пар Cut Geometry по положению: **{}** "
                    u"(это ещё не подтверждение вырезания).".format(len(data[u"cut_candidates"])))
    for host_id, parent_id in data[u"cut_candidates"]:
        output.print_md(u"Кандидат: основная стена {} / составная {}.".format(
            output.linkify(DB.ElementId(host_id)), output.linkify(DB.ElementId(parent_id))))
    if not data[u"host_volumes"]:
        output.print_md(u"Вблизи составных стен не найдены обычные стены для контроля объёма.")
    output.print_md(u"До разбиения найдены соседи: **{}** "
                    u"(соединения, торцы и пересечение габаритов).".format(len(data[u"neighbors"])))
    for value, snapshot in sorted(data[u"members"].items()):
        output.print_md(u"Подстена {}: {} — сохранить.".format(
            output.linkify(DB.ElementId(value)), snapshot[u"name"]))
    return data


def try_change(doc, action, validate=None):
    transaction = DB.SubTransaction(doc)
    transaction.Start()
    try:
        action()
        doc.Regenerate()
        if validate is not None:
            error = validate()
            if error:
                raise ValueError(error)
        if transaction.Commit() != DB.TransactionStatus.Committed:
            raise ValueError(u"Revit не подтвердил восстановление связи.")
        return None
    except Exception as error:
        if transaction.GetStatus() == DB.TransactionStatus.Started:
            transaction.RollBack()
        return u"{}".format(error)


def relation_error(doc, result):
    try:
        first = doc.GetElement(DB.ElementId(result[u"first"]))
        second = doc.GetElement(DB.ElementId(result[u"second"]))
        if first is None or second is None:
            return u"Один из элементов пары недоступен."
        if result[u"kind"] == u"geometry":
            if not DB.JoinGeometryUtils.AreElementsJoined(doc, first, second):
                return u"Revit не подтвердил соединение элементов."
            if DB.JoinGeometryUtils.IsCuttingElementInJoin(doc, first, second) != result[u"cutting"]:
                return u"Направление вырезания не соответствует исходному."
        elif result[u"kind"] == u"void":
            if not DB.InstanceVoidCutUtils.InstanceVoidCutExists(first, second):
                return u"Revit не подтвердил вырез семейства."
        elif result[u"kind"] == u"end":
            ids = set(id_value(element.Id) for element in first.Location.get_ElementsAtJoin(result[u"end"]))
            if result[u"second"] not in ids:
                return u"Торцевое соединение не найдено."
    except Exception as error:
        return u"{}".format(error)
    return None


def refresh_relation_results(doc, results):
    for result in results:
        error = relation_error(doc, result)
        if error:
            attempt_error = result.get(u"attempt_error", u"")
            result[u"error"] = u"{}; {}".format(attempt_error, error) if attempt_error and attempt_error != error else error
            result[u"status"] = u"Не восстановлено"
        else:
            result[u"error"] = u""
            result[u"status"] = (u"Порядок вырезания восстановлен"
                                 if result.get(u"switched") else u"Соединение подтверждено")


def element_link(doc, output, value):
    try:
        element_id = DB.ElementId(value)
        if doc.GetElement(element_id) is not None:
            return output.linkify(element_id)
    except Exception:
        pass
    return str(value)


def print_relation_results(doc, output, results, cancelled=False):
    if not results:
        output.print_md(u"Записанных пар соединения и вырезания не найдено.")
        return
    names = {u"geometry": u"Соединение геометрии", u"void": u"Вырез семейства", u"end": u"Торцевое соединение"}
    rows = []
    for result in results:
        cutter = None
        if result[u"kind"] == u"geometry":
            cutter = result[u"first"] if result[u"cutting"] else result[u"second"]
        elif result[u"kind"] == u"void":
            cutter = result[u"second"]
        rows.append([element_link(doc, output, result[u"first"]),
                     element_link(doc, output, result[u"second"]), names[result[u"kind"]],
                     element_link(doc, output, cutter) if cutter is not None else u"—",
                     u"Изменения отменены" if cancelled else result[u"status"], result.get(u"error", u"")])
    output.print_table(table_data=rows,
                       columns=[u"Первый ID", u"Второй ID", u"Связь", u"Режущий элемент", u"Результат", u"Причина"])


def cut_opening_corners(doc, parent_id, host_id):
    """Прямоугольная замена утраченного выреза по оси и высоте исходной стены."""
    parent = doc.GetElement(DB.ElementId(parent_id))
    host = doc.GetElement(DB.ElementId(host_id))
    if not isinstance(host, DB.Wall) or host.IsStackedWall:
        raise ValueError(u"Основа встроенной стены ID {} должна быть обычной стеной.".format(host_id))
    if not isinstance(parent, DB.Wall) or not isinstance(parent.Location, DB.LocationCurve):
        raise ValueError(u"Недоступна ось составной стены ID {}.".format(parent_id))
    curve = parent.Location.Curve
    host_curve = host.Location.Curve if isinstance(host.Location, DB.LocationCurve) else None
    if not isinstance(curve, DB.Line) or not isinstance(host_curve, DB.Line):
        raise ValueError(u"Встроенная стена ID {} / основная стена ID {}: "
                         u"непрямая ось. Автоматический прямоугольный проём не создаётся.".format(
                             parent_id, host_id))
    corner_box = bounds(parent)
    if corner_box is None:
        raise ValueError(u"Не получены габариты составной стены ID {}.".format(parent_id))
    bottom, top = corner_box[0].Z, corner_box[1].Z
    a, b = curve.GetEndPoint(0), curve.GetEndPoint(1)
    if a.DistanceTo(b) < POSITION_TOLERANCE or top - bottom < POSITION_TOLERANCE:
        raise ValueError(u"Недопустимая длина или высота составной стены ID {}.".format(parent_id))
    # NewOpening проецирует углы прямоугольника на плоскость основной стены.
    return (DB.XYZ(a.X, a.Y, bottom), DB.XYZ(b.X, b.Y, top))


def restore_lost_cut_openings(doc, data, output):
    """Заменяет только ДОКАЗАННО утраченные при пробном удалении вырезы.

    Не воссоздаёт саму зависимость Cut Geometry. Имеет право создать Opening
    только если после удаления исходной стены изменился объём основной стены.
    """
    for host_id, parent_id in data[u"lost_cuts"]:
        host = doc.GetElement(DB.ElementId(host_id))
        if host is None:
            raise ValueError(u"Основная стена ID {} исчезла.".format(host_id))
        first, second = data[u"cut_corners"][(host_id, parent_id)]
        try:
            opening = doc.Create.NewOpening(host, first, second)
            doc.Regenerate()
        except Exception as error:
            raise ValueError(u"Не удалось создать независимый Opening в основной стене {} "
                             u"вместо утраченного выреза от составной {}: {}.".format(
                                 host_id, parent_id, error))
        if (opening is None or not isinstance(opening, DB.Opening) or opening.Host is None
                or id_value(opening.Host.Id) != host_id):
            raise ValueError(u"Новый Opening основной стены ID {} не подтверждён.".format(host_id))
        opening_id = id_value(opening.Id)
        data[u"created_openings"][(host_id, parent_id)] = opening_id
        output.print_md(u"Вырез заменён отдельным проёмом: основная {} / исходная составная {} "
                        u"/ Opening {}.".format(output.linkify(host.Id), parent_id,
                                                 output.linkify(opening.Id)))
    verify_neighbor_volumes(doc, data, stage=u"После создания независимых Opening")


def verify_neighbor_volumes(doc, data, stage=u"Контроль объёмов", warn_only=True):
    states = record_volume_stage(doc, data, stage)
    changed = []
    for host_id, before in sorted(data[u"host_volumes"].items()):
        after = states[host_id][u"volume"]
        if after is None:
            data.setdefault(u"volume_mismatches", set()).add(host_id)
            warning = u"{}: не удалось проверить объём соседней стены ID {}: {}.".format(
                stage, host_id, u"; ".join(states[host_id][u"errors"]) or u"объём недоступен")
            data.setdefault(u"volume_warnings", []).append(warning)
            continue
        if not same_volume(before, after):
            changed.append((host_id, before, after))
    if changed:
        data.setdefault(u"volume_mismatches", set()).update(value for value, before, after in changed)
    data[u"final_volume_changes"] = changed
    data[u"final_volume_totals"] = (
        sum(data[u"host_volumes"][value] for value, state in states.items() if state[u"volume"] is not None),
        sum(state[u"volume"] for state in states.values() if state[u"volume"] is not None),
    )


def restore_relations(doc, data, mapping, output):
    restored_joins = 0
    restored_voids = 0
    requests = {}
    priorities = {}
    join_pairs = data[u"joins"] if RESTORE_WALL_JOINS else []
    for first, second, cutting in join_pairs:
        for first_id in mapping.get(first, [first]):
            for second_id in mapping.get(second, [second]):
                if first_id == second_id:
                    continue
                a, b = doc.GetElement(DB.ElementId(first_id)), doc.GetElement(DB.ElementId(second_id))
                if a is None or b is None:
                    raise ValueError(u"Исчез сосед соединения: {} / {}.".format(first_id, second_id))
                if not boxes_overlap(bounds(a), bounds(b)):
                    continue
                pair = tuple(sorted((first_id, second_id)))
                priority = 2 if first in data[u"parents"] or second in data[u"parents"] else 1
                if priority >= priorities.get(pair, 0):
                    requests[pair] = cutting if pair[0] == first_id else not cutting
                    priorities[pair] = priority
    for pair, cutting in sorted(requests.items()):
        a, b = (doc.GetElement(DB.ElementId(value)) for value in pair)
        result = {u"kind": u"geometry", u"first": pair[0], u"second": pair[1],
                  u"cutting": cutting, u"switched": False, u"status": u"Не восстановлено", u"error": u""}

        def join():
            if not DB.JoinGeometryUtils.AreElementsJoined(doc, a, b):
                DB.JoinGeometryUtils.JoinGeometry(doc, a, b)
            if DB.JoinGeometryUtils.IsCuttingElementInJoin(doc, a, b) != cutting:
                DB.JoinGeometryUtils.SwitchJoinOrder(doc, a, b)
                result[u"switched"] = True

        error = try_change(doc, join, lambda: (
            relation_error(doc, result) or new_wall_position_error(doc, data, mapping)))
        result[u"error"] = error or u""
        result[u"attempt_error"] = error or u""
        if error:
            # A failed SubTransaction was rolled back; no order change survived.
            result[u"switched"] = False
            output.print_md(u"Соединение {} / {} не восстановлено: {}.".format(
                output.linkify(a.Id), output.linkify(b.Id), error))
        else:
            restored_joins += 1
            result[u"status"] = u"Порядок вырезания восстановлен" if result[u"switched"] else u"Соединено"
        data[u"relation_results"].append(result)
    for owner_id, cutter_id in sorted(set(data[u"voids"])):
        cutter = doc.GetElement(DB.ElementId(cutter_id))
        if cutter is None:
            raise ValueError(u"Исчезло вырезающее семейство ID {}.".format(cutter_id))
        for new_id in mapping.get(owner_id, [owner_id]):
            wall = doc.GetElement(DB.ElementId(new_id))
            if not boxes_overlap(bounds(wall), bounds(cutter)):
                continue
            result = {u"kind": u"void", u"first": new_id, u"second": cutter_id,
                      u"status": u"Не восстановлено", u"error": u""}

            def cut():
                if not DB.InstanceVoidCutUtils.InstanceVoidCutExists(wall, cutter):
                    DB.InstanceVoidCutUtils.AddInstanceVoidCut(doc, wall, cutter)

            error = try_change(doc, cut, lambda: (
                relation_error(doc, result) or new_wall_position_error(doc, data, mapping)))
            result[u"error"] = error or u""
            result[u"attempt_error"] = error or u""
            if error:
                output.print_md(u"Вырез {} → {} не восстановлен: {}.".format(
                    output.linkify(cutter.Id), output.linkify(wall.Id), error))
            else:
                restored_voids += 1
                result[u"status"] = u"Вырез восстановлен"
            data[u"relation_results"].append(result)
    return restored_joins, restored_voids


def verify_result(doc, data, mapping, insert_mapping, volume_stage=u"До Commit (проверка участка)",
                  warn_volume_changes=False):
    for old_id, snapshot in data[u"members"].items():
        new_id = mapping[old_id][0]
        wall = doc.GetElement(DB.ElementId(new_id))
        if not isinstance(wall, DB.Wall) or wall.IsStackedWall or wall.IsStackedWallMember:
            raise ValueError(u"Не подтверждена самостоятельная новая стена ID {}.".format(new_id))
        error = wall_position_error(snapshot, wall)
        if error:
            raise ValueError(u"Нарушено положение стены ID {} → {}: {}.".format(
                old_id, new_id, error))
    for value in data[u"neighbors"]:
        if doc.GetElement(DB.ElementId(value)) is None:
            raise ValueError(u"Не сохранился соседний элемент ID {}.".format(value))
    for old_id, new_id in insert_mapping.items():
        element = doc.GetElement(DB.ElementId(new_id))
        snapshot = data[u"inserts"][old_id]
        if element is None or not matches_insert(snapshot, element, mapping[snapshot[u"host"]]):
            raise ValueError(u"Вставка ID {} не сохранилась после восстановления соединений.".format(old_id))
    for (host_id, parent_id), opening_id in data[u"created_openings"].items():
        opening = doc.GetElement(DB.ElementId(opening_id))
        if (not isinstance(opening, DB.Opening) or opening.Host is None
                or id_value(opening.Host.Id) != host_id or not opening.IsRectBoundary):
            raise ValueError(u"Независимый проём ID {} не сохранился в основной стене ID {} "
                             u"(бывшая составная ID {}).".format(opening_id, host_id, parent_id))
    verify_neighbor_volumes(doc, data, stage=volume_stage, warn_only=warn_volume_changes)
    refresh_relation_results(doc, data.get(u"relation_results", []))


def deletion_details(doc, values):
    candidates = set(values)
    for value in list(candidates):
        try:
            element = doc.GetElement(DB.ElementId(value))
            if element is not None:
                candidates.update(id_value(item) for item in element.GetDependentElements(None))
        except Exception:
            pass
    details = {}
    for value in candidates:
        try:
            element = doc.GetElement(DB.ElementId(value))
            if element is None:
                continue
            class_name = element.GetType().Name
            category = element.Category.Name if element.Category else u"—"
            try:
                name = element.Name or u"Без имени"
            except Exception:
                name = u"Без имени"
            details[value] = (class_name, category, name)
        except Exception:
            continue
    return details


def deletion_report_row(doc, output, value, details):
    element_id = DB.ElementId(value)
    link = str(value)
    available = False
    try:
        element = doc.GetElement(element_id)
        available = element is not None and element.IsValidObject
        if available:
            link = output.linkify(element_id)
    except Exception:
        pass
    info = details.get(value)
    if info is None and available:
        info = deletion_details(doc, [value]).get(value)
    class_name, category, name = info or (u"Не определён", u"—", u"—")
    status = u"Доступен после отката" if available else u"ID недоступен после отката пробного удаления"
    return [link, class_name, category, name, status]


def check_deleted_survivors(deleted, protected):
    lost = deleted.intersection(protected)
    if lost:
        raise ValueError(u"Удаление исходных стен затрагивает элементы, которые должны сохраниться: {}.".format(
            u", ".join(str(value) for value in sorted(lost))))


def process(doc, data, output, context):
    context[u"stage"] = u"Копирование всех подстен (включая воздух)"
    kept = sorted(data[u"members"])
    if not kept:
        raise ValueError(u"Нет подстен для разбиения.")
    copy_ids = set(kept)
    for value, snapshot in data[u"inserts"].items():
        if snapshot[u"host"] in kept:
            copy_ids.add(value)
    created_ids = list(DB.ElementTransformUtils.CopyElements(doc, net_ids(sorted(copy_ids)), DB.XYZ.Zero))
    doc.Regenerate()
    new_elements = [doc.GetElement(value) for value in created_ids]
    new_walls = [element for element in new_elements if isinstance(element, DB.Wall)]
    mapping = {}
    used = set()
    context[u"stage"] = u"Сопоставление исходных и новых подстен"
    for value in kept:
        snapshot = data[u"members"][value]
        candidates = [wall for wall in new_walls if id_value(wall.Id) not in used and matches_wall(snapshot, wall)]
        if len(candidates) != 1:
            raise ValueError(u"Подстена ID {}: найдено копий {}, требуется одна.".format(value, len(candidates)))
        wall = candidates[0]
        if wall.IsStackedWall or wall.IsStackedWallMember:
            raise ValueError(u"Копия ID {} не стала самостоятельной стеной.".format(id_value(wall.Id)))
        if restore_copy_orientation(doc, snapshot, wall):
            output.print_md(u"Наружная ориентация копии восстановлена через Wall.Flip: "
                            u"исходная стена {}, новая {}.".format(
                                output.linkify(DB.ElementId(value)), output.linkify(wall.Id)))
        error = wall_position_error(snapshot, wall)
        if error:
            raise ValueError(u"Копия стены ID {} → {} не соответствует исходной: {}.".format(
                value, id_value(wall.Id), error))
        mapping[value] = [id_value(wall.Id)]
        used.add(id_value(wall.Id))
        wall.Pinned = False
    if len(new_walls) != len(kept):
        raise ValueError(u"При копировании появились неожиданные дополнительные стены.")
    for parent, members in data[u"parents"].items():
        mapping[parent] = [new_id for member in members for new_id in mapping[member]]
    context[u"stage"] = u"Проверка переноса дверей, окон и проёмов"
    insert_mapping = {}
    used_inserts = set()
    for value, snapshot in data[u"inserts"].items():
        host_ids = mapping.get(snapshot[u"host"], [])
        candidates = [element for element in new_elements if element is not None
                      and id_value(element.Id) not in used_inserts and matches_insert(snapshot, element, host_ids)]
        if len(candidates) != 1:
            raise ValueError(u"Вставка ID {}: не подтверждено сохранение на новой стене "
                             u"(найдено копий {}).".format(value, len(candidates)))
        insert_mapping[value] = id_value(candidates[0].Id)
        used_inserts.add(id_value(candidates[0].Id))
    context[u"stage"] = u"Предварительная проверка удаления составных стен"
    for value in data[u"parents"]:
        doc.GetElement(DB.ElementId(value)).Pinned = False
    details = deletion_details(doc, set(data[u"parents"]) | set(data[u"members"])
                               | set(data[u"inserts"]) | data[u"owned"]
                               | set(id_value(value) for value in created_ids))
    # Копирование само по себе не должно менять геометрию основной стены.
    context[u"stage"] = u"Проверка объёмов соседних стен после копирования"
    verify_neighbor_volumes(doc, data, stage=u"После копирования и восстановления ориентации")
    context[u"stage"] = u"Пробное удаление и определение утраченных Cut Geometry"
    probe = DB.SubTransaction(doc)
    probe.Start()
    probe_volumes = {}
    try:
        deleted = set(id_value(value) for value in doc.Delete(net_ids(sorted(data[u"parents"]))))
        doc.Regenerate()
        for host_id in data[u"host_volumes"]:
            host = doc.GetElement(DB.ElementId(host_id))
            if host is not None:
                probe_volumes[host_id] = wall_volume(host)
        record_volume_stage(doc, data, u"Пробное удаление (отменяется)", probe_volumes)
    finally:
        if probe.RollBack() != DB.TransactionStatus.RolledBack:
            raise ValueError(u"Не удалось откатить пробное удаление составных стен.")
    doc.Regenerate()
    verify_neighbor_volumes(doc, data, stage=u"После отката общей пробы")
    ambiguous_hosts = ambiguous_lost_cut_hosts(data, probe_volumes)
    individual_volumes = {}
    if ambiguous_hosts:
        context[u"stage"] = u"Уточнение независимых вырезов нескольких составных стен"
        output.print_md(u"Для {} основных стен найдено несколько возможных резчиков. "
                        u"Каждая составная стена будет пробно удалена отдельно.".format(
                            len(ambiguous_hosts)))
        individual_volumes = probe_individual_cut_volumes(doc, data, ambiguous_hosts)
    context[u"stage"] = u"Сопоставление утраченных вырезов с исходными стенами"
    data[u"lost_cuts"] = detect_lost_cut_pairs(data, probe_volumes, individual_volumes)
    for warning in data.get(u"cut_warnings", []):
        output.print_md(u"**Предупреждение:** {}".format(warning))
    data[u"cut_corners"] = {
        (host_id, parent_id): cut_opening_corners(doc, parent_id, host_id)
        for host_id, parent_id in data[u"lost_cuts"]
    }
    output.print_md(u"**Подтверждено отдельных утраченных вырезов:** {}. "
                    u"Для каждого будет создан самостоятельный Opening. "
                    u"В одной основной стене может быть несколько Opening.".format(
                        len(data[u"lost_cuts"])))
    for host_id, parent_id in data[u"lost_cuts"]:
        output.print_md(u"Утрата: обычная стена ID {} / составная ID {} "
                        u"(объём основы при удалении всех выбранных стен {:.6f} → {:.6f} фут³).".format(
                            host_id, parent_id, data[u"host_volumes"][host_id], probe_volumes[host_id]))
    expected = set(data[u"parents"]) | set(data[u"members"]) | set(insert_mapping) | data[u"owned"]
    protected = used | used_inserts | set(data[u"neighbors"])
    protected.update(cutter_id for owner_id, cutter_id in data[u"voids"])
    protected.update(value for value, info in details.items()
                     if value not in expected and info[0] in ("Wall", "FamilyInstance", "Opening"))
    check_deleted_survivors(deleted, protected)
    accompanying = deleted - expected
    if accompanying:
        output.print_md(u"### Сопутствующее удаление зависимостей исходных стен — информационно")
        output.print_table(table_data=[deletion_report_row(doc, output, value, details)
                                      for value in sorted(accompanying)],
                           columns=[u"ID", u"Класс", u"Категория", u"Имя", u"Состояние после проверки"])
    context[u"stage"] = u"Удаление исходных составных стен"
    actual_deleted = set(id_value(value) for value in doc.Delete(net_ids(sorted(data[u"parents"]))))
    check_deleted_survivors(actual_deleted, protected)
    if actual_deleted != deleted:
        output.print_md(u"Сопутствующие ID изменились между пробным и окончательным удалением. "
                        u"Проверяются сохранность новых стен, вставок, соседей и их геометрия.")
    data[u"deleted_dependencies"] = actual_deleted - expected
    data[u"deletion_details"] = details
    doc.Regenerate()
    context[u"stage"] = u"Замена подтверждённых утраченных вырезов"
    record_volume_stage(doc, data, u"После окончательного удаления исходных стен")
    restore_lost_cut_openings(doc, data, output)
    doc.Regenerate()
    context[u"stage"] = u"Проверка геометрии новых стен до соединений"
    preliminary_error = new_wall_position_error(doc, data, mapping)
    if preliminary_error:
        raise ValueError(u"После замены Cut Geometry на Opening: {}".format(preliminary_error))
    context[u"stage"] = (u"Безопасное восстановление торцевых соединений" if RESTORE_WALL_JOINS
                         else u"Пропуск автоматического восстановления соединений стен")
    data[u"join_warnings"] = []
    if not RESTORE_WALL_JOINS:
        output.print_md(u"Автоматическое восстановление соединений геометрии, торцов "
                        u"и порядка участников стен **отключено**. "
                        u"Подтверждённые утраченные вырезы заменяются отдельными Opening.")
    for value in (kept if RESTORE_WALL_JOINS else []):
        new_id = mapping[value][0]
        wall = doc.GetElement(DB.ElementId(new_id))
        snapshot = data[u"members"][value]
        for end, state in enumerate(snapshot[u"ends"]):
            current_end = actual_wall_end(snapshot, wall, end)

            def set_end():
                currently_allowed = DB.WallUtils.IsWallJoinAllowedAtEnd(wall, current_end)
                if state[u"allowed"] and not currently_allowed:
                    DB.WallUtils.AllowWallJoinAtEnd(wall, current_end)
                elif not state[u"allowed"] and currently_allowed:
                    DB.WallUtils.DisallowWallJoinAtEnd(wall, current_end)
                if state[u"allowed"] and wall.Location.get_JoinType(current_end) != state[u"kind"]:
                    wall.Location.set_JoinType(current_end, state[u"kind"])

            error = try_change(doc, set_end, lambda: new_wall_position_error(doc, data, mapping))
            if error:
                warning = (u"Исходный торец {} (текущий {}) новой стены ID {} "
                           u"(исходная ID {}): {}. "
                           u"Изменение торца отменено, исходное положение стен сохранено.".format(
                               end, current_end, new_id, value, error))
                data[u"join_warnings"].append(warning)
                output.print_md(u"**Предупреждение:** {}".format(warning))
    doc.Regenerate()
    context[u"stage"] = (u"Восстановление соединений геометрии и вырезов семейств" if RESTORE_WALL_JOINS
                         else u"Восстановление вырезов семейств без соединения стен")
    joins, voids = restore_relations(doc, data, mapping, output)
    doc.Regenerate()
    context[u"stage"] = (u"Восстановление порядка участников торцевых соединений" if RESTORE_WALL_JOINS
                         else u"Пропуск восстановления порядка торцевых соединений")
    end_targets = [(mapping[value][0], data[u"members"][value][u"ends"],
                    data[u"members"][value]) for value in (kept if RESTORE_WALL_JOINS else [])]
    end_targets.extend((value, snapshot[u"ends"], None)
                        for value, snapshot in data[u"neighbors"].items()
                        if RESTORE_WALL_JOINS and snapshot[u"ends"] is not None)
    for target_id, states, original_snapshot in end_targets:
        wall = doc.GetElement(DB.ElementId(target_id))
        for end, state in enumerate(states):
            current_end = (actual_wall_end(original_snapshot, wall, end)
                           if original_snapshot is not None else end)
            current = list(wall.Location.get_ElementsAtJoin(current_end))
            current_ids = set(id_value(item.Id) for item in current)
            for old_neighbor in state[u"neighbors"]:
                neighbor_ids = mapping.get(old_neighbor, [old_neighbor])
                if target_id in neighbor_ids:
                    continue
                intersecting = [value for value in neighbor_ids
                                if doc.GetElement(DB.ElementId(value)) is not None
                                and boxes_overlap(bounds(wall), bounds(doc.GetElement(DB.ElementId(value))))]
                if intersecting and not current_ids.intersection(intersecting):
                    output.print_md(u"Торцевое соединение стены ID {} с исходным соседом ID {} "
                                    u"не восстановлено; пара будет показана в отчёте.".format(
                                        target_id, old_neighbor))
                if intersecting:
                    matching = current_ids.intersection(intersecting)
                    second_id = min(matching) if matching else intersecting[0]
                    data[u"relation_results"].append({
                        u"kind": u"end", u"first": target_id, u"second": second_id, u"end": current_end,
                        u"status": u"Торцевое соединение подтверждено" if matching else u"Не восстановлено",
                        u"error": u"" if matching else u"Торцевое соединение не найдено.",
                    })
            desired = [new_id for old_id in state[u"order"] for new_id in mapping.get(old_id, [old_id])]
            rank = dict((value, index) for index, value in enumerate(desired))
            reordered = sorted(enumerate(current), key=lambda item: (
                rank.get(id_value(item[1].Id), len(rank)), item[0]))
            if [id_value(item.Id) for item in current] != [id_value(item.Id) for index, item in reordered]:
                array = DB.ElementArray()
                for index, item in reordered:
                    array.Append(item)
                def set_end_order():
                    wall.Location.set_ElementsAtJoin(current_end, array)

                error = try_change(doc, set_end_order,
                                   lambda: new_wall_position_error(doc, data, mapping))
                if error:
                    warning = (u"Порядок торца {} стены ID {} не изменён: {}. "
                               u"Положение новых стен сохранено.".format(current_end, target_id, error))
                    data[u"join_warnings"].append(warning)
                    output.print_md(u"**Предупреждение:** {}".format(warning))
    doc.Regenerate()
    context[u"stage"] = u"Проверка новых стен, проёмов, вставок и штатных соединений"
    verify_result(doc, data, mapping, insert_mapping)
    context[u"stage"] = u"Завершение и проверка новых стен"
    for value in kept:
        wall = doc.GetElement(DB.ElementId(mapping[value][0]))
        snapshot = data[u"members"][value]
        error = wall_position_error(snapshot, wall)
        if error:
            raise ValueError(u"При завершении изменена подстена ID {}: {}.".format(value, error))
        wall.Pinned = snapshot[u"pinned"]
    return mapping, insert_mapping, joins, voids


def sections_from_descriptors(descriptors):
    roots = dict((value, value) for value in descriptors)

    def root(value):
        while roots[value] != value:
            roots[value] = roots[roots[value]]
            value = roots[value]
        return value

    values = sorted(descriptors)
    for index, first_id in enumerate(values):
        first = descriptors[first_id]
        for second_id in values[index + 1:]:
            second = descriptors[second_id]
            connected = (first[u"joined"].intersection(second[u"owned"])
                         or second[u"joined"].intersection(first[u"owned"]))
            overlap = boxes_overlap(first[u"bounds"], second[u"bounds"])
            if connected or overlap:
                first_root, second_root = root(first_id), root(second_id)
                roots[max(first_root, second_root)] = min(first_root, second_root)
    groups = {}
    for value in values:
        groups.setdefault(root(value), []).append(value)
    return sorted(groups.values(), key=lambda group: group[0])


def partition_sections(doc, parent_ids):
    descriptors, errors = {}, {}
    for value in sorted(parent_ids):
        try:
            parent = doc.GetElement(DB.ElementId(value))
            if not isinstance(parent, DB.Wall) or not parent.IsStackedWall:
                raise ValueError(u"Исходная составная стена недоступна.")
            box = bounds(parent)
            if box is None:
                raise ValueError(u"Не получены габариты для выделения независимого участка.")
            owned = set(id_value(item) for item in parent.GetStackedWallMemberIds())
            owned.add(value)
            joined = set()
            for owner_id in sorted(owned):
                owner = doc.GetElement(DB.ElementId(owner_id))
                if owner is None:
                    raise ValueError(u"Не найдена подстена ID {}.".format(owner_id))
                joined.update(id_value(item) for item in DB.JoinGeometryUtils.GetJoinedElements(doc, owner))
                if isinstance(owner.Location, DB.LocationCurve):
                    for state in end_snapshot(owner):
                        joined.update(state[u"neighbors"])
            descriptors[value] = {u"owned": owned, u"joined": joined, u"bounds": box}
        except Exception as error:
            errors[value] = u"{}".format(error)
    return sections_from_descriptors(descriptors), errors


def run_section(doc, output, parent_ids, section_number):
    context = {u"stage": u"Подготовка участка"}
    transaction = None
    group = None
    data = None
    try:
        parents = [doc.GetElement(DB.ElementId(value)) for value in parent_ids]
        if any(not isinstance(parent, DB.Wall) or not parent.IsStackedWall for parent in parents):
            raise ValueError(u"Не все исходные стены участка доступны перед обработкой.")
        output.print_md(u"## Участок {}".format(section_number))
        output.print_table(table_data=[[output.linkify(parent.Id), type_name(doc, parent)] for parent in parents],
                           columns=[u"Исходная составная стена", u"Тип"])
        context[u"stage"] = u"Сохранение исходных подстен и встроенных вырезов"
        data = capture(doc, parents, output)
        group = DB.TransactionGroup(doc, u"Умное разбиение стен — участок {}".format(section_number))
        group.Start()
        transaction = DB.Transaction(doc, u"Разбиение стен участка {}".format(section_number))
        transaction.Start()
        mapping, insert_mapping, joins, voids = process(doc, data, output, context)
        record_volume_stage(doc, data, u"Непосредственно перед Commit")
        context[u"stage"] = u"Подтверждение итоговой транзакции"
        if transaction.Commit() != DB.TransactionStatus.Committed:
            raise ValueError(u"Revit не подтвердил разбиение.")
        context[u"stage"] = u"Проверка результата после подтверждения транзакции"
        verify_result(doc, data, mapping, insert_mapping, volume_stage=u"После Commit", warn_volume_changes=True)
        if group.Assimilate() != DB.TransactionStatus.Committed:
            raise ValueError(u"Revit не подтвердил группу транзакций.")
    except Exception as error:
        error_trace = traceback.format_exc()
        rollback_errors = []
        try:
            if transaction and transaction.GetStatus() == DB.TransactionStatus.Started:
                transaction.RollBack()
        except Exception as rollback_error:
            rollback_errors.append(u"Транзакция: {}".format(rollback_error))
        try:
            if group:
                group_status = group.GetStatus()
                if group_status == DB.TransactionStatus.Started:
                    if group.RollBack() != DB.TransactionStatus.RolledBack:
                        rollback_errors.append(u"Группа транзакций не подтвердила откат.")
                elif group_status != DB.TransactionStatus.RolledBack:
                    rollback_errors.append(u"Состояние группы транзакций {} не подтверждает откат.".format(group_status))
        except Exception as rollback_error:
            rollback_errors.append(u"Группа транзакций: {}".format(rollback_error))
        output.print_md(u"**Участок {} не разобран. Этап: {}. Причина: {}**".format(
            section_number, context[u"stage"], error))
        output.print_code(error_trace)
        if data:
            print_volume_diagnostics(doc, output, data)
            output.print_table(table_data=[[output.linkify(DB.ElementId(value)), name]
                                          for value, name in sorted(data[u"labels"].items())],
                               columns=[u"Исходный ID", u"Тип стены"])
            if data[u"relation_results"]:
                output.print_md(u"### Попытки восстановления соединений — изменения отменены")
                print_relation_results(doc, output, data[u"relation_results"], cancelled=True)
        if rollback_errors:
            output.print_md(u"**Не подтверждён откат участка: {}. Дальнейшая обработка остановлена.**".format(
                u"; ".join(rollback_errors)))
        return {u"success": False, u"parents": parent_ids, u"section": section_number,
                u"rollback_ok": not rollback_errors, u"error": u"{}: {}".format(context[u"stage"], error)}
    rows = []
    for value, snapshot in sorted(data[u"members"].items()):
        rows.append([str(value), snapshot[u"name"],
                     output.linkify(DB.ElementId(mapping[value][0])) if mapping[value] else u"—",
                     u"Самостоятельная стена (IFC без изменений)"])
    output.print_md(u"### Разбиение выполнено")
    output.print_table(table_data=rows, columns=[u"Старый ID", u"Тип", u"Новый ID", u"Результат"])
    volume_changes = data.get(u"final_volume_changes", [])
    if volume_changes:
        output.print_md(u"### Предупреждение: объёмы изменились после Commit — участок сохранён")
        output.print_table(table_data=[[
            element_link(doc, output, value), u"{:.6f}".format(before), u"{:.6f}".format(after),
            u"{:+.6f}".format(after - before), u"{:+.3f}".format((after - before) * 28.316846592),
        ] for value, before, after in volume_changes],
            columns=[u"Стена ID", u"До, фут³", u"После, фут³", u"Разница, фут³", u"Разница, л"])
        before_total, after_total = data[u"final_volume_totals"]
        output.print_md(u"Сумма объёмов **контролируемых соседних стен**: {:.6f} → {:.6f} фут³. "
                        u"Разница: {:+.3f} л. {}. Результат оставлен для ручной проверки.".format(
                            before_total, after_total, (after_total - before_total) * 28.316846592,
                            u"Сумма сохранена в пределах допуска" if same_volume(before_total, after_total)
                            else u"Изменилась также суммарная величина"))
        print_volume_diagnostics(doc, output, data)
    output.print_md(u"### Проверка вырезов Cut Geometry")
    output.print_md(u"При пробном удалении утрачено и заменено отдельными проёмами: **{}**. "
                    u"Изменения объёма не отменяют участок.".format(len(data[u"created_openings"])))
    warnings = data.get(u"cut_warnings", []) + data.get(u"volume_warnings", [])
    if warnings:
        output.print_md(u"### Требуется ручная проверка — участок сохранён")
        for warning in warnings:
            output.print_md(u"- {}".format(warning))
    if data[u"created_openings"]:
        output.print_md(u"### Замена утраченного Cut Geometry независимыми проёмами")
        output.print_table(table_data=[
            [output.linkify(DB.ElementId(host_id)), str(parent_id),
             output.linkify(DB.ElementId(opening_id)), u"Проём создан и подтверждён"]
            for (host_id, parent_id), opening_id in sorted(data[u"created_openings"].items())],
            columns=[u"Основная стена", u"Старая составная", u"Новый Opening", u"Результат"])
    if insert_mapping:
        output.print_table(table_data=[[str(old_id), output.linkify(DB.ElementId(new_id))]
                                      for old_id, new_id in sorted(insert_mapping.items())],
                           columns=[u"Старый ID вставки", u"Новый ID вставки"])
    if data.get(u"deleted_dependencies"):
        output.print_md(u"### Фактически удалённые сопутствующие зависимости")
        output.print_table(table_data=[[str(value)] + list(data[u"deletion_details"].get(
            value, (u"Не определён", u"—", u"—"))) for value in sorted(data[u"deleted_dependencies"])],
                           columns=[u"Удалённый ID", u"Класс", u"Категория", u"Имя"])
    if data.get(u"join_warnings"):
        output.print_md(u"### Ограничения восстановления торцевых соединений")
        output.print_md(u"Пропущено небезопасных изменений: **{}**. "
                        u"Стены не сдвигались ради восстановления торцов; "
                        u"проверьте перечисленные ID.".format(len(data[u"join_warnings"])))
        for warning in data[u"join_warnings"]:
            output.print_md(u"- {}".format(warning))
    output.print_md(u"### Соединения и порядок вырезания — фактическое состояние")
    if not RESTORE_WALL_JOINS:
        output.print_md(u"Восстановление соединений стен отключено. "
                        u"В таблице учитываются только восстановленные вырезы семейств, если они были.")
    print_relation_results(doc, output, data[u"relation_results"])
    joins = sum(result[u"kind"] == u"geometry" and not result[u"error"] for result in data[u"relation_results"])
    voids = sum(result[u"kind"] == u"void" and not result[u"error"] for result in data[u"relation_results"])
    failed = sum(bool(result[u"error"]) for result in data[u"relation_results"])
    output.print_md(u"Подтверждено соединений геометрии: {}. Вырезов семейств: {}. "
                    u"Пар с ошибками: {}.".format(joins, voids, failed))
    return {u"success": True, u"parents": parent_ids, u"section": section_number,
            u"walls": len(data[u"members"]), u"openings": len(data[u"created_openings"]),
            u"failed_relations": failed, u"volume_warnings": len(volume_changes),
            u"warning_ids": [value for value, before, after in volume_changes], u"error": u""}


def main():
    doc = revit.doc
    output = script.get_output()
    try:
        if doc is None or doc.IsFamilyDocument:
            forms.alert(u"Откройте проект и выделите составные стены.")
            return
        parent_ids, ignored = set(), []
        for selected_id in revit.uidoc.Selection.GetElementIds():
            element = doc.GetElement(selected_id)
            if isinstance(element, DB.Wall) and element.IsStackedWallMember:
                element = doc.GetElement(element.StackedWallOwnerId)
            if isinstance(element, DB.Wall) and element.IsStackedWall:
                parent_ids.add(id_value(element.Id))
            else:
                ignored.append(selected_id)
        if not parent_ids:
            forms.alert(u"Выделите составные стены (Stacked Wall) или их подстены.")
            return
        sections, preparation_errors = partition_sections(doc, parent_ids)
        output.print_md(u"# Умное разбиение стен по независимым участкам")
        output.print_md(u"Выбрано составных стен: {}. Независимых участков: {}. "
                        u"Ошибок подготовки: {}. Других выделенных элементов: {}.".format(
                            len(parent_ids), len(sections), len(preparation_errors), len(ignored)))
        output.print_md(u"Автовосстановление соединений стен: **{}**.".format(
            u"включено" if RESTORE_WALL_JOINS else u"отключено"))
        if sections and not forms.alert(u"Обработать составных стен: {}?\nНезависимых участков: {}.\n\n"
                                       u"Каждый участок сохраняется отдельно. При ошибке откатывается "
                                       u"только этот участок, остальные обрабатываются дальше.\n"
                                       u"Сохраняются все подстены, включая воздух. "
                                       u"Утраченные вырезы заменяются Opening. IFC-параметры не меняются.\n"
                                       u"Изменение объёма после Commit — предупреждение без отката; "
                                       u"результат можно проверить вручную.".format(
                                           len(parent_ids) - len(preparation_errors), len(sections)),
                                       yes=True, no=True, title=u"Разбиение по участкам"):
            return
    except Exception as error:
        forms.alert(u"Не удалось подготовить участки:\n{}".format(error))
        return
    results = [{u"success": False, u"parents": [value], u"section": u"—",
                u"rollback_ok": True, u"not_started": True, u"error": error}
               for value, error in sorted(preparation_errors.items())]
    for index, section in enumerate(sections, 1):
        result = run_section(doc, output, section, index)
        results.append(result)
        output.update_progress(index, len(sections))
        if not result[u"success"] and not result[u"rollback_ok"]:
            results.extend({u"success": False, u"parents": pending, u"section": number,
                            u"not_started": True, u"error": u"Остановка после неподтверждённого отката."}
                           for number, pending in enumerate(sections[index:], index + 1))
            break
    output.print_md(u"## Итог по участкам")
    output.print_table(table_data=[[
        str(result[u"section"]),
        u", ".join(element_link(doc, output, value) for value in result[u"parents"]),
        (u"Разобран с предупреждением" if result.get(u"volume_warnings") else u"Разобран")
        if result[u"success"] else u"Не обработан" if result.get(u"not_started")
        else u"Откатан" if result[u"rollback_ok"] else u"Откат не подтверждён",
        u"Изменились объёмы стен ID {}. Результат сохранён.".format(
            u", ".join(str(value) for value in result[u"warning_ids"]))
        if result.get(u"volume_warnings") else result[u"error"],
    ] for result in results], columns=[u"Участок", u"Исходные составные стены", u"Результат", u"Причина"])
    succeeded = sum(len(result[u"parents"]) for result in results if result[u"success"])
    wall_count = sum(result.get(u"walls", 0) for result in results if result[u"success"])
    opening_count = sum(result.get(u"openings", 0) for result in results if result[u"success"])
    warning_count = sum(bool(result.get(u"volume_warnings")) for result in results if result[u"success"])
    forms.alert(u"Разобрано составных стен: {}. Не разобрано: {}.\n"
                u"Новых стен: {}. Новых проёмов: {}.\n"
                u"Сохранено участков с предупреждениями по объёму: {}. Проверьте их вручную.\n"
                u"Ошибочные участки сохранены в исходном состоянии при подтверждённом откате.\n"
                u"Причины и диагностика до/после Commit — в отчёте.".format(
                    succeeded, len(parent_ids) - succeeded, wall_count, opening_count, warning_count))


if __name__ == "__main__":
    main()
