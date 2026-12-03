# -*- coding: utf-8 -*-
import re

from pyrevit import revit, DB, forms, script
from Autodesk.Revit.DB.Architecture import Room
from System.Collections.Generic import List


doc = revit.doc
output = script.get_output()
TITLE = u"Копирование помещений по этажам"


def rollback(transaction):
    try:
        if transaction.GetStatus() == DB.TransactionStatus.Started:
            transaction.RollBack()
    except Exception:
        pass


def get_plan(plans, level_id, phase_id):
    for plan in plans:
        try:
            phase = plan.get_Parameter(DB.BuiltInParameter.VIEW_PHASE)
            if (plan.GenLevel.Id == level_id and phase is not None
                    and phase.AsElementId() == phase_id):
                return plan
        except Exception:
            continue
    return None


def copy_room(room, target_level, floor, plans, occupied):
    subtransaction = None
    old_number = u"?"
    new_number = u"—"
    try:
        old_number = room.Number or u""
        parts = old_number.split(u".", 1)
        if len(parts) != 2 or not re.match(r"^-?\d+$", parts[0]) or not parts[1]:
            raise ValueError(u"Номер должен иметь вид 4.3.23 или 4.5.23.")
        new_number = u"{}.{}".format(floor, parts[1])
        if room.LevelId == target_level.Id:
            raise ValueError(u"Помещение уже на целевом уровне.")
        if room.Location is None or room.Area <= 0:
            raise ValueError(u"Помещение не размещено или не замкнуто.")
        phase_id = room.get_Parameter(DB.BuiltInParameter.ROOM_PHASE).AsElementId()
        key = (phase_id, new_number)
        if key in occupied:
            raise ValueError(u"Этот номер уже есть на целевом уровне в той же фазе.")
        source_plan = get_plan(plans, room.LevelId, phase_id)
        target_plan = get_plan(plans, target_level.Id, phase_id)
        if source_plan is None or target_plan is None:
            raise ValueError(u"Нужны планы исходного и целевого уровня с фазой помещения.")

        subtransaction = DB.SubTransaction(doc)
        subtransaction.Start()
        ids = List[DB.ElementId]()
        ids.Add(room.Id)
        copied_ids = DB.ElementTransformUtils.CopyElements(
            source_plan, ids, target_plan, None, DB.CopyPasteOptions())
        copies = []
        for element_id in copied_ids:
            element = doc.GetElement(element_id)
            if isinstance(element, Room):
                copies.append(element)
        if len(copies) != 1:
            raise ValueError(u"Revit не создал одну копию помещения.")
        copied = copies[0]
        if copied.LevelId != target_level.Id:
            raise ValueError(u"Revit не привязал копию к целевому уровню.")
        copied.Number = new_number
        doc.Regenerate()
        copied_phase = copied.get_Parameter(DB.BuiltInParameter.ROOM_PHASE).AsElementId()
        if copied_phase != phase_id or copied.Number != new_number:
            raise ValueError(u"Не удалось сохранить фазу или назначить номер.")
        if copied.Area <= 0:
            raise ValueError(u"На целевом уровне нет замкнутого контура помещения.")
        if subtransaction.Commit() != DB.TransactionStatus.Committed:
            raise ValueError(u"Revit отменил копирование помещения.")
        occupied.add(key)
        return {u"status": u"updated", u"source": old_number,
                u"target": new_number, u"reason": u"Скопировано"}
    except Exception as error:
        if subtransaction is not None:
            rollback(subtransaction)
        return {u"status": u"skipped", u"source": old_number,
                u"target": new_number, u"reason": u"{}".format(error)}


def main():
    try:
        rooms = []
        for element_id in revit.uidoc.Selection.GetElementIds():
            element = doc.GetElement(element_id)
            if isinstance(element, Room):
                rooms.append(element)
        if not rooms:
            forms.alert(u"Сначала выделите помещения в модели и запустите кнопку.",
                        title=TITLE)
            return
        levels = sorted(DB.FilteredElementCollector(doc).OfClass(DB.Level),
                        key=lambda level: level.Elevation)
        level_items = dict((level.Name, level) for level in levels)
        plans = []
        for plan in DB.FilteredElementCollector(doc).OfClass(DB.ViewPlan):
            try:
                if not plan.IsTemplate and plan.ViewType == DB.ViewType.FloorPlan:
                    plans.append(plan)
            except Exception:
                continue
    except Exception as error:
        forms.alert(u"Не удалось получить помещения и уровни:\n{}".format(error),
                    title=TITLE)
        return

    selected = forms.SelectFromList.show(
        [level.Name for level in levels], title=u"Целевые уровни",
        button_name=u"Копировать на выбранные уровни", multiselect=True)
    if not selected:
        return
    targets = []
    for level_name in selected:
        match = re.match(u"^\\s*Ур\\.?\\s*(-?\\d+)\\s*$", level_name, re.IGNORECASE)
        floor = match.group(1) if match else forms.ask_for_string(
            prompt=u"Этаж для уровня «{}» (например, 5):".format(level_name),
            title=TITLE)
        if floor is None:
            return
        floor = floor.strip()
        if not re.match(r"^-?\d+$", floor):
            forms.alert(u"Номер этажа должен быть целым числом.", title=TITLE)
            return
        targets.append((level_name, level_items[level_name], floor))

    transaction = None
    results = []
    try:
        occupied_by_level = dict((level.Id, set()) for name, level, floor in targets)
        for room in DB.FilteredElementCollector(doc).OfCategory(
                DB.BuiltInCategory.OST_Rooms).WhereElementIsNotElementType():
            if room.LevelId in occupied_by_level:
                phase_id = room.get_Parameter(DB.BuiltInParameter.ROOM_PHASE).AsElementId()
                occupied_by_level[room.LevelId].add((phase_id, room.Number))
        transaction = DB.Transaction(doc, TITLE)
        transaction.Start()
        for level_name, target_level, floor in targets:
            occupied = occupied_by_level[target_level.Id]
            for room in rooms:
                result = copy_room(room, target_level, floor, plans, occupied)
                result[u"level"] = level_name
                results.append(result)
        if transaction.Commit() != DB.TransactionStatus.Committed:
            raise ValueError(u"Revit отменил транзакцию. Копии не сохранены.")
    except Exception as error:
        if transaction is not None:
            rollback(transaction)
        forms.alert(u"Копирование отменено:\n{}".format(error), title=TITLE)
        return

    count = sum(1 for result in results if result[u"status"] == u"updated")
    output.print_md(u"## Копирование помещений")
    output.print_md(u"Уровни: **{}**. Скопировано: **{}**. Пропущено: **{}**.".format(
        u", ".join(selected), count, len(results) - count))
    output.print_table(
        table_data=[[result[u"level"], result[u"source"], result[u"target"], result[u"reason"]]
                    for result in results],
        columns=[u"Уровень", u"Исходный номер", u"Новый номер", u"Результат"])


if __name__ == u"__main__":
    main()
