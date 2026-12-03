# -*- coding: utf-8 -*-
from pyrevit import revit, DB, forms, script


PARAM_NAME = u"СВОР_Позиция"
WORKSET_NAME = u"999_Исключить для проверки"

doc = revit.doc
output = script.get_output()


def normalize_for_compare(value):
    return (value or u"").strip()


def matches_position(element):
    try:
        parameters = element.GetParameters(PARAM_NAME)
        for parameter in parameters:
            if not parameter.HasValue:
                continue
            if parameter.StorageType == DB.StorageType.String:
                if normalize_for_compare(parameter.AsString()) == u"999":
                    return True
            elif parameter.StorageType == DB.StorageType.Integer:
                if parameter.AsInteger() == 999:
                    return True
            elif parameter.StorageType == DB.StorageType.Double:
                if abs(parameter.AsDouble() - 999.0) < 0.000000001:
                    return True
    except Exception:
        return False
    return False


def rollback(transaction):
    if transaction is None:
        return
    try:
        if transaction.GetStatus() == DB.TransactionStatus.Started:
            transaction.RollBack()
    except Exception:
        pass


def outermost_group(element):
    group = None
    visited = set()
    while True:
        group_id = element.GroupId
        if group_id == DB.ElementId.InvalidElementId:
            return group
        key = group_id.ToString()
        if key in visited:
            raise RuntimeError(u"Обнаружена циклическая вложенность групп.")
        visited.add(key)
        group = doc.GetElement(group_id)
        if group is None or not isinstance(group, DB.Group):
            raise RuntimeError(u"Не удалось получить содержащую элемент группу.")
        element = group


def move_element(element_id, workset_id):
    subtransaction = None
    try:
        element = doc.GetElement(element_id)
        if element is None:
            raise RuntimeError(u"Элемент больше не существует.")
        if isinstance(element, DB.Group):
            raise RuntimeError(u"Параметр задан самой группе: группа пропущена.")
        if element.WorksetId == workset_id:
            return {u"status": u"already_ok", u"groups": 0, u"reason": None}
        subtransaction = DB.SubTransaction(doc)
        subtransaction.Start()
        group_count = 0
        while True:
            element = doc.GetElement(element_id)
            if element is None:
                raise RuntimeError(u"Элемент недоступен после разгруппирования.")
            group = outermost_group(element)
            if group is None:
                break
            if group.Pinned:
                group.Pinned = False
            group.UngroupMembers()
            doc.Regenerate()
            group_count += 1
        parameter = element.get_Parameter(DB.BuiltInParameter.ELEM_PARTITION_PARAM)
        if parameter is None or parameter.IsReadOnly:
            raise RuntimeError(u"Рабочий набор недоступен для изменения.")
        try:
            target_value = workset_id.Value
        except AttributeError:
            target_value = workset_id.IntegerValue
        if not parameter.Set(int(target_value)):
            raise RuntimeError(u"Revit отказал в изменении рабочего набора.")
        doc.Regenerate()
        if element.WorksetId != workset_id:
            raise RuntimeError(u"Рабочий набор элемента не изменился.")
        if subtransaction.Commit() != DB.TransactionStatus.Committed:
            raise RuntimeError(u"Изменения элемента не подтверждены.")
        return {u"status": u"updated", u"groups": group_count, u"reason": None}
    except Exception as error:
        rollback(subtransaction)
        return {u"status": u"skipped", u"groups": 0, u"reason": u"{}".format(error)}


def report(results):
    updated = sum(1 for _, result in results if result[u"status"] == u"updated")
    already_ok = sum(1 for _, result in results if result[u"status"] == u"already_ok")
    groups = sum(result[u"groups"] for _, result in results)
    output.print_md(u"## Исключение элементов с позицией 999")
    output.print_md(
        u"Перенесено: **{}**. Уже в наборе: **{}**. "
        u"Разгруппировано экземпляров групп: **{}**.".format(updated, already_ok, groups)
    )
    rows = []
    for element_id, result in results:
        if result[u"status"] == u"skipped":
            try:
                reference = output.linkify(element_id)
            except Exception:
                reference = u"{}".format(element_id)
            rows.append([reference, result[u"reason"]])
    if rows:
        output.print_table(table_data=rows, columns=[u"Пропущенный элемент", u"Причина"])
    forms.alert(
        u"Перенесено: {}.\nУже в наборе: {}.\nПропущено: {}.\n"
        u"Разгруппировано групп: {}.\n\nПодробности — в отчёте pyRevit.".format(
            updated, already_ok, len(rows), groups
        ),
        title=u"999 — исключить из проверки",
    )


def main():
    transaction = None
    try:
        if doc is None or doc.IsFamilyDocument or not doc.IsWorkshared:
            forms.alert(u"Откройте проект с включёнными рабочими наборами.")
            return
        if doc.IsReadOnly:
            forms.alert(u"Документ открыт только для чтения.")
            return
        element_ids = []
        grouped_count = 0
        collector = DB.FilteredElementCollector(doc).WhereElementIsNotElementType()
        for element in collector:
            if matches_position(element):
                try:
                    element_ids.append(element.Id)
                    if element.GroupId != DB.ElementId.InvalidElementId:
                        grouped_count += 1
                except Exception:
                    continue
        if not element_ids:
            forms.alert(u"Элементы с параметром экземпляра СВОР_Позиция = 999 не найдены.")
            return
        confirmed = forms.alert(
            u"Найдено элементов: {}. Из них в группах: {}.\n\n"
            u"Целевой рабочий набор:\n{}\n\n"
            u"Группы, мешающие переносу, будут разгруппированы, включая внешние "
            u"и вложенные. Все остальные участники этих групп также потеряют "
            u"связь с группой, но не будут перенесены в целевой набор.\n"
            u"Закрепление разгруппируемых групп будет снято.\n\n"
            u"Рекомендуется заранее сохранить резервную копию. Продолжить?".format(
                len(element_ids), grouped_count, WORKSET_NAME
            ),
            title=u"999 — разгруппирование и перенос",
            yes=True,
            no=True,
        )
        if not confirmed:
            return
        transaction = DB.Transaction(doc, u"999 — исключить из проверки")
        transaction.Start()
        workset = None
        for candidate in DB.FilteredWorksetCollector(doc).OfKind(DB.WorksetKind.UserWorkset):
            if candidate.Name == WORKSET_NAME:
                workset = candidate
                break
        if workset is None:
            workset = DB.Workset.Create(doc, WORKSET_NAME)
        workset_id = workset.Id
        results = []
        for element_id in element_ids:
            results.append((element_id, move_element(element_id, workset_id)))
        if transaction.Commit() != DB.TransactionStatus.Committed:
            raise RuntimeError(u"Revit не подтвердил транзакцию. Перенос не выполнен.")
    except Exception as error:
        rollback(transaction)
        forms.alert(u"Операция не завершена:\n{}".format(error))
        return
    report(results)


if __name__ == u"__main__":
    main()
