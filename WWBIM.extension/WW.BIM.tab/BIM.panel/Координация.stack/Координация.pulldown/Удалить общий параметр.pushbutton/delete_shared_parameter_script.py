# -*- coding: utf-8 -*-
from pyrevit import revit, DB, forms, script


def main():
    doc = revit.doc
    try:
        if doc is None or doc.IsFamilyDocument:
            forms.alert(u"Откройте документ проекта.")
            return
        parameters = {}
        for parameter in DB.FilteredElementCollector(doc).OfClass(DB.SharedParameterElement):
            label = u"{} | GUID: {} | ID: {}".format(
                parameter.Name, parameter.GuidValue, parameter.Id.IntegerValue)
            parameters[label] = parameter
    except Exception as error:
        forms.alert(u"Не удалось получить общие параметры:\n{}".format(error))
        return

    if not parameters:
        forms.alert(u"В проекте нет общих параметров.")
        return
    selected = forms.SelectFromList.show(
        sorted(parameters),
        title=u"Удалить общий параметр из проекта",
        button_name=u"Выбрать параметр",
        multiselect=False,
        width=950)
    if not selected:
        return
    transaction = None
    try:
        parameter = parameters[selected]
        guid = parameter.GuidValue
        parameter_id = parameter.Id
        transaction = DB.Transaction(doc, u"Проверить удаление общего параметра")
        transaction.Start()
        deleted_ids = list(doc.Delete(parameter_id))
        doc.Regenerate()
        if transaction.RollBack() != DB.TransactionStatus.RolledBack:
            raise Exception(u"Не удалось откатить предварительную проверку.")
    except Exception as error:
        try:
            if transaction and transaction.GetStatus() == DB.TransactionStatus.Started:
                transaction.RollBack()
        except Exception:
            pass
        forms.alert(u"Не удалось проверить удаление:\n{}".format(error))
        return

    output = script.get_output()
    output.print_md(u"## Предварительная проверка удаления параметра")
    output.print_md(u"Проверочная транзакция отменена. Изменения не сохранены.")
    rows = []
    for element_id in deleted_ids:
        try:
            element = doc.GetElement(element_id)
            name = element.Name if element else u"Элемент недоступен"
            category = element.Category.Name if element and element.Category else u"—"
        except Exception:
            name, category = u"Не удалось прочитать имя", u"—"
        rows.append([
            output.linkify(element_id), name, category,
            u"Выбранный параметр" if element_id == parameter_id else u"Зависимый элемент"])
    output.print_table(
        table_data=rows,
        columns=[u"ID (ссылка)", u"Имя", u"Категория", u"Причина удаления"])

    expected_ids = set(element_id.IntegerValue for element_id in deleted_ids)
    if not forms.alert(
            u"Удалить выбранный параметр:\n{}\n\n"
            u"Всего будет удалено элементов: {} (включая параметр).\n"
            u"Список с кликабельными ID показан в окне отчёта.\n\n"
            u"Значения параметра проекта будут потеряны. "
            u"Его использование в спецификациях и фильтрах может измениться.\n"
            u"Параметры внутри семейств останутся без изменений.\n\n"
            u"Удалить параметр и сопутствующие элементы из отчёта?".format(
                selected, len(deleted_ids)),
            title=u"Удаление общего параметра", yes=True, no=True):
        return

    transaction = None
    try:
        transaction = DB.Transaction(doc, u"Удалить общий параметр")
        transaction.Start()
        deleted = doc.Delete(parameter_id)
        if set(element_id.IntegerValue for element_id in deleted) != expected_ids:
            raise Exception(u"Список удаляемых элементов изменился относительно отчёта. "
                            u"Операция отменена; запустите проверку повторно.")
        doc.Regenerate()
        if DB.SharedParameterElement.Lookup(doc, guid) is not None:
            raise Exception(u"Общий параметр с этим GUID остался в проекте.")
        if transaction.Commit() != DB.TransactionStatus.Committed:
            raise Exception(u"Revit не подтвердил удаление.")
    except Exception as error:
        try:
            if transaction and transaction.GetStatus() == DB.TransactionStatus.Started:
                transaction.RollBack()
        except Exception:
            pass
        forms.alert(u"Не удалось удалить параметр:\n{}".format(error))
        return

    output.print_md(u"**Удаление выполнено. Удалено элементов: {}.**".format(len(deleted_ids)))
    forms.alert(u"Общий параметр удалён из проекта:\n{}\n\n"
                u"Удалено элементов: {}. Список сохранён в отчёте.".format(
                    selected, len(deleted_ids)))


if __name__ == "__main__":
    main()
