# -*- coding: utf-8 -*-
from __future__ import print_function, division

from pyrevit import revit, DB, forms
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
from Autodesk.Revit.Exceptions import OperationCanceledException


doc = revit.doc
uidoc = revit.uidoc


def get_excluded_parameter_ids():
    result = set()
    for name in (u"ELEM_FAMILY_AND_TYPE_PARAM", u"ELEM_FAMILY_PARAM", u"ELEM_TYPE_PARAM"):
        try:
            builtin_parameter = getattr(DB.BuiltInParameter, name)
            result.add(DB.ElementId(builtin_parameter).IntegerValue)
        except Exception:
            pass
    return result


EXCLUDED_PARAMETER_IDS = get_excluded_parameter_ids()


class ParameterElementFilter(ISelectionFilter):
    def AllowElement(self, element):
        try:
            return element.Category is not None and not isinstance(element, DB.ElementType) and \
                element.Parameters is not None and element.Parameters.Size > 0
        except Exception:
            return False

    def AllowReference(self, reference, position):
        return False


class TargetFilter(ParameterElementFilter):
    def __init__(self, source_id, type_mode):
        self.source_id = source_id
        self.type_mode = type_mode

    def AllowElement(self, element):
        try:
            if not ParameterElementFilter.AllowElement(self, element):
                return False
            if element.Id.IntegerValue == self.source_id:
                return False
            if self.type_mode:
                return isinstance(element, DB.FamilyInstance)
            return True
        except Exception:
            return False

    def AllowReference(self, reference, position):
        return False


def get_parameter_id(parameter):
    try:
        return parameter.Id.IntegerValue
    except Exception:
        return None


def get_parameter_key(parameter):
    try:
        return (parameter.Definition.Name, parameter.StorageType)
    except Exception:
        return None


def compatible_parameters(source_parameter, target_parameter):
    try:
        if source_parameter.StorageType != target_parameter.StorageType:
            return False
        if source_parameter.StorageType in (DB.StorageType.Double, DB.StorageType.Integer):
            try:
                return source_parameter.Definition.GetDataType() == target_parameter.Definition.GetDataType()
            except Exception:
                return source_parameter.Definition.ParameterType == target_parameter.Definition.ParameterType
        return True
    except Exception:
        return False


def collect_target_parameters(element):
    by_id = {}
    by_key = {}
    duplicate_keys = set()

    try:
        parameters = element.Parameters
    except Exception:
        parameters = []

    for parameter in parameters:
        parameter_id = get_parameter_id(parameter)
        if parameter_id is not None:
            by_id[parameter_id] = parameter

        key = get_parameter_key(parameter)
        if key is None:
            continue
        if key in by_key:
            duplicate_keys.add(key)
        else:
            by_key[key] = parameter

    for key in duplicate_keys:
        try:
            del by_key[key]
        except Exception:
            pass

    return by_id, by_key


def find_target_parameter(source_parameter, by_id, by_key):
    parameter_id = get_parameter_id(source_parameter)
    if parameter_id is not None and parameter_id in by_id:
        return by_id[parameter_id]

    key = get_parameter_key(source_parameter)
    if key is not None:
        return by_key.get(key)
    return None


def values_equal(source_parameter, target_parameter):
    try:
        storage_type = source_parameter.StorageType
        if storage_type != target_parameter.StorageType:
            return False
        if storage_type == DB.StorageType.String:
            return (source_parameter.AsString() or u"") == (target_parameter.AsString() or u"")
        if storage_type == DB.StorageType.Double:
            return abs(source_parameter.AsDouble() - target_parameter.AsDouble()) < 1e-9
        if storage_type == DB.StorageType.Integer:
            return source_parameter.AsInteger() == target_parameter.AsInteger()
        if storage_type == DB.StorageType.ElementId:
            return source_parameter.AsElementId().IntegerValue == target_parameter.AsElementId().IntegerValue
    except Exception:
        return False
    return False


def set_parameter_value(source_parameter, target_parameter):
    try:
        if target_parameter.IsReadOnly:
            return u"readonly"
        if source_parameter.StorageType != target_parameter.StorageType:
            return u"storage_mismatch"
        if values_equal(source_parameter, target_parameter):
            return u"unchanged"

        storage_type = source_parameter.StorageType
        if storage_type == DB.StorageType.String:
            target_parameter.Set(source_parameter.AsString() or u"")
        elif storage_type == DB.StorageType.Double:
            target_parameter.Set(source_parameter.AsDouble())
        elif storage_type == DB.StorageType.Integer:
            target_parameter.Set(source_parameter.AsInteger())
        elif storage_type == DB.StorageType.ElementId:
            target_parameter.Set(source_parameter.AsElementId())
        else:
            return u"unsupported"
        return u"updated"
    except Exception:
        return u"error"


def copy_parameters(source, target, cross_family=False):
    result = {
        u"updated": 0,
        u"unchanged": 0,
        u"skipped": 0,
        u"errors": 0,
    }
    by_id, by_key = collect_target_parameters(target)

    try:
        source_parameters = source.Parameters
    except Exception:
        source_parameters = []

    for source_parameter in source_parameters:
        if get_parameter_id(source_parameter) in EXCLUDED_PARAMETER_IDS:
            result[u"skipped"] += 1
            continue
        try:
            if not source_parameter.HasValue:
                result[u"skipped"] += 1
                continue
        except Exception:
            result[u"skipped"] += 1
            continue

        target_parameter = find_target_parameter(source_parameter, by_id, by_key)
        if target_parameter is None:
            result[u"skipped"] += 1
            continue

        if not compatible_parameters(source_parameter, target_parameter):
            result[u"skipped"] += 1
            continue
        if cross_family and source_parameter.StorageType == DB.StorageType.ElementId:
            result[u"skipped"] += 1
            continue

        status = set_parameter_value(source_parameter, target_parameter)
        if status == u"updated":
            result[u"updated"] += 1
        elif status == u"unchanged":
            result[u"unchanged"] += 1
        elif status == u"error":
            result[u"errors"] += 1
        else:
            result[u"skipped"] += 1

    return result


def element_description(element):
    try:
        if isinstance(element, DB.FamilyInstance):
            return u"{0} — {1}".format(element.Symbol.Family.Name, element.Symbol.Name)
        return u"{0} (ID {1})".format(element.Category.Name, element.Id.IntegerValue)
    except Exception:
        return u"ID {0}".format(element.Id.IntegerValue)


def family_id(element):
    try:
        return element.Symbol.Family.Id.IntegerValue
    except Exception:
        return None


def needs_confirmation(source, target, type_mode):
    try:
        source_category = source.Category.Id.IntegerValue
        target_category = target.Category.Id.IntegerValue
        if source_category != target_category:
            return True
        if isinstance(source, DB.FamilyInstance) and isinstance(target, DB.FamilyInstance):
            if family_id(source) != family_id(target):
                return True
            if source.Symbol.Id != target.Symbol.Id:
                return True
        return type_mode
    except Exception:
        return True


def main():
    try:
        source_reference = uidoc.Selection.PickObject(
            ObjectType.Element,
            ParameterElementFilter(),
            u"Пипетка: выберите исходный элемент"
        )
    except OperationCanceledException:
        return
    except Exception:
        return

    try:
        source = doc.GetElement(source_reference.ElementId)
        source_id = source.Id.IntegerValue
    except Exception:
        return

    type_mode = False
    if isinstance(source, DB.FamilyInstance):
        mode = forms.CommandSwitchWindow.show(
            [u"Параметры экземпляра", u"Параметры типа"],
            message=u"Что копировать из выбранного элемента?"
        )
        if mode is None:
            return
        type_mode = mode == u"Параметры типа"

    target_filter = TargetFilter(source_id, type_mode)
    totals = {u"updated": 0, u"unchanged": 0, u"skipped": 0, u"errors": 0}
    processed = 0

    while True:
        try:
            target_reference = uidoc.Selection.PickObject(
                ObjectType.Element,
                target_filter,
                u"Пипетка: выбирайте элементы-приёмники, Esc — завершить"
            )
            target = doc.GetElement(target_reference.ElementId)
        except OperationCanceledException:
            break
        except Exception:
            break

        try:
            source_params = source.Symbol if type_mode else source
            target_params = target.Symbol if type_mode else target
            if source_params.Id == target_params.Id:
                forms.alert(u"Источник и приёмник используют один и тот же тип. Выберите другой тип.",
                            title=u"Пипетка")
                continue
            cross_family = family_id(source) != family_id(target) or \
                source.Category.Id.IntegerValue != target.Category.Id.IntegerValue
            if needs_confirmation(source, target, type_mode):
                warning = u"Источник: {0}\nПриёмник: {1}\n\n".format(
                    element_description(source), element_description(target))
                if type_mode:
                    warning += u"Будут изменены ПАРАМЕТРЫ ТИПА: это затронет все экземпляры этого типа в проекте.\n\n"
                else:
                    warning += u"Тип, семейство или категория отличаются. Будут скопированы только совместимые параметры экземпляра.\n\n"
                warning += u"Продолжить копирование?"
                if not forms.alert(warning, title=u"Пипетка", yes=True, no=True):
                    continue
        except Exception as error:
            forms.alert(u"Не удалось проверить совместимость элементов: {0}".format(error), title=u"Пипетка")
            continue

        transaction = DB.Transaction(doc, u"Пипетка: копировать параметры типа" if type_mode else
                                     u"Пипетка: копировать параметры экземпляра")
        try:
            transaction.Start()
            result = copy_parameters(source_params, target_params, cross_family)
            transaction_status = transaction.Commit()
            if transaction_status != DB.TransactionStatus.Committed:
                raise Exception(u"Транзакция не была завершена")
            processed += 1
            for key in totals:
                totals[key] += result[key]
        except Exception as error:
            try:
                if transaction.GetStatus() == DB.TransactionStatus.Started:
                    transaction.RollBack()
            except Exception:
                pass
            forms.alert(u"Не удалось скопировать параметры: {0}".format(error), title=u"Пипетка")

    if processed:
        forms.alert(u"Обработано элементов: {0}. Изменено параметров: {1}. Без изменений: {2}. Пропущено: {3}. Ошибок записи: {4}.".format(
            processed, totals[u"updated"], totals[u"unchanged"], totals[u"skipped"], totals[u"errors"]),
            title=u"Пипетка")


if __name__ == u"__main__":
    main()
