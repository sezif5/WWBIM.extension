# -*- coding: utf-8 -*-
import math
import traceback

from pyrevit import revit, DB, forms, script


FAMILY_RULES = (
    (u"Кубик_Стена_Прямоугольный", u"Пересечение_Стена_Прямоугольное"),
    (u"Кубик_Перекрытие_Прямоугольное", u"Пересечение_Плита_Прямоугольное"),
    (u"Кубик_Перекрытие_Прямоугольный", u"Пересечение_Плита_Прямоугольное"),
    (u"Кубик_Стена_Круглый", u"Пересечение_Стена_Круглое"),
    (u"Кубик_Перекрытие_Круглое", u"Пересечение_Плита_Круглое"),
)
WALL_PARAMETER_RULES = (
    (u"Высота", u"ADSK_Размер_Высота"),
    (u"Ширина", u"ADSK_Размер_Ширина"),
    (u"Толщина стены", u"Рзм.Толщина"),
)
SLAB_RECTANGLE_PARAMETER_RULES = (
    (u"Длина", u"ADSK_Размер_Высота"),
    (u"Ширина", u"ADSK_Размер_Ширина"),
    (u"Толщина плиты", u"Рзм.Толщина"),
)
EXTRA_WALL_THICKNESS = (
    (u"Дополнительная толщина 1",),
    (u"Дополнителная толщина 2", u"Дополнительная толщина 2"),
)
OFFSET_PARAMETERS = (
    DB.BuiltInParameter.INSTANCE_ELEVATION_PARAM,
    DB.BuiltInParameter.INSTANCE_FREE_HOST_OFFSET_PARAM,
)
TOLERANCE = 1e-6


def source_prefix(element):
    try:
        if not isinstance(element, DB.FamilyInstance):
            return None
        if element.Category.Id.IntegerValue != int(DB.BuiltInCategory.OST_GenericModel):
            return None
        name = element.Symbol.Family.Name
        for prefix, target in FAMILY_RULES:
            if name.startswith(prefix):
                return prefix
    except Exception:
        pass
    return None


def get_length(element, name, allow_type=False):
    parameters = list(element.GetParameters(name))
    if not parameters and allow_type:
        parameters = list(element.Symbol.GetParameters(name))
    if len(parameters) != 1:
        raise ValueError(u"Параметр «{}»: найдено {}, требуется один.".format(name, len(parameters)))
    parameter = parameters[0]
    if parameter.StorageType != DB.StorageType.Double:
        raise ValueError(u"Параметр «{}» должен быть числовым размером.".format(name))
    if parameter.Definition.GetDataType() != DB.SpecTypeId.Length:
        raise ValueError(u"Параметр «{}» должен иметь тип данных «Длина».".format(name))
    return parameter


def parameter_rules(prefix):
    if prefix in (u"Кубик_Перекрытие_Прямоугольное", u"Кубик_Перекрытие_Прямоугольный"):
        return SLAB_RECTANGLE_PARAMETER_RULES
    return WALL_PARAMETER_RULES


def extra_wall_thickness(source, names):
    existing = [name for name in names if source.GetParameters(name).Count
                or source.Symbol.GetParameters(name).Count]
    if not existing:
        return 0.0
    if len(existing) > 1:
        raise ValueError(u"Неоднозначная дополнительная толщина: найдены {}.".format(
            u", ".join(existing)))
    parameter = get_length(source, existing[0], True)
    if not parameter.HasValue:
        raise ValueError(u"Параметр «{}» не заполнен.".format(existing[0]))
    value = parameter.AsDouble()
    if math.isnan(value) or math.isinf(value):
        raise ValueError(u"Параметр «{}» содержит некорректное значение.".format(existing[0]))
    return value


def choose_symbol(doc, prefix, output):
    candidates = {}
    available = []
    for symbol in DB.FilteredElementCollector(doc).OfClass(DB.FamilySymbol):
        try:
            type_name = symbol.get_Parameter(DB.BuiltInParameter.SYMBOL_NAME_PARAM).AsString()
            if symbol.Family.Name.startswith(prefix):
                available.append([symbol.Family.Name, type_name, symbol.Category.Name,
                                  str(symbol.Family.FamilyPlacementType), output.linkify(symbol.Id)])
            if (symbol.Family.Name.startswith(prefix) and type_name.strip() == u"Отверстие"
                    and symbol.Category.Id.IntegerValue == int(DB.BuiltInCategory.OST_GenericModel)):
                candidates[u"{} : {} [ID {}]".format(
                    symbol.Family.Name, type_name, symbol.Id.IntegerValue)] = symbol
        except Exception:
            continue
    output.print_md(u"### Поиск целевого семейства: {} — Отверстие".format(prefix))
    if available:
        output.print_table(table_data=available,
                           columns=[u"Семейство", u"Тип", u"Категория", u"Способ размещения", u"ID типа"])
    else:
        output.print_md(u"**Семейств с таким началом имени в проекте не найдено.**")
    if not candidates:
        raise ValueError(u"Загрузите семейство «{}*» категории «Обобщённые модели» "
                         u"с типом «Отверстие».".format(prefix))
    exact_candidates = dict((label, symbol) for label, symbol in candidates.items()
                            if symbol.Family.Name == prefix)
    if exact_candidates:
        candidates = exact_candidates
    if len(candidates) == 1:
        return next(iter(candidates.values()))
    selected = forms.SelectFromList.show(
        sorted(candidates), title=u"Выберите {} — Отверстие".format(prefix),
        button_name=u"Выбрать", multiselect=False)
    return candidates.get(selected)


def selected_elements(doc, uidoc):
    pending = list(uidoc.Selection.GetElementIds())
    visited = set()
    result = []
    while pending:
        element_id = pending.pop()
        if element_id.IntegerValue in visited:
            continue
        visited.add(element_id.IntegerValue)
        element = doc.GetElement(element_id)
        if isinstance(element, DB.Group):
            pending.extend(element.GetMemberIds())
        elif element is not None:
            result.append(element)
    return result


def restore_transform(doc, element, desired):
    current = element.GetTransform()
    if current.HasReflection != desired.HasReflection:
        DB.ElementTransformUtils.MirrorElement(
            doc, element.Id, DB.Plane.CreateByNormalAndOrigin(current.BasisX, current.Origin))
        doc.Regenerate()
    current = element.GetTransform()
    axis = current.BasisZ.CrossProduct(desired.BasisZ)
    dot = max(-1.0, min(1.0, current.BasisZ.DotProduct(desired.BasisZ)))
    if axis.GetLength() > TOLERANCE or dot < 0:
        normal = axis.Normalize() if axis.GetLength() > TOLERANCE else current.BasisX
        DB.ElementTransformUtils.RotateElement(
            doc, element.Id, DB.Line.CreateUnbound(current.Origin, normal), math.acos(dot))
        doc.Regenerate()
    current = element.GetTransform()
    angle = math.atan2(desired.BasisZ.DotProduct(current.BasisX.CrossProduct(desired.BasisX)),
                       current.BasisX.DotProduct(desired.BasisX))
    if abs(angle) > TOLERANCE:
        DB.ElementTransformUtils.RotateElement(
            doc, element.Id, DB.Line.CreateUnbound(current.Origin, desired.BasisZ), angle)
        doc.Regenerate()
    delta = desired.Origin - element.GetTransform().Origin
    if delta.GetLength() > TOLERANCE:
        DB.ElementTransformUtils.MoveElement(doc, element.Id, delta)
        doc.Regenerate()


def create_instance(doc, source, symbol, point, transform, level):
    placement = symbol.Family.FamilyPlacementType
    structural_type = DB.Structure.StructuralType.NonStructural
    if placement == DB.FamilyPlacementType.OneLevelBased:
        return doc.Create.NewFamilyInstance(point, symbol, level, structural_type)
    if placement == DB.FamilyPlacementType.OneLevelBasedHosted:
        host = source.Host
        if host is None:
            raise ValueError(u"Целевое семейство требует основу, которой нет у исходного кубика.")
        return doc.Create.NewFamilyInstance(point, symbol, host, level, structural_type)
    if placement == DB.FamilyPlacementType.WorkPlaneBased:
        host_face = source.HostFace
        if host_face is not None:
            return doc.Create.NewFamilyInstance(host_face, point, transform.BasisX, symbol)
        sketch_plane = DB.SketchPlane.Create(
            doc, DB.Plane.CreateByNormalAndOrigin(transform.BasisZ, point))
        return doc.Create.NewFamilyInstance(point, symbol, sketch_plane, structural_type)
    raise ValueError(u"Не поддерживается способ размещения целевого семейства: {}.".format(placement))


def place_instance(doc, source, symbol, context):
    context[u"stage"] = u"Проверка точки вставки"
    if not isinstance(source.Location, DB.LocationPoint):
        raise ValueError(u"Поддерживаются только экземпляры с точкой вставки.")
    dimensions = []
    for name, target in parameter_rules(source_prefix(source)):
        context[u"stage"] = u"Чтение исходного размера «{}»".format(name)
        parameter = get_length(source, name, True)
        if not parameter.HasValue:
            raise ValueError(u"Исходный размер «{}» не заполнен.".format(name))
        value = parameter.AsDouble()
        if math.isnan(value) or math.isinf(value):
            raise ValueError(u"Исходный размер «{}» некорректен.".format(name))
        if name == u"Толщина стены" and source.Symbol.Family.Name.startswith(u"Кубик_Стена_"):
            context[u"stage"] = u"Чтение дополнительных толщин стены"
            extra_values = [extra_wall_thickness(source, names) for names in EXTRA_WALL_THICKNESS]
            base_value = value
            value += sum(extra_values)
            values_mm = [DB.UnitUtils.ConvertFromInternalUnits(item, DB.UnitTypeId.Millimeters)
                         for item in [base_value] + extra_values + [value]]
            context[u"thickness"] = u"Рзм.Толщина: {:.3f} + {:.3f} + {:.3f} = {:.3f} мм".format(*values_mm)
        dimensions.append((target, value))
    if any(value < 0 for name, value in dimensions):
        raise ValueError(u"Исходные размеры не могут быть отрицательными.")
    context[u"stage"] = u"Определение исходного уровня"
    level_id = source.LevelId
    level = doc.GetElement(level_id)
    if not isinstance(level, DB.Level):
        for built_in in (DB.BuiltInParameter.FAMILY_LEVEL_PARAM,
                         DB.BuiltInParameter.INSTANCE_SCHEDULE_ONLY_LEVEL_PARAM):
            parameter = source.get_Parameter(built_in)
            if parameter and parameter.StorageType == DB.StorageType.ElementId:
                candidate = doc.GetElement(parameter.AsElementId())
                if isinstance(candidate, DB.Level):
                    level = candidate
                    level_id = level.Id
                    break
    if not isinstance(level, DB.Level):
        raise ValueError(u"Не удалось определить исходный уровень.")
    context[u"stage"] = u"Чтение расположения и смещений"
    point = source.Location.Point
    transform = source.GetTransform()
    pinned = source.Pinned
    offsets = []
    for built_in in OFFSET_PARAMETERS:
        parameter = source.get_Parameter(built_in)
        if parameter and parameter.StorageType == DB.StorageType.Double and parameter.HasValue:
            offsets.append((built_in, parameter.AsDouble()))
    if not symbol.IsActive:
        context[u"stage"] = u"Активация целевого типа"
        symbol.Activate()
        doc.Regenerate()
    context[u"stage"] = u"Создание экземпляра ({})".format(symbol.Family.FamilyPlacementType)
    replacement = create_instance(doc, source, symbol, point, transform, level)
    if replacement is None or replacement.Id == source.Id:
        raise ValueError(u"Revit не создал отдельный новый экземпляр.")
    doc.Regenerate()
    context[u"stage"] = u"Назначение уровня новому экземпляру"
    if replacement.LevelId != level_id:
        for built_in in (DB.BuiltInParameter.FAMILY_LEVEL_PARAM,
                         DB.BuiltInParameter.INSTANCE_SCHEDULE_ONLY_LEVEL_PARAM):
            parameter = replacement.get_Parameter(built_in)
            if parameter and not parameter.IsReadOnly and parameter.StorageType == DB.StorageType.ElementId:
                parameter.Set(level_id)
        doc.Regenerate()
    for name, value in dimensions:
        context[u"stage"] = u"Запись целевого размера «{}»".format(name)
        parameter = get_length(replacement, name)
        if parameter.IsReadOnly:
            raise ValueError(u"Целевой параметр «{}» недоступен для записи.".format(name))
        parameter.Set(value)
    context[u"stage"] = u"Перенос отметки и смещения"
    for built_in, value in offsets:
        parameter = replacement.get_Parameter(built_in)
        if parameter and not parameter.IsReadOnly and parameter.StorageType == DB.StorageType.Double:
            parameter.Set(value)
    doc.Regenerate()
    context[u"stage"] = u"Совмещение точки вставки, поворота и отражения"
    restore_transform(doc, replacement, transform)
    context[u"stage"] = u"Проверка уровня"
    actual_level_id = replacement.LevelId
    if actual_level_id != level_id:
        parameter = replacement.get_Parameter(DB.BuiltInParameter.INSTANCE_SCHEDULE_ONLY_LEVEL_PARAM)
        if not parameter or parameter.StorageType != DB.StorageType.ElementId or parameter.AsElementId() != level_id:
            raise ValueError(u"Не удалось сохранить исходный уровень: исходный ID {}, новый ID {}.".format(
                level_id.IntegerValue, actual_level_id.IntegerValue))
    context[u"stage"] = u"Проверка расположения и ориентации"
    if replacement.Location.Point.DistanceTo(point) > TOLERANCE:
        raise ValueError(u"Не совпадает точка вставки.")
    actual = replacement.GetTransform()
    for name in ("Origin", "BasisX", "BasisY", "BasisZ"):
        if getattr(actual, name).DistanceTo(getattr(transform, name)) > TOLERANCE:
            raise ValueError(u"Не совпадает расположение или ориентация семейства.")
    for name, value in dimensions:
        context[u"stage"] = u"Проверка размера «{}» после пересчёта".format(name)
        if abs(get_length(replacement, name).AsDouble() - value) > TOLERANCE:
            raise ValueError(u"Не совпадает размер «{}» после пересчёта семейства.".format(name))
    context[u"stage"] = u"Проверка отметки и смещения"
    for built_in, value in offsets:
        parameter = replacement.get_Parameter(built_in)
        if (parameter and parameter.StorageType == DB.StorageType.Double
                and abs(parameter.AsDouble() - value) > TOLERANCE):
            raise ValueError(u"Не удалось сохранить отметку/смещение относительно основы.")
    if replacement.Symbol.Id != symbol.Id:
        raise ValueError(u"Не удалось назначить целевой тип.")
    context[u"stage"] = u"Проверка типа и закрепление"
    replacement.Pinned = pinned
    return replacement.Id


def main():
    doc = revit.doc
    output = script.get_output()
    try:
        if doc is None or doc.IsFamilyDocument:
            forms.alert(u"Откройте проект.")
            return
        scope = forms.SelectFromList.show(
            [u"Выделенные экземпляры", u"Все подходящие экземпляры проекта"],
            title=u"Отверстия по кубикам — область размещения", button_name=u"Далее")
        if not scope:
            return
        output.print_md(u"## Размещение отверстий по кубикам — диагностика")
        output.print_md(u"Область: {}. Исходные кубики сохраняются.".format(scope))
        if scope == u"Выделенные экземпляры":
            elements = selected_elements(doc, revit.uidoc)
        else:
            elements = DB.FilteredElementCollector(doc).OfClass(DB.FamilyInstance).OfCategory(
                DB.BuiltInCategory.OST_GenericModel).WhereElementIsNotElementType()
        sources = []
        inspected = []
        for element in elements:
            try:
                prefix = source_prefix(element)
                family_name = element.Symbol.Family.Name if isinstance(element, DB.FamilyInstance) else u"—"
                relevant = (scope == u"Выделенные экземпляры" or family_name.startswith(u"Кубик_Стена_")
                            or family_name.startswith(u"Кубик_Перекрытие_"))
                if relevant:
                    inspected.append([output.linkify(element.Id), family_name,
                                      element.Category.Name if element.Category else u"—",
                                      u"Будет обработан" if prefix else u"Пропущен: имя или категория не соответствует правилам"])
                if prefix:
                    sources.append((element.Id, prefix))
            except Exception as error:
                output.print_md(u"Не удалось распознать элемент: {}".format(error))
        if inspected:
            output.print_table(table_data=inspected,
                               columns=[u"Исходный ID", u"Фактическое имя семейства", u"Категория", u"Распознавание"])
        else:
            output.print_md(u"**Исходных кубиков в выбранной области не найдено.**")
        if not sources:
            forms.alert(u"Не найдены поддерживаемые прямоугольные или круглые экземпляры "
                        u"Кубик_Стена_* / Кубик_Перекрытие_*.")
            return
        targets = {}
        prefixes = set(prefix for element_id, prefix in sources)
        for prefix, target_prefix in FAMILY_RULES:
            if prefix in prefixes:
                symbol = next((targets[known_prefix] for known_prefix, known_target in FAMILY_RULES
                               if known_target == target_prefix and known_prefix in targets), None)
                if symbol is None:
                    symbol = choose_symbol(doc, target_prefix, output)
                if symbol is None:
                    return
                targets[prefix] = symbol
                output.print_md(u"Выбран тип для {}: **{} — Отверстие**, размещение: **{}**.".format(
                    prefix, symbol.Family.Name, symbol.Family.FamilyPlacementType))
        mappings = []
        for prefix, target_prefix in FAMILY_RULES:
            if prefix in prefixes:
                mappings.append(u"{}:\n{}".format(prefix, u"\n".join(
                    u"{} → {}".format(
                        u"Толщина стены + Дополнительная толщина 1 + Дополнителная толщина 2"
                        if name == u"Толщина стены" and prefix.startswith(u"Кубик_Стена_") else name,
                        target)
                    for name, target in parameter_rules(prefix))))
        if not forms.alert(u"Создать новых экземпляров по кубикам: {}?\n"
                           u"Исходные кубики сохраняются без изменений.\n\n"
                           u"{}\n\n"
                           u"Размеры нового семейства должны быть параметрами экземпляра. "
                           u"При ошибке создание конкретного экземпляра отменяется.".format(
                               len(sources), u"\n\n".join(mappings)),
                           yes=True, no=True, title=u"Отверстия по кубикам"):
            return
    except Exception as error:
        output.print_md(u"**Ошибка подготовки: {}**".format(error))
        output.print_code(traceback.format_exc())
        forms.alert(u"Не удалось подготовить размещение:\n{}".format(error))
        return

    rows = []
    success = 0
    transaction = None
    try:
        transaction = DB.Transaction(doc, u"Разместить отверстия по кубикам")
        transaction.Start()
        for source_id, prefix in sources:
            subtransaction = DB.SubTransaction(doc)
            context = {u"stage": u"Начало транзакции экземпляра"}
            try:
                subtransaction.Start()
                target_id = place_instance(doc, doc.GetElement(source_id), targets[prefix], context)
                context[u"stage"] = u"Подтверждение создания экземпляра"
                if subtransaction.Commit() != DB.TransactionStatus.Committed:
                    raise ValueError(u"Revit не подтвердил создание экземпляра.")
                success += 1
                result_message = u"Создан; кубик сохранён"
                if context.get(u"thickness"):
                    result_message += u". {}".format(context[u"thickness"])
                rows.append([output.linkify(source_id), prefix, targets[prefix].Family.Name,
                             output.linkify(target_id), result_message])
            except Exception as error:
                error_trace = traceback.format_exc()
                if subtransaction.GetStatus() == DB.TransactionStatus.Started:
                    subtransaction.RollBack()
                message = u"Этап: {}. Причина: {}".format(context[u"stage"], error)
                rows.append([output.linkify(source_id), prefix, targets[prefix].Family.Name, u"—", message])
                output.print_md(u"### Не создано по кубику ID {}".format(source_id.IntegerValue))
                output.print_md(message)
                output.print_code(error_trace)
        if transaction.Commit() != DB.TransactionStatus.Committed:
            raise ValueError(u"Revit не подтвердил итоговую транзакцию.")
    except Exception as error:
        try:
            if transaction and transaction.GetStatus() == DB.TransactionStatus.Started:
                transaction.RollBack()
        except Exception:
            pass
        output.print_md(u"**Пакетное размещение не завершено: {}**".format(error))
        output.print_code(traceback.format_exc())
        if rows:
            output.print_table(table_data=rows,
                               columns=[u"Исходный ID", u"Исходное семейство", u"Целевое семейство", u"Новый ID (транзакция не подтверждена)", u"Результат попытки"])
        forms.alert(u"Пакетное размещение не завершено:\n{}".format(error))
        return
    output.print_md(u"## Размещение отверстий по кубикам")
    output.print_md(u"Создано: **{}**, не создано: **{}**. Исходные кубики сохранены.".format(success, len(sources) - success))
    output.print_table(table_data=rows, columns=[u"Исходный ID", u"Исходное семейство", u"Целевое семейство", u"Новый ID", u"Результат"])
    forms.alert(u"Создано: {}. Не создано: {}.\nИсходные кубики сохранены. Подробности в отчёте.".format(
        success, len(sources) - success))


if __name__ == "__main__":
    main()
