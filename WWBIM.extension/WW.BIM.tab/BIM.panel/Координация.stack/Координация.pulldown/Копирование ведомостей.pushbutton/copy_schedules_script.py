# -*- coding: utf-8 -*-
from __future__ import print_function, division

import math
import os
from decimal import Decimal, InvalidOperation

from pyrevit import revit, DB, forms, script

import clr
clr.AddReference('System.Data')
from System import Double, Int32, String
from System.Data import DataTable
from System.Windows import Clipboard
from System.Windows.Controls import DataGridTextColumn, DataGridEditingUnit, DataGridLength
from System.Windows.Data import Binding, BindingMode, UpdateSourceTrigger
from System.Windows.Input import Key, Keyboard, ModifierKeys


try:
    text_type = unicode
except NameError:
    text_type = str


def to_unicode(value):
    return u'' if value is None else text_type(value)


def normalize_for_compare(value):
    return to_unicode(value).strip().lower()


def get_name(element):
    try:
        return to_unicode(DB.Element.Name.GetValue(element))
    except Exception:
        try:
            return to_unicode(element.Name)
        except Exception:
            return u''


def format_double(doc, field, value):
    try:
        return to_unicode(DB.UnitFormatUtils.Format(doc.GetUnits(), field.GetSpecTypeId(), value, False))
    except Exception:
        return to_unicode(DB.UnitFormatUtils.Format(doc.GetUnits(), field.UnitType, value, False, False))


def parse_double(doc, field, text):
    result = clr.Reference[Double]()
    try:
        valid = DB.UnitFormatUtils.TryParse(doc.GetUnits(), field.GetSpecTypeId(), text, result)
    except Exception:
        valid = DB.UnitFormatUtils.TryParse(doc.GetUnits(), field.UnitType, text, result)
    if not valid or math.isnan(result.Value) or math.isinf(result.Value):
        raise ValueError(u'Ожидается число в единицах проекта, например 2500 мм.')
    return Double(result.Value)


def element_choices(doc, element_id):
    choices = {}
    try:
        original = doc.GetElement(element_id)
        if original is None:
            return choices
        if original.Category is not None:
            elements = DB.FilteredElementCollector(doc).OfCategoryId(original.Category.Id)
        else:
            elements = DB.FilteredElementCollector(doc).OfClass(original.GetType())
        original_type = original.GetType()
        for element in elements:
            try:
                if element.GetType() != original_type:
                    continue
                name = get_name(element)
                if name:
                    choices.setdefault(normalize_for_compare(name), []).append(element.Id)
            except Exception:
                continue
    except Exception:
        return choices
    return choices


def read_filters(doc, schedule):
    filters, skipped = [], []
    try:
        definition = schedule.Definition
        count = definition.GetFilterCount()
    except Exception as error:
        raise ValueError(u'Не удалось прочитать фильтры: {}'.format(error))
    for index in range(count):
        try:
            item = definition.GetFilter(index)
            field = definition.GetField(item.FieldId)
            label = u'{}. {} [{}]'.format(index + 1, field.GetName(), item.FilterType)
            choices = {}
            if item.IsStringValue:
                kind, value = u'string', item.GetStringValue()
                display = to_unicode(value)
            elif item.IsIntegerValue:
                kind, value = u'integer', item.GetIntegerValue()
                display = to_unicode(value)
            elif item.IsDoubleValue:
                kind, value = u'double', item.GetDoubleValue()
                display = format_double(doc, field, value)
            elif item.IsElementIdValue:
                kind, value = u'element', item.GetElementIdValue()
                display = get_name(doc.GetElement(value))
                if not display:
                    skipped.append(label)
                    continue
                choices = element_choices(doc, value)
            else:
                skipped.append(label)
                continue
            filters.append({u'index': index, u'label': label, u'field': field,
                            u'kind': kind, u'value': value, u'display': display,
                            u'choices': choices})
        except Exception as error:
            skipped.append(u'Фильтр {}: {}'.format(index + 1, error))
    return filters, skipped


def parse_filter_value(doc, info, text):
    try:
        if text == info[u'display']:
            if info[u'kind'] == u'double':
                return Double(info[u'value'])
            if info[u'kind'] == u'integer':
                return Int32(info[u'value'])
            return info[u'value']
        if info[u'kind'] == u'string':
            return text
        if info[u'kind'] == u'integer':
            value = int(text.strip())
            if not -2147483648 <= value <= 2147483647:
                raise ValueError(u'Число выходит за диапазон целого параметра.')
            return Int32(value)
        if info[u'kind'] == u'double':
            return parse_double(doc, info[u'field'], text)
        choices = info[u'choices'].get(normalize_for_compare(text), [])
        if len(choices) != 1:
            raise ValueError(u'Укажите точное уникальное имя элемента (например, уровня). Найдено: {}.'.format(len(choices)))
        return choices[0]
    except Exception as error:
        raise ValueError(u'{}: {}'.format(info[u'label'], error))


def make_name(source_name, value, mode, token, occurrence):
    if mode == 1:
        return value + token + source_name
    if mode == 2:
        return source_name + token + value
    if not token or token not in source_name:
        return u''
    if occurrence == 0:
        return source_name.replace(token, value, 1)
    if occurrence == 1:
        head, tail = source_name.rsplit(token, 1)
        return head + value + tail
    return source_name.replace(token, value)


class CopySchedulesWindow(forms.WPFWindow):
    def __init__(self, doc, schedule, filters, skipped, existing_names):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), 'window.xaml'))
        self.doc = doc
        self.filters = filters
        self.existing_names = existing_names
        self.source_name = get_name(schedule)
        self.result = None
        self.ready = False
        self.refreshing = False
        self.source_label.Text = self.source_name
        self.filter_note.Text = u'Редактируются фильтры основной ведомости; фильтры вложенной ведомости не изменяются. Для ссылочных параметров вводите точное имя элемента.'
        if skipped:
            self.filter_note.Text += u' Фильтры без редактируемого значения сохранены: {}.'.format(len(skipped))
        self.table = DataTable('Copies')
        self.table.Columns.Add('number', Int32)
        self.add_column(u'№', 'number', True, 48)
        for index, info in enumerate(filters):
            key = 'filter{}'.format(index)
            info[u'column'] = key
            self.table.Columns.Add(key, String)
            self.add_column(info[u'label'], key, False, 190)
            self.filter_box.Items.Add(info[u'label'])
        self.table.Columns.Add('copy_name', String)
        self.add_column(u'Имя новой ведомости (предпросмотр)', 'copy_name', True, 360)
        self.copies_grid.ItemsSource = self.table.DefaultView
        self.filter_box.SelectedIndex = 0
        self.occurrence_box.SelectedIndex = 0
        initial = filters[0][u'display']
        self.mode_box.SelectedIndex = 0 if initial and initial in self.source_name else 2
        self.token_box.Text = initial if self.mode_box.SelectedIndex == 0 else u' — '
        self.table.ColumnChanged += self.on_column_changed
        self.filter_box.SelectionChanged += self.on_settings_changed
        self.mode_box.SelectionChanged += self.on_mode_changed
        self.occurrence_box.SelectionChanged += self.on_settings_changed
        self.token_box.TextChanged += self.on_settings_changed
        self.resize_button.Click += self.on_resize
        self.sequence_button.Click += self.on_sequence
        self.create_button.Click += self.on_create
        self.cancel_button.Click += self.on_cancel
        self.copies_grid.PreviewKeyDown += self.on_paste
        self.ready = True
        self.update_mode_label()
        self.resize_rows(20)

    def add_column(self, title, key, read_only, width):
        column = DataGridTextColumn()
        column.Header = title
        column.IsReadOnly = read_only
        column.Width = DataGridLength(float(width))
        binding = Binding(key)
        binding.Mode = BindingMode.OneWay if read_only else BindingMode.TwoWay
        binding.UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged
        column.Binding = binding
        self.copies_grid.Columns.Add(column)

    def commit_grid(self):
        if not self.copies_grid.CommitEdit(DataGridEditingUnit.Cell, True):
            raise ValueError(u'Завершите редактирование текущей ячейки.')
        if not self.copies_grid.CommitEdit(DataGridEditingUnit.Row, True):
            raise ValueError(u'Не удалось сохранить строку таблицы.')

    def resize_rows(self, count):
        self.refreshing = True
        try:
            while self.table.Rows.Count > count:
                self.table.Rows.RemoveAt(self.table.Rows.Count - 1)
            while self.table.Rows.Count < count:
                row = self.table.NewRow()
                row['number'] = self.table.Rows.Count + 1
                for info in self.filters:
                    row[info[u'column']] = info[u'display']
                row['copy_name'] = u''
                self.table.Rows.Add(row)
        finally:
            self.refreshing = False
        self.refresh_names()

    def refresh_names(self):
        if not self.ready or self.refreshing:
            return
        self.refreshing = True
        try:
            index = self.filter_box.SelectedIndex
            if index < 0:
                return
            info = self.filters[index]
            seen, problems = set(), 0
            for row in self.table.Rows:
                name = make_name(self.source_name, to_unicode(row[info[u'column']]),
                                 self.mode_box.SelectedIndex, to_unicode(self.token_box.Text),
                                 self.occurrence_box.SelectedIndex).strip()
                row['copy_name'] = name
                key = normalize_for_compare(name)
                if not key or key in seen or key in self.existing_names:
                    problems += 1
                seen.add(key)
            self.status_label.Text = u'Копий: {}. Пустых или повторяющихся имён: {}.'.format(self.table.Rows.Count, problems)
        finally:
            self.refreshing = False

    def update_mode_label(self):
        replace = self.mode_box.SelectedIndex == 0
        self.token_label.Text = u'Какой фрагмент имени заменять' if replace else u'Разделитель между именем и значением'
        self.occurrence_box.IsEnabled = replace

    def on_column_changed(self, sender, args):
        if args.Column.ColumnName.startswith('filter'):
            self.refresh_names()

    def on_settings_changed(self, sender, args):
        self.refresh_names()

    def on_mode_changed(self, sender, args):
        self.update_mode_label()
        self.refresh_names()

    def on_resize(self, sender, args):
        try:
            self.commit_grid()
            count = int(self.count_box.Text)
            if not 1 <= count <= 500:
                raise ValueError(u'Количество копий должно быть от 1 до 500.')
            if count < self.table.Rows.Count:
                if not forms.alert(u'Удалить последние {} строк таблицы?'.format(self.table.Rows.Count - count), yes=True, no=True):
                    return
            self.resize_rows(count)
        except Exception as error:
            forms.alert(to_unicode(error), title=u'Количество копий')

    def on_sequence(self, sender, args):
        try:
            self.commit_grid()
            start = Decimal(to_unicode(self.start_box.Text).replace(u',', u'.'))
            step = Decimal(to_unicode(self.step_box.Text).replace(u',', u'.'))
            if not start.is_finite() or not step.is_finite():
                raise ValueError(u'Начало и шаг должны быть конечными числами.')
            values = [format(start + step * i, 'f') for i in range(self.table.Rows.Count)]
            if not forms.alert(u'Перезаписать выбранный столбец последовательностью для всех {} копий?'.format(len(values)), yes=True, no=True):
                return
            self.refreshing = True
            try:
                key = self.filters[self.filter_box.SelectedIndex][u'column']
                for index, row in enumerate(self.table.Rows):
                    row[key] = values[index]
            finally:
                self.refreshing = False
            self.refresh_names()
        except (ValueError, InvalidOperation) as error:
            forms.alert(u'Проверьте начало и шаг последовательности.\n{}'.format(error), title=u'Автозаполнение')
        except Exception as error:
            forms.alert(to_unicode(error), title=u'Автозаполнение')

    def on_paste(self, sender, args):
        if args.Key != Key.V or (Keyboard.Modifiers & ModifierKeys.Control) != ModifierKeys.Control:
            return
        args.Handled = True
        try:
            cell = self.copies_grid.CurrentCell
            if cell.Column is None or cell.Column.IsReadOnly:
                raise ValueError(u'Выберите ячейку в редактируемом столбце фильтра.')
            row_index = self.copies_grid.Items.IndexOf(cell.Item)
            column_index = self.copies_grid.Columns.IndexOf(cell.Column) - 1
            self.commit_grid()
            text = to_unicode(Clipboard.GetText()).replace(u'\r\n', u'\n').replace(u'\r', u'\n')
            if text.endswith(u'\n'):
                text = text[:-1]
            cells = [line.split(u'\t') for line in text.split(u'\n')]
            if row_index < 0 or column_index < 0:
                raise ValueError(u'Сначала выберите ячейку таблицы.')
            if row_index + len(cells) > self.table.Rows.Count or any(column_index + len(row) > len(self.filters) for row in cells):
                raise ValueError(u'Блок не помещается в таблицу. Увеличьте число строк или выберите другой начальный столбец.')
            self.refreshing = True
            try:
                for offset, values in enumerate(cells):
                    for col_offset, value in enumerate(values):
                        key = self.filters[column_index + col_offset][u'column']
                        self.table.Rows[row_index + offset][key] = value
            finally:
                self.refreshing = False
            self.refresh_names()
        except Exception as error:
            forms.alert(to_unicode(error), title=u'Вставка из Excel')

    def on_create(self, sender, args):
        try:
            self.commit_grid()
            if int(self.count_box.Text) != self.table.Rows.Count:
                raise ValueError(u'Нажмите «Обновить строки», чтобы применить новое количество копий.')
            self.refresh_names()
            seen, requests, errors = set(), [], []
            for row in self.table.Rows:
                name = to_unicode(row['copy_name'])
                key = normalize_for_compare(name)
                try:
                    if not key:
                        raise ValueError(u'Фрагмент для замены не найден или имя пустое.')
                    if key in seen or key in self.existing_names:
                        raise ValueError(u'Имя «{}» уже существует или повторяется в таблице.'.format(name))
                    if not DB.NamingUtils.IsValidName(name):
                        raise ValueError(u'Имя «{}» содержит недопустимые для Revit символы.'.format(name))
                    seen.add(key)
                    values = [parse_filter_value(self.doc, info, to_unicode(row[info[u'column']])) for info in self.filters]
                    requests.append({u'name': name, u'values': values})
                except Exception as error:
                    errors.append(u'Строка {}: {}'.format(row['number'], error))
            if errors:
                raise ValueError(u'\n'.join(errors[:12]) + (u'\n…' if len(errors) > 12 else u''))
            self.result = requests
            self.Close()
        except Exception as error:
            forms.alert(to_unicode(error), title=u'Проверьте таблицу')

    def on_cancel(self, sender, args):
        self.Close()


def choose_schedule(doc):
    try:
        schedules = []
        for schedule in DB.FilteredElementCollector(doc).OfClass(DB.ViewSchedule):
            try:
                if not schedule.IsTemplate and schedule.CanViewBeDuplicated(DB.ViewDuplicateOption.Duplicate):
                    schedules.append(schedule)
            except Exception:
                continue
        preferred = doc.ActiveView
        try:
            for element_id in revit.uidoc.Selection.GetElementIds():
                selected = doc.GetElement(element_id)
                if isinstance(selected, DB.ScheduleSheetInstance):
                    preferred = doc.GetElement(selected.ScheduleId)
                    break
                if isinstance(selected, DB.ViewSchedule):
                    preferred = selected
                    break
        except Exception:
            pass
        choices = {get_name(schedule): schedule for schedule in schedules}
        if not choices:
            forms.alert(u'В документе нет ведомостей, доступных для копирования.')
            return None
        preferred_name = get_name(preferred)
        if preferred_name in choices:
            return choices[preferred_name]
        selected = forms.SelectFromList.show(
            sorted(choices, key=normalize_for_compare), title=u'Исходная ведомость / спецификация',
            button_name=u'Выбрать', multiselect=False)
        return choices.get(selected)
    except Exception as error:
        forms.alert(u'Не удалось получить список ведомостей:\n{}'.format(error))
        return None


def rollback(transaction):
    try:
        if transaction is not None and transaction.GetStatus() == DB.TransactionStatus.Started:
            transaction.RollBack()
    except Exception:
        pass


def create_copy(doc, source, filters, request):
    transaction = None
    try:
        transaction = DB.Transaction(doc, u'Копирование ведомости: {}'.format(request[u'name']))
        if transaction.Start() != DB.TransactionStatus.Started:
            raise ValueError(u'Не удалось начать транзакцию.')
        copy_id = source.Duplicate(DB.ViewDuplicateOption.Duplicate)
        duplicate = doc.GetElement(copy_id)
        duplicate.Name = request[u'name']
        definition = duplicate.Definition
        for info, value in zip(filters, request[u'values']):
            current = definition.GetFilter(info[u'index'])
            replacement = DB.ScheduleFilter(current.FieldId, current.FilterType, value)
            definition.SetFilter(info[u'index'], replacement)
        doc.Regenerate()
        for info, value in zip(filters, request[u'values']):
            current = duplicate.Definition.GetFilter(info[u'index'])
            kind = info[u'kind']
            if kind == u'string':
                matches = current.GetStringValue() == value
            elif kind == u'integer':
                matches = current.GetIntegerValue() == value
            elif kind == u'double':
                matches = abs(current.GetDoubleValue() - value) <= max(1e-9, abs(value) * 1e-12)
            else:
                matches = current.GetElementIdValue().Equals(value)
            if not matches:
                raise ValueError(u'Значение фильтра не применилось: {}. Проверьте управление фильтрами шаблоном вида.'.format(info[u'label']))
        if transaction.Commit() != DB.TransactionStatus.Committed:
            raise ValueError(u'Revit не подтвердил сохранение копии.')
        return {u'status': u'updated', u'reason': None, u'target': request[u'name'], u'id': copy_id}
    except Exception as error:
        rollback(transaction)
        return {u'status': u'exception', u'reason': to_unicode(error), u'target': request[u'name'], u'id': None}


def print_report(results):
    output = script.get_output()
    created = sum(item[u'status'] == u'updated' for item in results)
    output.print_md(u'## Копирование ведомостей')
    output.print_md(u'Создано: **{}**. Ошибок: **{}**. Исходная ведомость не изменена.'.format(created, len(results) - created))
    rows = []
    for item in results:
        link = u''
        if item[u'id'] is not None:
            try:
                link = output.linkify(item[u'id'])
            except Exception:
                pass
        rows.append([item[u'target'], u'Создана' if item[u'status'] == u'updated' else u'Ошибка', item[u'reason'] or u'', link])
    output.print_table(table_data=rows, columns=[u'Ведомость', u'Результат', u'Причина', u'Элемент'])


def main():
    group = None
    try:
        doc = revit.doc
        if doc is None or doc.IsFamilyDocument or doc.IsReadOnly:
            forms.alert(u'Откройте проект Revit, доступный для редактирования.')
            return
        source = choose_schedule(doc)
        if source is None:
            return
        filters, skipped = read_filters(doc, source)
        if not filters:
            forms.alert(u'В ведомости нет доступных фильтров со значением. Добавьте фильтр в свойствах ведомости, затем запустите команду снова.\n\n{}'.format(u'\n'.join(skipped)))
            return
        existing_names = set(normalize_for_compare(get_name(view)) for view in DB.FilteredElementCollector(doc).OfClass(DB.View))
        window = CopySchedulesWindow(doc, source, filters, skipped, existing_names)
        window.ShowDialog()
        if not window.result:
            return
        group = DB.TransactionGroup(doc, u'Копирование ведомостей')
        if group.Start() != DB.TransactionStatus.Started:
            raise ValueError(u'Не удалось начать группу транзакций.')
        results = [create_copy(doc, source, filters, request) for request in window.result]
        if group.Assimilate() != DB.TransactionStatus.Committed:
            raise ValueError(u'Revit не подтвердил сохранение группы копий.')
        print_report(results)
    except Exception as error:
        rollback(group)
        forms.alert(u'Не удалось завершить копирование ведомостей:\n{}'.format(error))


if __name__ == '__main__':
    main()
