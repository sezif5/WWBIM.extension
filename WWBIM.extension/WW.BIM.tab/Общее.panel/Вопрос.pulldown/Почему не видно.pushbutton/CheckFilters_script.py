# -*- coding: utf-8 -*-

import clr

from Autodesk.Revit.DB import (
    FilteredElementCollector,
    View,
    ViewType,
    ElementId,
    ElementIdSetFilter,
    ParameterFilterElement,
    SelectionFilterElement,
    OverrideGraphicSettings,
    TemporaryViewMode,
    RevitLinkInstance,
    BuiltInCategory,
    View3D,
    ViewPlan,
    PlanViewRange,
    PlanViewPlane,
    XYZ,
    WorksetTable,
    WorksetKind,
    WorksetVisibility,
    LinkElementId,
    Grid,
    Level,
    BuiltInParameter,
    WorksetDefaultVisibilitySettings,
)
from Autodesk.Revit.UI import TaskDialog
from Autodesk.Revit.UI.Selection import ObjectType

from pyrevit import script, forms

from System.Collections.Generic import List as Clist

uidoc = __revit__.ActiveUIDocument
doc = uidoc.Document
output = script.get_output()

# Режим отладки - включить для диагностики
DEBUG_MODE = False

def debug_print(msg):
    """Вывод отладочной информации"""
    if DEBUG_MODE:
        print(msg)


def _id_value(element_id):
    try:
        return element_id.Value
    except Exception:
        try:
            return element_id.IntegerValue
        except Exception:
            return None


def get_target_element():
    """
    Возвращает (element, linked_info):
      * element        - элемент в активном документе (в т.ч. экземпляр связи)
      * linked_info    - dict с данными о выбранном элементе из связи или None
    
    Если элемент из связи нужно проверить - пользователь должен выбрать его 
    заранее (Tab для переключения на элемент связи) перед запуском плагина.
    """
    sel = uidoc.Selection
    sel_ids = sel.GetElementIds()
    linked_info = None
    
    debug_print("=== ОТЛАДКА get_target_element ===")
    
    # Получаем количество выбранных элементов из активного документа
    count = 0
    try:
        count = sel_ids.Count
        debug_print("sel_ids.Count = {}".format(count))
    except Exception as e:
        debug_print("Ошибка получения Count: {}".format(e))
        count = 0

    # === ПРОВЕРКА ВЫБРАННЫХ ЭЛЕМЕНТОВ ИЗ СВЯЗЕЙ ===
    debug_print("Проверяем элементы из связей...")
    
    # Пробуем GetReferences - может содержать информацию о выбранных элементах из связей
    debug_print("Пробуем GetReferences()...")
    try:
        refs = sel.GetReferences()
        debug_print("  GetReferences вернул: {}".format(refs))
        if refs:
            debug_print("  Тип: {}".format(type(refs)))
            try:
                debug_print("  Count: {}".format(refs.Count))
            except:
                try:
                    debug_print("  len: {}".format(len(list(refs))))
                except:
                    pass
            
            for ref in refs:
                debug_print("  Reference:")
                debug_print("    ElementId: {}".format(_id_value(ref.ElementId)))
                if hasattr(ref, 'LinkedElementId'):
                    debug_print("    LinkedElementId: {}".format(_id_value(ref.LinkedElementId)))
                    if ref.LinkedElementId and ref.LinkedElementId != ElementId.InvalidElementId:
                        # Нашли выбранный элемент из связи!
                        link_instance = doc.GetElement(ref.ElementId)
                        if isinstance(link_instance, RevitLinkInstance):
                            linked_elem_id = ref.LinkedElementId
                            link_doc = None
                            linked_elem = None
                            try:
                                link_doc = link_instance.GetLinkDocument()
                                if link_doc:
                                    linked_elem = link_doc.GetElement(linked_elem_id)
                            except:
                                pass
                            
                            linked_info = {
                                "link_instance": link_instance,
                                "linked_element_id": linked_elem_id,
                                "linked_element": linked_elem,
                                "link_doc": link_doc,
                            }
                            debug_print("  Найден элемент из связи через GetReferences!")
                            return link_instance, linked_info
    except Exception as e:
        debug_print("  Ошибка GetReferences: {}".format(e))
    
    # Пробуем другой подход - проверяем все связи через GetSelectedLinkedElements (если есть)
    debug_print("hasattr(sel, 'GetSelectedLinkedElements'): {}".format(hasattr(sel, 'GetSelectedLinkedElements')))
    
    if hasattr(sel, 'GetSelectedLinkedElements'):
        try:
            all_links = FilteredElementCollector(doc).OfClass(RevitLinkInstance).ToElements()
            debug_print("Найдено связей в документе: {}".format(len(list(all_links))))
            
            for link in all_links:
                link_id = link.Id
                debug_print("  Проверяем связь ID: {}".format(_id_value(link_id)))
                
                try:
                    linked_elem_ids = sel.GetSelectedLinkedElements(link_id)
                    debug_print("    GetSelectedLinkedElements вернул: {}".format(linked_elem_ids))
                    if linked_elem_ids and linked_elem_ids.Count > 0:
                        debug_print("    Найдены выбранные элементы в связи! Count: {}".format(linked_elem_ids.Count))
                        
                        # Получаем первый выбранный элемент
                        linked_elem_id = list(linked_elem_ids)[0]
                        debug_print("    linked_elem_id: {}".format(_id_value(linked_elem_id)))
                        
                        link_doc = None
                        linked_elem = None
                        try:
                            link_doc = link.GetLinkDocument()
                            if link_doc:
                                linked_elem = link_doc.GetElement(linked_elem_id)
                                debug_print("    linked_elem: {}".format(type(linked_elem).__name__ if linked_elem else "None"))
                                if linked_elem and linked_elem.Category:
                                    debug_print("    Category: {}".format(linked_elem.Category.Name))
                        except Exception as e:
                            debug_print("    Ошибка получения элемента: {}".format(e))
                        
                        linked_info = {
                            "link_instance": link,
                            "linked_element_id": linked_elem_id,
                            "linked_element": linked_elem,
                            "link_doc": link_doc,
                        }
                        debug_print("  Возвращаем link + linked_info")
                        return link, linked_info
                except Exception as e:
                    debug_print("    Ошибка GetSelectedLinkedElements: {}".format(e))
        except Exception as e:
            debug_print("Ошибка при проверке связей: {}".format(e))

    # === ПРОВЕРКА ОБЫЧНЫХ ЭЛЕМЕНТОВ ===
    if count > 0:
        debug_print("Есть выбранные элементы в активном документе, обрабатываем...")
        for elem_id in sel_ids:
            elem = doc.GetElement(elem_id)
            if elem is None:
                continue
            
            debug_print("  Элемент: {} (ID: {})".format(type(elem).__name__, _id_value(elem_id)))
            
            # Проверяем, является ли это экземпляром связи
            if isinstance(elem, RevitLinkInstance):
                debug_print("  -> Это RevitLinkInstance (выбрана сама связь)")
                link_doc = None
                try:
                    link_doc = elem.GetLinkDocument()
                except:
                    link_doc = None
                
                linked_info = {
                    "link_instance": elem,
                    "linked_element_id": None,
                    "linked_element": None,
                    "link_doc": link_doc,
                }
                return elem, linked_info
            else:
                debug_print("  -> Обычный элемент, возвращаем")
                return elem, None
    
    # === ЕСЛИ НИЧЕГО НЕ ВЫБРАНО ===
    debug_print("Ничего не выбрано, вызываем PickObject...")
    try:
        ref = sel.PickObject(
            ObjectType.Element,
            "Выберите элемент для проверки фильтров на активном виде"
        )
        if ref:
            elem = doc.GetElement(ref.ElementId)
            if elem is not None:
                return elem, None
    except Exception as e:
        debug_print("Ошибка PickObject: {}".format(e))
        return None, None

    debug_print("Возвращаем None, None")
    return None, None


def has_any_override(ogs):
    """Пытается определить, есть ли какие-либо графические переопределения в OverrideGraphicSettings."""
    if ogs is None:
        return False

    # Цвет линий
    for name in ("ProjectionLineColor", "CutLineColor", "SurfaceForegroundPatternColor",
                 "SurfaceBackgroundPatternColor", "CutForegroundPatternColor", "CutBackgroundPatternColor"):
        try:
            col = getattr(ogs, name, None)
            if col is not None and col.IsValid:
                return True
        except Exception:
            pass

    element_id_type = ElementId

    # Штриховки / паттерны
    ids_to_check = [
        getattr(ogs, "ProjectionLinePatternId", None),
        getattr(ogs, "CutLinePatternId", None),
        getattr(ogs, "SurfaceForegroundPatternId", None),
        getattr(ogs, "SurfaceBackgroundPatternId", None),
        getattr(ogs, "CutForegroundPatternId", None),
        getattr(ogs, "CutBackgroundPatternId", None),
    ]

    for pid in ids_to_check:
        try:
            if isinstance(pid, element_id_type):
                if pid != ElementId.InvalidElementId:
                    return True
        except:
            pass

    # Толщина линий
    for wprop in ("ProjectionLineWeight", "CutLineWeight"):
        try:
            w = getattr(ogs, wprop, None)
            if w is not None and w > 0:
                return True
        except:
            pass

    for name in ("SurfaceTransparency", "Transparency"):
        try:
            if getattr(ogs, name, 0) > 0:
                return True
        except Exception:
            pass
    try:
        if ogs.Halftone:
            return True
    except Exception:
        pass
    return False


def _get_element_category_for_filters(element):
    """
    Возвращает категорию элемента для анализа фильтров.

    Для экземпляров связи пытаемся явно взять категорию 'Revit Links', если element.Category == None.
    """
    if element is None:
        return None

    try:
        category = element.Category
    except Exception:
        category = None
    if category is not None:
        return category

    # Специальный кейс для RevitLinkInstance
    try:
        if isinstance(element, RevitLinkInstance):
            try:
                cat = doc.Settings.Categories.get_Item(BuiltInCategory.OST_RvtLinks)
                if cat is not None:
                    return cat
            except:
                return None
    except:
        pass

    return None


def find_filters_for_element(view, element, linked_info=None):
    """Находит фильтры вида, которые реально отбирают данный элемент."""
    result = []

    if view is None or element is None:
        return result

    if linked_info and linked_info.get("linked_element") is not None:
        return result

    category = _get_element_category_for_filters(element)
    try:
        id_list = Clist[ElementId]()
        id_list.Add(element.Id)
        elem_id_filter = ElementIdSetFilter(id_list)
    except Exception:
        return result

    if category is None:
        return result

    try:
        filter_ids = list(view.GetFilters())
    except:
        filter_ids = []

    if not filter_ids:
        return result

    for fid in filter_ids:
        try:
            if hasattr(view, "GetIsFilterEnabled") and not view.GetIsFilterEnabled(fid):
                continue
        except Exception:
            continue
        try:
            f_elem = doc.GetElement(fid)
        except:
            continue

        if f_elem is None:
            continue

        filter_type = f_elem.GetType().Name

        # Общая видимость фильтра на виде
        try:
            visible_by_filter = view.GetFilterVisibility(fid)
        except:
            visible_by_filter = None

        # Фильтр по параметрам
        if isinstance(f_elem, ParameterFilterElement):
            try:
                cats = f_elem.GetCategories()
            except:
                continue

            if cats and not cats.Contains(category.Id):
                # Категория элемента не входит в категории фильтра
                continue

            passes_filter = False
            try:
                elem_filter = f_elem.GetElementFilter()
            except:
                continue

            if elem_filter is not None:
                # Проверяем, отбирают ли правила фильтра именно этот элемент
                # ВАЖНО: используем коллектор по документу, а не по виду,
                # т.к. элемент может быть уже скрыт фильтром на виде
                try:
                    collector = FilteredElementCollector(doc)
                    collector = collector.WherePasses(elem_filter).WherePasses(elem_id_filter)
                    if collector.GetElementCount() > 0:
                        passes_filter = True
                except:
                    passes_filter = False
            else:
                # Нет ElementFilter'а (редкий случай) - считаем, что фильтр влияет по категории
                passes_filter = True

            if not passes_filter:
                continue

            # Проверяем, есть ли графические переопределения у фильтра на виде
            try:
                ogs = view.GetFilterOverrides(fid)
            except:
                ogs = None

            has_override = False
            try:
                has_override = has_any_override(ogs)
            except:
                has_override = False

            # Список категорий по имени
            cat_names = []
            if cats:
                for cid in cats:
                    try:
                        cat = doc.Settings.Categories.get_Item(cid)
                    except:
                        cat = None
                    if cat:
                        try:
                            cat_names.append(cat.Name)
                        except:
                            continue

            result.append({
                "filter": f_elem,
                "type": filter_type,
                "categories": cat_names,
                "has_override": has_override,
                "visible": visible_by_filter,
            })

        # Фильтр по выбору
        elif isinstance(f_elem, SelectionFilterElement):
            passes_filter = False
            try:
                elem_ids = f_elem.GetElementIds()
                passes_filter = elem_ids is not None and elem_ids.Contains(element.Id)
            except:
                passes_filter = False

            if not passes_filter:
                continue

            # Для SelectionFilterElement графические настройки обычно не используются,
            # но на всякий случай проверим GetFilterOverrides.
            try:
                ogs = view.GetFilterOverrides(fid)
            except:
                ogs = None

            has_override = False
            try:
                has_override = has_any_override(ogs)
            except:
                has_override = False

            result.append({
                "filter": f_elem,
                "type": filter_type,
                "categories": [],
                "has_override": has_override,
                "visible": visible_by_filter,
            })

        else:
            # Другие типы фильтров - пропускаем
            continue

    return result


def _get_world_box_from_view_box(box):
    """
    Строит мировой AABB для CropBox / SectionBox:
    берём 8 углов локального бокса, умножаем на Transform и строим общий min/max.
    """
    if box is None:
        return None

    try:
        bb_min = box.Min
        bb_max = box.Max
        t = box.Transform
    except:
        return None

    pts = [
        XYZ(bb_min.X, bb_min.Y, bb_min.Z),
        XYZ(bb_min.X, bb_min.Y, bb_max.Z),
        XYZ(bb_min.X, bb_max.Y, bb_min.Z),
        XYZ(bb_min.X, bb_max.Y, bb_max.Z),
        XYZ(bb_max.X, bb_min.Y, bb_min.Z),
        XYZ(bb_max.X, bb_min.Y, bb_max.Z),
        XYZ(bb_max.X, bb_max.Y, bb_min.Z),
        XYZ(bb_max.X, bb_max.Y, bb_max.Z),
    ]

    xs = []
    ys = []
    zs = []
    for p in pts:
        try:
            wp = t.OfPoint(p)
        except:
            continue
        xs.append(wp.X)
        ys.append(wp.Y)
        zs.append(wp.Z)

    if not xs or not ys or not zs:
        return None

    world_min = XYZ(min(xs), min(ys), min(zs))
    world_max = XYZ(max(xs), max(ys), max(zs))

    class WBox(object):
        def __init__(self, mn, mx):
            self.Min = mn
            self.Max = mx

    return WBox(world_min, world_max)


def _aabb_intersects(a_min, a_max, b_min, b_max):
    """Проверка пересечения двух мировых AABB."""
    try:
        no_intersection = (
            a_max.X < b_min.X or a_min.X > b_max.X or
            a_max.Y < b_min.Y or a_min.Y > b_max.Y or
            a_max.Z < b_min.Z or a_min.Z > b_max.Z
        )
    except:
        return None
    return not no_intersection


def _aabb_intersects_2d(a_min, a_max, b_min, b_max):
    """Проверка пересечения двух AABB только по X и Y (для планов)."""
    try:
        no_intersection = (
            a_max.X < b_min.X or a_min.X > b_max.X or
            a_max.Y < b_min.Y or a_min.Y > b_max.Y
        )
    except:
        return None
    return not no_intersection


MM_PER_FOOT = 304.8
VIEW_RANGE_MARGIN_MM = 10.0


def _plane_info(view, view_range, plane):
    try:
        level_id = view_range.GetLevelId(plane)
        if level_id == PlanViewRange.Unlimited:
            return {"unlimited": True, "z": None}
        document = view.Document
        if level_id == PlanViewRange.Current:
            level = view.GenLevel
        elif level_id in (PlanViewRange.LevelAbove, PlanViewRange.LevelBelow):
            associated = view.GenLevel
            if associated is None:
                return None
            elevation = associated.ProjectElevation
            levels = list(FilteredElementCollector(document).OfClass(Level))
            if level_id == PlanViewRange.LevelAbove:
                candidates = [item for item in levels if item.ProjectElevation > elevation + 1e-6]
                level = min(candidates, key=lambda item: item.ProjectElevation) if candidates else None
            else:
                candidates = [item for item in levels if item.ProjectElevation < elevation - 1e-6]
                level = max(candidates, key=lambda item: item.ProjectElevation) if candidates else None
        else:
            level = document.GetElement(level_id)
        if level is None:
            return None
        offset = view_range.GetOffset(plane)
        elevation = level.ProjectElevation
        return {"level": level.Name, "elevation": elevation,
                "offset": offset, "z": elevation + offset, "unlimited": False}
    except Exception:
        return None


def _get_plan_view_range_planes(view):
    try:
        if not isinstance(view, ViewPlan):
            return {}
        view_range = view.GetViewRange()
        return {
            "bottom": _plane_info(view, view_range, PlanViewPlane.BottomClipPlane),
            "depth": _plane_info(view, view_range, PlanViewPlane.ViewDepthPlane),
            "top": _plane_info(view, view_range, PlanViewPlane.TopClipPlane),
            "cut": _plane_info(view, view_range, PlanViewPlane.CutPlane),
        }
    except Exception:
        return {}


def _plane_z(planes, name, unlimited_z):
    plane = planes.get(name)
    if plane is None:
        return None
    return unlimited_z if plane.get("unlimited") else plane.get("z")


def _plan_range_bounds(planes, is_rcp):
    top = _plane_z(planes, "top", float("inf"))
    depth = _plane_z(planes, "depth", float("inf") if is_rcp else -float("inf"))
    bottom = _plane_z(planes, "cut" if is_rcp else "bottom", -float("inf"))
    if top is None or bottom is None or depth is None:
        return None
    low, high = (bottom, max(top, depth)) if is_rcp else (min(bottom, depth), top)
    return (low, high) if low <= high else None


def _format_m(value):
    if value == float("inf"):
        return u"без верхнего ограничения"
    if value == -float("inf"):
        return u"без нижнего ограничения"
    return u"{0:.3f} м".format(value * 0.3048)


def _format_offset_mm(value):
    return u"{0:+.0f} мм".format(value * MM_PER_FOOT)


def _plane_change(label, plane, target_z):
    if plane is None:
        return u"Не удалось определить смещение плоскости «{0}» — проверьте её уровень в секущем диапазоне.".format(label)
    if plane.get("unlimited"):
        return u"{0}: без ограничения; изменение не требуется.".format(label)
    target_offset = target_z - plane["elevation"]
    return u"{0} (уровень «{1}»): смещение {2} → {3}.".format(
        label, plane["level"], _format_offset_mm(plane["offset"]),
        _format_offset_mm(target_offset))


def _range_recommendation(crop_info):
    element_z = crop_info.get("element_z")
    issue = crop_info.get("range_issue")
    if not element_z or not issue:
        return None
    planes = crop_info.get("view_range_planes") or {}
    margin = VIEW_RANGE_MARGIN_MM / MM_PER_FOOT
    is_rcp = crop_info.get("is_rcp", False)
    steps = []
    if issue == "below":
        target_z = element_z[1] - margin
        if is_rcp:
            steps.append(_plane_change(u"Секущая плоскость", planes.get("cut"), target_z))
        else:
            steps.append(_plane_change(u"Нижняя граница", planes.get("bottom"), target_z))
            depth_z = _plane_z(planes, "depth", -float("inf"))
            if depth_z is None or depth_z > target_z:
                steps.append(_plane_change(u"Глубина проецирования", planes.get("depth"), target_z))
        text = u"Чтобы включить элемент в основной диапазон: "
    else:
        if is_rcp or crop_info.get("above_cut_visible") is not False:
            target_z = element_z[0] + margin
            text = u"Чтобы включить элемент в основной диапазон, поднимите верхнюю границу: "
            if not is_rcp and crop_info.get("above_cut_visible") is None:
                text = u"Чтобы включить габариты в общий диапазон, поднимите верхнюю границу. Допустимость отображения выше секущей плоскости зависит от категории и дисциплины: "
        else:
            target_z = element_z[0] + min(margin, (element_z[1] - element_z[0]) / 2.0)
            steps.append(_plane_change(u"Секущая плоскость", planes.get("cut"), target_z))
            text = u"Одного повышения верхней границы недостаточно. Для пересечения габаритов элемента секущей плоскостью: "
        top_z = _plane_z(planes, "top", float("inf"))
        if top_z is None or top_z < target_z:
            steps.append(_plane_change(u"Верхняя граница", planes.get("top"), target_z))
        if is_rcp:
            depth_z = _plane_z(planes, "depth", float("inf"))
            if depth_z is None or depth_z < target_z:
                steps.append(_plane_change(u"Глубина проецирования", planes.get("depth"), target_z))
    return text + u" ".join(steps) + u" Расчёт по габаритному боксу; после изменения проверьте фактическую геометрию и перекрывающие элементы."


def _analyse_plan_range(element_z, planes, is_rcp, above_cut_visible, bottom_extension=0.0):
    bounds = _plan_range_bounds(planes, is_rcp)
    result = {"view_range_z": bounds, "z_intersects": None, "range_issue": None,
              "range_excluded": None, "is_rcp": is_rcp,
              "above_cut_visible": above_cut_visible}
    if bounds is None:
        return result
    low, high = bounds
    if not is_rcp and bottom_extension:
        bottom = _plane_z(planes, "bottom", -float("inf"))
        if bottom is not None:
            low = min(low, bottom - bottom_extension)
            result["adjusted_range_z"] = (low, high)
    minimum, maximum = element_z
    result["z_intersects"] = not (maximum < low - 1e-6 or minimum > high + 1e-6)
    cut = _plane_z(planes, "cut", -float("inf"))
    if maximum < low - 1e-6:
        result["range_issue"] = "below"
        result["range_reason"] = u"Габариты элемента целиком ниже диапазона этого плана."
    elif minimum > high + 1e-6:
        result["range_issue"] = "above"
        result["range_reason"] = u"Габариты элемента целиком выше диапазона этого плана."
    elif not is_rcp and above_cut_visible is False and cut is not None and minimum > cut + 1e-6:
        result["range_issue"] = "above_cut"
        result["range_reason"] = u"Элемент целиком выше секущей плоскости. Для этой категории и дисциплины попадания под верхний предел недостаточно."
    result["range_excluded"] = bool(result["range_issue"])
    return result


def _category_matches(element, names):
    try:
        category_id = element.Category.Id
        return any(category_id == ElementId(getattr(BuiltInCategory, name))
                   for name in names if hasattr(BuiltInCategory, name))
    except Exception:
        return False


def _is_mep_element(element):
    mep_categories = (
        "OST_PipeCurves", "OST_FlexPipeCurves", "OST_PipeFitting", "OST_PipeAccessory",
        "OST_PipeInsulations", "OST_DuctCurves", "OST_FlexDuctCurves", "OST_DuctFitting",
        "OST_DuctAccessory", "OST_DuctInsulations", "OST_DuctLinings", "OST_DuctTerminal",
        "OST_Conduit", "OST_ConduitFitting", "OST_CableTray", "OST_CableTrayFitting",
        "OST_MechanicalEquipment", "OST_ElectricalEquipment", "OST_ElectricalFixtures",
        "OST_LightingFixtures", "OST_LightingDevices", "OST_PlumbingFixtures",
        "OST_Sprinklers", "OST_FireAlarmDevices", "OST_DataDevices", "OST_TelephoneDevices",
        "OST_CommunicationDevices", "OST_SecurityDevices", "OST_NurseCallDevices",
        "OST_FabricationDuctwork", "OST_FabricationPipework", "OST_FabricationContainment")
    return _category_matches(element, mep_categories)


def _plan_category_rule(view, element):
    try:
        if str(element.Category.CategoryType) != "Model" or isinstance(element, RevitLinkInstance):
            return None
        discipline = str(view.Discipline)
    except Exception:
        return None
    if _category_matches(element, ("OST_Windows", "OST_Casework", "OST_GenericModel")):
        return True
    if _is_mep_element(element):
        if discipline in ("Mechanical", "Electrical", "Plumbing"):
            return True
        if discipline == "Coordination":
            return None
    return False


def _uses_model_view_range(element):
    try:
        return (str(element.Category.CategoryType) == "Model" and
                not isinstance(element, RevitLinkInstance) and
                not _category_matches(element, ("OST_Grids", "OST_Levels", "OST_Rooms", "OST_Areas", "OST_MEPSpaces")))
    except Exception:
        return False


def _get_element_world_bbox(element, view=None, link_instance=None):
    bbox = None
    try:
        bbox = element.get_BoundingBox(None)
    except Exception:
        pass
    if bbox is None and link_instance is None and view is not None:
        try:
            bbox = element.get_BoundingBox(view)
        except Exception:
            pass
    if bbox is not None:
        try:
            if link_instance is not None:
                transform = link_instance.GetTotalTransform().Multiply(bbox.Transform)
                points = [transform.OfPoint(XYZ(x, y, z))
                          for x in (bbox.Min.X, bbox.Max.X)
                          for y in (bbox.Min.Y, bbox.Max.Y)
                          for z in (bbox.Min.Z, bbox.Max.Z)]
                return (XYZ(min(p.X for p in points), min(p.Y for p in points), min(p.Z for p in points)),
                        XYZ(max(p.X for p in points), max(p.Y for p in points), max(p.Z for p in points)))
            world = _get_world_box_from_view_box(bbox)
            if world is not None:
                return world.Min, world.Max
        except Exception:
            pass
    return None, None


def _intersects_view_box(elem_min, elem_max, box, only_xy=False):
    try:
        inverse = box.Transform.Inverse
        points = [inverse.OfPoint(XYZ(x, y, z))
                  for x in (elem_min.X, elem_max.X)
                  for y in (elem_min.Y, elem_max.Y)
                  for z in (elem_min.Z, elem_max.Z)]
        local_min = XYZ(min(p.X for p in points), min(p.Y for p in points), min(p.Z for p in points))
        local_max = XYZ(max(p.X for p in points), max(p.Y for p in points), max(p.Z for p in points))
        if only_xy:
            return _aabb_intersects_2d(local_min, local_max, box.Min, box.Max)
        return _aabb_intersects(local_min, local_max, box.Min, box.Max)
    except Exception:
        return None


def _has_local_plan_range(view, elem_min, elem_max):
    try:
        regions = FilteredElementCollector(view.Document).OfCategory(BuiltInCategory.OST_PlanRegion)
        for region in regions:
            if region.OwnerViewId != view.Id:
                continue
            region_min, region_max = _get_element_world_bbox(region, view)
            if region_min is None or _aabb_intersects_2d(elem_min, elem_max, region_min, region_max) is not False:
                return True
        return False
    except Exception:
        return None


def _view_collector_contains(view, element):
    try:
        ids = Clist[ElementId]()
        ids.Add(element.Id)
        collector = FilteredElementCollector(view.Document, view.Id)
        return collector.WherePasses(ElementIdSetFilter(ids)).GetElementCount() > 0
    except Exception:
        return None


def get_crop_diagnostic(view, element, linked_info=None):
    """Возвращает точные данные о габаритах элемента и ограничениях вида."""
    check_element = linked_info.get("linked_element") if linked_info else element
    if check_element is None:
        return {}
    link_instance = linked_info.get("link_instance") if linked_info else None
    elem_min, elem_max = _get_element_world_bbox(check_element, view, link_instance)
    if elem_min is None or elem_max is None:
        return {"status": u"не удалось получить BoundingBox элемента"}

    result = {
        "element_min": elem_min,
        "element_max": elem_max,
        "element_z": (elem_min.Z, elem_max.Z),
    }

    if isinstance(view, ViewPlan):
        planes = _get_plan_view_range_planes(view)
        result["view_range_planes"] = planes
        try:
            is_rcp = view.ViewType == ViewType.CeilingPlan
        except Exception:
            result["range_note"] = u"Не удалось определить тип плана; диапазон по высоте не проверен."
            return result
        result["is_rcp"] = is_rcp
        try:
            result["discipline"] = str(view.Discipline)
        except Exception:
            pass
        rule = _plan_category_rule(view, check_element)
        if _uses_model_view_range(check_element):
            bottom_extension = 4.0 if _category_matches(check_element, (
                "OST_Floors", "OST_Stairs", "OST_StairsRuns", "OST_StairsLandings", "OST_Ramps")) else 0.0
            result.update(_analyse_plan_range(result["element_z"], planes, is_rcp, rule, bottom_extension))
            result["range_recommendation"] = _range_recommendation(result)
        else:
            result["view_range_z"] = _plan_range_bounds(planes, is_rcp)
            result["range_note"] = u"Категорийные правила диапазона для этого элемента/дисциплины не определены; пересечение бокса не подтверждает видимость."
        if linked_info:
            result["range_excluded"] = None
            result["range_note"] = u"Отметки элемента связи приведены в координатах основного файла. Диапазон активного вида показан для сравнения: связь может использовать связанный вид или собственные настройки диапазона."
        else:
            local_range = _has_local_plan_range(view, elem_min, elem_max)
            if local_range is not False and not _is_mep_element(check_element):
                result["range_excluded"] = None
                result["range_note"] = u"Область плана может задавать локальный диапазон для элемента. Рекомендация ниже относится к общему диапазону вида."

        try:
            if view.CropBoxActive:
                crop = _get_world_box_from_view_box(view.CropBox)
                result["crop_box"] = crop
                if crop is not None:
                    result["xy_intersects"] = _intersects_view_box(elem_min, elem_max, view.CropBox, True)
            else:
                result["crop_box"] = None
                result["xy_intersects"] = True
        except:
            result["crop_box"] = None
            result["xy_intersects"] = None
        result["status"] = u"план: проверены CropBox по XY и View Range по Z"
        return result

    if isinstance(view, View3D):
        box = None
        try:
            if view.IsSectionBoxActive:
                box = view.GetSectionBox()
        except:
            pass
        if box is None:
            try:
                if view.CropBoxActive:
                    box = view.CropBox
            except:
                pass
        result["crop_box"] = _get_world_box_from_view_box(box) if box is not None else None
        result["box_intersects"] = _intersects_view_box(elem_min, elem_max, box) if box is not None else None
        result["status"] = u"3D: проверен Section Box"
        try:
            if not view.IsSectionBoxActive:
                result["box_intersects"] = (_intersects_view_box(elem_min, elem_max, view.CropBox, True)
                                            if view.CropBoxActive else None)
                result["status"] = u"3D: проверена экранная подрезка по XY"
        except Exception:
            pass
        return result

    try:
        if view.CropBoxActive:
            result["box_intersects"] = _intersects_view_box(elem_min, elem_max, view.CropBox, True)
            result["status"] = u"Проверена подрезка в плоскости вида; дальняя граница отдельно не проверена."
    except Exception:
        pass
    return result


def _phase_label(document, phase_id):
    try:
        phase = document.GetElement(phase_id)
        return phase.Name if phase is not None else u"—"
    except:
        return u"—"


def _phase_sequence(document, phase_id):
    try:
        for index, phase in enumerate(document.Phases):
            if phase.Id == phase_id:
                return index
    except:
        return None


def get_phase_design_info(view, element, linked_info=None):
    result = {}
    check_element = linked_info.get("linked_element") if linked_info else element
    check_doc = linked_info.get("link_doc") if linked_info and linked_info.get("link_doc") else doc
    if check_element is None or check_doc is None:
        return result

    if linked_info:
        result["phase_note"] = u"Для элемента связи фазы и варианты зависят от сопоставления фаз и настроек отображения связи; фазы разных документов по порядковым номерам не сравниваются."
        return result

    try:
        phase_param = view.get_Parameter(BuiltInParameter.VIEW_PHASE)
        view_phase_id = phase_param.AsElementId() if phase_param is not None else ElementId.InvalidElementId
        created_id = check_element.CreatedPhaseId
        demolished_id = check_element.DemolishedPhaseId
        view_sequence = _phase_sequence(doc, view_phase_id)
        created_sequence = _phase_sequence(check_doc, created_id)
        demolished_sequence = _phase_sequence(check_doc, demolished_id)
        result["view_phase_name"] = _phase_label(doc, view_phase_id)
        result["created_phase_name"] = _phase_label(check_doc, created_id)
        result["demolished_phase_name"] = _phase_label(check_doc, demolished_id)
        result["phase_visible"] = None
        if view_sequence is not None and created_sequence is not None and created_sequence > view_sequence:
            result["phase_visible"] = False
            result["phase_reason"] = u"Элемент создан на более поздней фазе, чем активный вид."
        elif view_sequence is not None and demolished_sequence is not None and demolished_sequence < view_sequence:
            result["phase_visible"] = False
            result["phase_reason"] = u"Элемент демонтирован до фазы активного вида."
        elif view_sequence is not None:
            filter_param = view.get_Parameter(BuiltInParameter.VIEW_PHASE_FILTER)
            phase_filter = doc.GetElement(filter_param.AsElementId()) if filter_param is not None else None
            status = check_element.GetPhaseStatus(view_phase_id)
            result["phase_status"] = str(status)
            if phase_filter is not None and str(status) in ("New", "Existing", "Demolished", "Temporary"):
                presentation = phase_filter.GetPhaseStatusPresentation(status)
                result["phase_filter_name"] = phase_filter.Name
                result["phase_visible"] = str(presentation) != "DontShow"
                if result["phase_visible"] is False:
                    result["phase_reason"] = u"Фильтр стадий «{}» скрывает статус элемента «{}».".format(phase_filter.Name, status)
    except:
        pass

    try:
        option = check_element.DesignOption
        option_id = option.Id if option is not None else ElementId.InvalidElementId
        option_param = view.get_Parameter(BuiltInParameter.VIEWER_OPTION_VISIBILITY)
        view_option_id = option_param.AsElementId() if option_param is not None else ElementId.InvalidElementId
        result["design_option_name"] = option.Name if option is not None else u"Основная модель"
        result["view_design_option_id"] = view_option_id
        selected_option = doc.GetElement(view_option_id)
        if option is not None and selected_option is not None and option_id != view_option_id:
            element_set = option.get_Parameter(BuiltInParameter.OPTION_SET_ID)
            view_set = selected_option.get_Parameter(BuiltInParameter.OPTION_SET_ID)
            if element_set is not None and view_set is not None and element_set.AsElementId() == view_set.AsElementId():
                result["design_option_visible"] = False
                result["design_option_reason"] = u"В этом наборе вариантов вид показывает другой вариант проектирования."
    except:
        pass
    return result


def get_grid_info(view, element, linked_info=None):
    result = {}
    result["is_grid"] = False
    check_element = linked_info.get("linked_element") if linked_info else element
    if check_element is None:
        return result
    try:
        result["is_grid"] = isinstance(check_element, Grid)
    except:
        try:
            result["is_grid"] = check_element.Category.Id == ElementId(BuiltInCategory.OST_Grids)
        except:
            result["is_grid"] = False
    if not result["is_grid"]:
        return result

    if linked_info:
        result["note"] = u"Экстенты оси связи и её отображение необходимо проверить в связанном виде."
        return result

    if not isinstance(view, View3D):
        return result

    try:
        shown_level_ids = view.GetLevelsThatShowGrids()
        result["shown_level_ids"] = set(_id_value(item) for item in shown_level_ids)
        result["shown_level_names"] = []
        for level_id in shown_level_ids:
            level = doc.GetElement(level_id)
            if level is not None:
                result["shown_level_names"].append(level.Name)
        if not result["shown_level_ids"]:
            result["three_d_setting"] = u"В 3D-виде не выбран ни один уровень в настройке «Показать оси»."
    except:
        result["shown_level_ids"] = None
        result["shown_level_names"] = []
        result["note"] = u"Не удалось прочитать настройку «Показать оси» этого 3D-вида."
        return result

    z_min = None
    z_max = None
    try:
        extents = check_element.GetExtents()
        z_min = extents.MinimumPoint.Z
        z_max = extents.MaximumPoint.Z
    except Exception:
        result["note"] = u"Не удалось получить пространственные экстенты оси; высота её линии не используется вместо экстентов."
    result["grid_z_min"] = z_min
    result["grid_z_max"] = z_max
    result["grid_intersects_shown_level"] = None
    if z_min is not None and z_max is not None:
        for level in FilteredElementCollector(doc).OfClass(Level):
            try:
                if _id_value(level.Id) in result.get("shown_level_ids", set()) and \
                         z_min - 1e-6 <= level.ProjectElevation <= z_max + 1e-6:
                    result["grid_intersects_shown_level"] = True
                    break
            except:
                continue
        if result["grid_intersects_shown_level"] is not True and result.get("shown_level_ids"):
            result["grid_intersects_shown_level"] = False
    return result


def get_visibility_info(view, element, linked_info=None):
    """Собирает дополнительную информацию о видимости и переопределениях для элемента и его категории."""
    info = {}

    if view is None or element is None:
        return info

    # Определяем, с каким элементом работаем для проверки категории
    # Для элементов из связи - используем linked_element
    linked_element = None
    link_instance = None
    if linked_info:
        linked_element = linked_info.get("linked_element")
        link_instance = linked_info.get("link_instance")

    # Категория для проверки - либо элемента из связи, либо обычного элемента
    check_element = linked_element if linked_element else element
    
    category = _get_element_category_for_filters(check_element)
    if category is not None:
        try:
            info["category_name"] = category.Name
        except:
            info["category_name"] = None

        # Скрыта ли категория на виде
        try:
            info["category_hidden"] = (None if linked_element is not None
                                       else bool(view.GetCategoryHidden(category.Id)))
        except:
            info["category_hidden"] = None

        # Переопределения категории на виде
        try:
            cat_ogs = view.GetCategoryOverrides(category.Id) if linked_element is None else None
        except:
            cat_ogs = None

        has_cat_overrides = False
        try:
            has_cat_overrides = has_any_override(cat_ogs)
        except:
            has_cat_overrides = False

        info["category_has_overrides"] = has_cat_overrides
    else:
        info["category_name"] = None
        info["category_hidden"] = None
        info["category_has_overrides"] = False

    # Постоянно скрыт ли элемент на виде (Hide in View / Скрыть при просмотре)
    # Для связей проверяем сам экземпляр связи
    try:
        info["element_hidden"] = element.IsHidden(view)
    except:
        info["element_hidden"] = None

    # Переопределения конкретного элемента (экземпляра связи)
    try:
        elem_ogs = view.GetElementOverrides(element.Id)
    except:
        elem_ogs = None

    has_elem_overrides = False
    try:
        has_elem_overrides = has_any_override(elem_ogs)
    except:
        has_elem_overrides = False

    info["element_has_overrides"] = has_elem_overrides
    if linked_element is None:
        try:
            if check_element.ViewSpecific and check_element.OwnerViewId != view.Id:
                owner = doc.GetElement(check_element.OwnerViewId)
                active_primary = view.GetPrimaryViewId()
                owner_primary = owner.GetPrimaryViewId() if owner is not None else ElementId.InvalidElementId
                active_root = active_primary if active_primary != ElementId.InvalidElementId else view.Id
                owner_root = owner_primary if owner_primary != ElementId.InvalidElementId else check_element.OwnerViewId
                if active_root != owner_root:
                    info["owner_view_hidden"] = True
                    info["owner_view_name"] = owner.Name if owner is not None else u"неизвестный вид"
        except Exception:
            pass

    # Временный режим вида (изоляция/скрытие, Показать скрытые элементы и т.п.)
    try:
        info["reveal_hidden_elements"] = view.IsInTemporaryViewMode(TemporaryViewMode.RevealHiddenElements)
        info["temporary_view_mode"] = "RevealHiddenElements" if info["reveal_hidden_elements"] else None
    except:
        info["temporary_view_mode"] = None

    try:
        info["temporary_hide_isolate"] = view.IsInTemporaryViewMode(TemporaryViewMode.TemporaryHideIsolate)
    except:
        info["temporary_hide_isolate"] = None
    if info.get("temporary_hide_isolate") and linked_element is None:
        try:
            info["temporary_element_visible"] = view.IsElementVisibleInTemporaryViewMode(
                TemporaryViewMode.TemporaryHideIsolate, element.Id)
        except Exception:
            info["temporary_element_visible"] = None
    try:
        info["temporary_view_properties"] = view.IsInTemporaryViewMode(TemporaryViewMode.TemporaryViewProperties)
    except:
        info["temporary_view_properties"] = None

    try:
        template_id = view.ViewTemplateId
        info["view_template_name"] = doc.GetElement(template_id).Name if template_id != ElementId.InvalidElementId else None
    except:
        info["view_template_name"] = None

    phase_info = get_phase_design_info(view, element, linked_info)
    for key, value in phase_info.items():
        info[key] = value
    info["grid_info"] = get_grid_info(view, element, linked_info)

    # Попадает ли элемент в объём подрезки вида / секущий диапазон / 3D-бокс
    # Для элементов из связи - проверяем с учётом трансформации связи
    info["inside_crop"] = None
    if linked_element is None:
        info["view_collector_contains"] = _view_collector_contains(view, element)
    else:
        info["link_note"] = u"Категории, фильтры, варианты и рабочие наборы элемента связи требуют проверки в настройках отображения связи. Фильтры основного вида не считаются подтверждённой причиной скрытия элемента связи."
    try:
        info["crop_diagnostic"] = get_crop_diagnostic(view, element, linked_info)
        crop_info = info["crop_diagnostic"]
        checks = [crop_info.get("xy_intersects"), crop_info.get("box_intersects")]
        if not linked_info:
            if info.get("view_collector_contains") is True and crop_info.get("range_excluded"):
                crop_info["range_excluded"] = None
                crop_info["range_note"] = u"Revit включает элемент в набор кандидатов вида: общий диапазон не подтверждает его невидимость. Возможны локальный диапазон, подложка или специальные правила отображения."
            if crop_info.get("range_excluded") is not None:
                checks.append(not crop_info["range_excluded"])
        if any(check is False for check in checks):
            info["inside_crop"] = False if not linked_info else None
        elif any(check is True for check in checks):
            info["inside_crop"] = True
    except:
        info["crop_diagnostic"] = {}

    # Дополнительно для связей - проверяем видимость категории "Связанные файлы"
    if linked_info:
        link_category = _get_element_category_for_filters(element)
        if link_category:
            try:
                info["link_category_name"] = link_category.Name
                info["link_category_hidden"] = bool(view.GetCategoryHidden(link_category.Id))
            except:
                pass
        
        # Проверяем, скрыт ли сам экземпляр связи на виде
        try:
            info["link_instance_hidden"] = element.IsHidden(view)
        except:
            info["link_instance_hidden"] = None
        
    # === Проверка рабочих наборов ===
    # Проверяем, включена ли работа с рабочими наборами в документе
    try:
        check_doc_for_workset = linked_info.get("link_doc") if linked_info and linked_element is not None else doc
        if doc.IsWorkshared or (check_doc_for_workset is not None and check_doc_for_workset.IsWorkshared):
            workset_table = doc.GetWorksetTable()
            
            # Для элемента из связи проверяем рабочий набор linked_element
            check_elem_for_workset = linked_element if linked_element else element
            
            # Получаем рабочий набор элемента
            try:
                workset_id = check_elem_for_workset.WorksetId
                if workset_id and workset_id.IntegerValue != -1:
                    # Получаем информацию о рабочем наборе
                    if check_doc_for_workset and check_doc_for_workset.IsWorkshared:
                        ws_table = check_doc_for_workset.GetWorksetTable()
                        workset = ws_table.GetWorkset(workset_id)
                        if workset:
                            info["workset_name"] = workset.Name
                            info["workset_is_open"] = workset.IsOpen
                            
                            # Проверяем видимость рабочего набора на виде
                            try:
                                ws_visibility = view.GetWorksetVisibility(workset_id) if linked_element is None else None
                                if ws_visibility is None:
                                    info["workset_visible_on_view"] = None
                                elif ws_visibility == WorksetVisibility.Hidden:
                                    info["workset_visible_on_view"] = False
                                elif ws_visibility == WorksetVisibility.Visible:
                                    info["workset_visible_on_view"] = True
                                else:
                                    # UseGlobalSetting - используем глобальную настройку
                                    defaults = WorksetDefaultVisibilitySettings.GetWorksetDefaultVisibilitySettings(check_doc_for_workset)
                                    info["workset_visible_on_view"] = defaults.IsWorksetVisible(workset_id)
                            except:
                                info["workset_visible_on_view"] = None
            except:
                pass
            
            # Для связей - также проверяем рабочий набор самой связи
            if linked_info and element:
                try:
                    link_workset_id = element.WorksetId
                    if link_workset_id and link_workset_id.IntegerValue != -1:
                        link_workset = workset_table.GetWorkset(link_workset_id)
                        if link_workset:
                            info["link_workset_name"] = link_workset.Name
                            info["link_workset_is_open"] = link_workset.IsOpen
                            
                            # Проверяем видимость рабочего набора связи на виде
                            try:
                                link_ws_visibility = view.GetWorksetVisibility(link_workset_id)
                                if link_ws_visibility == WorksetVisibility.Hidden:
                                    info["link_workset_visible_on_view"] = False
                                elif link_ws_visibility == WorksetVisibility.Visible:
                                    info["link_workset_visible_on_view"] = True
                                else:
                                    defaults = WorksetDefaultVisibilitySettings.GetWorksetDefaultVisibilitySettings(doc)
                                    info["link_workset_visible_on_view"] = defaults.IsWorksetVisible(link_workset_id)
                            except:
                                info["link_workset_visible_on_view"] = None
                except:
                    pass
    except:
        pass

    return info


def show_result(filters_info, visibility_info, view, element, linked_info=None):
    """Выводит результаты в окно вывода pyRevit в виде Markdown-таблиц."""
    output.print_md(u"---")
    output.print_md(u"## 🔍 К каким фильтрам относится элемент?")
    output.print_md(u"")

    try:
        view_title = u"{} ({})".format(view.Name, view.ViewType)
    except:
        view_title = view.Name

    try:
        elem_id_str = str(_id_value(element.Id))
    except:
        elem_id_str = str(element.Id)

    output.print_md(u"**Активный вид:** {}  ".format(view_title))
    output.print_md(u"**ID элемента (в активном файле):** `{}`  ".format(elem_id_str))

    # Доп. информация, если элемент выбран из связи
    if linked_info:
        link_instance = linked_info.get("link_instance")
        linked_element = linked_info.get("linked_element")
        linked_id = linked_info.get("linked_element_id")
        link_doc = linked_info.get("link_doc")

        output.print_md(u"")
        output.print_md(u"### 🔗 Элемент из связанной модели")

        try:
            link_name = link_instance.Name if link_instance else u"—"
        except:
            link_name = u"—"

        try:
            link_doc_title = link_doc.Title if link_doc else u"—"
        except:
            link_doc_title = u"—"

        try:
            linked_id_str = str(_id_value(linked_id)) if linked_id else u"—"
        except:
            linked_id_str = u"—"

        try:
            linked_cat = linked_element.Category.Name if linked_element and linked_element.Category else u"—"
        except:
            linked_cat = u"—"

        link_table_data = [
            [u"Связь", link_name],
            [u"Файл связи", link_doc_title],
            [u"ID элемента в связи", linked_id_str],
            [u"Категория элемента", linked_cat],
        ]
        
        # Показываем статус скрытия экземпляра связи
        link_instance_hidden = visibility_info.get("link_instance_hidden")
        if link_instance_hidden is True:
            link_table_data.append([u"⚠️ Экземпляр связи", u"СКРЫТ на виде"])
        elif link_instance_hidden is False:
            link_table_data.append([u"Экземпляр связи", u"не скрыт через «Скрыть при просмотре»"])
        
        # Показываем статус видимости категории
        cat_hidden = visibility_info.get("category_hidden")
        if cat_hidden is True:
            link_table_data.append([u"⚠️ Видимость категории", u"СКРЫТА на виде"])
        elif cat_hidden is False:
            link_table_data.append([u"Видимость категории", u"не скрыта настройкой категории"])
        
        # Показываем статус категории "Связанные файлы"
        link_cat_hidden = visibility_info.get("link_category_hidden")
        link_cat_name = visibility_info.get("link_category_name", u"Связанные файлы")
        if link_cat_hidden is True:
            link_table_data.append([u"⚠️ Категория «{}»".format(link_cat_name), u"СКРЫТА на виде"])
        elif link_cat_hidden is False:
            link_table_data.append([u"Категория «{}»".format(link_cat_name), u"не скрыта настройкой категории"])
        
        # Показываем статус скрытия элемента из связи
        linked_elem_hidden = visibility_info.get("linked_element_hidden")
        if linked_elem_hidden is True:
            link_table_data.append([u"⚠️ Элемент в связи", u"СКРЫТ на виде (Скрыть при просмотре)"])
        elif linked_elem_hidden is False:
            link_table_data.append([u"Элемент в связи", u"отображается"])
        
        output.print_table(link_table_data, columns=[u"Параметр", u"Значение"])
        output.print_md(u"")

    output.print_md(u"")

    # --- Блок причин невидимости ---
    cat_hidden = visibility_info.get("category_hidden")
    cat_name = visibility_info.get("category_name")
    elem_hidden = visibility_info.get("element_hidden")
    link_cat_hidden = visibility_info.get("link_category_hidden")
    link_cat_name = visibility_info.get("link_category_name")
    link_instance_hidden = visibility_info.get("link_instance_hidden")
    linked_element_hidden = visibility_info.get("linked_element_hidden")
    tvm = visibility_info.get("temporary_view_mode")
    inside_crop = visibility_info.get("inside_crop")
    
    # Рабочие наборы
    workset_name = visibility_info.get("workset_name")
    workset_is_open = visibility_info.get("workset_is_open")
    workset_visible = visibility_info.get("workset_visible_on_view")
    link_workset_name = visibility_info.get("link_workset_name")
    link_workset_is_open = visibility_info.get("link_workset_is_open")
    link_workset_visible = visibility_info.get("link_workset_visible_on_view")
    
    reveal_mode = False
    if tvm and "RevealHiddenElements" in tvm:
        reveal_mode = True

    # Фильтры, которые выключают видимость (visible == False)
    hiding_filters = [f for f in filters_info if f.get("visible") is False]

    reasons = []

    # Проверка скрытия экземпляра связи
    if linked_info and link_instance_hidden:
        if reveal_mode:
            reasons.append(u"🔗 <span style='color:#e74c3c;'>Экземпляр связи скрыт на виде (Скрыть при просмотре), сейчас виден только в режиме «Показать скрытые элементы».</span>")
        else:
            reasons.append(u"🔗 <span style='color:#e74c3c;'>Экземпляр связи скрыт на виде (Скрыть при просмотре).</span>")

    if elem_hidden and not linked_info:
        if reveal_mode:
            reasons.append(u"🔴 <span style='color:#e74c3c;'>Элемент скрыт на виде (Скрыть при просмотре), сейчас отображается только из-за режима «Показать скрытые элементы».</span>")
        else:
            reasons.append(u"🔴 <span style='color:#e74c3c;'>Элемент скрыт на виде (Скрыть при просмотре).</span>")

    if cat_hidden:
        cat_name_str = u"«{}»".format(cat_name) if cat_name else u"элемента"
        if reveal_mode:
            reasons.append(u"🟥 <span style='color:#e74c3c;'>Категория {} скрыта на виде, видна только в режиме «Показать скрытые элементы».</span>".format(cat_name_str))
        else:
            reasons.append(u"🟥 <span style='color:#e74c3c;'>Категория {} скрыта на виде.</span>".format(cat_name_str))

    # Проверка категории "Связанные файлы" для элементов из связи
    if link_cat_hidden:
        link_cat_str = u"«{}»".format(link_cat_name) if link_cat_name else u"«Связанные файлы»"
        if reveal_mode:
            reasons.append(u"🟥 <span style='color:#e74c3c;'>Категория {} скрыта на виде (связь не отображается), видна только в режиме «Показать скрытые элементы».</span>".format(link_cat_str))
        else:
            reasons.append(u"🟥 <span style='color:#e74c3c;'>Категория {} скрыта на виде (связь не отображается).</span>".format(link_cat_str))

    # Проверка рабочих наборов
    if workset_is_open is False:
        ws_name_str = u"«{}»".format(workset_name) if workset_name else u"элемента"
        reasons.append(u"📁 <span style='color:#e74c3c;'>Рабочий набор {} закрыт (не загружен в память).</span>".format(ws_name_str))
    
    if workset_visible is False:
        ws_name_str = u"«{}»".format(workset_name) if workset_name else u"элемента"
        reasons.append(u"📁 <span style='color:#e74c3c;'>Рабочий набор {} скрыт на виде (Видимость рабочих наборов).</span>".format(ws_name_str))

    # Проверка рабочего набора связи
    if link_workset_is_open is False:
        link_ws_name_str = u"«{}»".format(link_workset_name) if link_workset_name else u"связи"
        reasons.append(u"📁 <span style='color:#e74c3c;'>Рабочий набор {} (связь) закрыт (не загружен в память).</span>".format(link_ws_name_str))
    
    if link_workset_visible is False:
        link_ws_name_str = u"«{}»".format(link_workset_name) if link_workset_name else u"связи"
        reasons.append(u"📁 <span style='color:#e74c3c;'>Рабочий набор {} (связь) скрыт на виде (Видимость рабочих наборов).</span>".format(link_ws_name_str))

    if hiding_filters:
        names = []
        for finfo in hiding_filters:
            f = finfo["filter"]
            try:
                names.append(f.Name)
            except:
                names.append(u"<без имени>")
        names_str = u", ".join(names)
        reasons.append(u"🚫 <span style='color:#e74c3c;'>Видимость элемента отключена фильтром(ами) вида: {}</span>".format(names_str))

    grid_info = visibility_info.get("grid_info", {})
    if grid_info.get("is_grid"):
        grid_setting = grid_info.get("three_d_setting")
        if grid_setting:
            reasons.append(u"📐 <span style='color:#e74c3c;'>{}</span>".format(grid_setting))
        if grid_info.get("grid_intersects_shown_level") is False:
            reasons.append(u"📐 <span style='color:#e74c3c;'>3D-экстенты оси не пересекают ни один уровень, выбранный в «Показать оси».</span>")
        if grid_info.get("shown_level_names") and grid_info.get("grid_intersects_shown_level") is True:
            output.print_md(u"📐 Ось пересекает уровни 3D-вида: {}".format(
                u", ".join(grid_info.get("shown_level_names"))))

    if visibility_info.get("phase_visible") is False:
        reasons.append(u"🕒 <span style='color:#e74c3c;'>{}</span>".format(
            visibility_info.get("phase_reason", u"Элемент не проходит проверку фаз.")))
    if visibility_info.get("design_option_visible") is False:
        reasons.append(u"🔀 <span style='color:#e74c3c;'>{}</span>".format(
            visibility_info.get("design_option_reason", u"Элемент находится в другом варианте проектирования.")))
    if visibility_info.get("owner_view_hidden"):
        reasons.append(u"📄 Элемент принадлежит другому виду: «{}».".format(visibility_info.get("owner_view_name")))
    if visibility_info.get("temporary_element_visible") is False:
        reasons.append(u"🟣 <span style='color:#e74c3c;'>Элемент исключён временной изоляцией или временным скрытием.</span>")
    elif visibility_info.get("temporary_hide_isolate") is True:
        output.print_md(u"🟣 Временная изоляция/скрытие включены; сам факт включения режима не означает, что выбранный элемент скрыт.")
    if visibility_info.get("temporary_view_properties") is True:
        output.print_md(u"🟣 Временные свойства вида активны: результат ниже рассчитан по их текущему состоянию.")
    if visibility_info.get("view_template_name"):
        output.print_md(u"📋 Настройки вида получены с учётом шаблона «{}». Сам шаблон не считается причиной невидимости, если конкретная проверка этого не подтверждает.".format(
            visibility_info.get("view_template_name")))

    # Объём подрезки / секущий диапазон / глубина / 3D-бокс
    if inside_crop is False:
        crop_info = visibility_info.get("crop_diagnostic", {})
        if isinstance(view, ViewPlan):
            if crop_info.get("xy_intersects") is False:
                reasons.append(u"📦 <span style='color:#e74c3c;'>Элемент находится за пределами CropBox плана по XY.</span>")
            if crop_info.get("range_excluded") is True:
                reasons.append(u"📦 <span style='color:#e74c3c;'>{}</span>".format(crop_info.get("range_reason")))
                recommendation = crop_info.get("range_recommendation")
                if recommendation:
                    reasons.append(u"🛠 <span style='color:#e67e22;'>{}</span>".format(recommendation))
        else:
            reasons.append(u"📦 <span style='color:#e74c3c;'>Элемент не попадает в Section Box/CropBox текущего вида.</span>")

    if reveal_mode and not reasons:
        reasons.append(u"🟠 Режим «Показать скрытые элементы» включён, но явных причин скрытия элемента не обнаружено (категория и сам элемент не скрыты, фильтры не отключают видимость, по объёму подрезки элемент, вероятно, попадает в видимость).")

    if not reasons:
        reasons.append(u"🟢 <span style='color:#27ae60;'>Проверенные настройки не выявили подтверждённой причины невидимости. Это не подтверждает отображение геометрии элемента.</span>")
    
    # Дисклеймер для элементов из связи
    if visibility_info.get("link_note"):
        output.print_md(u"🔗 {}".format(visibility_info["link_note"]))
    if visibility_info.get("phase_note"):
        output.print_md(u"🕒 {}".format(visibility_info["phase_note"]))

    output.print_md(u"### ⚠️ Причины невидимости элемента")
    for r in reasons:
        output.print_md(u"- {}".format(r))
    output.print_md(u"")

    crop_info = visibility_info.get("crop_diagnostic", {})
    if crop_info.get("range_note"):
        output.print_md(u"**Уточнение диапазона:** {}".format(crop_info["range_note"]))
    candidate = visibility_info.get("view_collector_contains")
    if candidate is True:
        output.print_md(u"Revit включает элемент в набор кандидатов активного вида. Этот набор не учитывает полное перекрытие геометрии другими элементами и не гарантирует наличие видимых линий.")
    elif candidate is False:
        output.print_md(u"Revit не включает элемент в набор кандидатов активного вида. Дополнительно проверьте дисциплину, стадию, вариант, принадлежность другому виду и настройки семейства.")
    if isinstance(view, ViewPlan):
        output.print_md(u"Для плана дополнительно учитываются подложка, области плана, перекрывающая геометрия и маскировки. Для семейства проверьте видимость на плане/потолке и уровень детализации.")
        check_element = linked_info.get("linked_element") if linked_info else element
        if _category_matches(check_element, ("OST_Roofs", "OST_Walls")):
            output.print_md(u"Для стен и крыш общий диапазон и пересечение габаритов с секущей плоскостью не гарантируют видимости: проверьте профиль, проёмы, присоединения и перекрытие другими элементами. Низкие неприсоединённые стены могут отображаться в проекции даже при пересечении секущей плоскостью.")
        if _is_mep_element(check_element):
            output.print_md(u"Для инженерных элементов учитывается дисциплина вида: на видах ОВ/ВК/ЭОМ положение выше секущей плоскости само по себе не означает скрытие. Область плана не управляет отображением MEP-элементов. Проверьте также детализацию, символы подъёма/опуска и перекрытие перекрытиями/потолками.")

    # --- Таблица фильтров ---
    if filters_info:
        output.print_md(u"### ✅ Фильтры вида, влияющие на элемент")
        output.print_md(u"")
        
        filters_table_data = []
        for idx, finfo in enumerate(filters_info, 1):
            f = finfo["filter"]
            f_type = finfo.get("type") or "-"
            cat_names = finfo.get("categories") or []
            has_override = finfo.get("has_override", False)
            visible = finfo.get("visible", True)

            try:
                fname = f.Name
            except:
                fname = u"<без имени>"

            try:
                link = output.linkify(f.Id, title=fname)
            except:
                link = fname

            cat_cell = u", ".join(cat_names) if cat_names else u"—"
            override_cell = u"🎨" if has_override else u"—"

            if visible is None:
                vis_cell = u"?"
            elif visible:
                vis_cell = u"👁️"
            else:
                vis_cell = u"❌"

            filters_table_data.append([idx, link, f_type, cat_cell, override_cell, vis_cell])
        
        output.print_table(
            filters_table_data,
            columns=[u"№", u"Фильтр", u"Тип", u"Категории фильтра", u"Графика", u"Видимость"]
        )
        output.print_md(u"")
    else:
        if linked_info and linked_info.get("linked_element") is not None:
            output.print_md(u"### Фильтры элемента связи: проверяются в параметрах отображения связи и связанном виде.")
        else:
            output.print_md(u"### Для активного вида не найдено включённых фильтров, которые бы отбирали этот элемент.")
        output.print_md(u"")

    # --- Дополнительная информация о видимости ---
    output.print_md(u"### 👁 Дополнительные настройки вида, влияющие на элемент")

    settings_table_data = []
    
    cat_name = visibility_info.get("category_name")
    settings_table_data.append([u"Категория элемента", cat_name or u"—"])

    grid_info = visibility_info.get("grid_info", {})
    if grid_info.get("is_grid") and isinstance(view, View3D):
        shown_levels = grid_info.get("shown_level_names") or []
        if grid_info.get("note"):
            settings_table_data.append([u"Проверка осей", grid_info["note"]])
        settings_table_data.append([u"Уровни настройки «Показать оси»", u", ".join(shown_levels) if shown_levels else
                                    (u"не определено" if grid_info.get("note") else u"не выбраны")])
        grid_intersection = grid_info.get("grid_intersects_shown_level")
        if grid_intersection is True:
            grid_intersection_text = u"пересекает"
        elif grid_intersection is False:
            grid_intersection_text = u"не пересекает"
        else:
            grid_intersection_text = u"не определено"
        settings_table_data.append([u"Пересечение оси с уровнями 3D-вида", grid_intersection_text])
        if grid_info.get("grid_z_min") is not None:
            settings_table_data.append([u"Z-диапазон 3D-экстентов оси", u"{0:.3f} … {1:.3f}".format(
                grid_info.get("grid_z_min"), grid_info.get("grid_z_max"))])

    if visibility_info.get("view_phase_name"):
        settings_table_data.append([u"Фаза вида", visibility_info.get("view_phase_name")])
        settings_table_data.append([u"Фаза создания элемента", visibility_info.get("created_phase_name", u"—")])
        settings_table_data.append([u"Фаза демонтажа элемента", visibility_info.get("demolished_phase_name", u"—")])
        if visibility_info.get("phase_filter_name"):
            settings_table_data.append([u"Фильтр стадий", visibility_info["phase_filter_name"]])
            settings_table_data.append([u"Статус элемента на стадии", visibility_info.get("phase_status", u"—")])
    if visibility_info.get("design_option_name"):
        settings_table_data.append([u"Вариант проектирования элемента", visibility_info.get("design_option_name")])
    if visibility_info.get("view_template_name"):
        settings_table_data.append([u"Шаблон вида", visibility_info.get("view_template_name")])

    if cat_hidden is None:
        cat_hidden_str = u"неизвестно"
    else:
        cat_hidden_str = u"скрыта" if cat_hidden else u"не скрыта настройкой категории"
    settings_table_data.append([u"Категория на виде", cat_hidden_str])

    cat_has_over = visibility_info.get("category_has_overrides", False)
    settings_table_data.append([u"Переопределения графики категории", u"есть" if cat_has_over else u"нет"])

    # Для элементов из связи - показываем статус категории "Связанные файлы"
    if linked_info:
        link_cat_name_show = visibility_info.get("link_category_name", u"Связанные файлы")
        if link_cat_hidden is None:
            link_cat_hidden_str = u"неизвестно"
        else:
            link_cat_hidden_str = u"скрыта" if link_cat_hidden else u"не скрыта настройкой категории"
        settings_table_data.append([u"Категория «{}»".format(link_cat_name_show), link_cat_hidden_str])

    elem_has_over = visibility_info.get("element_has_overrides", False)
    settings_table_data.append([u"Переопределения графики элемента", u"есть" if elem_has_over else u"нет"])

    # Рабочие наборы
    if workset_name:
        ws_open_str = u"открыт" if workset_is_open else u"закрыт"
        if workset_visible is None:
            ws_vis_str = u"неизвестно"
        elif workset_visible:
            ws_vis_str = u"отображается"
        else:
            ws_vis_str = u"скрыт"
        settings_table_data.append([u"Рабочий набор элемента", u"{} ({}, на виде: {})".format(workset_name, ws_open_str, ws_vis_str)])
    
    # Рабочий набор связи
    if link_workset_name:
        link_ws_open_str = u"открыт" if link_workset_is_open else u"закрыт"
        if link_workset_visible is None:
            link_ws_vis_str = u"неизвестно"
        elif link_workset_visible:
            link_ws_vis_str = u"отображается"
        else:
            link_ws_vis_str = u"скрыт"
        settings_table_data.append([u"Рабочий набор связи", u"{} ({}, на виде: {})".format(link_workset_name, link_ws_open_str, link_ws_vis_str)])

    # Объём подрезки вида
    if inside_crop is None:
        crop_str = u"не определено (подрезка отключена или данные недоступны)"
    else:
        crop_str = u"габариты не исключены проверенными ограничениями" if inside_crop else u"габариты исключены ограничениями вида"
    settings_table_data.append([u"Объём подрезки / секущий диапазон", crop_str])

    crop_info = visibility_info.get("crop_diagnostic", {})
    if crop_info.get("discipline"):
        settings_table_data.append([u"Дисциплина вида", crop_info["discipline"]])
    for key, label in (("top", u"Верхняя граница"), ("cut", u"Секущая плоскость"),
                       ("bottom", u"Нижняя граница"), ("depth", u"Глубина проецирования")):
        plane = (crop_info.get("view_range_planes") or {}).get(key)
        if plane is None:
            plane_text = u"не определено"
        elif plane.get("unlimited"):
            plane_text = u"без ограничения"
        else:
            plane_text = u"{}; уровень «{}», смещение {}".format(
                _format_m(plane["z"]), plane["level"], _format_offset_mm(plane["offset"]))
        if key == "bottom" and crop_info.get("is_rcp"):
            plane_text = u"не используется на плане потолка"
        if isinstance(view, ViewPlan):
            settings_table_data.append([label, plane_text])
    element_z = crop_info.get("element_z")
    if element_z:
        settings_table_data.append([u"Габариты элемента по Z", u"{0} … {1}".format(
            _format_m(element_z[0]), _format_m(element_z[1]))])
    view_range_z = crop_info.get("view_range_z")
    if view_range_z:
        settings_table_data.append([u"View Range по Z", u"{0} … {1}".format(
            _format_m(view_range_z[0]), _format_m(view_range_z[1]))])
    adjusted_range = crop_info.get("adjusted_range_z")
    if adjusted_range:
        settings_table_data.append([u"Диапазон с исключением для перекрытий/лестниц/пандусов", u"{0} … {1}; учтены 4 фута ниже нижней границы".format(
            _format_m(adjusted_range[0]), _format_m(adjusted_range[1]))])
    if crop_info.get("range_recommendation"):
        settings_table_data.append([u"Рекомендация по View Range", crop_info.get("range_recommendation")])
    if crop_info.get("xy_intersects") is not None:
        settings_table_data.append([u"Пересечение CropBox по XY", u"да" if crop_info.get("xy_intersects") else u"нет"])
    if crop_info.get("z_intersects") is not None:
        settings_table_data.append([u"Пересечение View Range по Z", u"да" if crop_info.get("z_intersects") else u"нет"])
    if crop_info.get("box_intersects") is not None:
        settings_table_data.append([u"Пересечение Section Box/CropBox", u"да" if crop_info.get("box_intersects") else u"нет"])

    if tvm:
        if reveal_mode:
            tvm_str = u"RevealHiddenElements (Показать скрытые элементы)"
        else:
            tvm_str = tvm
        settings_table_data.append([u"Временный режим вида", tvm_str])
    else:
        settings_table_data.append([u"Временный режим вида", u"—"])

    output.print_table(settings_table_data, columns=[u"Параметр", u"Значение"])
    output.print_md(u"")
    output.print_md(u"---")
    output.print_md(u"_Подсказка: клик по имени фильтра откроет его свойства в Revit._")


def main():
    view = doc.ActiveView
    if view is None:
        TaskDialog.Show(
            "Проверка фильтров",
            "Нет активного вида."
        )
        return

    # Игнорируем спецификации и листы
    try:
        if view.ViewType in (ViewType.Schedule, ViewType.DrawingSheet, ViewType.Report):
            TaskDialog.Show(
                "Проверка фильтров",
                "Скрипт работает только на графических видах, а не на листах и спецификациях."
            )
            return
    except:
        pass

    element, linked_info = get_target_element()
    if element is None:
        TaskDialog.Show(
            "Проверка фильтров",
            "Не удалось получить элемент. Выберите один элемент и запустите скрипт снова."
        )
        return

    filters_info = find_filters_for_element(view, element, linked_info)
    visibility_info = get_visibility_info(view, element, linked_info)
    show_result(filters_info, visibility_info, view, element, linked_info)


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        output.print_md(u"**Проверка не завершена:** {}".format(error))
        TaskDialog.Show(u"Проверка видимости", u"Не удалось завершить проверку. Подробности в окне отчёта pyRevit.")
