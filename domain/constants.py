from enum import Enum, EnumMeta

from domain.decimal_input import normalize_decimal_text


class TableColumnsMeta(EnumMeta):
    def __new__(mcs, cls, bases, classdict):
        enum_class = super().__new__(mcs, cls, bases, classdict)
        for index, member in enumerate(enum_class):
            member._index = index
        return enum_class


class TableColumns(Enum, metaclass=TableColumnsMeta):
    def __init__(self, name, dtype, slug=None) -> None:
        self._name = name
        self._dtype = dtype
        self._slug = slug

    @property
    def name(self):
        return self._name

    @property
    def dtype(self):
        return self._dtype

    @property
    def index(self):
        return self._index

    @property
    def slug(self):
        return self._slug

    def parse(self, text: str) -> object:
        """Typed value of a cell text; decimals accept ',' as well as '.'. Raises ValueError like ``dtype(text)``."""
        if self.dtype is float:
            text = normalize_decimal_text(text)
        return self.dtype(text)

    @classmethod
    def get_all_names(cls):
        return [member.name for member in cls]

    @classmethod
    def get_all_slugs(cls):
        return [member.slug for member in cls]

    @classmethod
    def get_by_index(cls, index: int):
        for i, item in enumerate(cls):
            if i == index:
                return item
        return None


class DataTableColumns(TableColumns, metaclass=TableColumnsMeta):
    NUMBER = ("№", int, "№")
    NAME = ("Имя", str, "Имя")
    SELECT = ("", bool, "✓")
    DIAMETER = ("Диаметр ACAD (μm)", float, "Диаметр ACAD (μm)")
    RESISTANCE = ("Rₙ (Ω)", float, "Rn (Ω)")
    RNS = ("RnS", float, "RnS")
    RNS_ERROR = ("Ошибка RnS", float, "Ошибка RnS")
    DRIFT = ("Суммарный Уход (μm)", float, "Суммарный Уход (μm)")
    SQUARE = ("RnS/Rn", float, "RnS/Rn")
    RN_SQRT = ("1/√Rₙ", float, "1/√Rₙ")
    SAMPLE_AREA = ("Площадь ACAD (μm²)", float, "Площадь ACAD (μm²)")


class ParamTableColumns(TableColumns, metaclass=TableColumnsMeta):
    SLOPE = ("Наклон", float, "slope")
    INTERCEPT = ("Пересечение", float, "intercept")
    DRIFT = ("Суммарный Уход", float, "drift")
    RNS = ("RnS", float, "rns")
    DRIFT_ERROR = ("Ошибка ухода", float, "drift_error")
    RNS_ERROR = ("Ошибка RnS", float, "rns_error")
    RN_CONSISTENT = ("Последовательное R", float, "rn_consistent")
    ALLOWED_ERROR = ("Допустимое отклонение (%)", float, "allowed_error")
    PLANNED_DRIFT = ("Заложенный уход (μm)", float, "planned_drift")
    S_CUSTOM1 = ("Заданная площадь S1 (μm²)", float, "s_custom1")
    S_CUSTOM2 = ("Заданная площадь S2 (μm²)", float, "s_custom2")
    S_CUSTOM3 = ("Заданная площадь S3 (μm²)", float, "s_custom3")
    D_CUSTOM1 = ("Заданный диаметр D1 (μm)", float, "d_custom1")
    D_CUSTOM2 = ("Заданный диаметр D2 (μm)", float, "d_custom2")
    D_CUSTOM3 = ("Заданный диаметр D3 (μm)", float, "d_custom3")
    S_REAL_CUSTOM1 = ("S-1 (μm²)", float, "s_real_custom1")
    S_REAL_CUSTOM2 = ("S-2 (μm²)", float, "s_real_custom2")
    S_REAL_CUSTOM3 = ("S-3 (μm²)", float, "s_real_custom3")


BLUE = "#1976D2"
RED = "#E53935"
