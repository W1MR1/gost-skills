# -*- coding: utf-8 -*-
"""Совместимость python-docx с файлами из pandoc, Google Docs, LibreOffice и Word в режиме ISO 29500:
значения выравнивания «start»/«end» (вместо «left»/«right») и выравнивание по кашиде python-docx не знает
и падает при чтении `paragraph.alignment`, табуляций, таблиц. Импорт модуля добавляет эти синонимы."""
from __future__ import annotations

from docx.enum.base import BaseXmlEnum

ALIASES = {"start": "left", "end": "right", "thaiDistribute": "distribute", "lowKashida": "distribute",
           "mediumKashida": "distribute", "highKashida": "distribute"}

if not getattr(BaseXmlEnum, "_gost_compat", False):
    _orig = BaseXmlEnum.from_xml.__func__

    def _from_xml(cls, xml_value):
        try:
            return _orig(cls, xml_value)
        except ValueError:
            alias = ALIASES.get(xml_value or "")
            if alias is None:
                raise
            return _orig(cls, alias)

    BaseXmlEnum.from_xml = classmethod(_from_xml)
    BaseXmlEnum._gost_compat = True
