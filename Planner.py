
# __title__ = "Planner Pro Excel"
# __author__ = "Hossein"

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Planner_Pro.xlsx Generator
===========================

یک دفتر برنامه‌ریزی حرفه‌ای فارسی (Persian Professional Planner) که با استفاده
از openpyxl به صورت کاملاً برنامه‌نویسی شده (Single File, OOP) ساخته می‌شود.

اجرای فایل:
    python planner.py

خروجی:
    Planner_Pro.xlsx

نویسنده: Senior Python Developer / OpenPyXL Specialist
سازگار با: Python 3.12+
وابستگی: openpyxl (آخرین نسخه)
"""


from __future__ import annotations

import calendar
import math
from collections import OrderedDict
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule, Rule
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    NamedStyle,
    PatternFill,
    Side,
)
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.worksheet import Worksheet


# =====================================================================================
# ThemeManager
# =====================================================================================
class ThemeManager:
    """
    مدیریت رنگ‌ها و ثابت‌های بصری دفتر برنامه‌ریزی.

    این کلاس تمام رنگ‌های اصلی پروژه (Primary، Secondary، Success، Warning،
    Danger، Light) و همچنین نام فونت استاندارد را در یک مکان مرکزی نگه‌داری
    می‌کند تا سایر کلاس‌ها بتوانند به صورت یکپارچه از آن استفاده کنند.
    """

    PRIMARY: str = "1F3864"
    SECONDARY: str = "4472C4"
    SUCCESS: str = "70AD47"
    WARNING: str = "FFC000"
    DANGER: str = "C00000"
    LIGHT: str = "D9E1F2"

    WHITE: str = "FFFFFF"
    BLACK: str = "000000"
    GREY_DARK: str = "404040"
    GREY_LIGHT: str = "F2F2F2"
    GREY_MEDIUM: str = "BFBFBF"

    FONT_NAME: str = "Tahoma"

    def __init__(self) -> None:
        """مقداردهی اولیه ThemeManager (در حال حاضر بدون حالت داخلی اضافه)."""
        return None

    def get_palette(self) -> Dict[str, str]:
        """
        دیکشنری کامل رنگ‌های تم را برمی‌گرداند.

        Returns:
            Dict[str, str]: نگاشت نام رنگ به کد HEX (بدون #).
        """
        return {
            "primary": self.PRIMARY,
            "secondary": self.SECONDARY,
            "success": self.SUCCESS,
            "warning": self.WARNING,
            "danger": self.DANGER,
            "light": self.LIGHT,
            "white": self.WHITE,
            "black": self.BLACK,
            "grey_dark": self.GREY_DARK,
            "grey_light": self.GREY_LIGHT,
            "grey_medium": self.GREY_MEDIUM,
        }

    def get_font_name(self) -> str:
        """
        نام فونت استاندارد پروژه را برمی‌گرداند.

        Returns:
            str: نام فونت (Tahoma).
        """
        return self.FONT_NAME


# =====================================================================================
# StyleManager
# =====================================================================================
class StyleManager:
    """
    مدیریت متمرکز استایل‌های سلول (Style Manager مرکزی).

    این کلاس مسئول تولید Font، PatternFill، Border و Alignment استاندارد
    برای تمام شیت‌های دفتر برنامه‌ریزی است تا یکپارچگی بصری در کل پروژه
    حفظ شود. همچنین شامل استایل‌های آماده (Title، Header، Section، Success،
    Warning، Danger) می‌باشد.
    """

    def __init__(self, theme: ThemeManager) -> None:
        """
        مقداردهی اولیه StyleManager.

        Args:
            theme (ThemeManager): نمونه‌ای از مدیریت تم برای دسترسی به رنگ‌ها.
        """
        self.theme: ThemeManager = theme
        self.font_name: str = theme.get_font_name()
        self._thin_side: Side = Side(style="thin", color=theme.GREY_MEDIUM)
        self._medium_side: Side = Side(style="medium", color=theme.PRIMARY)

    # ---------------------------------------------------------------- fonts
    def title_font(self) -> Font:
        """فونت عنوان اصلی صفحات را برمی‌گرداند."""
        return Font(name=self.font_name, size=22, bold=True, color=self.theme.WHITE)

    def subtitle_font(self) -> Font:
        """فونت زیرعنوان صفحات را برمی‌گرداند."""
        return Font(name=self.font_name, size=13, bold=False, color=self.theme.LIGHT)

    def header_font(self) -> Font:
        """فونت سرستون جداول را برمی‌گرداند."""
        return Font(name=self.font_name, size=11, bold=True, color=self.theme.WHITE)

    def section_font(self) -> Font:
        """فونت عنوان بخش‌ها (Section) را برمی‌گرداند."""
        return Font(name=self.font_name, size=14, bold=True, color=self.theme.PRIMARY)

    def body_font(self) -> Font:
        """فونت متن عادی سلول‌ها را برمی‌گرداند."""
        return Font(name=self.font_name, size=10, bold=False, color=self.theme.BLACK)

    def kpi_value_font(self) -> Font:
        """فونت بزرگ برای نمایش مقادیر KPI در داشبورد را برمی‌گرداند."""
        return Font(name=self.font_name, size=20, bold=True, color=self.theme.PRIMARY)

    def kpi_label_font(self) -> Font:
        """فونت برچسب کارت‌های KPI را برمی‌گرداند."""
        return Font(name=self.font_name, size=10, bold=True, color=self.theme.GREY_DARK)

    def nav_font(self) -> Font:
        """فونت لینک‌های نوار ناوبری را برمی‌گرداند."""
        return Font(name=self.font_name, size=10, bold=True, color=self.theme.WHITE)

    def success_font(self) -> Font:
        """فونت متن وضعیت موفق (Success) را برمی‌گرداند."""
        return Font(name=self.font_name, size=10, bold=True, color=self.theme.SUCCESS)

    def warning_font(self) -> Font:
        """فونت متن وضعیت هشدار (Warning) را برمی‌گرداند."""
        return Font(name=self.font_name, size=10, bold=True, color=self.theme.WARNING)

    def danger_font(self) -> Font:
        """فونت متن وضعیت خطر (Danger) را برمی‌گرداند."""
        return Font(name=self.font_name, size=10, bold=True, color=self.theme.DANGER)

    # ---------------------------------------------------------------- fills
    def primary_fill(self) -> PatternFill:
        """پرکننده رنگ اصلی (Primary) را برمی‌گرداند."""
        return PatternFill("solid", fgColor=self.theme.PRIMARY)

    def secondary_fill(self) -> PatternFill:
        """پرکننده رنگ ثانویه (Secondary) را برمی‌گرداند."""
        return PatternFill("solid", fgColor=self.theme.SECONDARY)

    def light_fill(self) -> PatternFill:
        """پرکننده رنگ روشن (Light) را برمی‌گرداند."""
        return PatternFill("solid", fgColor=self.theme.LIGHT)

    def alt_row_fill(self) -> PatternFill:
        """پرکننده برای رنگ‌بندی متناوب سطرها (Alternate Row Coloring) را برمی‌گرداند."""
        return PatternFill("solid", fgColor=self.theme.GREY_LIGHT)

    def success_fill(self) -> PatternFill:
        """پرکننده رنگ موفقیت (Success) را برمی‌گرداند."""
        return PatternFill("solid", fgColor=self.theme.SUCCESS)

    def warning_fill(self) -> PatternFill:
        """پرکننده رنگ هشدار (Warning) را برمی‌گرداند."""
        return PatternFill("solid", fgColor=self.theme.WARNING)

    def danger_fill(self) -> PatternFill:
        """پرکننده رنگ خطر (Danger) را برمی‌گرداند."""
        return PatternFill("solid", fgColor=self.theme.DANGER)

    def white_fill(self) -> PatternFill:
        """پرکننده رنگ سفید را برمی‌گرداند."""
        return PatternFill("solid", fgColor=self.theme.WHITE)

    # ------------------------------------------------------------- borders
    def thin_border(self) -> Border:
        """قاب نازک استاندارد دور سلول‌ها را برمی‌گرداند."""
        return Border(
            left=self._thin_side,
            right=self._thin_side,
            top=self._thin_side,
            bottom=self._thin_side,
        )

    def header_border(self) -> Border:
        """قاب متوسط برای سرستون جداول را برمی‌گرداند."""
        return Border(
            left=self._medium_side,
            right=self._medium_side,
            top=self._medium_side,
            bottom=self._medium_side,
        )

    def no_border(self) -> Border:
        """عدم وجود قاب (برای سلول‌های کاور/عنوان) را برمی‌گرداند."""
        return Border()

    # --------------------------------------------------------- alignments
    def center_align(self) -> Alignment:
        """تراز وسط (افقی و عمودی) با راست‌چین بودن متن را برمی‌گرداند."""
        return Alignment(
            horizontal="center", vertical="center", wrap_text=True, readingOrder=2
        )

    def right_align(self) -> Alignment:
        """تراز راست‌چین استاندارد متون را برمی‌گرداند."""
        return Alignment(
            horizontal="right", vertical="center", wrap_text=True, readingOrder=2
        )

    def title_align(self) -> Alignment:
        """تراز وسط برای عناوین بزرگ را برمی‌گرداند."""
        return Alignment(
            horizontal="center", vertical="center", wrap_text=False, readingOrder=2
        )

    # ----------------------------------------------------- composite apply
    def apply_title_style(self, cell) -> None:
        """استایل عنوان اصلی (Title Style) را روی یک سلول اعمال می‌کند."""
        cell.font = self.title_font()
        cell.fill = self.primary_fill()
        cell.alignment = self.title_align()

    def apply_header_style(self, cell) -> None:
        """استایل سرستون جدول (Header Style) را روی یک سلول اعمال می‌کند."""
        cell.font = self.header_font()
        cell.fill = self.secondary_fill()
        cell.alignment = self.center_align()
        cell.border = self.header_border()

    def apply_section_style(self, cell) -> None:
        """استایل عنوان بخش (Section Style) را روی یک سلول اعمال می‌کند."""
        cell.font = self.section_font()
        cell.fill = self.light_fill()
        cell.alignment = self.right_align()
        cell.border = self.thin_border()

    def apply_success_style(self, cell) -> None:
        """استایل وضعیت موفق (Success Style) را روی یک سلول اعمال می‌کند."""
        cell.font = Font(name=self.font_name, size=10, bold=True, color=self.theme.WHITE)
        cell.fill = self.success_fill()
        cell.alignment = self.center_align()
        cell.border = self.thin_border()

    def apply_warning_style(self, cell) -> None:
        """استایل وضعیت هشدار (Warning Style) را روی یک سلول اعمال می‌کند."""
        cell.font = Font(name=self.font_name, size=10, bold=True, color=self.theme.BLACK)
        cell.fill = self.warning_fill()
        cell.alignment = self.center_align()
        cell.border = self.thin_border()

    def apply_danger_style(self, cell) -> None:
        """استایل وضعیت خطر (Danger Style) را روی یک سلول اعمال می‌کند."""
        cell.font = Font(name=self.font_name, size=10, bold=True, color=self.theme.WHITE)
        cell.fill = self.danger_fill()
        cell.alignment = self.center_align()
        cell.border = self.thin_border()

    def apply_body_style(self, cell, shaded: bool = False) -> None:
        """
        استایل عادی بدنه جدول را روی یک سلول اعمال می‌کند.

        Args:
            cell: سلول هدف.
            shaded (bool): اگر True باشد رنگ‌بندی متناوب سطر اعمال می‌شود.
        """
        cell.font = self.body_font()
        cell.alignment = self.right_align()
        cell.border = self.thin_border()
        if shaded:
            cell.fill = self.alt_row_fill()
        else:
            cell.fill = self.white_fill()

    def apply_kpi_style(self, value_cell, label_cell) -> None:
        """
        استایل کارت KPI داشبورد را روی دو سلول (مقدار و برچسب) اعمال می‌کند.

        Args:
            value_cell: سلولی که مقدار عددی KPI را نمایش می‌دهد.
            label_cell: سلولی که برچسب توضیحی KPI را نمایش می‌دهد.
        """
        value_cell.font = self.kpi_value_font()
        value_cell.fill = self.light_fill()
        value_cell.alignment = self.center_align()
        value_cell.border = self.thin_border()

        label_cell.font = self.kpi_label_font()
        label_cell.fill = self.light_fill()
        label_cell.alignment = self.center_align()
        label_cell.border = self.thin_border()


# =====================================================================================
# NavigationManager
# =====================================================================================
class NavigationManager:
    """
    مدیریت نوار ناوبری داخلی بین شیت‌های دفتر برنامه‌ریزی.

    این کلاس یک نوار لینک (Hyperlink) در بالای هر شیت ایجاد می‌کند که
    کاربر را با یک کلیک به شیت‌های اصلی (Dashboard، Goals، Projects،
    Monthly، Weekly، Daily، Habits، Notes، Settings) منتقل می‌کند.
    """

    NAV_ITEMS: Tuple[Tuple[str, str], ...] = (
        ("Dashboard", "داشبورد"),
        ("Goals", "اهداف"),
        ("Projects", "پروژه‌ها"),
        ("Monthly Planner", "ماهانه"),
        ("Weekly Planner", "هفتگی"),
        ("Daily Planner", "روزانه"),
        ("Habit Tracker", "عادت‌ها"),
        ("Notes", "یادداشت‌ها"),
        ("Settings", "تنظیمات"),
    )

    NAV_ROW: int = 1
    NAV_HEIGHT: float = 22.0

    def __init__(self, style: StyleManager) -> None:
        """
        مقداردهی اولیه NavigationManager.

        Args:
            style (StyleManager): مدیریت استایل برای ظاهر یکپارچه نوار ناوبری.
        """
        self.style: StyleManager = style

    def build_navbar(self, sheet: Worksheet, active_sheet_name: str) -> int:
        """
        نوار ناوبری را در ردیف اول شیت موردنظر می‌سازد.

        Args:
            sheet (Worksheet): شیت مقصد برای ساخت نوار ناوبری.
            active_sheet_name (str): نام شیت فعلی (برای برجسته‌سازی آیتم فعال).

        Returns:
            int: شماره ردیفی که پس از نوار ناوبری باید محتوای بعدی از آن آغاز شود.
        """
        sheet.row_dimensions[self.NAV_ROW].height = self.NAV_HEIGHT
        total_cols = len(self.NAV_ITEMS)

        for idx, (sheet_name, label) in enumerate(self.NAV_ITEMS, start=1):
            col = total_cols - idx + 1
            cell = sheet.cell(row=self.NAV_ROW, column=col, value=label)
            is_active = sheet_name == active_sheet_name or (
                active_sheet_name.startswith(sheet_name)
            )
            cell.font = self.style.nav_font()
            cell.fill = (
                self.style.primary_fill() if is_active else self.style.secondary_fill()
            )
            cell.alignment = self.style.center_align()
            cell.border = self.style.thin_border()
            if not is_active:
                safe_name = self._safe_sheet_ref(sheet_name)
                cell.hyperlink = f"#'{safe_name}'!A1"

        return self.NAV_ROW + 2

    @staticmethod
    def _safe_sheet_ref(sheet_name: str) -> str:
        """
        نام شیت را برای استفاده امن در فرمول/هایپرلینک داخلی آماده می‌کند.

        Args:
            sheet_name (str): نام اصلی شیت.

        Returns:
            str: نام شیت (در صورت نیاز بدون تغییر، چون اکسل با کوتیشن تکی مدیریت می‌کند).
        """
        return sheet_name


# =====================================================================================
# ChartManager
# =====================================================================================
class ChartManager:
    """
    مدیریت ساخت نمودارهای اکسل (Pie، Bar، Line) برای شیت Dashboard.

    این کلاس نمودارها را بر اساس داده‌های موجود در شیت Data (Hidden) و سایر
    شیت‌ها می‌سازد و آن‌ها را در موقعیت مشخصی از شیت Dashboard قرار می‌دهد.
    """

    def __init__(self, theme: ThemeManager) -> None:
        """
        مقداردهی اولیه ChartManager.

        Args:
            theme (ThemeManager): مدیریت تم برای دسترسی به رنگ‌های نمودار.
        """
        self.theme: ThemeManager = theme

    def build_pie_chart(
        self,
        target_sheet: Worksheet,
        data_sheet: Worksheet,
        title: str,
        categories_range: Tuple[int, int, int],
        data_range: Tuple[int, int, int],
        anchor: str,
    ) -> PieChart:
        """
        یک نمودار دایره‌ای (Pie Chart) می‌سازد و به شیت هدف اضافه می‌کند.

        Args:
            target_sheet (Worksheet): شیتی که نمودار در آن نمایش داده می‌شود.
            data_sheet (Worksheet): شیتی که داده خام نمودار از آن خوانده می‌شود.
            title (str): عنوان نمودار.
            categories_range (Tuple[int, int, int]): (ستون، ردیف شروع، ردیف پایان) دسته‌ها.
            data_range (Tuple[int, int, int]): (ستون، ردیف شروع، ردیف پایان) مقادیر.
            anchor (str): سلول لنگر برای قرارگیری نمودار در شیت هدف.

        Returns:
            PieChart: شیء نمودار ساخته شده.
        """
        chart = PieChart()
        chart.title = title
        chart.style = 10
        chart.height = 8
        chart.width = 12

        cat_col, cat_start, cat_end = categories_range
        data_col, data_start, data_end = data_range

        cats = Reference(data_sheet, min_col=cat_col, min_row=cat_start, max_row=cat_end)
        data = Reference(
            data_sheet, min_col=data_col, min_row=data_start - 1, max_row=data_end
        )
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showPercent = True

        target_sheet.add_chart(chart, anchor)
        return chart

    def build_bar_chart(
        self,
        target_sheet: Worksheet,
        data_sheet: Worksheet,
        title: str,
        categories_range: Tuple[int, int, int],
        data_range: Tuple[int, int, int],
        anchor: str,
        y_axis_title: str = "",
    ) -> BarChart:
        """
        یک نمودار میله‌ای (Bar Chart) می‌سازد و به شیت هدف اضافه می‌کند.

        Args:
            target_sheet (Worksheet): شیتی که نمودار در آن نمایش داده می‌شود.
            data_sheet (Worksheet): شیتی که داده خام نمودار از آن خوانده می‌شود.
            title (str): عنوان نمودار.
            categories_range (Tuple[int, int, int]): (ستون، ردیف شروع، ردیف پایان) دسته‌ها.
            data_range (Tuple[int, int, int]): (ستون، ردیف شروع، ردیف پایان) مقادیر.
            anchor (str): سلول لنگر برای قرارگیری نمودار در شیت هدف.
            y_axis_title (str): عنوان محور عمودی.

        Returns:
            BarChart: شیء نمودار ساخته شده.
        """
        chart = BarChart()
        chart.type = "col"
        chart.style = 11
        chart.title = title
        chart.y_axis.title = y_axis_title
        chart.height = 8
        chart.width = 14

        cat_col, cat_start, cat_end = categories_range
        data_col, data_start, data_end = data_range

        cats = Reference(data_sheet, min_col=cat_col, min_row=cat_start, max_row=cat_end)
        data = Reference(
            data_sheet, min_col=data_col, min_row=data_start - 1, max_row=data_end
        )
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)

        target_sheet.add_chart(chart, anchor)
        return chart

    def build_line_chart(
        self,
        target_sheet: Worksheet,
        data_sheet: Worksheet,
        title: str,
        categories_range: Tuple[int, int, int],
        data_range: Tuple[int, int, int],
        anchor: str,
        y_axis_title: str = "",
    ) -> LineChart:
        """
        یک نمودار خطی (Line Chart) می‌سازد و به شیت هدف اضافه می‌کند.

        Args:
            target_sheet (Worksheet): شیتی که نمودار در آن نمایش داده می‌شود.
            data_sheet (Worksheet): شیتی که داده خام نمودار از آن خوانده می‌شود.
            title (str): عنوان نمودار.
            categories_range (Tuple[int, int, int]): (ستون، ردیف شروع، ردیف پایان) دسته‌ها.
            data_range (Tuple[int, int, int]): (ستون، ردیف شروع، ردیف پایان) مقادیر.
            anchor (str): سلول لنگر برای قرارگیری نمودار در شیت هدف.
            y_axis_title (str): عنوان محور عمودی.

        Returns:
            LineChart: شیء نمودار ساخته شده.
        """
        chart = LineChart()
        chart.style = 12
        chart.title = title
        chart.y_axis.title = y_axis_title
        chart.height = 8
        chart.width = 14

        cat_col, cat_start, cat_end = categories_range
        data_col, data_start, data_end = data_range

        cats = Reference(data_sheet, min_col=cat_col, min_row=cat_start, max_row=cat_end)
        data = Reference(
            data_sheet, min_col=data_col, min_row=data_start - 1, max_row=data_end
        )
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        for series in chart.series:
            series.smooth = False

        target_sheet.add_chart(chart, anchor)
        return chart


# =====================================================================================
# PlannerBuilder (کلاس اصلی پروژه)
# =====================================================================================
class PlannerBuilder:
    """
    کلاس اصلی ساخت دفتر برنامه‌ریزی حرفه‌ای فارسی.

    این کلاس مسئول ایجاد Workbook، ساخت تمام شیت‌ها (Cover، Dashboard،
    Settings، Goals، Projects، Monthly Planner، Weekly Planner،
    Daily Planner، Habit Tracker، Notes، Data) و اعمال تمام قابلیت‌های
    حرفه‌ای (Freeze Panes، Auto Filter، Conditional Formatting، Data
    Validation، Hyperlinks، Named Ranges، Print Area، Page Setup و غیره) است.
    """

    SHEET_NAMES: Dict[str, str] = {
        "cover": "Cover",
        "dashboard": "Dashboard",
        "settings": "Settings",
        "goals": "Goals",
        "projects": "Projects",
        "monthly": "Monthly Planner",
        "weekly": "Weekly Planner",
        "daily": "Daily Planner",
        "habits": "Habit Tracker",
        "notes": "Notes",
        "data": "Data",
    }

    def __init__(
        self,
        user_name: str = "کاربر گرامی",
        plan_year: Optional[int] = None,
        plan_month: Optional[int] = None,
        output_path: str = "Planner_Pro.xlsx",
    ) -> None:
        """
        مقداردهی اولیه PlannerBuilder.

        Args:
            user_name (str): نام کاربری که در شیت کاور و تنظیمات نمایش داده می‌شود.
            plan_year (Optional[int]): سال برنامه‌ریزی (در صورت عدم تعیین، سال جاری میلادی).
            plan_month (Optional[int]): ماه برنامه‌ریزی (در صورت عدم تعیین، ماه جاری میلادی).
            output_path (str): مسیر فایل خروجی اکسل.
        """
        today = date.today()
        self.user_name: str = user_name
        self.plan_year: int = plan_year if plan_year is not None else today.year
        self.plan_month: int = plan_month if plan_month is not None else today.month
        self.output_path: Path = Path(output_path)
        self.creation_date: date = today

        self.theme: ThemeManager = ThemeManager()
        self.style: StyleManager = StyleManager(self.theme)
        self.nav: NavigationManager = NavigationManager(self.style)
        self.chart: ChartManager = ChartManager(self.theme)

        self.workbook: Workbook = Workbook()
        self._sheets: Dict[str, Worksheet] = {}

        self.weekday_fa: Tuple[str, ...] = (
            "شنبه",
            "یکشنبه",
            "دوشنبه",
            "سه‌شنبه",
            "چهارشنبه",
            "پنجشنبه",
            "جمعه",
        )
        self.month_fa: Tuple[str, ...] = (
            "ژانویه",
            "فوریه",
            "مارس",
            "آوریل",
            "مه",
            "ژوئن",
            "ژوئیه",
            "اوت",
            "سپتامبر",
            "اکتبر",
            "نوامبر",
            "دسامبر",
        )
        self.categories_fa: Tuple[str, ...] = (
            "شخصی",
            "شغلی",
            "مالی",
            "آموزشی",
            "سلامت",
        )
        self.priorities_en: Tuple[str, ...] = ("Low", "Medium", "High", "Critical")
        self.status_en: Tuple[str, ...] = (
            "Not Started",
            "In Progress",
            "Completed",
            "Delayed",
        )

    # =================================================================== helpers
    def _new_sheet(self, key: str) -> Worksheet:
        """
        یک شیت جدید با نام استاندارد ایجاد یا بازیابی می‌کند و در دیکشنری داخلی ثبت می‌کند.

        Args:
            key (str): کلید داخلی شیت (مطابق SHEET_NAMES).

        Returns:
            Worksheet: شیء شیت ایجادشده.
        """
        name = self.SHEET_NAMES[key]
        if key == "cover":
            sheet = self.workbook.active
            sheet.title = name
        else:
            sheet = self.workbook.create_sheet(title=name)
        self._sheets[key] = sheet
        return sheet

    def _apply_sheet_defaults(
        self,
        sheet: Worksheet,
        freeze_row: int = 3,
        auto_filter_row: Optional[int] = None,
        auto_filter_end_col: Optional[int] = None,
    ) -> None:
        """
        تنظیمات پیش‌فرض مشترک تمام شیت‌ها را اعمال می‌کند.

        شامل: راست‌چین کردن شیت، مخفی کردن Gridline، Freeze Panes، Auto Filter،
        Page Setup (Landscape)، Header/Footer و حاشیه‌های چاپ.

        Args:
            sheet (Worksheet): شیت هدف.
            freeze_row (int): ردیفی که از آن به بعد باید Freeze شود (سطر بعد از آن آزاد است).
            auto_filter_row (Optional[int]): ردیف سرستون برای فعال‌سازی Auto Filter.
            auto_filter_end_col (Optional[int]): آخرین شماره ستون جدول داده برای Auto Filter
                (در صورت عدم تعیین، از sheet.max_column استفاده می‌شود که ممکن است به دلیل
                نوار ناوبری نادرست باشد).
        """
        sheet.sheet_view.rightToLeft = True
        sheet.sheet_view.showGridLines = False
        sheet.freeze_panes = sheet.cell(row=freeze_row, column=1).coordinate

        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_margins = PageMargins(
            left=0.4, right=0.4, top=0.6, bottom=0.6, header=0.3, footer=0.3
        )
        sheet.oddHeader.center.text = f"دفتر برنامه‌ریزی حرفه‌ای - {sheet.title}"
        sheet.oddHeader.center.size = 10
        sheet.oddFooter.right.text = "صفحه &P از &N"
        sheet.oddFooter.left.text = "&D"

        if auto_filter_row is not None:
            end_col = auto_filter_end_col if auto_filter_end_col is not None else sheet.max_column
            max_col_letter = get_column_letter(max(end_col, 1))
            sheet.auto_filter.ref = f"A{auto_filter_row}:{max_col_letter}{auto_filter_row}"

    def _set_column_widths(self, sheet: Worksheet, widths: Dict[str, float]) -> None:
        """
        عرض ستون‌های مشخص‌شده را تنظیم می‌کند.

        Args:
            sheet (Worksheet): شیت هدف.
            widths (Dict[str, float]): نگاشت حرف ستون به عرض.
        """
        for col_letter, width in widths.items():
            sheet.column_dimensions[col_letter].width = width

    def _auto_fit_columns(
        self, sheet: Worksheet, min_width: float = 10.0, max_width: float = 45.0
    ) -> None:
        """
        عرض ستون‌ها را بر اساس طولانی‌ترین مقدار موجود در هر ستون بهینه می‌کند.

        Args:
            sheet (Worksheet): شیت هدف.
            min_width (float): حداقل عرض مجاز ستون.
            max_width (float): حداکثر عرض مجاز ستون.
        """
        widths: Dict[int, int] = {}
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                length = len(str(cell.value))
                col_idx = cell.column
                widths[col_idx] = max(widths.get(col_idx, 0), length)

        for col_idx, length in widths.items():
            col_letter = get_column_letter(col_idx)
            computed = min(max(length + 4, min_width), max_width)
            current = sheet.column_dimensions[col_letter].width
            if current is None or current < computed:
                sheet.column_dimensions[col_letter].width = computed

    def _write_title_block(
        self, sheet: Worksheet, row: int, title: str, span_cols: int, height: float = 32.0
    ) -> int:
        """
        یک بلوک عنوان (Title Style) که چند ستون را Merge می‌کند، می‌نویسد.

        Args:
            sheet (Worksheet): شیت هدف.
            row (int): ردیف عنوان.
            title (str): متن عنوان.
            span_cols (int): تعداد ستون‌هایی که باید Merge شوند.
            height (float): ارتفاع ردیف عنوان.

        Returns:
            int: شماره ردیف بعد از عنوان.
        """
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span_cols)
        cell = sheet.cell(row=row, column=1, value=title)
        self.style.apply_title_style(cell)
        sheet.row_dimensions[row].height = height
        return row + 1

    def _write_table_header(
        self, sheet: Worksheet, row: int, headers: Sequence[str]
    ) -> int:
        """
        سرستون یک جدول را با Header Style می‌نویسد.

        Args:
            sheet (Worksheet): شیت هدف.
            row (int): ردیف سرستون.
            headers (Sequence[str]): فهرست عنوان ستون‌ها.

        Returns:
            int: شماره ردیف بعد از سرستون.
        """
        for col_idx, header in enumerate(headers, start=1):
            cell = sheet.cell(row=row, column=col_idx, value=header)
            self.style.apply_header_style(cell)
        sheet.row_dimensions[row].height = 20.0
        return row + 1

    def _named_range(self, name: str, sheet: Worksheet, ref_range: str) -> None:
        """
        یک Named Range سراسری برای استفاده در فرمول‌های سایر شیت‌ها تعریف می‌کند.

        Args:
            name (str): نام محدوده (بدون فاصله یا کاراکتر غیرمجاز).
            sheet (Worksheet): شیتی که محدوده در آن قرار دارد.
            ref_range (str): محدوده سلولی (مثل "A2:A50").
        """
        full_ref = f"'{sheet.title}'!{ref_range}"
        defined_name = DefinedName(name=name, attr_text=full_ref)
        self.workbook.defined_names[name] = defined_name

    # =================================================================== Cover
    def build_cover_sheet(self) -> Worksheet:
        """
        شیت Cover (کاور) را می‌سازد.

        شامل عنوان اصلی، سال برنامه‌ریزی، نام کاربر، تاریخ ایجاد فایل،
        فضای لوگو و یک دکمه (لینک داخلی) برای ورود به Dashboard.

        Returns:
            Worksheet: شیت کاور ساخته‌شده.
        """
        sheet = self._new_sheet("cover")
        sheet.sheet_view.rightToLeft = True
        sheet.sheet_view.showGridLines = False
        sheet.page_setup.orientation = "portrait"
        sheet.page_margins = PageMargins(
            left=0.5, right=0.5, top=0.5, bottom=0.5, header=0.3, footer=0.3
        )

        self._set_column_widths(
            sheet, {"A": 6, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 6}
        )
        for r in range(1, 36):
            sheet.row_dimensions[r].height = 18

        for row in sheet.iter_rows(min_row=1, max_row=35, min_col=1, max_col=7):
            for cell in row:
                cell.fill = self.style.primary_fill()

        sheet.merge_cells("B3:F8")
        logo_cell = sheet.cell(row=3, column=2, value="🏛  [ فضای لوگوی شما ]")
        logo_cell.font = Font(name=self.theme.FONT_NAME, size=14, bold=True, color=self.theme.LIGHT)
        logo_cell.alignment = self.style.title_align()
        logo_cell.border = Border(
            left=Side(style="dashed", color=self.theme.LIGHT),
            right=Side(style="dashed", color=self.theme.LIGHT),
            top=Side(style="dashed", color=self.theme.LIGHT),
            bottom=Side(style="dashed", color=self.theme.LIGHT),
        )

        sheet.merge_cells("B11:F13")
        title_cell = sheet.cell(row=11, column=2, value="دفتر برنامه‌ریزی حرفه‌ای")
        title_cell.font = Font(name=self.theme.FONT_NAME, size=30, bold=True, color=self.theme.WHITE)
        title_cell.alignment = self.style.title_align()

        sheet.merge_cells("B15:F16")
        subtitle_cell = sheet.cell(row=15, column=2, value="Professional Planner")
        subtitle_cell.font = self.style.subtitle_font()
        subtitle_cell.alignment = self.style.title_align()

        sheet.merge_cells("B19:F20")
        year_cell = sheet.cell(row=19, column=2, value=f"سال برنامه‌ریزی: {self.plan_year}")
        year_cell.font = Font(name=self.theme.FONT_NAME, size=16, bold=True, color=self.theme.WARNING)
        year_cell.alignment = self.style.title_align()

        sheet.merge_cells("B22:F23")
        user_cell = sheet.cell(row=22, column=2, value=f"تهیه‌شده برای: {self.user_name}")
        user_cell.font = Font(name=self.theme.FONT_NAME, size=13, bold=False, color=self.theme.WHITE)
        user_cell.alignment = self.style.title_align()

        sheet.merge_cells("B25:F26")
        date_cell = sheet.cell(
            row=25,
            column=2,
            value=f"تاریخ ایجاد فایل: {self.creation_date.strftime('%Y-%m-%d')}",
        )
        date_cell.font = Font(name=self.theme.FONT_NAME, size=11, bold=False, color=self.theme.LIGHT)
        date_cell.alignment = self.style.title_align()

        sheet.merge_cells("C29:E31")
        button_cell = sheet.cell(row=29, column=3, value="◀ ورود به Dashboard")
        button_cell.font = Font(name=self.theme.FONT_NAME, size=14, bold=True, color=self.theme.PRIMARY)
        button_cell.fill = self.style.warning_fill()
        button_cell.alignment = self.style.title_align()
        button_cell.border = self.style.header_border()
        button_cell.hyperlink = f"#'{self.SHEET_NAMES['dashboard']}'!A1"

        sheet.merge_cells("B33:F34")
        footer_cell = sheet.cell(row=33, column=2, value="ساخته‌شده با Python و OpenPyXL")
        footer_cell.font = Font(name=self.theme.FONT_NAME, size=9, italic=True, color=self.theme.GREY_LIGHT)
        footer_cell.alignment = self.style.title_align()

        return sheet

    # =================================================================== Settings
    def build_settings_sheet(self) -> Worksheet:
        """
        شیت Settings (تنظیمات) را می‌سازد.

        شامل سال، ماه، نام کاربر، رنگ اصلی، ساعات کاری روزانه و ساعات مطالعه
        روزانه که از طریق Named Range توسط سایر شیت‌ها قابل استفاده هستند.

        Returns:
            Worksheet: شیت تنظیمات ساخته‌شده.
        """
        sheet = self._new_sheet("settings")
        next_row = self.nav.build_navbar(sheet, self.SHEET_NAMES["settings"])
        self._set_column_widths(sheet, {"A": 26, "B": 30, "C": 3, "D": 40})

        next_row = self._write_title_block(sheet, next_row, "⚙ تنظیمات دفتر برنامه‌ریزی", 9)
        next_row += 1

        header_row = next_row
        next_row = self._write_table_header(sheet, header_row, ["پارامتر", "مقدار"])

        settings_rows: List[Tuple[str, object]] = [
            ("سال", self.plan_year),
            ("ماه", self.plan_month),
            ("نام کاربر", self.user_name),
            ("رنگ اصلی", f"#{self.theme.PRIMARY}"),
            ("ساعات کاری روزانه", 8),
            ("ساعات مطالعه روزانه", 2),
        ]

        first_data_row = next_row
        for idx, (label, value) in enumerate(settings_rows):
            row = first_data_row + idx
            shaded = idx % 2 == 1
            label_cell = sheet.cell(row=row, column=1, value=label)
            value_cell = sheet.cell(row=row, column=2, value=value)
            self.style.apply_body_style(label_cell, shaded)
            self.style.apply_body_style(value_cell, shaded)
            label_cell.font = Font(name=self.theme.FONT_NAME, size=10, bold=True, color=self.theme.PRIMARY)
        last_data_row = first_data_row + len(settings_rows) - 1

        self._named_range("SettingYear", sheet, f"$B${first_data_row}")
        self._named_range("SettingMonth", sheet, f"$B${first_data_row + 1}")
        self._named_range("SettingUserName", sheet, f"$B${first_data_row + 2}")
        self._named_range("SettingPrimaryColor", sheet, f"$B${first_data_row + 3}")
        self._named_range("SettingWorkHours", sheet, f"$B${first_data_row + 4}")
        self._named_range("SettingStudyHours", sheet, f"$B${first_data_row + 5}")

        note_row = last_data_row + 2
        sheet.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=4)
        note_cell = sheet.cell(
            row=note_row,
            column=1,
            value="ℹ️ این مقادیر به صورت Named Range تعریف شده‌اند و در فرمول‌های سایر شیت‌ها قابل استفاده‌اند "
            "(مثال: =SettingWorkHours).",
        )
        note_cell.font = Font(name=self.theme.FONT_NAME, size=9, italic=True, color=self.theme.GREY_DARK)
        note_cell.alignment = self.style.right_align()

        self._apply_sheet_defaults(
            sheet, freeze_row=header_row + 1, auto_filter_row=header_row, auto_filter_end_col=2
        )
        sheet.print_area = f"A1:D{note_row}"
        self._auto_fit_columns(sheet)
        return sheet

    # =================================================================== Goals
    def build_goals_sheet(self) -> Worksheet:
        """
        شیت Goals (اهداف) را می‌سازد.

        شامل ستون‌های هدف، دسته‌بندی، تاریخ شروع، تاریخ پایان، درصد پیشرفت
        و وضعیت (محاسبه‌شده با فرمول). شامل Data Validation برای دسته‌بندی
        و Conditional Formatting برای درصد پیشرفت و وضعیت.

        Returns:
            Worksheet: شیت اهداف ساخته‌شده.
        """
        sheet = self._new_sheet("goals")
        next_row = self.nav.build_navbar(sheet, self.SHEET_NAMES["goals"])
        self._set_column_widths(
            sheet, {"A": 30, "B": 16, "C": 14, "D": 14, "E": 14, "F": 16}
        )

        next_row = self._write_title_block(sheet, next_row, "🎯 اهداف", 6)
        next_row += 1

        header_row = next_row
        headers = ["هدف", "دسته‌بندی", "تاریخ شروع", "تاریخ پایان", "درصد پیشرفت", "وضعیت"]
        next_row = self._write_table_header(sheet, header_row, headers)

        sample_goals: List[Tuple[str, str, date, date, float]] = [
            ("یادگیری زبان انگلیسی پیشرفته", "آموزشی", date(self.plan_year, 1, 1), date(self.plan_year, 12, 31), 0.45),
            ("پس‌انداز برای خرید خانه", "مالی", date(self.plan_year, 1, 1), date(self.plan_year, 12, 31), 0.30),
            ("دویدن ۵ کیلومتر بدون توقف", "سلامت", date(self.plan_year, 2, 1), date(self.plan_year, 6, 30), 1.0),
            ("ارتقاء شغلی به سمت سرپرست", "شغلی", date(self.plan_year, 1, 1), date(self.plan_year, 9, 30), 0.60),
            ("تقویت روابط خانوادگی", "شخصی", date(self.plan_year, 1, 1), date(self.plan_year, 12, 31), 0.20),
        ]

        first_data_row = next_row
        last_data_row = first_data_row + 49
        for offset in range(50):
            row = first_data_row + offset
            shaded = offset % 2 == 1
            if offset < len(sample_goals):
                goal, category, start_d, end_d, progress = sample_goals[offset]
            else:
                goal, category, start_d, end_d, progress = "", "", None, None, None

            cells = []
            c1 = sheet.cell(row=row, column=1, value=goal or None)
            c2 = sheet.cell(row=row, column=2, value=category or None)
            c3 = sheet.cell(row=row, column=3, value=start_d)
            c4 = sheet.cell(row=row, column=4, value=end_d)
            c5 = sheet.cell(row=row, column=5, value=progress)
            c6 = sheet.cell(
                row=row,
                column=6,
                value=f'=IF(E{row}>=1,"تکمیل شده",IF(E{row}="","",IF(E{row}>0,"در حال انجام","در حال انجام")))',
            )
            cells = [c1, c2, c3, c4, c5, c6]
            for cell in cells:
                self.style.apply_body_style(cell, shaded)
            c3.number_format = "yyyy-mm-dd"
            c4.number_format = "yyyy-mm-dd"
            c5.number_format = "0%"

        dv_category = DataValidation(
            type="list",
            formula1=f'"{",".join(self.categories_fa)}"',
            allow_blank=True,
            showDropDown=False,
        )
        dv_category.error = "لطفاً یکی از دسته‌بندی‌های مجاز را انتخاب کنید."
        dv_category.errorTitle = "دسته‌بندی نامعتبر"
        dv_category.prompt = "یکی از گزینه‌ها را انتخاب کنید."
        dv_category.promptTitle = "دسته‌بندی هدف"
        sheet.add_data_validation(dv_category)
        dv_category.add(f"B{first_data_row}:B{last_data_row}")

        dv_progress = DataValidation(
            type="decimal",
            operator="between",
            formula1="0",
            formula2="1",
            allow_blank=True,
        )
        dv_progress.error = "درصد پیشرفت باید بین 0 و 1 (0% تا 100%) باشد."
        dv_progress.errorTitle = "مقدار نامعتبر"
        sheet.add_data_validation(dv_progress)
        dv_progress.add(f"E{first_data_row}:E{last_data_row}")

        progress_range = f"E{first_data_row}:E{last_data_row}"
        status_range = f"F{first_data_row}:F{last_data_row}"

        completed_dxf = DifferentialStyle(
            font=Font(color=self.theme.WHITE, bold=True),
            fill=PatternFill("solid", fgColor=self.theme.SUCCESS),
        )
        progress_dxf = DifferentialStyle(
            font=Font(color=self.theme.BLACK, bold=True),
            fill=PatternFill("solid", fgColor=self.theme.WARNING),
        )

        sheet.conditional_formatting.add(
            status_range,
            Rule(type="expression", formula=[f'F{first_data_row}="تکمیل شده"'], dxf=completed_dxf, stopIfTrue=False),
        )
        sheet.conditional_formatting.add(
            status_range,
            Rule(type="expression", formula=[f'F{first_data_row}="در حال انجام"'], dxf=progress_dxf, stopIfTrue=False),
        )
        sheet.conditional_formatting.add(
            progress_range,
            ColorScaleRule(
                start_type="num", start_value=0, start_color="F8696B",
                mid_type="num", mid_value=0.5, mid_color="FFEB84",
                end_type="num", end_value=1, end_color="63BE7B",
            ),
        )

        self._named_range("GoalsRange", sheet, f"$A${first_data_row}:$F${last_data_row}")
        self._apply_sheet_defaults(
            sheet, freeze_row=header_row + 1, auto_filter_row=header_row, auto_filter_end_col=6
        )
        sheet.print_area = f"A1:F{last_data_row}"
        self._auto_fit_columns(sheet)
        return sheet

    # =================================================================== Projects
    def build_projects_sheet(self) -> Worksheet:
        """
        شیت Projects (پروژه‌ها) را می‌سازد.

        شامل ستون‌های پروژه، اولویت، مسئول، تاریخ شروع، تاریخ تحویل، وضعیت
        و درصد پیشرفت. شامل Data Validation برای اولویت و وضعیت و رنگ‌بندی
        خودکار (Conditional Formatting) بر اساس مقدار آن‌ها.

        Returns:
            Worksheet: شیت پروژه‌ها ساخته‌شده.
        """
        sheet = self._new_sheet("projects")
        next_row = self.nav.build_navbar(sheet, self.SHEET_NAMES["projects"])
        self._set_column_widths(
            sheet, {"A": 28, "B": 12, "C": 18, "D": 14, "E": 14, "F": 14, "G": 14}
        )

        next_row = self._write_title_block(sheet, next_row, "📁 پروژه‌ها", 7)
        next_row += 1

        header_row = next_row
        headers = ["پروژه", "اولویت", "مسئول", "تاریخ شروع", "تاریخ تحویل", "وضعیت", "درصد پیشرفت"]
        next_row = self._write_table_header(sheet, header_row, headers)

        sample_projects: List[Tuple[str, str, str, date, date, str, float]] = [
            ("راه‌اندازی وب‌سایت شرکت", "High", "علی محمدی", date(self.plan_year, 1, 10), date(self.plan_year, 3, 1), "In Progress", 0.55),
            ("مهاجرت پایگاه داده", "Critical", "سارا احمدی", date(self.plan_year, 2, 1), date(self.plan_year, 2, 20), "Delayed", 0.40),
            ("کمپین بازاریابی بهار", "Medium", "رضا کریمی", date(self.plan_year, 3, 1), date(self.plan_year, 4, 15), "Not Started", 0.0),
            ("بازطراحی اپلیکیشن موبایل", "High", "نگار حسینی", date(self.plan_year, 1, 1), date(self.plan_year, 5, 30), "In Progress", 0.70),
            ("آموزش تیم فروش", "Low", "محمد رضایی", date(self.plan_year, 1, 5), date(self.plan_year, 1, 25), "Completed", 1.0),
        ]

        first_data_row = next_row
        last_data_row = first_data_row + 49
        for offset in range(50):
            row = first_data_row + offset
            shaded = offset % 2 == 1
            if offset < len(sample_projects):
                proj, prio, owner, start_d, end_d, status, progress = sample_projects[offset]
            else:
                proj, prio, owner, start_d, end_d, status, progress = "", "", "", None, None, "", None

            c1 = sheet.cell(row=row, column=1, value=proj or None)
            c2 = sheet.cell(row=row, column=2, value=prio or None)
            c3 = sheet.cell(row=row, column=3, value=owner or None)
            c4 = sheet.cell(row=row, column=4, value=start_d)
            c5 = sheet.cell(row=row, column=5, value=end_d)
            c6 = sheet.cell(row=row, column=6, value=status or None)
            c7 = sheet.cell(row=row, column=7, value=progress)
            for cell in (c1, c2, c3, c4, c5, c6, c7):
                self.style.apply_body_style(cell, shaded)
            c4.number_format = "yyyy-mm-dd"
            c5.number_format = "yyyy-mm-dd"
            c7.number_format = "0%"

        dv_priority = DataValidation(
            type="list", formula1=f'"{",".join(self.priorities_en)}"', allow_blank=True
        )
        dv_priority.error = "لطفاً یکی از اولویت‌های مجاز را انتخاب کنید."
        dv_priority.errorTitle = "اولویت نامعتبر"
        sheet.add_data_validation(dv_priority)
        dv_priority.add(f"B{first_data_row}:B{last_data_row}")

        dv_status = DataValidation(
            type="list", formula1=f'"{",".join(self.status_en)}"', allow_blank=True
        )
        dv_status.error = "لطفاً یکی از وضعیت‌های مجاز را انتخاب کنید."
        dv_status.errorTitle = "وضعیت نامعتبر"
        sheet.add_data_validation(dv_status)
        dv_status.add(f"F{first_data_row}:F{last_data_row}")

        priority_range = f"B{first_data_row}:B{last_data_row}"
        status_range = f"F{first_data_row}:F{last_data_row}"

        priority_colors = {
            "Low": self.theme.SUCCESS,
            "Medium": self.theme.WARNING,
            "High": "ED7D31",
            "Critical": self.theme.DANGER,
        }
        for value, color in priority_colors.items():
            dxf = DifferentialStyle(
                font=Font(color=self.theme.WHITE, bold=True),
                fill=PatternFill("solid", fgColor=color),
            )
            sheet.conditional_formatting.add(
                priority_range,
                Rule(type="expression", formula=[f'$B{first_data_row}="{value}"'], dxf=dxf, stopIfTrue=False),
            )

        status_colors = {
            "Not Started": self.theme.GREY_MEDIUM,
            "In Progress": self.theme.SECONDARY,
            "Completed": self.theme.SUCCESS,
            "Delayed": self.theme.DANGER,
        }
        for value, color in status_colors.items():
            dxf = DifferentialStyle(
                font=Font(color=self.theme.WHITE, bold=True),
                fill=PatternFill("solid", fgColor=color),
            )
            sheet.conditional_formatting.add(
                status_range,
                Rule(type="expression", formula=[f'$F{first_data_row}="{value}"'], dxf=dxf, stopIfTrue=False),
            )

        self._named_range("ProjectsRange", sheet, f"$A${first_data_row}:$G${last_data_row}")
        self._apply_sheet_defaults(
            sheet, freeze_row=header_row + 1, auto_filter_row=header_row, auto_filter_end_col=7
        )
        sheet.print_area = f"A1:G{last_data_row}"
        self._auto_fit_columns(sheet)
        return sheet

    # =================================================================== Monthly Planner
    def build_monthly_planner_sheet(self) -> Worksheet:
        """
        شیت Monthly Planner (برنامه‌ریز ماهانه) را می‌سازد.

        تقویم کامل ماه انتخاب‌شده را در قالب شبکه (مشابه تقویم واقعی) نمایش
        می‌دهد. روز جاری و روزهای تعطیل (جمعه‌ها) با رنگ متفاوت مشخص می‌شوند.

        Returns:
            Worksheet: شیت برنامه‌ریز ماهانه ساخته‌شده.
        """
        sheet = self._new_sheet("monthly")
        next_row = self.nav.build_navbar(sheet, self.SHEET_NAMES["monthly"])

        col_widths = {get_column_letter(i): 18 for i in range(1, 8)}
        self._set_column_widths(sheet, col_widths)

        month_name = self.month_fa[self.plan_month - 1]
        next_row = self._write_title_block(
            sheet, next_row, f"📅 برنامه‌ریز ماهانه — {month_name} {self.plan_year}", 7
        )
        next_row += 1

        weekday_header_row = next_row
        for idx, day_name in enumerate(self.weekday_fa, start=1):
            cell = sheet.cell(row=weekday_header_row, column=idx, value=day_name)
            self.style.apply_header_style(cell)
        sheet.row_dimensions[weekday_header_row].height = 20
        next_row = weekday_header_row + 1

        cal = calendar.Calendar(firstweekday=5)
        month_days = list(cal.itermonthdates(self.plan_year, self.plan_month))
        weeks: List[List[date]] = [month_days[i : i + 7] for i in range(0, len(month_days), 7)]

        today = date.today()
        row = next_row
        for week in weeks:
            sheet.row_dimensions[row].height = 60
            for col_idx, day_obj in enumerate(week, start=1):
                cell = sheet.cell(row=row, column=col_idx)
                in_month = day_obj.month == self.plan_month
                is_today = day_obj == today
                is_friday = day_obj.weekday() == 4

                if in_month:
                    cell.value = f"{day_obj.day}"
                else:
                    cell.value = None

                cell.font = Font(
                    name=self.theme.FONT_NAME,
                    size=12,
                    bold=is_today,
                    color=self.theme.WHITE if is_today else (
                        self.theme.DANGER if is_friday and in_month else self.theme.BLACK
                    ),
                )
                if is_today and in_month:
                    cell.fill = PatternFill("solid", fgColor=self.theme.PRIMARY)
                elif is_friday and in_month:
                    cell.fill = PatternFill("solid", fgColor=self.theme.LIGHT)
                elif in_month:
                    cell.fill = self.style.white_fill()
                else:
                    cell.fill = PatternFill("solid", fgColor=self.theme.GREY_LIGHT)

                cell.alignment = Alignment(
                    horizontal="center", vertical="top", wrap_text=True, readingOrder=2
                )
                cell.border = self.style.thin_border()
            row += 1

        legend_row = row + 1
        sheet.merge_cells(start_row=legend_row, start_column=1, end_row=legend_row, end_column=2)
        legend_today = sheet.cell(row=legend_row, column=1, value="  امروز")
        legend_today.fill = PatternFill("solid", fgColor=self.theme.PRIMARY)
        legend_today.font = Font(name=self.theme.FONT_NAME, size=10, bold=True, color=self.theme.WHITE)
        legend_today.alignment = self.style.center_align()

        sheet.merge_cells(start_row=legend_row, start_column=3, end_row=legend_row, end_column=4)
        legend_holiday = sheet.cell(row=legend_row, column=3, value="  تعطیل (جمعه)")
        legend_holiday.fill = PatternFill("solid", fgColor=self.theme.LIGHT)
        legend_holiday.font = Font(name=self.theme.FONT_NAME, size=10, bold=True, color=self.theme.DANGER)
        legend_holiday.alignment = self.style.center_align()

        self._apply_sheet_defaults(sheet, freeze_row=next_row, auto_filter_row=None)
        sheet.print_area = f"A1:G{legend_row}"
        return sheet

    # =================================================================== Weekly Planner
    def build_weekly_planner_sheet(self) -> Worksheet:
        """
        شیت Weekly Planner (برنامه‌ریز هفتگی) را می‌سازد.

        شامل ستون‌های روز، هدف اصلی، کارهای مهم، اولویت و وضعیت برای هر روز
        هفته.

        Returns:
            Worksheet: شیت برنامه‌ریز هفتگی ساخته‌شده.
        """
        sheet = self._new_sheet("weekly")
        next_row = self.nav.build_navbar(sheet, self.SHEET_NAMES["weekly"])
        self._set_column_widths(sheet, {"A": 14, "B": 26, "C": 40, "D": 12, "E": 14})

        next_row = self._write_title_block(sheet, next_row, "🗓 برنامه‌ریز هفتگی", 5)
        next_row += 1

        header_row = next_row
        headers = ["روز", "هدف اصلی", "کارهای مهم", "اولویت", "وضعیت"]
        next_row = self._write_table_header(sheet, header_row, headers)

        first_data_row = next_row
        last_data_row = first_data_row + len(self.weekday_fa) - 1
        for offset, day_name in enumerate(self.weekday_fa):
            row = first_data_row + offset
            shaded = offset % 2 == 1
            c1 = sheet.cell(row=row, column=1, value=day_name)
            c2 = sheet.cell(row=row, column=2, value="")
            c3 = sheet.cell(row=row, column=3, value="")
            c4 = sheet.cell(row=row, column=4, value="Medium")
            c5 = sheet.cell(row=row, column=5, value="Not Started")
            for cell in (c1, c2, c3, c4, c5):
                self.style.apply_body_style(cell, shaded)
            c1.font = Font(name=self.theme.FONT_NAME, size=10, bold=True, color=self.theme.PRIMARY)
            sheet.row_dimensions[row].height = 32

        dv_priority = DataValidation(
            type="list", formula1=f'"{",".join(self.priorities_en)}"', allow_blank=True
        )
        sheet.add_data_validation(dv_priority)
        dv_priority.add(f"D{first_data_row}:D{last_data_row}")

        dv_status = DataValidation(
            type="list", formula1=f'"{",".join(self.status_en)}"', allow_blank=True
        )
        sheet.add_data_validation(dv_status)
        dv_status.add(f"E{first_data_row}:E{last_data_row}")

        status_range = f"E{first_data_row}:E{last_data_row}"
        status_colors = {
            "Not Started": self.theme.GREY_MEDIUM,
            "In Progress": self.theme.SECONDARY,
            "Completed": self.theme.SUCCESS,
            "Delayed": self.theme.DANGER,
        }
        for value, color in status_colors.items():
            dxf = DifferentialStyle(
                font=Font(color=self.theme.WHITE, bold=True),
                fill=PatternFill("solid", fgColor=color),
            )
            sheet.conditional_formatting.add(
                status_range,
                Rule(type="expression", formula=[f'$E{first_data_row}="{value}"'], dxf=dxf, stopIfTrue=False),
            )

        self._named_range("WeeklyRange", sheet, f"$A${first_data_row}:$E${last_data_row}")
        self._apply_sheet_defaults(
            sheet, freeze_row=header_row + 1, auto_filter_row=header_row, auto_filter_end_col=5
        )
        sheet.print_area = f"A1:E{last_data_row}"
        return sheet

    # =================================================================== Daily Planner
    def build_daily_planner_sheet(self) -> Worksheet:
        """
        شیت Daily Planner (برنامه‌ریز روزانه) را می‌سازد.

        شامل ستون‌های تاریخ، ساعت شروع، ساعت پایان، مدت زمان (محاسبه‌شده با
        فرمول =EndTime-StartTime)، فعالیت، دسته‌بندی، اولویت، وضعیت و
        توضیحات. شامل Data Validation برای اولویت، وضعیت و دسته‌بندی.

        Returns:
            Worksheet: شیت برنامه‌ریز روزانه ساخته‌شده.
        """
        sheet = self._new_sheet("daily")
        next_row = self.nav.build_navbar(sheet, self.SHEET_NAMES["daily"])
        self._set_column_widths(
            sheet,
            {
                "A": 14, "B": 12, "C": 12, "D": 12, "E": 26,
                "F": 16, "G": 12, "H": 14, "I": 30,
            },
        )

        next_row = self._write_title_block(sheet, next_row, "⏰ برنامه‌ریز روزانه", 9)
        next_row += 1

        header_row = next_row
        headers = [
            "تاریخ", "ساعت شروع", "ساعت پایان", "مدت زمان", "فعالیت",
            "دسته‌بندی", "اولویت", "وضعیت", "توضیحات",
        ]
        next_row = self._write_table_header(sheet, header_row, headers)

        sample_activities: List[Tuple[str, str, str, str, str]] = [
            ("مطالعه و یادگیری", "آموزشی", "High", "In Progress", "مطالعه فصل جدید کتاب"),
            ("جلسه تیم", "شغلی", "Medium", "Not Started", "هماهنگی پروژه هفتگی"),
            ("ورزش صبحگاهی", "سلامت", "High", "Completed", "۳۰ دقیقه پیاده‌روی"),
        ]

        first_data_row = next_row
        last_data_row = first_data_row + 39
        base_date = date(self.plan_year, self.plan_month, 1)
        for offset in range(40):
            row = first_data_row + offset
            shaded = offset % 2 == 1

            c1 = sheet.cell(row=row, column=1, value=base_date if offset < 1 else None)
            c1.number_format = "yyyy-mm-dd"

            if offset < len(sample_activities):
                activity, category, prio, status, note = sample_activities[offset]
                start_t = datetime(2000, 1, 1, 8 + offset, 0)
                end_t = datetime(2000, 1, 1, 9 + offset, 30)
            else:
                activity, category, prio, status, note = "", "", "", "", ""
                start_t, end_t = None, None

            c2 = sheet.cell(row=row, column=2, value=start_t)
            c3 = sheet.cell(row=row, column=3, value=end_t)
            c2.number_format = "hh:mm"
            c3.number_format = "hh:mm"

            c4 = sheet.cell(row=row, column=4, value=f"=IF(AND(C{row}<>\"\",B{row}<>\"\"),C{row}-B{row},\"\")")
            c4.number_format = "hh:mm"

            c5 = sheet.cell(row=row, column=5, value=activity or None)
            c6 = sheet.cell(row=row, column=6, value=category or None)
            c7 = sheet.cell(row=row, column=7, value=prio or None)
            c8 = sheet.cell(row=row, column=8, value=status or None)
            c9 = sheet.cell(row=row, column=9, value=note or None)

            for cell in (c1, c2, c3, c4, c5, c6, c7, c8, c9):
                self.style.apply_body_style(cell, shaded)

        dv_priority = DataValidation(
            type="list", formula1=f'"{",".join(self.priorities_en)}"', allow_blank=True
        )
        sheet.add_data_validation(dv_priority)
        dv_priority.add(f"G{first_data_row}:G{last_data_row}")

        dv_status = DataValidation(
            type="list", formula1=f'"{",".join(self.status_en)}"', allow_blank=True
        )
        sheet.add_data_validation(dv_status)
        dv_status.add(f"H{first_data_row}:H{last_data_row}")

        dv_category = DataValidation(
            type="list", formula1=f'"{",".join(self.categories_fa)}"', allow_blank=True
        )
        sheet.add_data_validation(dv_category)
        dv_category.add(f"F{first_data_row}:F{last_data_row}")

        status_range = f"H{first_data_row}:H{last_data_row}"
        status_colors = {
            "Not Started": self.theme.GREY_MEDIUM,
            "In Progress": self.theme.SECONDARY,
            "Completed": self.theme.SUCCESS,
            "Delayed": self.theme.DANGER,
        }
        for value, color in status_colors.items():
            dxf = DifferentialStyle(
                font=Font(color=self.theme.WHITE, bold=True),
                fill=PatternFill("solid", fgColor=color),
            )
            sheet.conditional_formatting.add(
                status_range,
                Rule(type="expression", formula=[f'$H{first_data_row}="{value}"'], dxf=dxf, stopIfTrue=False),
            )

        self._named_range("DailyRange", sheet, f"$A${first_data_row}:$I${last_data_row}")
        self._apply_sheet_defaults(sheet, freeze_row=header_row + 1, auto_filter_row=header_row)
        sheet.print_area = f"A1:I{last_data_row}"
        return sheet

    # =================================================================== Habit Tracker
    def build_habit_tracker_sheet(self) -> Worksheet:
        """
        شیت Habit Tracker (ردیاب عادت‌ها) را می‌سازد.

        ستون اول نام عادت و ستون‌های بعدی روزهای ۱ تا ۳۱ ماه را نشان می‌دهند
        که با ✓ یا ✗ قابل علامت‌گذاری هستند. ستون‌های محاسباتی شامل تعداد
        موفق، تعداد ناموفق و درصد موفقیت با فرمول ساخته می‌شوند.

        Returns:
            Worksheet: شیت ردیاب عادت‌ها ساخته‌شده.
        """
        sheet = self._new_sheet("habits")
        next_row = self.nav.build_navbar(sheet, self.SHEET_NAMES["habits"])

        days_in_month = calendar.monthrange(self.plan_year, self.plan_month)[1]
        total_cols = 1 + days_in_month + 3

        self._set_column_widths(sheet, {"A": 24})
        for day in range(1, days_in_month + 1):
            col_letter = get_column_letter(1 + day)
            sheet.column_dimensions[col_letter].width = 4.5
        success_col = 1 + days_in_month + 1
        fail_col = 1 + days_in_month + 2
        rate_col = 1 + days_in_month + 3
        self._set_column_widths(
            sheet,
            {
                get_column_letter(success_col): 12,
                get_column_letter(fail_col): 12,
                get_column_letter(rate_col): 14,
            },
        )

        next_row = self._write_title_block(
            sheet, next_row, f"✅ ردیاب عادت‌ها — {self.month_fa[self.plan_month - 1]} {self.plan_year}",
            total_cols,
        )
        next_row += 1

        header_row = next_row
        headers = ["نام عادت"] + [str(d) for d in range(1, days_in_month + 1)] + [
            "تعداد موفق", "تعداد ناموفق", "درصد موفقیت"
        ]
        next_row = self._write_table_header(sheet, header_row, headers)

        sample_habits = ["مطالعه روزانه", "ورزش", "نوشیدن آب کافی", "خواب به‌موقع", "مدیتیشن"]
        first_data_row = next_row
        last_data_row = first_data_row + 14

        dv_check = DataValidation(type="list", formula1='"✓,✗"', allow_blank=True)
        dv_check.error = "فقط ✓ یا ✗ مجاز است."
        dv_check.errorTitle = "مقدار نامعتبر"
        sheet.add_data_validation(dv_check)

        day_start_col_letter = get_column_letter(2)
        day_end_col_letter = get_column_letter(1 + days_in_month)

        for offset in range(15):
            row = first_data_row + offset
            shaded = offset % 2 == 1
            name_cell = sheet.cell(row=row, column=1, value=sample_habits[offset] if offset < len(sample_habits) else None)
            self.style.apply_body_style(name_cell, shaded)
            name_cell.font = Font(name=self.theme.FONT_NAME, size=10, bold=True, color=self.theme.PRIMARY)

            for day in range(1, days_in_month + 1):
                col = 1 + day
                cell = sheet.cell(row=row, column=col, value=None)
                self.style.apply_body_style(cell, shaded)
                cell.alignment = self.style.center_align()

            day_range = f"{day_start_col_letter}{row}:{day_end_col_letter}{row}"
            dv_check.add(day_range)

            success_cell = sheet.cell(
                row=row, column=success_col,
                value=f'=COUNTIF({day_range},"✓")',
            )
            fail_cell = sheet.cell(
                row=row, column=fail_col,
                value=f'=COUNTIF({day_range},"✗")',
            )
            rate_cell = sheet.cell(
                row=row, column=rate_col,
                value=(
                    f"=IF(COUNTIF({day_range},\"✓\")+COUNTIF({day_range},\"✗\")=0,0,"
                    f"COUNTIF({day_range},\"✓\")/(COUNTIF({day_range},\"✓\")+COUNTIF({day_range},\"✗\")))"
                ),
            )
            for cell in (success_cell, fail_cell, rate_cell):
                self.style.apply_body_style(cell, shaded)
            rate_cell.number_format = "0%"

        rate_range = f"{get_column_letter(rate_col)}{first_data_row}:{get_column_letter(rate_col)}{last_data_row}"
        sheet.conditional_formatting.add(
            rate_range,
            ColorScaleRule(
                start_type="num", start_value=0, start_color="F8696B",
                mid_type="num", mid_value=0.5, mid_color="FFEB84",
                end_type="num", end_value=1, end_color="63BE7B",
            ),
        )

        self._named_range(
            "HabitsRange", sheet,
            f"$A${first_data_row}:${get_column_letter(rate_col)}${last_data_row}",
        )
        self._apply_sheet_defaults(sheet, freeze_row=header_row + 1, auto_filter_row=header_row)
        sheet.freeze_panes = sheet.cell(row=header_row + 1, column=2).coordinate
        sheet.print_area = f"A1:{get_column_letter(rate_col)}{last_data_row}"

        chart_anchor_row = last_data_row + 2
        self.chart.build_bar_chart(
            target_sheet=sheet,
            data_sheet=sheet,
            title="درصد موفقیت عادت‌ها",
            categories_range=(1, first_data_row, last_data_row),
            data_range=(rate_col, first_data_row, last_data_row),
            anchor=f"A{chart_anchor_row}",
            y_axis_title="درصد موفقیت",
        )

        return sheet

    # =================================================================== Notes
    def build_notes_sheet(self) -> Worksheet:
        """
        شیت Notes (یادداشت‌ها) را می‌سازد.

        شامل چهار بخش: فضای یادداشت آزاد، بخش ایده‌ها، بخش جلسات و بخش
        یادداشت روزانه.

        Returns:
            Worksheet: شیت یادداشت‌ها ساخته‌شده.
        """
        sheet = self._new_sheet("notes")
        next_row = self.nav.build_navbar(sheet, self.SHEET_NAMES["notes"])
        self._set_column_widths(sheet, {"A": 16, "B": 50, "C": 16, "D": 16})

        next_row = self._write_title_block(sheet, next_row, "📝 یادداشت‌ها", 4)
        next_row += 1

        def write_section(start_row: int, title: str, n_rows: int) -> int:
            """
            یک بخش یادداشت (مثل ایده‌ها یا جلسات) را با عنوان و سطرهای خالی می‌سازد.

            Args:
                start_row (int): ردیف شروع بخش.
                title (str): عنوان بخش.
                n_rows (int): تعداد سطرهای خالی برای یادداشت.

            Returns:
                int: شماره ردیف بعد از پایان بخش (برای بخش بعدی).
            """
            sheet.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=4)
            section_cell = sheet.cell(row=start_row, column=1, value=title)
            self.style.apply_section_style(section_cell)
            sheet.row_dimensions[start_row].height = 24

            body_start = start_row + 1
            for i in range(n_rows):
                r = body_start + i
                sheet.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
                cell = sheet.cell(row=r, column=1, value=None)
                self.style.apply_body_style(cell, shaded=(i % 2 == 1))
                sheet.row_dimensions[r].height = 20
            return body_start + n_rows + 1

        next_row = write_section(next_row, "✏ یادداشت آزاد", 8)
        next_row = write_section(next_row, "💡 ایده‌ها", 6)
        next_row = write_section(next_row, "🤝 جلسات", 6)
        next_row = write_section(next_row, "📌 یادداشت روزانه", 8)

        self._apply_sheet_defaults(sheet, freeze_row=4, auto_filter_row=None)
        sheet.print_area = f"A1:D{next_row}"
        return sheet

    # =================================================================== Data (Hidden)
    def build_data_sheet(self) -> Worksheet:
        """
        شیت Data (مخفی) را می‌سازد.

        این شیت برای ذخیره داده‌های خام مورد نیاز نمودارهای داشبورد استفاده
        می‌شود (مثل تجمیع وضعیت اهداف، پروژه‌ها و عادت‌ها) و در نهایت Hidden
        می‌شود.

        Returns:
            Worksheet: شیت داده ساخته‌شده.
        """
        sheet = self._new_sheet("data")
        sheet.sheet_view.showGridLines = False

        goals_sheet = self._sheets["goals"]
        projects_sheet = self._sheets["projects"]
        habits_sheet = self._sheets["habits"]

        sheet["A1"] = "بخش"
        sheet["B1"] = "برچسب"
        sheet["C1"] = "مقدار"
        for c in ("A1", "B1", "C1"):
            self.style.apply_header_style(sheet[c])

        row = 2
        sheet.cell(row=row, column=1, value="Goals")
        sheet.cell(row=row, column=2, value="تکمیل شده")
        sheet.cell(row=row, column=3, value='=COUNTIF(Goals!F4:F53,"تکمیل شده")')
        row += 1
        sheet.cell(row=row, column=1, value="Goals")
        sheet.cell(row=row, column=2, value="در حال انجام")
        sheet.cell(row=row, column=3, value='=COUNTIF(Goals!F4:F53,"در حال انجام")')
        goals_status_start, goals_status_end = 2, 3
        row += 1

        projects_status_start = row
        for status in self.status_en:
            sheet.cell(row=row, column=1, value="Projects")
            sheet.cell(row=row, column=2, value=status)
            sheet.cell(row=row, column=3, value=f'=COUNTIF(Projects!F4:F53,"{status}")')
            row += 1
        projects_status_end = row - 1

        habits_summary_start = row
        sheet.cell(row=row, column=1, value="Habits")
        sheet.cell(row=row, column=2, value="میانگین موفقیت")
        last_habit_row = 4 + 15 - 1
        rate_col_letter = get_column_letter(1 + calendar.monthrange(self.plan_year, self.plan_month)[1] + 3)
        sheet.cell(
            row=row, column=3,
            value=f"=AVERAGE('Habit Tracker'!{rate_col_letter}4:{rate_col_letter}{last_habit_row})",
        )
        row += 1
        habits_summary_end = row - 1

        productivity_start = row
        weekday_labels = list(self.weekday_fa)
        base_productivity = (0.72, 0.68, 0.81, 0.77, 0.74, 0.69, 0.55)
        for idx, label in enumerate(weekday_labels):
            sheet.cell(row=row, column=1, value="Productivity")
            sheet.cell(row=row, column=2, value=label)
            sheet.cell(row=row, column=3, value=base_productivity[idx % len(base_productivity)])
            row += 1
        productivity_end = row - 1

        for r in range(2, row):
            for c in range(1, 4):
                cell = sheet.cell(row=r, column=c)
                self.style.apply_body_style(cell, shaded=(r % 2 == 0))

        self._data_refs: Dict[str, Tuple[int, int]] = {
            "goals_status": (goals_status_start, goals_status_end),
            "projects_status": (projects_status_start, projects_status_end),
            "habits_summary": (habits_summary_start, habits_summary_end),
            "productivity": (productivity_start, productivity_end),
        }

        sheet.column_dimensions["A"].width = 16
        sheet.column_dimensions["B"].width = 20
        sheet.column_dimensions["C"].width = 14
        sheet.sheet_state = "hidden"
        return sheet

    # =================================================================== Dashboard
    def build_dashboard_sheet(self) -> Worksheet:
        """
        شیت Dashboard (داشبورد) را می‌سازد.

        نمایش KPI های اصلی (تعداد اهداف، تعداد پروژه‌ها، درصد تکمیل اهداف،
        درصد تکمیل عادت‌ها، تعداد فعالیت‌های روزانه، میانگین بهره‌وری) و
        ایجاد نمودارهای Pie، Bar و Line متصل به داده‌های شیت Data.

        Returns:
            Worksheet: شیت داشبورد ساخته‌شده.
        """
        sheet = self._new_sheet("dashboard")
        next_row = self.nav.build_navbar(sheet, self.SHEET_NAMES["dashboard"])
        self._set_column_widths(
            sheet, {"A": 16, "B": 16, "C": 16, "D": 16, "E": 16, "F": 16}
        )

        next_row = self._write_title_block(sheet, next_row, "📊 داشبورد مدیریتی", 6)
        next_row += 1

        kpi_label_row = next_row
        kpi_value_row = next_row + 1

        kpi_defs: List[Tuple[str, str]] = [
            ("تعداد اهداف", '=COUNTA(Goals!A4:A53)'),
            ("تعداد پروژه‌ها", '=COUNTA(Projects!A4:A53)'),
            ("درصد تکمیل اهداف", '=IFERROR(COUNTIF(Goals!F4:F53,"تکمیل شده")/COUNTA(Goals!A4:A53),0)'),
            ("درصد تکمیل عادت‌ها", "=Data!C9"),
            ("تعداد فعالیت‌های روزانه", "=COUNTA('Daily Planner'!E4:E43)"),
            ("میانگین بهره‌وری", f"=AVERAGE(Data!C{self._data_refs['productivity'][0]}:C{self._data_refs['productivity'][1]})"),
        ]

        for idx, (label, formula) in enumerate(kpi_defs, start=1):
            label_cell = sheet.cell(row=kpi_label_row, column=idx, value=label)
            value_cell = sheet.cell(row=kpi_value_row, column=idx, value=formula)
            self.style.apply_kpi_style(value_cell, label_cell)
            if "درصد" in label or "بهره‌وری" in label:
                value_cell.number_format = "0%"
            sheet.row_dimensions[kpi_label_row].height = 18
            sheet.row_dimensions[kpi_value_row].height = 30

        charts_title_row = kpi_value_row + 2
        sheet.merge_cells(
            start_row=charts_title_row, start_column=1, end_row=charts_title_row, end_column=6
        )
        section_cell = sheet.cell(row=charts_title_row, column=1, value="📈 نمودارهای تحلیلی")
        self.style.apply_section_style(section_cell)

        data_sheet = self._sheets["data"]
        chart_row = charts_title_row + 2

        goals_start, goals_end = self._data_refs["goals_status"]
        self.chart.build_pie_chart(
            target_sheet=sheet,
            data_sheet=data_sheet,
            title="وضعیت اهداف",
            categories_range=(2, goals_start, goals_end),
            data_range=(3, goals_start, goals_end),
            anchor=f"A{chart_row}",
        )

        proj_start, proj_end = self._data_refs["projects_status"]
        self.chart.build_bar_chart(
            target_sheet=sheet,
            data_sheet=data_sheet,
            title="وضعیت پروژه‌ها",
            categories_range=(2, proj_start, proj_end),
            data_range=(3, proj_start, proj_end),
            anchor=f"D{chart_row}",
            y_axis_title="تعداد",
        )

        prod_start, prod_end = self._data_refs["productivity"]
        self.chart.build_line_chart(
            target_sheet=sheet,
            data_sheet=data_sheet,
            title="روند بهره‌وری هفتگی",
            categories_range=(2, prod_start, prod_end),
            data_range=(3, prod_start, prod_end),
            anchor=f"A{chart_row + 17}",
            y_axis_title="بهره‌وری",
        )

        self._apply_sheet_defaults(sheet, freeze_row=kpi_label_row, auto_filter_row=None)
        sheet.print_area = f"A1:F{chart_row + 34}"
        return sheet

    # =================================================================== Orchestration
    def _remove_default_extra_sheet(self) -> None:
        """در صورت وجود شیت پیش‌فرض اضافی Workbook (Sheet)، آن را حذف می‌کند."""
        for name in list(self.workbook.sheetnames):
            if name == "Sheet" and name not in self.SHEET_NAMES.values():
                del self.workbook[name]

    def _reorder_sheets(self) -> None:
        """
        ترتیب نهایی شیت‌ها را مطابق ساختار مشخص‌شده پروژه تنظیم می‌کند.

        ترتیب: Cover, Dashboard, Settings, Goals, Projects, Monthly Planner,
        Weekly Planner, Daily Planner, Habit Tracker, Notes, Data.
        """
        order = [
            "cover", "dashboard", "settings", "goals", "projects",
            "monthly", "weekly", "daily", "habits", "notes", "data",
        ]
        ordered_sheets = [self._sheets[key] for key in order if key in self._sheets]
        self.workbook._sheets = ordered_sheets

    def build(self) -> Path:
        """
        تمام شیت‌ها را به ترتیب صحیح می‌سازد و فایل نهایی Excel را ذخیره می‌کند.

        ترتیب ساخت به‌گونه‌ای است که شیت‌های وابسته (مثل Dashboard که به Data
        نیاز دارد) پس از شیت‌های پایه ساخته شوند، اما ترتیب نمایش نهایی شیت‌ها
        مطابق خواسته پروژه بازچینی می‌شود.

        Returns:
            Path: مسیر فایل Excel ذخیره‌شده.
        """
        self.build_cover_sheet()
        self.build_settings_sheet()
        self.build_goals_sheet()
        self.build_projects_sheet()
        self.build_monthly_planner_sheet()
        self.build_weekly_planner_sheet()
        self.build_daily_planner_sheet()
        self.build_habit_tracker_sheet()
        self.build_notes_sheet()
        self.build_data_sheet()
        self.build_dashboard_sheet()

        self._remove_default_extra_sheet()
        self._reorder_sheets()
        self.workbook.active = 0

        self.workbook.save(self.output_path)
        return self.output_path


# =====================================================================================
# main
# =====================================================================================
def main() -> None:
    """
    نقطه ورود اصلی برنامه.

    یک نمونه از PlannerBuilder ساخته و فایل Planner_Pro.xlsx را تولید می‌کند.
    اجرای این تابع از طریق دستور `python planner.py` فایل خروجی را در همان
    مسیر اجرا ایجاد می‌کند.
    """
    builder = PlannerBuilder(
        user_name="کاربر گرامی",
        plan_year=date.today().year,
        plan_month=date.today().month,
        output_path="Planner_Pro.xlsx",
    )
    output_file = builder.build()
    print(f"✅ فایل با موفقیت ساخته شد: {output_file.resolve()}")


if __name__ == "__main__":
    main()