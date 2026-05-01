"""
LifeSheetCo Chart Engine
Besteller-standard charts for every planner type.
All charts use the sage/blush palette and are sized for print.
"""
from openpyxl.chart import BarChart, PieChart, LineChart, AreaChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabel
from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing

SAGE        = "8FAF8F"
BLUSH       = "D4A5A0"
SAGE_LIGHT  = "C8D8C0"
BLUSH_LIGHT = "EDD5D0"
DARK        = "2C3E35"
WHITE       = "FFFFFF"
GOLD        = "C9A84C"

PALETTE = [SAGE, BLUSH, SAGE_LIGHT, BLUSH_LIGHT,
           "A8C8A0", "E0C0B8", "B8D4B0", "D8B0A8",
           "9EC49E", "DCA898", "B4CEB4", "D4C0B8"]


def _apply_palette(series_list):
    for i, s in enumerate(series_list):
        c = PALETTE[i % len(PALETTE)]
        s.graphicalProperties.solidFill = c
        s.graphicalProperties.line.solidFill = c

# Export for use in chart_builders
__all__ = ['clustered_bar','stacked_bar','horizontal_bar','pie','line','area',
           'PALETTE','_apply_palette']


def _pie_slices(chart, n=8):
    if not chart.series:
        return
    for i in range(n):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = PALETTE[i % len(PALETTE)]
        chart.series[0].dPt.append(pt)


def clustered_bar(ws, data_ref, cat_ref, title="",
                  w=14, h=9, anchor="H2"):
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = title or None
    chart.style = 10
    chart.width = w
    chart.height = h
    chart.legend.position = "b"
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    _apply_palette(chart.series)
    # Remove chart border
    chart.plot_area.graphicalProperties = None
    ws.add_chart(chart, anchor)
    return chart


def stacked_bar(ws, data_ref, cat_ref, title="",
                w=14, h=9, anchor="H2"):
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "stacked"
    chart.title = title or None
    chart.style = 10
    chart.width = w
    chart.height = h
    chart.legend.position = "b"
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    _apply_palette(chart.series)
    ws.add_chart(chart, anchor)
    return chart


def horizontal_bar(ws, data_ref, cat_ref, title="",
                   w=14, h=9, anchor="H2"):
    chart = BarChart()
    chart.type = "bar"
    chart.grouping = "clustered"
    chart.title = title or None
    chart.style = 10
    chart.width = w
    chart.height = h
    chart.legend.position = "b"
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    _apply_palette(chart.series)
    ws.add_chart(chart, anchor)
    return chart


def pie(ws, data_ref, cat_ref, title="",
        w=12, h=9, anchor="H2", n_slices=8):
    chart = PieChart()
    chart.title = title or None
    chart.style = 10
    chart.width = w
    chart.height = h
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    _pie_slices(chart, n_slices)
    ws.add_chart(chart, anchor)
    return chart


def line(ws, data_ref, cat_ref, title="",
         w=16, h=9, anchor="H2"):
    chart = LineChart()
    chart.title = title or None
    chart.style = 10
    chart.width = w
    chart.height = h
    chart.legend.position = "b"
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    for i, s in enumerate(chart.series):
        c = PALETTE[i % len(PALETTE)]
        s.graphicalProperties.line.solidFill = c
        s.graphicalProperties.line.width = 25000
        s.marker.symbol = "circle"
        s.marker.size = 5
    ws.add_chart(chart, anchor)
    return chart


def area(ws, data_ref, cat_ref, title="",
         w=16, h=9, anchor="H2"):
    chart = AreaChart()
    chart.title = title or None
    chart.style = 10
    chart.width = w
    chart.height = h
    chart.grouping = "standard"
    chart.legend.position = "b"
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    _apply_palette(chart.series)
    ws.add_chart(chart, anchor)
    return chart
