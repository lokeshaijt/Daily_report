"""Small workbook helpers."""


def remove_groupings(wb):
    """remove every row/column outline grouping."""
    for ws in wb:
        for d in list(ws.row_dimensions.values()) + list(ws.column_dimensions.values()):
            d.outline_level = 0
        ws.sheet_format.outlineLevelRow = 0
        ws.sheet_format.outlineLevelCol = 0
