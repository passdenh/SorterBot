"""PathTbl GUI editing; the worksheet stays inside the single Sorter Brain workbook."""
from __future__ import annotations
from sorter_tables import load_table, save_table, TableGrid
from sorter_routes import validate_routes

RouteGrid = TableGrid


def load_route_grid(path):
    return load_table(path, 'PathTbl')


def save_route_grid(grid, rows):
    validate_routes(rows)
    return save_table(grid, rows)
