"""Table grid normalisation keeps cell geometry and merge changes visible."""
from copy import deepcopy
from contextlib import redirect_stdout
from io import StringIO
import json
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

from lxml import etree as ET
from test_docx_to_hwpx import ITEM, W, w, main
from hwp_docx_ai.roundtrip_opc import compare, select_alternates, document_view, semantic
from hwp_docx_ai.hwpx_roundtrip import _restore_phantom_grid

MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'


class WordSavedObjects(unittest.TestCase):


    def test_only_equal_width_single_merged_cell_grid_can_collapse(self):
        def table(widths, span=None, cell_width=300, extra_cell=False):
            root = ET.Element(w('document'))
            tbl = ET.SubElement(ET.SubElement(root, w('body')), w('tbl'))
            grid = ET.SubElement(tbl, w('tblGrid'))
            for width in widths:
                ET.SubElement(grid, w('gridCol'), {w('w'): str(width)})
            row = ET.SubElement(tbl, w('tr'))
            cell = ET.SubElement(row, w('tc'))
            props = ET.SubElement(cell, w('tcPr'))
            ET.SubElement(props, w('tcW'), {w('w'): str(cell_width), w('type'): 'dxa'})
            if span:
                ET.SubElement(props, w('gridSpan'), {w('val'): str(span)})
            ET.SubElement(cell, w('p'))
            if extra_cell:
                ET.SubElement(ET.SubElement(row, w('tc')), w('p'))
            return root
        project = lambda root: semantic(document_view(root))
        baseline = project(table([100, 200], span=2))
        self.assertEqual(baseline, project(table([300])))
        self.assertNotEqual(baseline, project(table([100, 201], span=2)))
        self.assertNotEqual(baseline, project(table([100, 200], span=2, cell_width=299)))
        self.assertNotEqual(project(table([100, 200], span=2, extra_cell=True)),
                            project(table([300], extra_cell=True)))


    def test_one_twip_grid_collapse_does_not_hide_geometry_or_merge_changes(self):
        def table(widths, first_span=None, first_width=101, merged=False):
            root = ET.Element(w('document'))
            tbl = ET.SubElement(ET.SubElement(root, w('body')), w('tbl'))
            grid = ET.SubElement(tbl, w('tblGrid'))
            for width in widths:
                ET.SubElement(grid, w('gridCol'), {w('w'): str(width)})
            row = ET.SubElement(tbl, w('tr'))
            for i, width in enumerate((first_width, 200)):
                cell = ET.SubElement(row, w('tc'))
                props = ET.SubElement(cell, w('tcPr'))
                ET.SubElement(props, w('tcW'), {w('w'): str(width), w('type'): 'dxa'})
                if i == 0 and first_span:
                    ET.SubElement(props, w('gridSpan'), {w('val'): str(first_span)})
                if i == 0 and merged:
                    ET.SubElement(props, w('vMerge'), {w('val'): 'restart'})
                ET.SubElement(cell, w('p'))
            return root
        original = table([100, 1, 200], first_span=2)
        same = table([101, 200])
        self.assertTrue(_restore_phantom_grid(original, same))
        self.assertEqual(semantic(original), semantic(same))
        self.assertFalse(_restore_phantom_grid(original, table([101, 200], first_width=102)))
        self.assertFalse(_restore_phantom_grid(original, table([102, 200])))
        changed_merge = table([101, 200], merged=True)
        _restore_phantom_grid(original, changed_merge)
        self.assertNotEqual(semantic(original), semantic(changed_merge))

    def test_unused_grid_boundaries_collapse_only_if_all_rows_preserve_cells(self):
        def table(widths, row_spans):
            root = ET.Element(w('document'))
            tbl = ET.SubElement(ET.SubElement(root, w('body')), w('tbl'))
            grid = ET.SubElement(tbl, w('tblGrid'))
            for width in widths:
                ET.SubElement(grid, w('gridCol'), {w('w'): str(width)})
            for spans in row_spans:
                row = ET.SubElement(tbl, w('tr'))
                for span in spans:
                    cell = ET.SubElement(row, w('tc'))
                    props = ET.SubElement(cell, w('tcPr'))
                    if span != 1:
                        ET.SubElement(props, w('gridSpan'), {w('val'): str(span)})
                    ET.SubElement(cell, w('p'))
            return root
        project = lambda value: semantic(document_view(value))
        original = table([100, 200, 300], [[2, 1], [2, 1]])
        collapsed = table([300, 300], [[1, 1], [1, 1]])
        self.assertEqual(project(original), project(collapsed))
        changed_second_row = table([100, 200, 300], [[2, 1], [1, 2]])
        self.assertNotEqual(project(changed_second_row), project(collapsed))
        changed_width = table([301, 300], [[1, 1], [1, 1]])
        self.assertNotEqual(project(original), project(changed_width))
        for kind in ('unknown_child', 'unknown_attribute'):
            changed = table([100, 200, 300], [[2, 1], [2, 1]])
            grid = next(changed.iter(w('tblGrid')))
            if kind == 'unknown_child':
                ET.SubElement(grid, '{urn:unexpected}extension')
            else:
                next(grid.iter(w('gridCol'))).set('{urn:unexpected}attribute', 'value')
            self.assertNotEqual(project(changed), project(collapsed), kind)


if __name__ == '__main__':
    unittest.main()
