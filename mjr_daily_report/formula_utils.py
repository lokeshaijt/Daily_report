"""Shift cell references one column left (used when copying TBGS-LOOSE without its LOCATION column)."""
import re
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
from openpyxl.formula.tokenizer import Tokenizer

REF = re.compile(r'(\$?)([A-Z]{1,3})(\$?)(\d+)')


def shift_ref(s):
    return REF.sub(lambda m: f'{m.group(1)}{L(CI(m.group(2)) - 1)}{m.group(3)}{m.group(4)}', s)


def shift_formula(f):
    out = '='
    for t in Tokenizer(f).items:
        out += shift_ref(t.value) if (t.type == 'OPERAND' and t.subtype == 'RANGE') else t.value
    return out
