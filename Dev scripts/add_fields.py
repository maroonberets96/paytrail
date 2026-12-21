# Adds fillable fields to the blank Print Req PDF. Fields with the same name on page 1 and 2
# (Req No, date, type, full/part, payee, total) are one field, so they fill in on both pages.
import json, sys
from pypdf import PdfReader, PdfWriter
from pypdf.generic import (ArrayObject, BooleanObject, DictionaryObject, FloatObject, NameObject,
                           NumberObject, StreamObject, TextStringObject)

src, pos, out = sys.argv[1:4]
fields = json.load(open(pos))
w = PdfWriter(clone_from=PdfReader(src))

OPTS = {
    'RequestType': ['', 'Contractor', 'Utility', 'Staff Expense', 'Board Member', 'Tenant Refund', 'Other'],
    'FullPart': ['', 'Full', 'Part'],
    'PHC': ['', 'Per', 'Hos', 'Cen'],
    'YesNo': ['', 'Yes', 'No'],
}
RIGHT = {'FullPart', 'InvNo', 'Total'}
CENTRE = {'PHC', 'ServiceCharge', 'Cyclical', 'Void'}
SIZE = {'ReqNo': 12, 'Payee': 12, 'Total': 14}
TITLES = {'ReqNo': 'Req No (from the Payments Register)', 'DatePrepared': 'Date prepared (dd/mm/yyyy)',
          'InvoiceDate': 'Invoice date (dd/mm/yyyy)', 'InvNo': 'Invoice no',
          'SupplierAccountNo': 'Supplier account no (utility bills only)', 'Total': 'Total (adds up the amounts)'}

def base(name):
    return name.rstrip('0123456789')

def opts_for(name):
    b = base(name)
    if b in ('ServiceCharge', 'Cyclical', 'Void'): return OPTS['YesNo']
    return OPTS.get(b)

# split the shared invoice date / no cell into two fields
expanded = []
for f in fields:
    if f['name'] == 'InvoiceDateNo':
        x0, y0, x1, y1 = f['rect']; mid = (x0 + x1) / 2
        expanded.append(dict(f, name='InvoiceDate', rect=[x0, y0, mid, y1]))
        expanded.append(dict(f, name='InvNo', rect=[mid, y0, x1, y1]))
    else:
        expanded.append(f)

parents = {}
order = []
for f in expanded:
    page = w.pages[f['page']]
    ph = float(page.mediabox.height)
    x0, y0, x1, y1 = f['rect']
    rect = [x0 + 2, ph - y1 + 2, x1 - 2, ph - y0 - 2]       # top-left PDF coords -> bottom-left, small inset
    b = base(f['name'])
    q = 2 if b in RIGHT or b == 'Amount' else 1 if b in CENTRE else 0
    size = SIZE.get(f['name'], 9 if b == 'Description' else 10)
    widget = DictionaryObject({
        NameObject('/Type'): NameObject('/Annot'), NameObject('/Subtype'): NameObject('/Widget'),
        NameObject('/Rect'): ArrayObject([FloatObject(v) for v in rect]),
        NameObject('/F'): NumberObject(4), NameObject('/P'): page.indirect_reference,
        NameObject('/MK'): DictionaryObject(),
    })
    wref = w._add_object(widget)
    page.setdefault(NameObject('/Annots'), ArrayObject()).append(wref)
    name = f['name']
    if name not in parents:
        opts = opts_for(name)
        field = DictionaryObject({
            NameObject('/T'): TextStringObject(name),
            NameObject('/DA'): TextStringObject(f'/Helv {size} Tf 0 g'),
            NameObject('/Q'): NumberObject(q),
            NameObject('/Kids'): ArrayObject(),
        })
        if name in TITLES: field[NameObject('/TU')] = TextStringObject(TITLES[name])
        if opts:
            field[NameObject('/FT')] = NameObject('/Ch')
            field[NameObject('/Ff')] = NumberObject(1 << 17)            # combo box
            field[NameObject('/Opt')] = ArrayObject([TextStringObject(o) for o in opts])
            field[NameObject('/V')] = TextStringObject('')
        else:
            field[NameObject('/FT')] = NameObject('/Tx')
            if b == 'Description': field[NameObject('/Ff')] = NumberObject(1 << 12)   # multiline
        parents[name] = (field, w._add_object(field)); order.append(name)
    field, fref = parents[name]
    widget[NameObject('/Parent')] = fref
    field['/Kids'].append(wref)

# QuickBooks tick boxes over the printed boxes, just left of "Posted" / "Paid"
p1 = w.pages[0]; ph = float(p1.mediabox.height)
for name, x_word in (('QBPosted', 402.55), ('QBPaid', 454.66)):
    top, bottom = 185.0, 196.0
    rect = [x_word - 13.5, ph - bottom, x_word - 2.5, ph - top]
    cb = DictionaryObject({
        NameObject('/Type'): NameObject('/Annot'), NameObject('/Subtype'): NameObject('/Widget'),
        NameObject('/FT'): NameObject('/Btn'), NameObject('/T'): TextStringObject(name),
        NameObject('/TU'): TextStringObject('QuickBooks ' + name[2:].lower()),
        NameObject('/Rect'): ArrayObject([FloatObject(v) for v in rect]),
        NameObject('/F'): NumberObject(4), NameObject('/P'): p1.indirect_reference,
        NameObject('/V'): NameObject('/Off'), NameObject('/AS'): NameObject('/Off'),
        NameObject('/DA'): TextStringObject('/ZaDb 9 Tf 0 g'),
        NameObject('/MK'): DictionaryObject({NameObject('/CA'): TextStringObject('4')}),
    })
    wd, hd = rect[2] - rect[0], rect[3] - rect[1]
    def ap(content):
        s = StreamObject()
        s.set_data(content.encode('latin-1'))
        s.update({NameObject('/Type'): NameObject('/XObject'), NameObject('/Subtype'): NameObject('/Form'),
                  NameObject('/BBox'): ArrayObject([FloatObject(0), FloatObject(0), FloatObject(wd), FloatObject(hd)])})
        return w._add_object(s)
    tick = f'q 0 g 1.2 w 0 G {wd*0.22:.2f} {hd*0.5:.2f} m {wd*0.42:.2f} {hd*0.25:.2f} l {wd*0.8:.2f} {hd*0.8:.2f} l S Q'
    cb[NameObject('/AP')] = DictionaryObject({NameObject('/N'): DictionaryObject({
        NameObject('/Yes'): ap(tick), NameObject('/Off'): ap('')})})
    ref = w._add_object(cb); p1['/Annots'].append(ref)
    parents[name] = (cb, ref); order.append(name)

# amounts as money, total adds them up
money_fmt = 'AFNumber_Format(2, 0, 0, 0, "\\u00A3", true);'
money_key = 'AFNumber_Keystroke(2, 0, 0, 0, "\\u00A3", true);'
def js(code):
    return DictionaryObject({NameObject('/S'): NameObject('/JavaScript'), NameObject('/JS'): TextStringObject(code)})
for n in [f'Amount{i}' for i in range(1, 6)] + ['Total']:
    aa = DictionaryObject({NameObject('/F'): js(money_fmt), NameObject('/K'): js(money_key)})
    if n == 'Total':
        aa[NameObject('/C')] = js('AFSimple_Calculate("SUM", new Array("Amount1", "Amount2", "Amount3", "Amount4", "Amount5"));')
    parents[n][0][NameObject('/AA')] = aa

acro = DictionaryObject({
    NameObject('/Fields'): ArrayObject([parents[n][1] for n in order]),
    NameObject('/NeedAppearances'): BooleanObject(True),
    NameObject('/DA'): TextStringObject('/Helv 0 Tf 0 g'),
    NameObject('/CO'): ArrayObject([parents['Total'][1]]),
    NameObject('/DR'): DictionaryObject({NameObject('/Font'): DictionaryObject({
        NameObject('/Helv'): w._add_object(DictionaryObject({NameObject('/Type'): NameObject('/Font'), NameObject('/Subtype'): NameObject('/Type1'),
                                                             NameObject('/BaseFont'): NameObject('/Helvetica'), NameObject('/Encoding'): NameObject('/WinAnsiEncoding')})),
        NameObject('/ZaDb'): w._add_object(DictionaryObject({NameObject('/Type'): NameObject('/Font'), NameObject('/Subtype'): NameObject('/Type1'),
                                                             NameObject('/BaseFont'): NameObject('/ZapfDingbats')})),
    })}),
})
w._root_object[NameObject('/AcroForm')] = w._add_object(acro)
w.add_metadata({'/Title': 'Payment Requisition Part 1 and 2 - Blank Template'})
with open(out, 'wb') as fh:
    w.write(fh)
print('fields:', len(order))
