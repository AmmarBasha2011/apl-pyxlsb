"""مولّد تلقائياً — مكتبة pyxlsb لـ APL.

قراءة xlsb.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية pyxlsb، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

PYXLSB_FUNCS = {
    "باي_إكس_إل_إس_بي_افتح_وركبوك": "pyxlsb.open_workbook",
    "باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير": "pyxlsb.reader.BIFF12Reader",
    "باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_أغلق": "pyxlsb.reader.BIFF12Reader.close",
    "باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_ابحث": "pyxlsb.reader.BIFF12Reader.seek",
    "باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_اقرأ_طول": "pyxlsb.reader.BIFF12Reader.read_len",
    "باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_اقرأ_يد": "pyxlsb.reader.BIFF12Reader.read_id",
    "باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_التالي": "pyxlsb.reader.BIFF12Reader.next",
    "باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_تيل": "pyxlsb.reader.BIFF12Reader.tell",
    "باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_ريجيستير_هاندلير": "pyxlsb.reader.BIFF12Reader.register_handler",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير": "pyxlsb.reader.RecordReader",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_ابحث": "pyxlsb.reader.RecordReader.seek",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ": "pyxlsb.reader.RecordReader.read",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_بيت": "pyxlsb.reader.RecordReader.read_byte",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_داوبل": "pyxlsb.reader.RecordReader.read_double",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_شورت": "pyxlsb.reader.RecordReader.read_short",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_صحيح": "pyxlsb.reader.RecordReader.read_int",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_عشري": "pyxlsb.reader.RecordReader.read_float",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_نص": "pyxlsb.reader.RecordReader.read_string",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_تيل": "pyxlsb.reader.RecordReader.tell",
    "باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_سكيب": "pyxlsb.reader.RecordReader.skip",
    "باي_إكس_إل_إس_بي_سترينجتابل_نص_تابل": "pyxlsb.stringtable.StringTable",
    "باي_إكس_إل_إس_بي_سترينجتابل_نص_تابل_أغلق": "pyxlsb.stringtable.StringTable.close",
    "باي_إكس_إل_إس_بي_سترينجتابل_نص_تابل_جلب_نص": "pyxlsb.stringtable.StringTable.get_string",
    "باي_إكس_إل_إس_بي_كونفيرت_تاريخ": "pyxlsb.convert_date",
    "باي_إكس_إل_إس_بي_هاندليرس_باسيك_هاندلير": "pyxlsb.handlers.BasicHandler",
    "باي_إكس_إل_إس_بي_هاندليرس_باسيك_هاندلير_اقرأ": "pyxlsb.handlers.BasicHandler.read",
    "باي_إكس_إل_إس_بي_هاندليرس_ديمينسيون_هاندلير": "pyxlsb.handlers.DimensionHandler",
    "باي_إكس_إل_إس_بي_هاندليرس_ديمينسيون_هاندلير_اقرأ": "pyxlsb.handlers.DimensionHandler.read",
    "باي_إكس_إل_إس_بي_هاندليرس_رو_هاندلير": "pyxlsb.handlers.RowHandler",
    "باي_إكس_إل_إس_بي_هاندليرس_رو_هاندلير_اقرأ": "pyxlsb.handlers.RowHandler.read",
    "باي_إكس_إل_إس_بي_هاندليرس_سيل_هاندلير": "pyxlsb.handlers.CellHandler",
    "باي_إكس_إل_إس_بي_هاندليرس_سيل_هاندلير_اقرأ": "pyxlsb.handlers.CellHandler.read",
    "باي_إكس_إل_إس_بي_هاندليرس_شيت_هاندلير": "pyxlsb.handlers.SheetHandler",
    "باي_إكس_إل_إس_بي_هاندليرس_شيت_هاندلير_اقرأ": "pyxlsb.handlers.SheetHandler.read",
    "باي_إكس_إل_إس_بي_هاندليرس_كولومن_هاندلير": "pyxlsb.handlers.ColumnHandler",
    "باي_إكس_إل_إس_بي_هاندليرس_كولومن_هاندلير_اقرأ": "pyxlsb.handlers.ColumnHandler.read",
    "باي_إكس_إل_إس_بي_هاندليرس_نص_تابل_هاندلير": "pyxlsb.handlers.StringTableHandler",
    "باي_إكس_إل_إس_بي_هاندليرس_نص_تابل_هاندلير_اقرأ": "pyxlsb.handlers.StringTableHandler.read",
    "باي_إكس_إل_إس_بي_هاندليرس_نص_ينستانك_هاندلير": "pyxlsb.handlers.StringInstanceHandler",
    "باي_إكس_إل_إس_بي_هاندليرس_نص_ينستانك_هاندلير_اقرأ": "pyxlsb.handlers.StringInstanceHandler.read",
    "باي_إكس_إل_إس_بي_هاندليرس_هاندلير": "pyxlsb.handlers.Handler",
    "باي_إكس_إل_إس_بي_هاندليرس_هاندلير_اقرأ": "pyxlsb.handlers.Handler.read",
    "باي_إكس_إل_إس_بي_هاندليرس_هيبيرلينك_هاندلير": "pyxlsb.handlers.HyperlinkHandler",
    "باي_إكس_إل_إس_بي_هاندليرس_هيبيرلينك_هاندلير_اقرأ": "pyxlsb.handlers.HyperlinkHandler.read",
    "باي_إكس_إل_إس_بي_وركبوك_وركبوك": "pyxlsb.workbook.Workbook",
    "باي_إكس_إل_إس_بي_وركبوك_وركبوك_أغلق": "pyxlsb.workbook.Workbook.close",
    "باي_إكس_إل_إس_بي_وركبوك_وركبوك_جلب_شيت": "pyxlsb.workbook.Workbook.get_sheet",
    "باي_إكس_إل_إس_بي_وركشيت_سيل": "pyxlsb.worksheet.Cell",
    "باي_إكس_إل_إس_بي_وركشيت_وركشيت": "pyxlsb.worksheet.Worksheet",
    "باي_إكس_إل_إس_بي_وركشيت_وركشيت_أغلق": "pyxlsb.worksheet.Worksheet.close",
    "باي_إكس_إل_إس_بي_وركشيت_وركشيت_روس": "pyxlsb.worksheet.Worksheet.rows",
}

PYXLSB_CONSTS = {
    "باي_إكس_إل_إس_بي_بيف_12_BLANK": "pyxlsb.biff12.BLANK",
    "باي_إكس_إل_إس_بي_بيف_12_BOOL": "pyxlsb.biff12.BOOL",
    "باي_إكس_إل_إس_بي_بيف_12_CFVO": "pyxlsb.biff12.CFVO",
    "باي_إكس_إل_إس_بي_بيف_12_COL": "pyxlsb.biff12.COL",
    "باي_إكس_إل_إس_بي_بيف_12_COLOR": "pyxlsb.biff12.COLOR",
    "باي_إكس_إل_إس_بي_بيف_12_COLS": "pyxlsb.biff12.COLS",
    "باي_إكس_إل_إس_بي_بيف_12_COLS_END": "pyxlsb.biff12.COLS_END",
    "باي_إكس_إل_إس_بي_بيف_12_DBPR": "pyxlsb.biff12.DBPR",
    "باي_إكس_إل_إس_بي_بيف_12_DBPR_END": "pyxlsb.biff12.DBPR_END",
    "باي_إكس_إل_إس_بي_بيف_12_DXFS": "pyxlsb.biff12.DXFS",
    "باي_إكس_إل_إس_بي_بيف_12_DXFS_END": "pyxlsb.biff12.DXFS_END",
    "باي_إكس_إل_إس_بي_بيف_12_FILL": "pyxlsb.biff12.FILL",
    "باي_إكس_إل_إس_بي_بيف_12_FILLS": "pyxlsb.biff12.FILLS",
    "باي_إكس_إل_إس_بي_بيف_12_FILLS_END": "pyxlsb.biff12.FILLS_END",
    "باي_إكس_إل_إس_بي_بيف_12_FLOAT": "pyxlsb.biff12.FLOAT",
    "باي_إكس_إل_إس_بي_بيف_12_FONT": "pyxlsb.biff12.FONT",
    "باي_إكس_إل_إس_بي_بيف_12_FONTS": "pyxlsb.biff12.FONTS",
    "باي_إكس_إل_إس_بي_بيف_12_FONTS_END": "pyxlsb.biff12.FONTS_END",
    "باي_إكس_إل_إس_بي_بيف_12_NUM": "pyxlsb.biff12.NUM",
    "باي_إكس_إل_إس_بي_بيف_12_ROW": "pyxlsb.biff12.ROW",
    "باي_إكس_إل_إس_بي_بيف_12_SHEET": "pyxlsb.biff12.SHEET",
    "باي_إكس_إل_إس_بي_بيف_12_SI": "pyxlsb.biff12.SI",
    "باي_إكس_إل_إس_بي_بيف_12_SST": "pyxlsb.biff12.SST",
    "باي_إكس_إل_إس_بي_بيف_12_SST_END": "pyxlsb.biff12.SST_END",
    "باي_إكس_إل_إس_بي_بيف_12_TABLE": "pyxlsb.biff12.TABLE",
    "باي_إكس_إل_إس_بي_بيف_12_TABLE_END": "pyxlsb.biff12.TABLE_END",
    "باي_إكس_إل_إس_بي_بيف_12_TEXT": "pyxlsb.biff12.TEXT",
    "باي_إكس_إل_إس_بي_بيف_12_XF": "pyxlsb.biff12.XF",
    "باي_إكس_إل_إس_بي_بيف_12_اوتوفيلتير": "pyxlsb.biff12.AUTOFILTER",
    "باي_إكس_إل_إس_بي_بيف_12_اوتوفيلتير_END": "pyxlsb.biff12.AUTOFILTER_END",
    "باي_إكس_إل_إس_بي_بيف_12_اوثور": "pyxlsb.biff12.AUTHOR",
    "باي_إكس_إل_إس_بي_بيف_12_اوثورس": "pyxlsb.biff12.AUTHORS",
    "باي_إكس_إل_إس_بي_بيف_12_اوثورس_END": "pyxlsb.biff12.AUTHORS_END",
    "باي_إكس_إل_إس_بي_بيف_12_باجيسيتوب": "pyxlsb.biff12.PAGESETUP",
    "باي_إكس_إل_إس_بي_بيف_12_باجيمارجينس": "pyxlsb.biff12.PAGEMARGINS",
    "باي_إكس_إل_إس_بي_بيف_12_برينتوبتيونس": "pyxlsb.biff12.PRINTOPTIONS",
    "باي_إكس_إل_إس_بي_بيف_12_بوردير": "pyxlsb.biff12.BORDER",
    "باي_إكس_إل_إس_بي_بيف_12_بورديرس": "pyxlsb.biff12.BORDERS",
    "باي_إكس_إل_إس_بي_بيف_12_بورديرس_END": "pyxlsb.biff12.BORDERS_END",
    "باي_إكس_إل_إس_بي_بيف_12_بوكفيوس": "pyxlsb.biff12.BOOKVIEWS",
    "باي_إكس_إل_إس_بي_بيف_12_بوكفيوس_END": "pyxlsb.biff12.BOOKVIEWS_END",
    "باي_إكس_إل_إس_بي_بيف_12_بولير": "pyxlsb.biff12.BOOLERR",
    "باي_إكس_إل_إس_بي_بيف_12_تابليبارت": "pyxlsb.biff12.TABLEPART",
    "باي_إكس_إل_إس_بي_بيف_12_تابليبارتس": "pyxlsb.biff12.TABLEPARTS",
    "باي_إكس_إل_إس_بي_بيف_12_تابليبارتس_END": "pyxlsb.biff12.TABLEPARTS_END",
    "باي_إكس_إل_إس_بي_بيف_12_تابليستيليس": "pyxlsb.biff12.TABLESTYLES",
    "باي_إكس_إل_إس_بي_بيف_12_تابليستيليس_END": "pyxlsb.biff12.TABLESTYLES_END",
    "باي_إكس_إل_إس_بي_بيف_12_تابليستيلينفو": "pyxlsb.biff12.TABLESTYLEINFO",
    "باي_إكس_إل_إس_بي_بيف_12_تابليكولومن": "pyxlsb.biff12.TABLECOLUMN",
    "باي_إكس_إل_إس_بي_بيف_12_تابليكولومن_END": "pyxlsb.biff12.TABLECOLUMN_END",
    "باي_إكس_إل_إس_بي_بيف_12_تابليكولومنس": "pyxlsb.biff12.TABLECOLUMNS",
    "باي_إكس_إل_إس_بي_بيف_12_تابليكولومنس_END": "pyxlsb.biff12.TABLECOLUMNS_END",
    "باي_إكس_إل_إس_بي_بيف_12_داتابار": "pyxlsb.biff12.DATABAR",
    "باي_إكس_إل_إس_بي_بيف_12_داتابار_END": "pyxlsb.biff12.DATABAR_END",
    "باي_إكس_إل_إس_بي_بيف_12_دراوينج": "pyxlsb.biff12.DRAWING",
    "باي_إكس_إل_إس_بي_بيف_12_ديفينيدنام": "pyxlsb.biff12.DEFINEDNAME",
    "باي_إكس_إل_إس_بي_بيف_12_ديمينسيون": "pyxlsb.biff12.DIMENSION",
    "باي_إكس_إل_إس_بي_بيف_12_ستيليشيت": "pyxlsb.biff12.STYLESHEET",
    "باي_إكس_إل_إس_بي_بيف_12_ستيليشيت_END": "pyxlsb.biff12.STYLESHEET_END",
    "باي_إكس_إل_إس_بي_بيف_12_سورتستات": "pyxlsb.biff12.SORTSTATE",
    "باي_إكس_إل_إس_بي_بيف_12_سورتستات_END": "pyxlsb.biff12.SORTSTATE_END",
    "باي_إكس_إل_إس_بي_بيف_12_سورتكونديتيون": "pyxlsb.biff12.SORTCONDITION",
    "باي_إكس_إل_إس_بي_بيف_12_سيلستيل": "pyxlsb.biff12.CELLSTYLE",
    "باي_إكس_إل_إس_بي_بيف_12_سيلستيليس": "pyxlsb.biff12.CELLSTYLES",
    "باي_إكس_إل_إس_بي_بيف_12_سيلستيليس_END": "pyxlsb.biff12.CELLSTYLES_END",
    "باي_إكس_إل_إس_بي_بيف_12_سيلستيليكسفس": "pyxlsb.biff12.CELLSTYLEXFS",
    "باي_إكس_إل_إس_بي_بيف_12_سيلستيليكسفس_END": "pyxlsb.biff12.CELLSTYLEXFS_END",
    "باي_إكس_إل_إس_بي_بيف_12_سيلكسفس": "pyxlsb.biff12.CELLXFS",
    "باي_إكس_إل_إس_بي_بيف_12_سيلكسفس_END": "pyxlsb.biff12.CELLXFS_END",
    "باي_إكس_إل_إس_بي_بيف_12_سيليكتيون": "pyxlsb.biff12.SELECTION",
    "باي_إكس_إل_إس_بي_بيف_12_شيتبر": "pyxlsb.biff12.SHEETPR",
    "باي_إكس_إل_إس_بي_بيف_12_شيتداتا": "pyxlsb.biff12.SHEETDATA",
    "باي_إكس_إل_إس_بي_بيف_12_شيتداتا_END": "pyxlsb.biff12.SHEETDATA_END",
    "باي_إكس_إل_إس_بي_بيف_12_شيتس": "pyxlsb.biff12.SHEETS",
    "باي_إكس_إل_إس_بي_بيف_12_شيتس_END": "pyxlsb.biff12.SHEETS_END",
    "باي_إكس_إل_إس_بي_بيف_12_شيتفورماتبر": "pyxlsb.biff12.SHEETFORMATPR",
    "باي_إكس_إل_إس_بي_بيف_12_شيتفيو": "pyxlsb.biff12.SHEETVIEW",
    "باي_إكس_إل_إس_بي_بيف_12_شيتفيو_END": "pyxlsb.biff12.SHEETVIEW_END",
    "باي_إكس_إل_إس_بي_بيف_12_شيتفيوس": "pyxlsb.biff12.SHEETVIEWS",
    "باي_إكس_إل_إس_بي_بيف_12_شيتفيوس_END": "pyxlsb.biff12.SHEETVIEWS_END",
    "باي_إكس_إل_إس_بي_بيف_12_صفّي": "pyxlsb.biff12.FILTER",
    "باي_إكس_إل_إس_بي_بيف_12_فورمولا_BOOL": "pyxlsb.biff12.FORMULA_BOOL",
    "باي_إكس_إل_إس_بي_بيف_12_فورمولا_FLOAT": "pyxlsb.biff12.FORMULA_FLOAT",
    "باي_إكس_إل_إس_بي_بيف_12_فورمولا_بولير": "pyxlsb.biff12.FORMULA_BOOLERR",
    "باي_إكس_إل_إس_بي_بيف_12_فورمولا_نص": "pyxlsb.biff12.FORMULA_STRING",
    "باي_إكس_إل_إس_بي_بيف_12_فيلتيرس": "pyxlsb.biff12.FILTERS",
    "باي_إكس_إل_إس_بي_بيف_12_فيلتيرس_END": "pyxlsb.biff12.FILTERS_END",
    "باي_إكس_إل_إس_بي_بيف_12_فيلتيركولومن": "pyxlsb.biff12.FILTERCOLUMN",
    "باي_إكس_إل_إس_بي_بيف_12_فيلتيركولومن_END": "pyxlsb.biff12.FILTERCOLUMN_END",
    "باي_إكس_إل_إس_بي_بيف_12_فيليفيرسيون": "pyxlsb.biff12.FILEVERSION",
    "باي_إكس_إل_إس_بي_بيف_12_كالكبر": "pyxlsb.biff12.CALCPR",
    "باي_إكس_إل_إس_بي_بيف_12_كفرول": "pyxlsb.biff12.CFRULE",
    "باي_إكس_إل_إس_بي_بيف_12_كفرول_END": "pyxlsb.biff12.CFRULE_END",
    "باي_إكس_إل_إس_بي_بيف_12_كولورس": "pyxlsb.biff12.COLORS",
    "باي_إكس_إل_إس_بي_بيف_12_كولورس_END": "pyxlsb.biff12.COLORS_END",
    "باي_إكس_إل_إس_بي_بيف_12_كولورسكال": "pyxlsb.biff12.COLORSCALE",
    "باي_إكس_إل_إس_بي_بيف_12_كولورسكال_END": "pyxlsb.biff12.COLORSCALE_END",
    "باي_إكس_إل_إس_بي_بيف_12_كومينت": "pyxlsb.biff12.COMMENT",
    "باي_إكس_إل_إس_بي_بيف_12_كومينت_END": "pyxlsb.biff12.COMMENT_END",
    "باي_إكس_إل_إس_بي_بيف_12_كومينتس": "pyxlsb.biff12.COMMENTS",
    "باي_إكس_إل_إس_بي_بيف_12_كومينتس_END": "pyxlsb.biff12.COMMENTS_END",
    "باي_إكس_إل_إس_بي_بيف_12_كومينتليست": "pyxlsb.biff12.COMMENTLIST",
    "باي_إكس_إل_إس_بي_بيف_12_كومينتليست_END": "pyxlsb.biff12.COMMENTLIST_END",
    "باي_إكس_إل_إس_بي_بيف_12_كونديتيونالفورماتينج": "pyxlsb.biff12.CONDITIONALFORMATTING",
    "باي_إكس_إل_إس_بي_بيف_12_كونديتيونالفورماتينج_END": "pyxlsb.biff12.CONDITIONALFORMATTING_END",
    "باي_إكس_إل_إس_بي_بيف_12_كونيكتيون": "pyxlsb.biff12.CONNECTION",
    "باي_إكس_إل_إس_بي_بيف_12_كونيكتيون_END": "pyxlsb.biff12.CONNECTION_END",
    "باي_إكس_إل_إس_بي_بيف_12_كونيكتيونس": "pyxlsb.biff12.CONNECTIONS",
    "باي_إكس_إل_إس_بي_بيف_12_كونيكتيونس_END": "pyxlsb.biff12.CONNECTIONS_END",
    "باي_إكس_إل_إس_بي_بيف_12_كويريتابل": "pyxlsb.biff12.QUERYTABLE",
    "باي_إكس_إل_إس_بي_بيف_12_كويريتابل_END": "pyxlsb.biff12.QUERYTABLE_END",
    "باي_إكس_إل_إس_بي_بيف_12_كويريتابليريفريش": "pyxlsb.biff12.QUERYTABLEREFRESH",
    "باي_إكس_إل_إس_بي_بيف_12_كويريتابليريفريش_END": "pyxlsb.biff12.QUERYTABLEREFRESH_END",
    "باي_إكس_إل_إس_بي_بيف_12_كويريتابليفيلد": "pyxlsb.biff12.QUERYTABLEFIELD",
    "باي_إكس_إل_إس_بي_بيف_12_كويريتابليفيلد_END": "pyxlsb.biff12.QUERYTABLEFIELD_END",
    "باي_إكس_إل_إس_بي_بيف_12_كويريتابليفيلدس": "pyxlsb.biff12.QUERYTABLEFIELDS",
    "باي_إكس_إل_إس_بي_بيف_12_كويريتابليفيلدس_END": "pyxlsb.biff12.QUERYTABLEFIELDS_END",
    "باي_إكس_إل_إس_بي_بيف_12_ليجاسيدراوينج": "pyxlsb.biff12.LEGACYDRAWING",
    "باي_إكس_إل_إس_بي_بيف_12_نص": "pyxlsb.biff12.STRING",
    "باي_إكس_إل_إس_بي_بيف_12_هيبيرلينك": "pyxlsb.biff12.HYPERLINK",
    "باي_إكس_إل_إس_بي_بيف_12_هيديرفوتير": "pyxlsb.biff12.HEADERFOOTER",
    "باي_إكس_إل_إس_بي_بيف_12_وركبوك": "pyxlsb.biff12.WORKBOOK",
    "باي_إكس_إل_إس_بي_بيف_12_وركبوك_END": "pyxlsb.biff12.WORKBOOK_END",
    "باي_إكس_إل_إس_بي_بيف_12_وركبوكبر": "pyxlsb.biff12.WORKBOOKPR",
    "باي_إكس_إل_إس_بي_بيف_12_وركبوكفيو": "pyxlsb.biff12.WORKBOOKVIEW",
    "باي_إكس_إل_إس_بي_بيف_12_وركشيت": "pyxlsb.biff12.WORKSHEET",
    "باي_إكس_إل_إس_بي_بيف_12_وركشيت_END": "pyxlsb.biff12.WORKSHEET_END",
    "باي_إكس_إل_إس_بي_بيف_12_وليوبجيكت": "pyxlsb.biff12.OLEOBJECT",
    "باي_إكس_إل_إس_بي_بيف_12_وليوبجيكتس": "pyxlsb.biff12.OLEOBJECTS",
    "باي_إكس_إل_إس_بي_بيف_12_وليوبجيكتس_END": "pyxlsb.biff12.OLEOBJECTS_END",
    "باي_إكس_إل_إس_بي_بيف_12_ويبوبليشينج": "pyxlsb.biff12.WEBPUBLISHING",
    "باي_إكس_إل_إس_بي_بيف_12_يكستيرنالريفيرينسيس": "pyxlsb.biff12.EXTERNALREFERENCES",
    "باي_إكس_إل_إس_بي_بيف_12_يكستيرنالريفيرينسيس_END": "pyxlsb.biff12.EXTERNALREFERENCES_END",
    "باي_إكس_إل_إس_بي_بيف_12_يكستيرنالريفيرينك": "pyxlsb.biff12.EXTERNALREFERENCE",
    "باي_إكس_إل_إس_بي_بيف_12_يكونسيت": "pyxlsb.biff12.ICONSET",
    "باي_إكس_إل_إس_بي_بيف_12_يكونسيت_END": "pyxlsb.biff12.ICONSET_END",
}

IMPORT_MODULES = ['pyxlsb', 'pyxlsb.biff12', 'pyxlsb.handlers', 'pyxlsb.reader', 'pyxlsb.stringtable', 'pyxlsb.workbook', 'pyxlsb.worksheet']
IMPORT_CHECK = r"(?<![\w.])(?:pyxlsb)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

PYXLSB_HELP = [
    "# pyxlsb - قراءة xlsb",
]

_PYXLSB_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _pyxlsb_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in PYXLSB_CONSTS:
        return PYXLSB_CONSTS[word]
    if word in PYXLSB_FUNCS:
        return PYXLSB_FUNCS[word] + (open_paren or "")
    return match.group(0)


def PYXLSB_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _PYXLSB_TOKEN.sub(_pyxlsb_replace, text)
