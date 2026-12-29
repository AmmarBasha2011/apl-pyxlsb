Last updated: 2026-12-02

# مكتبة pyxlsb للغة APL

قراءة xlsb. كلمات عربية للغة APL تلف حزمة Python الحقيقية `pyxlsb`.

## التثبيت

```
عمار مكتبة تحميل pyxlsb
```

أو من داخل مشروعك:

```apl
استورد pyxlsb
```

## الاستخدام

المكتبة بتلف حزمة Python اسمها `pyxlsb`، فلازم تكون متسطبة:

```
pip install pyxlsb
```

## الكلمات اللي بتضيفها

**187 عنصراً عربياً** (الدوال: 51، الثوابت: 136).

| الكلمة | تقابل في Python | النوع |
|---|---|---|
| `باي_إكس_إل_إس_بي_افتح_وركبوك` | `pyxlsb.open_workbook` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير` | `pyxlsb.reader.BIFF12Reader` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_أغلق` | `pyxlsb.reader.BIFF12Reader.close` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_ابحث` | `pyxlsb.reader.BIFF12Reader.seek` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_اقرأ_طول` | `pyxlsb.reader.BIFF12Reader.read_len` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_اقرأ_يد` | `pyxlsb.reader.BIFF12Reader.read_id` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_التالي` | `pyxlsb.reader.BIFF12Reader.next` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_تيل` | `pyxlsb.reader.BIFF12Reader.tell` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_BIFF_12_ريدير_ريجيستير_هاندلير` | `pyxlsb.reader.BIFF12Reader.register_handler` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير` | `pyxlsb.reader.RecordReader` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_ابحث` | `pyxlsb.reader.RecordReader.seek` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ` | `pyxlsb.reader.RecordReader.read` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_بيت` | `pyxlsb.reader.RecordReader.read_byte` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_داوبل` | `pyxlsb.reader.RecordReader.read_double` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_شورت` | `pyxlsb.reader.RecordReader.read_short` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_صحيح` | `pyxlsb.reader.RecordReader.read_int` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_عشري` | `pyxlsb.reader.RecordReader.read_float` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_اقرأ_نص` | `pyxlsb.reader.RecordReader.read_string` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_تيل` | `pyxlsb.reader.RecordReader.tell` | دالة |
| `باي_إكس_إل_إس_بي_ريدير_ريكورد_ريدير_سكيب` | `pyxlsb.reader.RecordReader.skip` | دالة |
| `باي_إكس_إل_إس_بي_سترينجتابل_نص_تابل` | `pyxlsb.stringtable.StringTable` | دالة |
| `باي_إكس_إل_إس_بي_سترينجتابل_نص_تابل_أغلق` | `pyxlsb.stringtable.StringTable.close` | دالة |
| `باي_إكس_إل_إس_بي_سترينجتابل_نص_تابل_جلب_نص` | `pyxlsb.stringtable.StringTable.get_string` | دالة |
| `باي_إكس_إل_إس_بي_كونفيرت_تاريخ` | `pyxlsb.convert_date` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_باسيك_هاندلير` | `pyxlsb.handlers.BasicHandler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_باسيك_هاندلير_اقرأ` | `pyxlsb.handlers.BasicHandler.read` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_ديمينسيون_هاندلير` | `pyxlsb.handlers.DimensionHandler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_ديمينسيون_هاندلير_اقرأ` | `pyxlsb.handlers.DimensionHandler.read` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_رو_هاندلير` | `pyxlsb.handlers.RowHandler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_رو_هاندلير_اقرأ` | `pyxlsb.handlers.RowHandler.read` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_سيل_هاندلير` | `pyxlsb.handlers.CellHandler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_سيل_هاندلير_اقرأ` | `pyxlsb.handlers.CellHandler.read` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_شيت_هاندلير` | `pyxlsb.handlers.SheetHandler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_شيت_هاندلير_اقرأ` | `pyxlsb.handlers.SheetHandler.read` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_كولومن_هاندلير` | `pyxlsb.handlers.ColumnHandler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_كولومن_هاندلير_اقرأ` | `pyxlsb.handlers.ColumnHandler.read` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_نص_تابل_هاندلير` | `pyxlsb.handlers.StringTableHandler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_نص_تابل_هاندلير_اقرأ` | `pyxlsb.handlers.StringTableHandler.read` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_نص_ينستانك_هاندلير` | `pyxlsb.handlers.StringInstanceHandler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_نص_ينستانك_هاندلير_اقرأ` | `pyxlsb.handlers.StringInstanceHandler.read` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_هاندلير` | `pyxlsb.handlers.Handler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_هاندلير_اقرأ` | `pyxlsb.handlers.Handler.read` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_هيبيرلينك_هاندلير` | `pyxlsb.handlers.HyperlinkHandler` | دالة |
| `باي_إكس_إل_إس_بي_هاندليرس_هيبيرلينك_هاندلير_اقرأ` | `pyxlsb.handlers.HyperlinkHandler.read` | دالة |
| `باي_إكس_إل_إس_بي_وركبوك_وركبوك` | `pyxlsb.workbook.Workbook` | دالة |
| `باي_إكس_إل_إس_بي_وركبوك_وركبوك_أغلق` | `pyxlsb.workbook.Workbook.close` | دالة |
| `باي_إكس_إل_إس_بي_وركبوك_وركبوك_جلب_شيت` | `pyxlsb.workbook.Workbook.get_sheet` | دالة |
| `باي_إكس_إل_إس_بي_وركشيت_سيل` | `pyxlsb.worksheet.Cell` | دالة |
| `باي_إكس_إل_إس_بي_وركشيت_وركشيت` | `pyxlsb.worksheet.Worksheet` | دالة |
| `باي_إكس_إل_إس_بي_وركشيت_وركشيت_أغلق` | `pyxlsb.worksheet.Worksheet.close` | دالة |
| `باي_إكس_إل_إس_بي_وركشيت_وركشيت_روس` | `pyxlsb.worksheet.Worksheet.rows` | دالة |
| `باي_إكس_إل_إس_بي_بيف_12_BLANK` | `pyxlsb.biff12.BLANK` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_BOOL` | `pyxlsb.biff12.BOOL` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_CFVO` | `pyxlsb.biff12.CFVO` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_COL` | `pyxlsb.biff12.COL` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_COLOR` | `pyxlsb.biff12.COLOR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_COLS` | `pyxlsb.biff12.COLS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_COLS_END` | `pyxlsb.biff12.COLS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_DBPR` | `pyxlsb.biff12.DBPR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_DBPR_END` | `pyxlsb.biff12.DBPR_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_DXFS` | `pyxlsb.biff12.DXFS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_DXFS_END` | `pyxlsb.biff12.DXFS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_FILL` | `pyxlsb.biff12.FILL` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_FILLS` | `pyxlsb.biff12.FILLS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_FILLS_END` | `pyxlsb.biff12.FILLS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_FLOAT` | `pyxlsb.biff12.FLOAT` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_FONT` | `pyxlsb.biff12.FONT` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_FONTS` | `pyxlsb.biff12.FONTS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_FONTS_END` | `pyxlsb.biff12.FONTS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_NUM` | `pyxlsb.biff12.NUM` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_ROW` | `pyxlsb.biff12.ROW` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_SHEET` | `pyxlsb.biff12.SHEET` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_SI` | `pyxlsb.biff12.SI` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_SST` | `pyxlsb.biff12.SST` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_SST_END` | `pyxlsb.biff12.SST_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_TABLE` | `pyxlsb.biff12.TABLE` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_TABLE_END` | `pyxlsb.biff12.TABLE_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_TEXT` | `pyxlsb.biff12.TEXT` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_XF` | `pyxlsb.biff12.XF` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_اوتوفيلتير` | `pyxlsb.biff12.AUTOFILTER` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_اوتوفيلتير_END` | `pyxlsb.biff12.AUTOFILTER_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_اوثور` | `pyxlsb.biff12.AUTHOR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_اوثورس` | `pyxlsb.biff12.AUTHORS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_اوثورس_END` | `pyxlsb.biff12.AUTHORS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_باجيسيتوب` | `pyxlsb.biff12.PAGESETUP` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_باجيمارجينس` | `pyxlsb.biff12.PAGEMARGINS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_برينتوبتيونس` | `pyxlsb.biff12.PRINTOPTIONS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_بوردير` | `pyxlsb.biff12.BORDER` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_بورديرس` | `pyxlsb.biff12.BORDERS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_بورديرس_END` | `pyxlsb.biff12.BORDERS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_بوكفيوس` | `pyxlsb.biff12.BOOKVIEWS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_بوكفيوس_END` | `pyxlsb.biff12.BOOKVIEWS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_بولير` | `pyxlsb.biff12.BOOLERR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليبارت` | `pyxlsb.biff12.TABLEPART` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليبارتس` | `pyxlsb.biff12.TABLEPARTS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليبارتس_END` | `pyxlsb.biff12.TABLEPARTS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليستيليس` | `pyxlsb.biff12.TABLESTYLES` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليستيليس_END` | `pyxlsb.biff12.TABLESTYLES_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليستيلينفو` | `pyxlsb.biff12.TABLESTYLEINFO` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليكولومن` | `pyxlsb.biff12.TABLECOLUMN` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليكولومن_END` | `pyxlsb.biff12.TABLECOLUMN_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليكولومنس` | `pyxlsb.biff12.TABLECOLUMNS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_تابليكولومنس_END` | `pyxlsb.biff12.TABLECOLUMNS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_داتابار` | `pyxlsb.biff12.DATABAR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_داتابار_END` | `pyxlsb.biff12.DATABAR_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_دراوينج` | `pyxlsb.biff12.DRAWING` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_ديفينيدنام` | `pyxlsb.biff12.DEFINEDNAME` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_ديمينسيون` | `pyxlsb.biff12.DIMENSION` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_ستيليشيت` | `pyxlsb.biff12.STYLESHEET` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_ستيليشيت_END` | `pyxlsb.biff12.STYLESHEET_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سورتستات` | `pyxlsb.biff12.SORTSTATE` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سورتستات_END` | `pyxlsb.biff12.SORTSTATE_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سورتكونديتيون` | `pyxlsb.biff12.SORTCONDITION` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سيلستيل` | `pyxlsb.biff12.CELLSTYLE` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سيلستيليس` | `pyxlsb.biff12.CELLSTYLES` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سيلستيليس_END` | `pyxlsb.biff12.CELLSTYLES_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سيلستيليكسفس` | `pyxlsb.biff12.CELLSTYLEXFS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سيلستيليكسفس_END` | `pyxlsb.biff12.CELLSTYLEXFS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سيلكسفس` | `pyxlsb.biff12.CELLXFS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سيلكسفس_END` | `pyxlsb.biff12.CELLXFS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_سيليكتيون` | `pyxlsb.biff12.SELECTION` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتبر` | `pyxlsb.biff12.SHEETPR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتداتا` | `pyxlsb.biff12.SHEETDATA` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتداتا_END` | `pyxlsb.biff12.SHEETDATA_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتس` | `pyxlsb.biff12.SHEETS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتس_END` | `pyxlsb.biff12.SHEETS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتفورماتبر` | `pyxlsb.biff12.SHEETFORMATPR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتفيو` | `pyxlsb.biff12.SHEETVIEW` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتفيو_END` | `pyxlsb.biff12.SHEETVIEW_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتفيوس` | `pyxlsb.biff12.SHEETVIEWS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_شيتفيوس_END` | `pyxlsb.biff12.SHEETVIEWS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_صفّي` | `pyxlsb.biff12.FILTER` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_فورمولا_BOOL` | `pyxlsb.biff12.FORMULA_BOOL` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_فورمولا_FLOAT` | `pyxlsb.biff12.FORMULA_FLOAT` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_فورمولا_بولير` | `pyxlsb.biff12.FORMULA_BOOLERR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_فورمولا_نص` | `pyxlsb.biff12.FORMULA_STRING` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_فيلتيرس` | `pyxlsb.biff12.FILTERS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_فيلتيرس_END` | `pyxlsb.biff12.FILTERS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_فيلتيركولومن` | `pyxlsb.biff12.FILTERCOLUMN` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_فيلتيركولومن_END` | `pyxlsb.biff12.FILTERCOLUMN_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_فيليفيرسيون` | `pyxlsb.biff12.FILEVERSION` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كالكبر` | `pyxlsb.biff12.CALCPR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كفرول` | `pyxlsb.biff12.CFRULE` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كفرول_END` | `pyxlsb.biff12.CFRULE_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كولورس` | `pyxlsb.biff12.COLORS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كولورس_END` | `pyxlsb.biff12.COLORS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كولورسكال` | `pyxlsb.biff12.COLORSCALE` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كولورسكال_END` | `pyxlsb.biff12.COLORSCALE_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كومينت` | `pyxlsb.biff12.COMMENT` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كومينت_END` | `pyxlsb.biff12.COMMENT_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كومينتس` | `pyxlsb.biff12.COMMENTS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كومينتس_END` | `pyxlsb.biff12.COMMENTS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كومينتليست` | `pyxlsb.biff12.COMMENTLIST` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كومينتليست_END` | `pyxlsb.biff12.COMMENTLIST_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كونديتيونالفورماتينج` | `pyxlsb.biff12.CONDITIONALFORMATTING` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كونديتيونالفورماتينج_END` | `pyxlsb.biff12.CONDITIONALFORMATTING_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كونيكتيون` | `pyxlsb.biff12.CONNECTION` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كونيكتيون_END` | `pyxlsb.biff12.CONNECTION_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كونيكتيونس` | `pyxlsb.biff12.CONNECTIONS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كونيكتيونس_END` | `pyxlsb.biff12.CONNECTIONS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كويريتابل` | `pyxlsb.biff12.QUERYTABLE` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كويريتابل_END` | `pyxlsb.biff12.QUERYTABLE_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كويريتابليريفريش` | `pyxlsb.biff12.QUERYTABLEREFRESH` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كويريتابليريفريش_END` | `pyxlsb.biff12.QUERYTABLEREFRESH_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كويريتابليفيلد` | `pyxlsb.biff12.QUERYTABLEFIELD` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كويريتابليفيلد_END` | `pyxlsb.biff12.QUERYTABLEFIELD_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كويريتابليفيلدس` | `pyxlsb.biff12.QUERYTABLEFIELDS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_كويريتابليفيلدس_END` | `pyxlsb.biff12.QUERYTABLEFIELDS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_ليجاسيدراوينج` | `pyxlsb.biff12.LEGACYDRAWING` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_نص` | `pyxlsb.biff12.STRING` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_هيبيرلينك` | `pyxlsb.biff12.HYPERLINK` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_هيديرفوتير` | `pyxlsb.biff12.HEADERFOOTER` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_وركبوك` | `pyxlsb.biff12.WORKBOOK` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_وركبوك_END` | `pyxlsb.biff12.WORKBOOK_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_وركبوكبر` | `pyxlsb.biff12.WORKBOOKPR` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_وركبوكفيو` | `pyxlsb.biff12.WORKBOOKVIEW` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_وركشيت` | `pyxlsb.biff12.WORKSHEET` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_وركشيت_END` | `pyxlsb.biff12.WORKSHEET_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_وليوبجيكت` | `pyxlsb.biff12.OLEOBJECT` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_وليوبجيكتس` | `pyxlsb.biff12.OLEOBJECTS` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_وليوبجيكتس_END` | `pyxlsb.biff12.OLEOBJECTS_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_ويبوبليشينج` | `pyxlsb.biff12.WEBPUBLISHING` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_يكستيرنالريفيرينسيس` | `pyxlsb.biff12.EXTERNALREFERENCES` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_يكستيرنالريفيرينسيس_END` | `pyxlsb.biff12.EXTERNALREFERENCES_END` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_يكستيرنالريفيرينك` | `pyxlsb.biff12.EXTERNALREFERENCE` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_يكونسيت` | `pyxlsb.biff12.ICONSET` | ثابت |
| `باي_إكس_إل_إس_بي_بيف_12_يكونسيت_END` | `pyxlsb.biff12.ICONSET_END` | ثابت |
