import 'package:archive/archive.dart';
import 'package:excel_plus/excel_plus.dart';
import 'package:test/test.dart';

import 'test_helper.dart';
import 'xls_builder.dart';

CellIndex _at(String ref) => CellIndex.indexByString(ref);

CellValue? _valueAt(Sheet sheet, String ref) => sheet.cell(_at(ref)).value;

/// `Sheet1` with one short row, and `Big` with the numbers 1 to 10 in A1:A10.
List<int> _workbook() {
  final excel = Excel.createExcel();
  excel['Sheet1'].updateCell(_at('A1'), TextCellValue('small'));
  for (var r = 1; r <= 10; r++) {
    excel['Big'].updateCell(_at('A$r'), IntCellValue(r));
  }
  return excel.encode()!;
}

/// A legacy `.xls` sheet with the numbers 1 to 10 in A1:A10.
List<int> _legacyWorkbook() {
  final builder = XlsBuilder();
  final sheet = builder.sheet('Data');
  for (var r = 0; r < 10; r++) {
    sheet.number(r, 0, r + 1);
  }
  sheet.rowInfo(8, height: 30);
  return builder.build();
}

/// A header and five data rows under an Excel table named `Sales`.
List<int> _tableWorkbook() {
  final excel = Excel.createExcel();
  final sheet = excel['Sheet1'];
  sheet.updateCell(_at('A1'), TextCellValue('Amount'));
  for (var r = 2; r <= 6; r++) {
    sheet.updateCell(_at('A$r'), IntCellValue(r));
  }
  sheet.addTable(ExcelTable(name: 'Sales', from: _at('A1'), to: _at('A6')));
  return excel.encode()!;
}

/// The result of [formula] typed into C1 of [sheet].
CellValue? _evaluate(Sheet sheet, String formula) {
  sheet.updateCell(_at('C1'), FormulaCellValue(formula));
  return sheet.evaluate(_at('C1'));
}

void main() {
  group('Decode Row Limit', () {
    test('reads only rows below the limit', () {
      final excel = Excel.decodeBytes(_workbook(), maxRows: 3);
      final big = excel['Big'];
      expect(big.maxRows, 3);
      expect(big.rows.map((r) => r.first?.value), [
        IntCellValue(1),
        IntCellValue(2),
        IntCellValue(3),
      ]);
      expect(big.isTruncated, isTrue);
      expect(excel['Sheet1'].isTruncated, isFalse);
    });

    test('counts blank rows toward the limit', () {
      final bytes = buildXlsx(
        '<row r="1"><c r="A1"><v>1</v></c></row>'
        '<row r="5"><c r="A5"><v>5</v></c></row>',
      );
      final sheet = Excel.decodeBytes(bytes, maxRows: 4)['Sheet1'];
      expect(sheet.maxRows, 1);
      expect(sheet.isTruncated, isTrue);
    });

    test('is not truncated when the sheet fits exactly', () {
      final excel = Excel.decodeBytes(_workbook(), maxRows: 10);
      expect(excel['Big'].maxRows, 10);
      expect(excel['Big'].isTruncated, isFalse);
    });

    test('keeps styles and merges', () {
      final source = Excel.createExcel();
      source['Sheet1']
        ..updateCell(
          _at('A1'),
          TextCellValue('title'),
          cellStyle: CellStyle(bold: true),
        )
        ..merge(_at('A1'), _at('B1'))
        ..merge(_at('A8'), _at('B9'))
        ..updateCell(_at('A10'), IntCellValue(10));

      final sheet = Excel.decodeBytes(source.encode()!, maxRows: 2)['Sheet1'];
      expect(sheet.cell(_at('A1')).cellStyle?.isBold, isTrue);
      expect(sheet.spannedItems, containsAll(['A1:B1', 'A8:B9']));
      expect(sheet.isTruncated, isTrue);
    });

    test('skips a cell addressed past the limit', () {
      final bytes = buildXlsx(
        '<row r="1"><c r="A1"><v>1</v></c><c r="B10"><v>2</v></c></row>',
      );
      final sheet = Excel.decodeBytes(bytes, maxRows: 5)['Sheet1'];
      expect(sheet.maxRows, 1);
      expect(sheet.isTruncated, isTrue);
    });

    test('rejects zero and negative limits', () {
      for (final limit in [0, -1]) {
        expect(
          () => Excel.decodeBytes(_workbook(), maxRows: limit),
          throwsArgumentError,
        );
        expect(
          () => Excel.decodeBytes(_legacyWorkbook(), maxRows: limit),
          throwsArgumentError,
        );
        expect(
          () => Excel.decodeBuffer(
            InputMemoryStream(_workbook()),
            maxRows: limit,
          ),
          throwsArgumentError,
        );
        expect(
          Excel.decodeBytesAsync(_workbook(), maxRows: limit),
          throwsArgumentError,
        );
      }
    });

    test('applies through decodeBuffer and decodeBytesAsync', () async {
      final buffered = Excel.decodeBuffer(
        InputMemoryStream(_workbook()),
        maxRows: 4,
      );
      final isolated = await Excel.decodeBytesAsync(_workbook(), maxRows: 4);
      for (final excel in [buffered, isolated]) {
        expect(excel['Big'].maxRows, 4);
        expect(excel['Big'].isTruncated, isTrue);
      }
    });

    test('limits a legacy xls file', () {
      final excel = Excel.decodeBytes(_legacyWorkbook(), maxRows: 3);
      final sheet = excel['Data'];
      expect(sheet.maxRows, 3);
      expect(sheet.getRowHeights, isEmpty);
      expect(sheet.isTruncated, isTrue);
      expect(excel.encode, throwsA(isA<ExcelEncodeException>()));

      final whole = Excel.decodeBytes(_legacyWorkbook(), maxRows: 10);
      expect(whole['Data'].isTruncated, isFalse);
      expect(whole.encode(), isNotNull);
    });

    test('clamps table rows to the limit', () {
      final sheet = Excel.decodeBytes(_tableWorkbook(), maxRows: 3)['Sheet1'];
      expect(sheet.tableRowsAsMaps('Sales'), [
        {'Amount': 2},
        {'Amount': 3},
      ]);
      expect(sheet.maxRows, 3);
    });
  });

  group('Truncated Workbook Save', () {
    final refused = throwsA(isA<ExcelEncodeException>());

    test('throws from encode, save, encodeToStream and encodeAsync', () async {
      // No sheet is read first: saving has to find out for itself.
      final excel = Excel.decodeBytes(_workbook(), maxRows: 3);
      var chunks = 0;
      expect(excel.encode, refused);
      expect(excel.save, refused);
      expect(() => excel.encodeToStream((_) => chunks++), refused);
      await expectLater(excel.encodeAsync(), refused);
      expect(chunks, 0);
    });

    test('still throws after rename or copy', () {
      final renamed = Excel.decodeBytes(_workbook(), maxRows: 3)
        ..rename('Big', 'Renamed');
      expect(renamed['Renamed'].isTruncated, isTrue);
      expect(renamed.encode, refused);

      final copied = Excel.decodeBytes(_workbook(), maxRows: 3)
        ..copy('Big', 'Copy')
        ..delete('Big');
      expect(copied['Copy'].isTruncated, isTrue);
      expect(copied.encode, refused);
    });

    test('saves after the truncated sheet is deleted', () {
      for (final readFirst in [true, false]) {
        final excel = Excel.decodeBytes(_workbook(), maxRows: 3);
        if (readFirst) expect(excel['Big'].isTruncated, isTrue);
        excel.delete('Big');

        final saved = Excel.decodeBytes(excel.encode()!);
        expect(saved.tables.keys, ['Sheet1'], reason: 'read first: $readFirst');
        expect(_valueAt(saved['Sheet1'], 'A1'), TextCellValue('small'));
      }
    });

    test('saves every row when each sheet fits the limit', () {
      final excel = Excel.decodeBytes(_workbook(), maxRows: 10);
      final saved = Excel.decodeBytes(excel.encode()!);
      expect(saved['Big'].maxRows, 10);
    });
  });

  group('Truncated Sheet Formulas', () {
    const unread = CellErrorValue.notAvailable;

    Sheet truncated() => Excel.decodeBytes(_workbook(), maxRows: 5)['Big'];

    test('returns #N/A for ranges past the limit, including COUNT and '
        'SUBTOTAL', () {
      final sheet = truncated();
      for (final formula in [
        'SUM(A1:A10)',
        'COUNT(A1:A10)',
        'COUNT(A8)',
        'SUBTOTAL(9,A1:A10)',
        'SUBTOTAL(103,A:A)',
        'SUM(A:A)',
        'ROWS(A:A)',
        'A8',
        'OFFSET(A1,7,0)',
        'SUM(OFFSET(A1,0,0,8,1))',
      ]) {
        expect(_evaluate(sheet, formula), unread, reason: formula);
      }
    });

    test('does not let IFERROR or ISNA hide an unread row', () {
      final sheet = truncated();
      expect(_evaluate(sheet, 'IFERROR(SUM(A:A),0)'), unread);
      expect(_evaluate(sheet, 'ISNA(A8)'), unread);
      // Through another formula cell, too.
      sheet.updateCell(_at('D1'), FormulaCellValue('SUM(A:A)'));
      expect(_evaluate(sheet, 'IFERROR(D1,0)'), unread);
    });

    test('evaluates ranges inside it', () {
      final sheet = truncated();
      expect(_evaluate(sheet, 'SUM(A1:A5)'), IntCellValue(15));
      expect(_evaluate(sheet, 'COUNT(A1:A5)'), IntCellValue(5));
      expect(_evaluate(sheet, 'SUBTOTAL(9,A2:A3)'), IntCellValue(5));
      expect(_evaluate(sheet, 'IFERROR(A5/0,7)'), IntCellValue(7));
    });

    test('moves the limit with inserted and removed rows', () {
      final sheet = truncated()..insertRow(0);
      expect(_evaluate(sheet, 'SUM(B1:B6)'), IntCellValue(0));
      expect(_evaluate(sheet, 'SUM(A2:A6)'), IntCellValue(15));
      expect(_evaluate(sheet, 'A7'), unread);

      sheet.removeRow(1);
      expect(_evaluate(sheet, 'SUM(A2:A5)'), IntCellValue(14));
      expect(_evaluate(sheet, 'A6'), unread);
    });

    test('returns #N/A for a table that runs past the limit', () {
      final sheet = Excel.decodeBytes(_tableWorkbook(), maxRows: 3)['Sheet1'];
      expect(_evaluate(sheet, 'SUM(Sales[Amount])'), unread);
    });
  });
}
