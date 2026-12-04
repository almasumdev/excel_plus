part of '../../excel_plus.dart';

Map<V, K> _createInverseMap<K, V>(Map<K, V> map) {
  final inverse = <V, K>{};
  for (var entry in map.entries) {
    assert(!inverse.containsKey(entry.value), 'map values are not unique');
    inverse[entry.value] = entry.key;
  }
  return inverse;
}

/// @nodoc
class NumFormatMaintainer {
  static const int _firstCustomFmtId = 164;
  int _nextFmtId = _firstCustomFmtId;
  Map<int, NumFormat> _map = {..._standardNumFormats};
  Map<NumFormat, int> _inverseMap = _createInverseMap(_standardNumFormats);

  /// Registers [format] under [numFmtId], throwing if the id is already in use
  /// or is below the first custom id (164).
  void add(int numFmtId, CustomNumFormat format) {
    if (_map.containsKey(numFmtId)) {
      throw ArgumentError.value(numFmtId, 'numFmtId', 'already exists');
    }
    if (numFmtId < _firstCustomFmtId) {
      throw ArgumentError.value(
        numFmtId,
        'numFmtId',
        'custom numFmtId must be $_firstCustomFmtId or greater',
      );
    }
    _map[numFmtId] = format;
    _inverseMap[format] = numFmtId;
    if (numFmtId >= _nextFmtId) {
      _nextFmtId = numFmtId + 1;
    }
  }

  /// Registers a `<numFmt>` declaration read from a file under [numFmtId].
  ///
  /// Unlike [add] this accepts ids below 164 and overwrites any entry already
  /// held for the id. An explicit `<numFmt>` in `styles.xml` is authoritative
  /// for that id: Excel writes such declarations below 164 for locale-specific
  /// and accounting formats, and dropping them renders the cell as General and
  /// loses the format code on save. Overwriting rather than throwing also keeps
  /// a file that repeats an id readable instead of failing the whole decode.
  void _addFromFile(int numFmtId, CustomNumFormat format) {
    _map[numFmtId] = format;
    // Keep the first id seen for a given code so write-side dedup stays stable.
    _inverseMap.putIfAbsent(format, () => numFmtId);
    if (numFmtId >= _nextFmtId) {
      _nextFmtId = numFmtId + 1;
    }
  }

  /// Returns the id already registered for [format], or assigns and returns the
  /// next available custom id.
  int findOrAdd(CustomNumFormat format) {
    var fmtId = _inverseMap[format];
    if (fmtId != null) {
      return fmtId;
    }
    fmtId = _nextFmtId;
    _nextFmtId++;
    _map[fmtId] = format;
    return fmtId;
  }

  /// Resets the maintainer to only the standard formats, discarding all
  /// registered custom formats.
  void clear() {
    _nextFmtId = _firstCustomFmtId;
    _map = {..._standardNumFormats};
    _inverseMap = _createInverseMap(_standardNumFormats);
  }

  /// Returns the format registered under [numFmtId], or `null` if none exists.
  NumFormat? getByNumFmtId(int numFmtId) {
    return _map[numFmtId];
  }
}

/// Base class for number formats that control how cell values are displayed.
///
/// {@category Number Formats}
sealed class NumFormat {
  /// The Excel format code string that controls how the value is displayed.
  final String formatCode;

  /// The default format for integer values (numeric `standard_1`).
  static const defaultNumeric = standard_1;

  /// The default format for floating-point values (`standard_2`, `0.00`).
  static const defaultFloat = standard_2;

  /// The default format for boolean values (`standard_0`, `General`).
  static const defaultBool = standard_0;

  /// The default format for date values (`standard_14`).
  static const defaultDate = standard_14;

  /// The default format for time values (`standard_20`).
  static const defaultTime = standard_20;

  /// The default format for date-time values (`standard_22`).
  static const defaultDateTime = standard_22;

  /// Standard format `0`: the `General` format (no specific formatting).
  static const standard_0 = StandardNumericNumFormat._(
    numFmtId: 0,
    formatCode: 'General',
  );

  /// Standard format `1`: integer with no decimals (`0`).
  static const standard_1 = StandardNumericNumFormat._(
    numFmtId: 1,
    formatCode: "0",
  );

  /// Standard format `2`: number with two decimals (`0.00`).
  static const standard_2 = StandardNumericNumFormat._(
    numFmtId: 2,
    formatCode: "0.00",
  );

  /// Standard format `3`: thousands-separated integer (`#,##0`).
  static const standard_3 = StandardNumericNumFormat._(
    numFmtId: 3,
    formatCode: "#,##0",
  );

  /// Standard format `4`: thousands-separated number with two decimals
  /// (`#,##0.00`).
  static const standard_4 = StandardNumericNumFormat._(
    numFmtId: 4,
    formatCode: "#,##0.00",
  );

  /// Standard format `5`: currency with parenthesized negatives
  /// (`$#,##0_);($#,##0)`).
  static const standard_5 = StandardNumericNumFormat._(
    numFmtId: 5,
    formatCode: r"$#,##0_);($#,##0)",
  );

  /// Standard format `6`: currency with red parenthesized negatives
  /// (`$#,##0_);[Red]($#,##0)`).
  static const standard_6 = StandardNumericNumFormat._(
    numFmtId: 6,
    formatCode: r"$#,##0_);[Red]($#,##0)",
  );

  /// Standard format `7`: two-decimal currency with parenthesized negatives
  /// (`$#,##0.00_);($#,##0.00)`).
  static const standard_7 = StandardNumericNumFormat._(
    numFmtId: 7,
    formatCode: r"$#,##0.00_);($#,##0.00)",
  );

  /// Standard format `8`: two-decimal currency with red parenthesized
  /// negatives (`$#,##0.00_);[Red]($#,##0.00)`).
  static const standard_8 = StandardNumericNumFormat._(
    numFmtId: 8,
    formatCode: r"$#,##0.00_);[Red]($#,##0.00)",
  );

  /// Standard format `9`: percentage with no decimals (`0%`).
  static const standard_9 = StandardNumericNumFormat._(
    numFmtId: 9,
    formatCode: "0%",
  );

  /// Standard format `10`: percentage with two decimals (`0.00%`).
  static const standard_10 = StandardNumericNumFormat._(
    numFmtId: 10,
    formatCode: "0.00%",
  );

  /// Standard format `11`: scientific notation (`0.00E+00`).
  static const standard_11 = StandardNumericNumFormat._(
    numFmtId: 11,
    formatCode: "0.00E+00",
  );

  /// Standard format `12`: single-digit fraction (`# ?/?`).
  static const standard_12 = StandardNumericNumFormat._(
    numFmtId: 12,
    formatCode: "# ?/?",
  );

  /// Standard format `13`: two-digit fraction (`# ??/??`).
  static const standard_13 = StandardNumericNumFormat._(
    numFmtId: 13,
    formatCode: "# ??/??",
  );

  /// Standard format `14`: short date (`mm-dd-yy`).
  static const standard_14 = StandardDateTimeNumFormat._(
    numFmtId: 14,
    formatCode: "mm-dd-yy",
  );

  /// Standard format `15`: day, abbreviated month and year (`d-mmm-yy`).
  static const standard_15 = StandardDateTimeNumFormat._(
    numFmtId: 15,
    formatCode: "d-mmm-yy",
  );

  /// Standard format `16`: day and abbreviated month (`d-mmm`).
  static const standard_16 = StandardDateTimeNumFormat._(
    numFmtId: 16,
    formatCode: "d-mmm",
  );

  /// Standard format `17`: abbreviated month and year (`mmm-yy`).
  static const standard_17 = StandardDateTimeNumFormat._(
    numFmtId: 17,
    formatCode: "mmm-yy",
  );

  /// Standard format `18`: 12-hour time with AM/PM (`h:mm AM/PM`).
  static const standard_18 = StandardTimeNumFormat._(
    numFmtId: 18,
    formatCode: "h:mm AM/PM",
  );

  /// Standard format `19`: 12-hour time with seconds and AM/PM
  /// (`h:mm:ss AM/PM`).
  static const standard_19 = StandardTimeNumFormat._(
    numFmtId: 19,
    formatCode: "h:mm:ss AM/PM",
  );

  /// Standard format `20`: 24-hour time (`h:mm`).
  static const standard_20 = StandardTimeNumFormat._(
    numFmtId: 20,
    formatCode: "h:mm",
  );

  /// Standard format `21`: 24-hour time with seconds (`h:mm:ss`).
  static const standard_21 = StandardTimeNumFormat._(
    numFmtId: 21,
    formatCode: "h:mm:ss",
  );

  /// Standard format `22`: date and time (`m/d/yy h:mm`).
  static const standard_22 = StandardDateTimeNumFormat._(
    numFmtId: 22,
    formatCode: "m/d/yy h:mm",
  );

  /// Standard format `37`: thousands-separated integer with parenthesized
  /// negatives (`#,##0 ;(#,##0)`).
  static const standard_37 = StandardNumericNumFormat._(
    numFmtId: 37,
    formatCode: "#,##0 ;(#,##0)",
  );

  /// Standard format `38`: thousands-separated integer with red parenthesized
  /// negatives (`#,##0 ;[Red](#,##0)`).
  static const standard_38 = StandardNumericNumFormat._(
    numFmtId: 38,
    formatCode: "#,##0 ;[Red](#,##0)",
  );

  /// Standard format `39`: two-decimal number with parenthesized negatives
  /// (`#,##0.00;(#,##0.00)`).
  static const standard_39 = StandardNumericNumFormat._(
    numFmtId: 39,
    formatCode: "#,##0.00;(#,##0.00)",
  );

  /// Standard format `40`: two-decimal number with red parenthesized negatives
  /// (`#,##0.00;[Red](#,##0.00)`).
  static const standard_40 = StandardNumericNumFormat._(
    numFmtId: 40,
    formatCode: "#,##0.00;[Red](#,##0.00)",
  );

  /// Standard format `41`: accounting, no currency symbol, no decimals.
  static const standard_41 = StandardNumericNumFormat._(
    numFmtId: 41,
    formatCode: r'_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)',
  );

  /// Standard format `42`: accounting with a currency symbol, no decimals.
  static const standard_42 = StandardNumericNumFormat._(
    numFmtId: 42,
    formatCode: r'_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)',
  );

  /// Standard format `43`: accounting, no currency symbol, two decimals.
  static const standard_43 = StandardNumericNumFormat._(
    numFmtId: 43,
    formatCode: r'_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)',
  );

  /// Standard format `44`: accounting with a currency symbol, two decimals.
  static const standard_44 = StandardNumericNumFormat._(
    numFmtId: 44,
    formatCode: r'_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)',
  );

  /// Standard format `45`: minutes and seconds (`mm:ss`).
  static const standard_45 = StandardTimeNumFormat._(
    numFmtId: 45,
    formatCode: "mm:ss",
  );

  /// Standard format `46`: elapsed hours, minutes and seconds (`[h]:mm:ss`).
  static const standard_46 = StandardTimeNumFormat._(
    numFmtId: 46,
    formatCode: "[h]:mm:ss",
  );

  /// Standard format `47`: minutes, seconds and tenths (`mmss.0`).
  static const standard_47 = StandardTimeNumFormat._(
    numFmtId: 47,
    formatCode: "mmss.0",
  );

  /// Standard format `48`: engineering notation with one decimal (`##0.0E+0`).
  static const standard_48 = StandardNumericNumFormat._(
    numFmtId: 48,
    formatCode: "##0.0E+0",
  );

  /// Standard format `49`: text (`@`).
  static const standard_49 = StandardNumericNumFormat._(
    numFmtId: 49,
    formatCode: "@",
  );

  const NumFormat({required this.formatCode});

  /// Renders [value] the way a spreadsheet application would display it under
  /// this format.
  ///
  /// This is the same renderer the `TEXT` formula function uses, so
  /// `NumFormat.standard_14.format(45000)` and `TEXT(45000, "m/d/yyyy")` agree.
  /// Use it to show a cell in your own table, grid or PDF without
  /// reimplementing Excel's format codes.
  ///
  /// [value] may be a [num], a [DateTime], a [bool], a [String] or null.
  /// Numbers and dates are formatted through [formatCode]; a date is converted
  /// to its serial number first. Text is returned unchanged, since a numeric
  /// format does not apply to it, and null renders as an empty string.
  ///
  /// ```dart
  /// NumFormat.standard_4.format(1234.5); // 1,234.50
  /// NumFormat.standard_9.format(0.25);   // 25%
  /// ```
  String format(Object? value) {
    if (value == null) return '';
    if (value is String) return _formatTextCode(value, formatCode) ?? value;
    if (_isGeneralCode(formatCode)) {
      if (value is DateTime) return value.toIso8601String();
      if (value is num) {
        // General shows a whole number without a trailing .0, which is what a
        // spreadsheet displays and what `TEXT(v, "General")` returns.
        return value == value.roundToDouble() && value.abs() < 1e15
            ? value.toInt().toString()
            : value.toString();
      }
      return value.toString();
    }

    final double? serial = switch (value) {
      DateTime d => _toDayFraction(
        DateTime.utc(
          d.year,
          d.month,
          d.day,
          d.hour,
          d.minute,
          d.second,
          d.millisecond,
          d.microsecond,
        ).difference(_excelEpoch),
      ),
      num n => n.toDouble(),
      bool b => b ? 1.0 : 0.0,
      _ => null,
    };
    if (serial == null) return value.toString();

    if (_isDateTimeCode(formatCode)) {
      return _formatDateTimeCode(serial, formatCode);
    }
    return _formatNumberCode(serial, formatCode);
  }

  /// Creates a custom number format from [formatCode], inferring whether it is a
  /// date/time or numeric format from the code.
  static CustomNumFormat custom({required String formatCode}) {
    if (_isGeneralCode(formatCode)) {
      return CustomNumericNumFormat(formatCode: 'General');
    }

    //const dateParts = ['m', 'mm', 'mmm', 'mmmm', 'mmmmm', 'd', 'dd', 'ddd', 'yy', 'yyyy'];
    //const timeParts = ['h', 'hh', 'm', 'mm', 's', 'ss', 'AM/PM'];

    /// mm appears in dateParts and timeParts, about this from the microsoft website:
    /// > If you use "m" immediately after the "h" or "hh" code or immediately before
    /// > the "ss" code, Excel displays minutes instead of the month.

    /// a very rudamentary check if we're talking date/time/numeric
    /// https://support.microsoft.com/en-us/office/format-numbers-as-dates-or-times-418bd3fe-0577-47c8-8caa-b4d30c528309
    /// or: https://www.ablebits.com/office-addins-blog/custom-excel-number-format/
    /// about dates: https://www.ablebits.com/office-addins-blog/change-date-format-excel/#custom-date-format
    /// about times: https://www.ablebits.com/office-addins-blog/excel-time-format/#custom
    /// [Green]#,##0.00\ \X\X"POSITIV";[Red]\-#\ "Negativ"\.##0.00

    if (_formatCodeLooksLikeDateTime(formatCode)) {
      return CustomDateTimeNumFormat(formatCode: formatCode);
    } else {
      return CustomNumericNumFormat(formatCode: formatCode);
    }
  }

  /// Parses the raw stored string [v] into the [CellValue] this format
  /// represents.
  CellValue read(String v);

  @override
  int get hashCode => Object.hash(runtimeType, formatCode);

  @override
  operator ==(Object other) =>
      other.runtimeType == runtimeType &&
      (other as NumFormat).formatCode == formatCode;

  /// Whether [value] can be displayed with this format.
  bool accepts(CellValue? value);

  /// Returns the default format appropriate for [value]'s runtime type.
  static NumFormat defaultFor(CellValue? value) => switch (value) {
    null ||
    FormulaCellValue() ||
    TextCellValue() ||
    CellErrorValue() => NumFormat.standard_0,
    IntCellValue() => NumFormat.defaultNumeric,
    DoubleCellValue() => NumFormat.defaultFloat,
    DateCellValue() => NumFormat.defaultDate,
    BoolCellValue() => NumFormat.defaultBool,
    TimeCellValue() => NumFormat.defaultTime,
    DateTimeCellValue() => NumFormat.defaultDateTime,
  };
}

// Ids 23 to 36 are deliberately absent. ECMA-376 leaves them reserved and
// their meaning is locale dependent, so there is no single format code that is
// correct to write back. A file using one still reads: the id is preserved and
// the cell falls back rather than being rewritten as something else.
const Map<int, NumFormat> _standardNumFormats = {
  0: NumFormat.standard_0,
  1: NumFormat.standard_1,
  2: NumFormat.standard_2,
  3: NumFormat.standard_3,
  4: NumFormat.standard_4,
  5: NumFormat.standard_5,
  6: NumFormat.standard_6,
  7: NumFormat.standard_7,
  8: NumFormat.standard_8,
  9: NumFormat.standard_9,
  10: NumFormat.standard_10,
  11: NumFormat.standard_11,
  12: NumFormat.standard_12,
  13: NumFormat.standard_13,
  14: NumFormat.standard_14,
  15: NumFormat.standard_15,
  16: NumFormat.standard_16,
  17: NumFormat.standard_17,
  18: NumFormat.standard_18,
  19: NumFormat.standard_19,
  20: NumFormat.standard_20,
  21: NumFormat.standard_21,
  22: NumFormat.standard_22,
  37: NumFormat.standard_37,
  38: NumFormat.standard_38,
  39: NumFormat.standard_39,
  40: NumFormat.standard_40,
  41: NumFormat.standard_41,
  42: NumFormat.standard_42,
  43: NumFormat.standard_43,
  44: NumFormat.standard_44,
  45: NumFormat.standard_45,
  46: NumFormat.standard_46,
  47: NumFormat.standard_47,
  48: NumFormat.standard_48,
  49: NumFormat.standard_49,
};

/// Whether [code] is the General format. Spreadsheet applications match the
/// keyword case-insensitively, and LibreOffice writes it as `GENERAL`.
bool _isGeneralCode(String code) => code.toLowerCase() == 'general';

/// Elapsed-time bracket tokens: `[h]`, `[hh]`, `[mm]`, `[ss]`, ...
final _elapsedTimeToken = RegExp(r'^(h+|m+|s+)$');

bool _formatCodeLooksLikeDateTime(String formatCode) {
  // for comparison, remove any character that is quoted or escaped
  var inEscape = false;
  var inQuotes = false;
  for (var i = 0; i < formatCode.length; ++i) {
    final c = formatCode[i];
    if (inEscape) {
      inEscape = false;
      continue;
    } else if (c == '\\') {
      inEscape = true;
      continue;
    }
    if (inQuotes) {
      if (c == '"') {
        inQuotes = false;
      }
      continue;
    } else if (c == '"') {
      inQuotes = true;
      continue;
    }
    if (c == '[') {
      // A bracket section is a color ([Red]), condition ([>100]) or locale
      // ([$-409]) prefix, none of which make the format temporal, the letters
      // inside must not be mistaken for date tokens. The exception is the
      // elapsed-time tokens ([h], [mm], [ss]), which are time formats.
      final end = formatCode.indexOf(']', i + 1);
      if (end < 0) return false;
      if (_elapsedTimeToken.hasMatch(
        formatCode.substring(i + 1, end).toLowerCase(),
      )) {
        return true;
      }
      i = end;
      continue;
    }

    // Date/time tokens are case-insensitive in Excel ('M/D/YYYY' == 'm/d/yyyy').
    switch (c.toLowerCase()) {
      case 'y':
      case 'm':
      case 'd':
      case 'h':
      case 's':
        return true;
      case ';':
        // separator only exists for decimal formats
        return false;
      default:
        break;
    }
  }
  return false;
}

/// Interface for standard (built-in) number formats.
///
/// {@category Number Formats}
sealed class StandardNumFormat implements NumFormat {
  /// The built-in Excel format id (`numFmtId`) of this standard format.
  int get numFmtId;
}

/// Interface for custom (user-defined) number formats.
///
/// {@category Number Formats}
sealed class CustomNumFormat implements NumFormat {
  @override
  String get formatCode;
}

/// Base class for numeric number formats.
///
/// {@category Number Formats}
sealed class NumericNumFormat extends NumFormat {
  const NumericNumFormat({required super.formatCode});

  @override
  CellValue read(String v) {
    // check if scientific notation e.g. 1E-3
    final eIdx = v.indexOf('E');
    final decimalSeparatorIdx = v.indexOf('.');

    if (decimalSeparatorIdx == -1 && eIdx == -1) {
      return IntCellValue(int.parse(v));
    }

    // also read .0 (or even .00) as an int
    bool noActualDecimalPlaces = true;
    for (var idx = decimalSeparatorIdx + 1; idx < v.length; ++idx) {
      if (v[idx] != '0') {
        noActualDecimalPlaces = false;
        break;
      }
    }
    if (noActualDecimalPlaces) {
      return IntCellValue(int.parse(v.substring(0, decimalSeparatorIdx)));
    }

    return DoubleCellValue(double.parse(v));
  }

  /// Returns the raw string used to store [value] in the worksheet.
  String writeDouble(DoubleCellValue value) {
    return value.value.toString();
  }

  /// Returns the raw string used to store [value] in the worksheet.
  String writeInt(IntCellValue value) {
    return value.value.toString();
  }
}

/// A standard numeric number format with a fixed format ID.
///
/// {@category Number Formats}
class StandardNumericNumFormat extends NumericNumFormat
    implements StandardNumFormat {
  @override
  final int numFmtId;

  const StandardNumericNumFormat._({
    required this.numFmtId,
    required super.formatCode,
  });

  @override
  bool accepts(CellValue? value) => switch (value) {
    null => true,
    FormulaCellValue() => true,
    IntCellValue() => true,
    TextCellValue() => numFmtId == 0,
    BoolCellValue() => true,
    DoubleCellValue() => true,
    CellErrorValue() => true,
    DateCellValue() => false,
    TimeCellValue() => false,
    DateTimeCellValue() => false,
  };

  @override
  String toString() {
    return 'StandardNumericNumFormat($numFmtId, "$formatCode")';
  }
}

/// A custom numeric number format with a user-defined format code.
///
/// {@category Number Formats}
class CustomNumericNumFormat extends NumericNumFormat
    implements CustomNumFormat {
  /// Creates a custom numeric format with the given [formatCode].
  const CustomNumericNumFormat({required super.formatCode});

  @override
  bool accepts(CellValue? value) => switch (value) {
    null => true,
    FormulaCellValue() => true,
    IntCellValue() => true,
    // A fourth section is the text section, so a code that has one does apply
    // to a text cell; one without it has nothing to say about text.
    TextCellValue() => _formatTextCode('', formatCode) != null,
    BoolCellValue() => true,
    DoubleCellValue() => true,
    CellErrorValue() => true,
    DateCellValue() => false,
    TimeCellValue() => false,
    DateTimeCellValue() => false,
  };

  @override
  String toString() {
    return 'CustomNumericNumFormat("$formatCode")';
  }
}
