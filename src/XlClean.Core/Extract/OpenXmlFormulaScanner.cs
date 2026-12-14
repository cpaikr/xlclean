namespace XlClean.Core.Extract;

using System.Text;

/// <summary>
/// Reports what a formula reads, from the text SpreadsheetML stores in .xlsx and .xlsm parts.
/// </summary>
/// <remarks>
/// <para>
/// This is a small tokenizer, not a parser. It skips string literals and error literals, then
/// reports sheet prefixes before <c>!</c> (plain, quoted with <c>''</c> escapes, 3-D spans, and
/// <c>[n]</c> or <c>[Book.xlsx]</c> external prefixes), identifiers that are not cell, column, or
/// row references (candidates for defined names and tables), table names of structured
/// references, calls to <c>INDIRECT</c> and the functions whose result depends on the set of
/// sheets, and calls to functions Excel does not define (<see cref="ExcelFunctionNames"/>). It
/// has no workbook knowledge; <see cref="ExtractTaintModel"/> judges what it reports.
/// </para>
/// <para>
/// <c>[0]</c> is this workbook: Excel writes a chart series that uses a workbook-level name as
/// <c>[0]!Name</c>, and a sheet-level one as <c>Sheet!Name</c> (Excel 16, 2026-12-14).
/// </para>
/// <para>
/// Anything it cannot classify makes the whole formula unreadable, which freezes a cell formula
/// and fails the file for any other location. Called identifiers are reported as name candidates
/// too, because a LAMBDA defined name is called like a function.
/// </para>
/// <para>
/// Every cell, area, column, and row reference of this workbook is reported as a rectangle with
/// its sheet prefix or none and a relative flag per coordinate, so a kept range can be judged
/// (plans/extract-range.md). Two literal corners joined by <c>:</c> are one area. Any other use of
/// the range operator is reported as a computed range, and a call to <c>OFFSET</c>, <c>SUMIF</c>,
/// or another function of <see cref="ExcelFunctionNames.ReachingPastArguments"/> as reaching past
/// its arguments, since none of them writes the extent it reads.
/// </para>
/// <para>
/// The spill operator is reported in both forms: <c>_xlfn.ANCHORARRAY(A1)</c>, as Excel stores it
/// in every part, and <c>A1#</c>. A defined name's definition may also start a reference with a
/// bare <c>!</c> (<c>!$A$1</c>), which means the sheet the name is used on and carries no sheet
/// qualifier; it is accepted there only.
/// </para>
/// </remarks>
internal static class OpenXmlFormulaScanner
{

    // Longest first, so a prefix never wins over the literal it starts.
    private static readonly string[] ErrorLiterals =
    [
        "#GETTING_DATA",
        "#EXTERNAL!",
        "#BLOCKED!",
        "#CONNECT!",
        "#UNKNOWN!",
        "#PYTHON!",
        "#DIV/0!",
        "#SPILL!",
        "#VALUE!",
        "#FIELD!",
        "#CALC!",
        "#NAME?",
        "#NULL!",
        "#BUSY!",
        "#NUM!",
        "#REF!",
        "#N/A",
    ];

    // INDIRECT and the functions whose result depends on the set of sheets. SHEET and SHEETS are
    // future functions, stored with the _xlfn. prefix. GET.DOCUMENT, NAMES, and GET.DEF are XLM
    // functions that list or describe sheets and names; the .xlsb token walker does not flag
    // them yet.
    private static readonly HashSet<string> SheetDependentFunctions = new(StringComparer.OrdinalIgnoreCase)
    {
        "INDIRECT",
        "SHEET",
        "SHEETS",
        "GET.WORKBOOK",
        "GET.CELL",
        "EVALUATE",
        "TEXTREF",
        "GET.DOCUMENT",
        "NAMES",
        "GET.DEF",
    };

    /// <param name="formula">The formula text as stored.</param>
    /// <param name="definedName">Whether the text is a defined name's definition.</param>
    public static FormulaReferences Scan(string formula, bool definedName = false)
    {
        ArgumentNullException.ThrowIfNull(formula);
        return new Scanner(formula, definedName).Run();
    }

    internal static bool IsCellReference(string word) => TryParseCell(word, out _);

    // [$]letters[$]digits
    private static bool TryParseCell(string word, out ReferenceCorner corner)
    {
        corner = default;
        int index = SkipDollar(word, 0, out bool columnRelative);
        int letters = ReadColumn(word, ref index, out int column);
        if (letters == 0)
        {
            return false;
        }

        index = SkipDollar(word, index, out bool rowRelative);
        if (!ReadRow(word, ref index, out int row) || index != word.Length || column > CellArea.MaximumColumn || row > CellArea.MaximumRow)
        {
            return false;
        }

        corner = new ReferenceCorner(row, column, rowRelative, columnRelative);
        return true;
    }

    // [$]letters, as one end of a whole-column reference; the rows are fixed at the sheet's extent.
    private static bool TryParseColumn(string word, bool last, out ReferenceCorner corner)
    {
        corner = default;
        int index = SkipDollar(word, 0, out bool relative);
        if (ReadColumn(word, ref index, out int column) == 0 || index != word.Length || column > CellArea.MaximumColumn)
        {
            return false;
        }

        corner = new ReferenceCorner(last ? CellArea.MaximumRow : 1, column, RowRelative: false, ColumnRelative: relative);
        return true;
    }

    // [$]digits, as one end of a whole-row reference; the columns are fixed at the sheet's extent.
    private static bool TryParseRow(string word, bool last, out ReferenceCorner corner)
    {
        corner = default;
        int index = SkipDollar(word, 0, out bool relative);
        if (!ReadRow(word, ref index, out int row) || index != word.Length || row > CellArea.MaximumRow)
        {
            return false;
        }

        corner = new ReferenceCorner(row, last ? CellArea.MaximumColumn : 1, RowRelative: relative, ColumnRelative: false);
        return true;
    }

    private static bool IsRow(string word) => TryParseRow(word, last: false, out _);

    private static int SkipDollar(string word, int index, out bool relative)
    {
        relative = !(index < word.Length && word[index] == '$');
        return relative ? index : index + 1;
    }

    private static int ReadColumn(string word, ref int index, out int column)
    {
        column = 0;
        int letters = 0;
        while (index < word.Length && char.IsAsciiLetter(word[index]) && letters < 4)
        {
            column = (column * 26) + (char.ToUpperInvariant(word[index]) - 'A' + 1);
            letters++;
            index++;
        }

        return letters <= 3 ? letters : 0;
    }

    private static bool ReadRow(string word, ref int index, out int row)
    {
        row = 0;
        int start = index;
        while (index < word.Length && char.IsAsciiDigit(word[index]) && index - start < 8)
        {
            row = (row * 10) + (word[index] - '0');
            index++;
        }

        return index > start && word[start] != '0';
    }

    private static bool IsWordCharacter(char character) =>
        char.IsLetterOrDigit(character) || character is '_' or '.' or '\\' or '?' or '$';

    private static bool IsName(string word)
    {
        if (word.Length == 0 || !(char.IsLetter(word[0]) || word[0] is '_' or '\\'))
        {
            return false;
        }

        foreach (char character in word)
        {
            if (!(char.IsLetterOrDigit(character) || character is '_' or '.' or '\\' or '?'))
            {
                return false;
            }
        }

        return true;
    }

    private delegate bool TryParseCorner(string word, out ReferenceCorner corner);

    private sealed class Scanner(string text, bool definedName)
    {
        private readonly FormulaReferences.Builder result = new();
        private int position;
        private bool afterReference;

        private char? Peek => position < text.Length ? text[position] : null;

        public FormulaReferences Run()
        {
            while (position < text.Length)
            {
                if (!Step())
                {
                    return FormulaReferences.Unreadable;
                }
            }

            return result.Build();
        }

        private bool Step()
        {
            char character = text[position];
            bool wasReference = afterReference;
            afterReference = false;

            switch (character)
            {
                case ' ' or '\t' or '\r' or '\n':
                    position++;
                    return true;
                case '"':
                    return SkipString();
                case '#' when wasReference:
                    // The spill operator: A1# or Name#.
                    result.MarkSpill();
                    position++;
                    return true;
                case '#':
                    return SkipError();
                case '\'':
                    return QuotedPrefix();
                case '[':
                    return Bracket();
                case '!' when definedName:
                    return CurrentSheetReference();
                case ':':
                    // Not part of a literal area, a 3-D prefix, or a column or row range, all of
                    // which are read with their first word: an operand is computed.
                    result.MarkComputedRange();
                    position++;
                    return true;
                case '{' or '}' or ',' or ';' or '(' or ')' or '+' or '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or '%' or '@':
                    position++;
                    return true;
                default:
                    return IsWordCharacter(character) && Word();
            }
        }

        private bool SkipString()
        {
            position++;
            while (position < text.Length)
            {
                if (text[position] == '"')
                {
                    if (position + 1 < text.Length && text[position + 1] == '"')
                    {
                        position += 2;
                        continue;
                    }

                    position++;
                    return true;
                }

                position++;
            }

            return false;
        }

        private bool SkipError()
        {
            foreach (string literal in ErrorLiterals)
            {
                if (text.AsSpan(position).StartsWith(literal, StringComparison.OrdinalIgnoreCase))
                {
                    position += literal.Length;
                    return true;
                }
            }

            return false;
        }

        private string ReadWord()
        {
            int start = position;
            while (position < text.Length && IsWordCharacter(text[position]))
            {
                position++;
            }

            return text[start..position];
        }

        private bool Word()
        {
            string word = ReadWord();
            if (Peek == '!')
            {
                position++;
                return AfterPrefix(new SheetSpan(word, null), external: false);
            }

            if (Peek == ':' && TryReadSpanEnd(out string? last))
            {
                return AfterPrefix(new SheetSpan(word, last), external: false);
            }

            if (Peek == '[')
            {
                if (!IsName(word))
                {
                    return false;
                }

                result.AddTable(word);
                return SkipBrackets() && MarkReference();
            }

            if (Peek == '(')
            {
                if (!IsName(word))
                {
                    return false;
                }

                string function = word.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ? word["_xlfn.".Length..] : word;
                if (SheetDependentFunctions.Contains(function))
                {
                    result.MarkIndirect();
                }

                if (function.Equals("ANCHORARRAY", StringComparison.OrdinalIgnoreCase))
                {
                    result.MarkSpill();
                }

                if (ExcelFunctionNames.ReachesPastArguments(function))
                {
                    result.MarkReachesPastArguments();
                }

                MarkIfUserDefined(word);

                result.AddName(new NameReference(null, word));
                return true;
            }

            return Classify(word, null, external: false);
        }

        // A call, qualified or not, to a function Excel does not define.
        private void MarkIfUserDefined(string function)
        {
            if (ExcelFunctionNames.IsUserDefined(function))
            {
                result.MarkUserFunction();
            }
        }

        // At '!' in a defined name: "!$A$1" or "!A:A" reads the sheet the name is used on. Only a
        // cell, column, or row reference may follow; the rest of a range is read as usual.
        private bool CurrentSheetReference()
        {
            position++;
            if (Peek is not { } next || !IsWordCharacter(next))
            {
                return false;
            }

            string word = ReadWord();
            return Reference(word, sheet: null, external: false) && MarkReference();
        }

        // At ':' after a word: "First:Last!" is a 3-D prefix; anything else is a range operator
        // and nothing is consumed.
        private bool TryReadSpanEnd(out string? last)
        {
            int end = position + 1;
            while (end < text.Length && IsWordCharacter(text[end]))
            {
                end++;
            }

            if (end > position + 1 && end < text.Length && text[end] == '!')
            {
                last = text[(position + 1)..end];
                position = end + 1;
                return true;
            }

            last = null;
            return false;
        }

        // At ':' after a reference's first corner: consumes the second when it parses.
        private bool TryConsumeRangeEnd(TryParseCorner parse, out ReferenceCorner corner)
        {
            corner = default;
            if (Peek != ':')
            {
                return false;
            }

            int end = position + 1;
            while (end < text.Length && IsWordCharacter(text[end]))
            {
                end++;
            }

            if (end > position + 1 && parse(text[(position + 1)..end], out corner))
            {
                position = end;
                return true;
            }

            return false;
        }

        // A cell or area (A1, A1:B2), a column range (A:C), or a row range (1:3) starting with
        // word, reported unless it is in another workbook. A column or row needs its second end.
        private bool Reference(string word, SheetSpan? sheet, bool external)
        {
            ReferenceCorner first;
            ReferenceCorner last;
            if (TryParseCell(word, out first))
            {
                if (!TryConsumeRangeEnd(TryParseCell, out last))
                {
                    last = first;
                }
            }
            else if (!(TryParseColumn(word, last: false, out first) &&
                    TryConsumeRangeEnd((string end, out ReferenceCorner corner) => TryParseColumn(end, last: true, out corner), out last)) &&
                !(TryParseRow(word, last: false, out first) &&
                    TryConsumeRangeEnd((string end, out ReferenceCorner corner) => TryParseRow(end, last: true, out corner), out last)))
            {
                return false;
            }

            if (!external)
            {
                result.AddArea(new AreaReference(sheet, first, last));
            }

            return true;
        }

        // A word that is not a prefix, a call, or a table: a reference, a literal, or a name.
        private bool Classify(string word, SheetSpan? qualifier, bool external)
        {
            if (char.IsAsciiDigit(word[0]) || word[0] == '.')
            {
                if (IsRow(word) && Reference(word, qualifier, external))
                {
                    return MarkReference();
                }

                return qualifier is null && !external && ReadNumber(word);
            }

            if (Reference(word, qualifier, external))
            {
                return MarkReference();
            }

            if (qualifier is null && !external &&
                (word.Equals("TRUE", StringComparison.OrdinalIgnoreCase) ||
                 word.Equals("FALSE", StringComparison.OrdinalIgnoreCase)))
            {
                return true;
            }

            if (!IsName(word))
            {
                return false;
            }

            if (!external)
            {
                // A name qualified by a 3-D span means nothing Excel accepts.
                if (qualifier is { Last: not null })
                {
                    return false;
                }

                result.AddName(new NameReference(qualifier?.First, word));
            }

            return MarkReference();
        }

        // digits[.digits][E[+|-]digits]; the sign ends the word, so it is read from the text.
        private bool ReadNumber(string word)
        {
            int index = 0;
            int digits = 0;
            while (index < word.Length && char.IsAsciiDigit(word[index]))
            {
                index++;
                digits++;
            }

            if (index < word.Length && word[index] == '.')
            {
                index++;
                while (index < word.Length && char.IsAsciiDigit(word[index]))
                {
                    index++;
                    digits++;
                }
            }

            if (digits == 0)
            {
                return false;
            }

            if (index == word.Length)
            {
                return true;
            }

            if (word[index] is not ('E' or 'e'))
            {
                return false;
            }

            index++;
            if (index < word.Length)
            {
                return word[index..].All(char.IsAsciiDigit);
            }

            if (Peek is not ('+' or '-'))
            {
                return false;
            }

            int start = ++position;
            while (position < text.Length && char.IsAsciiDigit(text[position]))
            {
                position++;
            }

            return position > start;
        }

        private bool MarkReference()
        {
            afterReference = true;
            return true;
        }

        // After "prefix!": a cell, column, row, or range start, a name, a table, or #REF!.
        private bool AfterPrefix(SheetSpan sheet, bool external)
        {
            if (!external)
            {
                result.AddSheet(sheet);
            }

            if (Peek is not { } next)
            {
                return false;
            }

            if (next == '#')
            {
                return SkipError();
            }

            if (!IsWordCharacter(next))
            {
                return false;
            }

            string word = ReadWord();
            if (Peek == '[')
            {
                if (!IsName(word))
                {
                    return false;
                }

                if (!external)
                {
                    result.AddTable(word);
                }

                return SkipBrackets() && MarkReference();
            }

            if (Peek == '(')
            {
                if (!IsName(word))
                {
                    return false;
                }

                if (!external)
                {
                    if (sheet.Last is not null)
                    {
                        return false;
                    }

                    result.AddName(new NameReference(sheet.First, word));
                    MarkIfUserDefined(word);
                }

                return true;
            }

            return Classify(word, sheet, external);
        }

        private bool QuotedPrefix()
        {
            if (!ReadQuotedPrefix(out string prefix))
            {
                return false;
            }

            if (prefix.StartsWith("[0]", StringComparison.Ordinal) && prefix.Length > 3)
            {
                prefix = prefix[3..];
            }

            // Sheet names cannot contain brackets, so a bracket means another workbook,
            // by index ("[1]Sheet") or by path ("C:\dir\[Book.xlsx]Sheet").
            if (prefix.Contains('[', StringComparison.Ordinal) || prefix.Contains(']', StringComparison.Ordinal))
            {
                result.MarkExternal();
                return AfterPrefix(new SheetSpan(prefix, null), external: true);
            }

            return AfterLocalPrefix(prefix);
        }

        // A quoted prefix of this workbook: one sheet, or "First:Last" (sheet names cannot
        // contain ':', so one ':' is a 3-D span).
        private bool AfterLocalPrefix(string prefix)
        {
            int colon = prefix.IndexOf(':', StringComparison.Ordinal);
            if (colon < 0)
            {
                return AfterPrefix(new SheetSpan(prefix, null), external: false);
            }

            if (colon == 0 || colon == prefix.Length - 1 || prefix.IndexOf(':', colon + 1) >= 0)
            {
                return false;
            }

            return AfterPrefix(new SheetSpan(prefix[..colon], prefix[(colon + 1)..]), external: false);
        }

        // At a quote: reads 'text' with '' escapes and the '!' after it.
        private bool ReadQuotedPrefix(out string prefix)
        {
            prefix = string.Empty;
            position++;
            StringBuilder content = new();
            while (true)
            {
                if (position >= text.Length)
                {
                    return false;
                }

                char character = text[position];
                if (character == '\'')
                {
                    if (position + 1 < text.Length && text[position + 1] == '\'')
                    {
                        content.Append('\'');
                        position += 2;
                        continue;
                    }

                    position++;
                    break;
                }

                content.Append(character);
                position++;
            }

            if (Peek != '!' || content.Length == 0)
            {
                return false;
            }

            position++;
            prefix = content.ToString();
            return true;
        }

        // At '[': a workbook prefix ("[1]Sheet!", "[0]!Name", "[Book.xlsx]Sheet!") when a sheet
        // name, a quote, or '!' follows the closing bracket; otherwise a structured reference
        // without a table name, which reads the table the formula is in.
        private bool Bracket()
        {
            int end = position + 1;
            while (end < text.Length && char.IsAsciiDigit(text[end]))
            {
                end++;
            }

            if (end > position + 1 && end < text.Length && text[end] == ']' && StartsBookPrefix(end + 1))
            {
                bool self = text[(position + 1)..end].All(digit => digit == '0');
                position = end + 1;
                return BookPrefix(external: !self);
            }

            if (!SkipBrackets())
            {
                return false;
            }

            return StartsBookPrefix(position) ? BookPrefix(external: true) : MarkReference();
        }

        private bool StartsBookPrefix(int index) =>
            index < text.Length && (IsWordCharacter(text[index]) || text[index] is '\'' or '!');

        // After "[book]": "!" and a workbook-level name, or a sheet (plain, quoted, or a 3-D span)
        // and "!". A reference to another workbook is reported as external and nothing more.
        private bool BookPrefix(bool external)
        {
            if (external)
            {
                result.MarkExternal();
            }

            if (Peek == '!')
            {
                position++;
                if (external)
                {
                    return AfterPrefix(new SheetSpan(string.Empty, null), external: true);
                }

                if (Peek is not { } next || !IsWordCharacter(next))
                {
                    return false;
                }

                string name = ReadWord();
                if (!IsName(name) || Peek == '[')
                {
                    return false;
                }

                result.AddName(new NameReference(null, name, WorkbookLevel: true));
                if (Peek == '(')
                {
                    MarkIfUserDefined(name);
                    return true;
                }

                return MarkReference();
            }

            if (Peek == '\'')
            {
                // A quoted sheet after the book: [1]'Sheet 1'!A1.
                if (!ReadQuotedPrefix(out string quoted) || quoted.Contains('[', StringComparison.Ordinal) || quoted.Contains(']', StringComparison.Ordinal))
                {
                    return false;
                }

                return external ? AfterPrefix(new SheetSpan(quoted, null), external: true) : AfterLocalPrefix(quoted);
            }

            string sheet = ReadWord();
            if (Peek == '!')
            {
                position++;
                return AfterPrefix(new SheetSpan(sheet, null), external);
            }

            return Peek == ':' && TryReadSpanEnd(out string? last) &&
                AfterPrefix(new SheetSpan(sheet, last), external);
        }

        // Structured-reference brackets nest; an apostrophe escapes the next character.
        private bool SkipBrackets()
        {
            int depth = 0;
            while (position < text.Length)
            {
                char character = text[position];
                if (character == '\'')
                {
                    position += 2;
                    continue;
                }

                if (character == '[')
                {
                    depth++;
                }
                else if (character == ']')
                {
                    depth--;
                    if (depth == 0)
                    {
                        position++;
                        return true;
                    }
                }

                position++;
            }

            return false;
        }
    }
}
