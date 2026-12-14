namespace XlClean.Core.Extract;

/// <summary>
/// Tells the worksheet functions Excel defines itself from the ones a formula calls by name: a
/// VBA user-defined function, or an add-in function, which looks the same in a file.
/// </summary>
/// <remarks>
/// <para>
/// Excel stores a function it defines by number in .xlsb, and by its plain name in SpreadsheetML.
/// A function newer than Excel 2007 carries a future-function prefix in both formats:
/// <c>_xlfn.</c>, with <c>_xlws.</c> after it for functions only a worksheet may call
/// (<c>_xlfn._xlws.SORT</c>). <c>_xludf.</c> marks a user-defined function whose name a later
/// Excel took for its own, so it counts as user-defined; <c>_xlpm.</c> names a LET or LAMBDA
/// parameter, which is not a function Excel defines either.
/// </para>
/// <para>
/// <see cref="BuiltIn"/> is the Ftab table of [MS-XLSB] 2.5.98.10 (page updated 2026-11-18),
/// every row except 0x00FF, which is the user-defined or future function, plus <c>CONVERT</c>:
/// Excel 16 stores it as function 0x01D4, which the table omits (observed 2026-12-14). The
/// future functions of that page all carry the <c>_xlfn.</c> prefix and are matched by it. A
/// built-in name missing here only freezes more formulas, and only in workbooks whose VBA project
/// is removed.
/// </para>
/// </remarks>
internal static class ExcelFunctionNames
{
    /// <summary>The function names of [MS-XLSB] 2.5.98.10 Ftab, compared ordinal ignoring case.</summary>
    public static readonly IReadOnlySet<string> BuiltIn = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        "ABS", "ABSREF", "ACCRINT", "ACCRINTM", "ACOS", "ACOSH", "ACTIVE.CELL", "ADD.BAR",
        "ADD.COMMAND", "ADD.MENU", "ADD.TOOLBAR", "ADDRESS", "AMORDEGRC", "AMORLINC", "AND",
        "APP.TITLE", "AREAS", "ARGUMENT", "ASC", "ASIN", "ASINH", "ATAN", "ATAN2", "ATANH",
        "AVEDEV", "AVERAGE", "AVERAGEA", "AVERAGEIF", "AVERAGEIFS", "BAHTTEXT", "BESSELI",
        "BESSELJ", "BESSELK", "BESSELY", "BETADIST", "BETAINV", "BIN2DEC", "BIN2HEX", "BIN2OCT",
        "BINOMDIST", "BREAK", "CALL", "CALLER", "CANCEL.KEY", "CEILING", "CELL", "CHAR",
        "CHECK.COMMAND", "CHIDIST", "CHIINV", "CHITEST", "CHOOSE", "CLEAN", "CODE", "COLUMN",
        "COLUMNS", "COMBIN", "COMPLEX", "CONCATENATE", "CONFIDENCE", "CORREL", "COS", "COSH",
        "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "COUPDAYBS", "COUPDAYS",
        "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD", "COVAR", "CREATE.OBJECT", "CRITBINOM",
        "CUBEKPIMEMBER", "CUBEMEMBER", "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER", "CUBESET",
        "CUBESETCOUNT", "CUBEVALUE", "CUMIPMT", "CUMPRINC", "CUSTOM.REPEAT", "CUSTOM.UNDO", "DATE",
        "DATEDIF", "DATESTRING", "DATEVALUE", "DAVERAGE", "DAY", "DAYS360", "DB", "DBCS", "DCOUNT",
        "DCOUNTA", "DDB", "DEC2BIN", "DEC2HEX", "DEC2OCT", "DEGREES", "DELETE.BAR",
        "DELETE.COMMAND", "DELETE.MENU", "DELETE.TOOLBAR", "DELTA", "DEREF", "DEVSQ", "DGET",
        "DIALOG.BOX", "DIRECTORY", "DISC", "DMAX", "DMIN", "DOCUMENTS", "DOLLAR", "DOLLARDE",
        "DOLLARFR", "DPRODUCT", "DSTDEV", "DSTDEVP", "DSUM", "DURATION", "DVAR", "DVARP", "ECHO",
        "EDATE", "EFFECT", "ELSE", "ELSE.IF", "ENABLE.COMMAND", "ENABLE.TOOL", "END.IF", "EOMONTH",
        "ERF", "ERFC", "ERROR", "ERROR.TYPE", "EVALUATE", "EVEN", "EXACT", "EXEC", "EXECUTE", "EXP",
        "EXPONDIST", "FACT", "FACTDOUBLE", "FALSE", "FCLOSE", "FDIST", "FILES", "FIND", "FINDB",
        "FINV", "FISHER", "FISHERINV", "FIXED", "FLOOR", "FOPEN", "FOR", "FOR.CELL", "FORECAST",
        "FORMULA.CONVERT", "FPOS", "FREAD", "FREADLN", "FREQUENCY", "FSIZE", "FTEST", "FV",
        "FVSCHEDULE", "FWRITE", "FWRITELN", "GAMMADIST", "GAMMAINV", "GAMMALN", "GCD", "GEOMEAN",
        "GESTEP", "GET.BAR", "GET.CELL", "GET.CHART.ITEM", "GET.DEF", "GET.DOCUMENT", "GET.FORMULA",
        "GET.LINK.INFO", "GET.MOVIE", "GET.NAME", "GET.NOTE", "GET.OBJECT", "GET.PIVOT.FIELD",
        "GET.PIVOT.ITEM", "GET.PIVOT.TABLE", "GET.TOOL", "GET.TOOLBAR", "GET.WINDOW",
        "GET.WORKBOOK", "GET.WORKSPACE", "GETPIVOTDATA", "GOTO", "GROUP", "GROWTH", "HALT",
        "HARMEAN", "HELP", "HEX2BIN", "HEX2DEC", "HEX2OCT", "HLOOKUP", "HOUR", "HYPERLINK",
        "HYPGEOMDIST", "IF", "IFERROR", "IMABS", "IMAGINARY", "IMARGUMENT", "IMCONJUGATE", "IMCOS",
        "IMDIV", "IMEXP", "IMLN", "IMLOG10", "IMLOG2", "IMPOWER", "IMPRODUCT", "IMREAL", "IMSIN",
        "IMSQRT", "IMSUB", "IMSUM", "INDEX", "INDIRECT", "INFO", "INITIATE", "INPUT", "INT",
        "INTERCEPT", "INTRATE", "IPMT", "IRR", "ISBLANK", "ISERR", "ISERROR", "ISEVEN", "ISLOGICAL",
        "ISNA", "ISNONTEXT", "ISNUMBER", "ISODD", "ISPMT", "ISREF", "ISTEXT", "ISTHAIDIGIT", "KURT",
        "LARGE", "LAST.ERROR", "LCM", "LEFT", "LEFTB", "LEN", "LENB", "LINEST", "LINKS", "LN",
        "LOG", "LOG10", "LOGEST", "LOGINV", "LOGNORMDIST", "LOOKUP", "LOWER", "MATCH", "MAX",
        "MAXA", "MDETERM", "MDURATION", "MEDIAN", "MID", "MIDB", "MIN", "MINA", "MINUTE",
        "MINVERSE", "MIRR", "MMULT", "MOD", "MODE", "MONTH", "MOVIE.COMMAND", "MROUND",
        "MULTINOMIAL", "N", "NA", "NAMES", "NEGBINOMDIST", "NETWORKDAYS", "NEXT", "NOMINAL",
        "NORMDIST", "NORMINV", "NORMSDIST", "NORMSINV", "NOT", "NOTE", "NOW", "NPER", "NPV",
        "NUMBERSTRING", "OCT2BIN", "OCT2DEC", "OCT2HEX", "ODD", "ODDFPRICE", "ODDFYIELD",
        "ODDLPRICE", "ODDLYIELD", "OFFSET", "OPEN.DIALOG", "OPTIONS.LISTS.GET", "OR", "PAUSE",
        "PEARSON", "PERCENTILE", "PERCENTRANK", "PERMUT", "PHONETIC", "PI", "PIVOT.ADD.DATA", "PMT",
        "POISSON", "POKE", "POWER", "PPMT", "PRESS.TOOL", "PRICE", "PRICEDISC", "PRICEMAT", "PROB",
        "PRODUCT", "PROPER", "PV", "QUARTILE", "QUOTIENT", "RADIANS", "RAND", "RANDBETWEEN", "RANK",
        "RATE", "RECEIVED", "REFTEXT", "REGISTER", "REGISTER.ID", "RELREF", "RENAME.COMMAND",
        "REPLACE", "REPLACEB", "REPT", "REQUEST", "RESET.TOOLBAR", "RESTART", "RESULT", "RESUME",
        "RETURN", "RIGHT", "RIGHTB", "ROMAN", "ROUND", "ROUNDBAHTDOWN", "ROUNDBAHTUP", "ROUNDDOWN",
        "ROUNDUP", "ROW", "ROWS", "RSQ", "RTD", "SAVE.DIALOG", "SAVE.TOOLBAR", "SCENARIO.GET",
        "SEARCH", "SEARCHB", "SECOND", "SELECTION", "SERIESSUM", "SET.NAME", "SET.VALUE",
        "SHOW.BAR", "SIGN", "SIN", "SINH", "SKEW", "SLN", "SLOPE", "SMALL", "SPELLING.CHECK",
        "SQRT", "SQRTPI", "STANDARDIZE", "STDEV", "STDEVA", "STDEVP", "STDEVPA", "STEP", "STEYX",
        "SUBSTITUTE", "SUBTOTAL", "SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "SUMSQ", "SUMX2MY2",
        "SUMX2PY2", "SUMXMY2", "SYD", "T", "TAN", "TANH", "TBILLEQ", "TBILLPRICE", "TBILLYIELD",
        "TDIST", "TERMINATE", "TEXT", "TEXT.BOX", "TEXTREF", "THAIDAYOFWEEK", "THAIDIGIT",
        "THAIMONTHOFYEAR", "THAINUMSOUND", "THAINUMSTRING", "THAISTRINGLENGTH", "THAIYEAR", "TIME",
        "TIMEVALUE", "TINV", "TODAY", "TRANSPOSE", "TREND", "TRIM", "TRIMMEAN", "TRUE", "TRUNC",
        "TTEST", "TYPE", "UNREGISTER", "UPPER", "USDOLLAR", "VALUE", "VAR", "VARA", "VARP", "VARPA",
        "VDB", "VIEW.GET", "VLOOKUP", "VOLATILE", "WEEKDAY", "WEEKNUM", "WEIBULL", "WHILE",
        "WINDOW.TITLE", "WINDOWS", "WORKDAY", "XIRR", "XNPV", "YEAR", "YEARFRAC", "YIELD",
        "YIELDDISC", "YIELDMAT", "ZTEST",
        "CONVERT",
    };

    /// <summary>
    /// The functions whose result or reads can reach cells outside their arguments, by name with
    /// their Ftab number ([MS-XLSB] 2.5.98.10, page updated 2026-11-18). While any kept sheet is
    /// limited to a range, a call to one of them may read a deleted cell, so it taints
    /// (plans/extract-range.md). Both formats' readers, and so both verifiers, use this one list.
    /// </summary>
    /// <remarks>
    /// <c>OFFSET</c> builds a reference from its arguments. <c>SUMIF</c> and <c>AVERAGEIF</c> resize
    /// their last argument to the size of the first, from its first cell, so <c>SUMIF(B2:B12,"&gt;0",C10)</c>
    /// reads C10:C20. <c>LOOKUP</c>'s vector form may resize its result vector the same way.
    /// <c>CELL</c> without a reference reads the active cell. The XLM functions <c>ABSREF</c>,
    /// <c>ACTIVE.CELL</c>, and <c>SELECTION</c> return a reference that is not written in the formula.
    /// </remarks>
    public static readonly IReadOnlyDictionary<string, ushort> ReachingPastArguments =
        new Dictionary<string, ushort>(StringComparer.OrdinalIgnoreCase)
        {
            ["LOOKUP"] = 0x001C,
            ["OFFSET"] = 0x004E,
            ["ABSREF"] = 0x004F,
            ["ACTIVE.CELL"] = 0x005E,
            ["SELECTION"] = 0x005F,
            ["CELL"] = 0x007D,
            ["SUMIF"] = 0x0159,
            ["AVERAGEIF"] = 0x01E3,
        };

    private static readonly HashSet<int> ReachingPastArgumentsFtab = [.. ReachingPastArguments.Values.Select(iftab => (int)iftab)];

    /// <summary>
    /// Gets a value indicating whether a call to <paramref name="name"/>, as SpreadsheetML writes it
    /// without a future-function prefix, can reach cells outside its arguments.
    /// </summary>
    public static bool ReachesPastArguments(string name) => ReachingPastArguments.ContainsKey(name);

    /// <summary>
    /// Gets a value indicating whether the function with Ftab number <paramref name="iftab"/> can reach
    /// cells outside its arguments.
    /// </summary>
    public static bool ReachesPastArguments(int iftab) => ReachingPastArgumentsFtab.Contains(iftab);

    /// <summary>
    /// Gets a value indicating whether a defined name's text is a future function's
    /// (<c>_xlfn.</c>, or <c>_xlws.</c> alone), which Excel defines itself.
    /// </summary>
    public static bool IsFutureFunction(string name) =>
        name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ||
        name.StartsWith("_xlws.", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Gets a value indicating whether a call to <paramref name="name"/>, as SpreadsheetML writes it,
    /// is to a function Excel does not define: neither a future function nor a built-in one.
    /// </summary>
    public static bool IsUserDefined(string name) => !IsFutureFunction(name) && !BuiltIn.Contains(name);
}
