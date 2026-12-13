using System.Text;
using System.Globalization;

namespace OfficeEngine.Formulas;

/// <summary>One function of the matrix, with the range of arguments it accepts.</summary>
internal sealed class FormulaFunction
{
    internal FormulaFunction(
        string name,
        int minimumArguments,
        int maximumArguments,
        Func<object?[], IFormulaContext, object?> implementation,
        bool acceptsErrors = false)
    {
        Name = name;
        MinimumArguments = minimumArguments;
        MaximumArguments = maximumArguments;
        Implementation = implementation;
        AcceptsErrors = acceptsErrors;
    }

    internal string Name { get; }

    internal int MinimumArguments { get; }

    internal int MaximumArguments { get; }

    internal Func<object?[], IFormulaContext, object?> Implementation { get; }

    /// <summary>Gets whether the function receives the errors of its arguments instead of failing.</summary>
    internal bool AcceptsErrors { get; }
}

/// <summary>The functions this engine understands.</summary>
internal static class FormulaFunctions
{
    private static readonly Dictionary<string, FormulaFunction> Functions =
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["SUM"] = new("SUM", 1, int.MaxValue, (args, context) => Numbers(args, context).Sum()),
            ["PRODUCT"] = new("PRODUCT", 1, int.MaxValue, (args, context) =>
            {
                double product = 1d;
                foreach (double number in Numbers(args, context))
                {
                    product *= number;
                }

                return product;
            }),
            ["AVERAGE"] = new("AVERAGE", 1, int.MaxValue, (args, context) =>
            {
                List<double> numbers = Numbers(args, context);
                if (numbers.Count == 0)
                {
                    throw new FormulaErrorException(FormulaError.DivideByZero);
                }

                return numbers.Sum() / numbers.Count;
            }),
            ["MIN"] = new("MIN", 1, int.MaxValue, (args, context) =>
            {
                List<double> numbers = Numbers(args, context);
                return numbers.Count == 0 ? 0d : numbers.Min();
            }),
            ["MAX"] = new("MAX", 1, int.MaxValue, (args, context) =>
            {
                List<double> numbers = Numbers(args, context);
                return numbers.Count == 0 ? 0d : numbers.Max();
            }),
            ["COUNT"] = new("COUNT", 1, int.MaxValue, (args, context) => (double)CountNumbers(args, context)),
            ["COUNTA"] = new("COUNTA", 1, int.MaxValue, (args, context) => (double)CountValues(args, context)),
            ["COUNTBLANK"] = new("COUNTBLANK", 1, int.MaxValue, (args, context) => (double)CountBlanks(args, context)),
            ["COUNTIF"] = new("COUNTIF", 2, 2, (args, context) => CountIf(args, context)),
            ["SUMIF"] = new("SUMIF", 2, 3, (args, context) => SumIf(args, context)),
            ["AVERAGEIF"] = new("AVERAGEIF", 2, 3, (args, context) => AverageIf(args, context)),
            ["COUNTIFS"] = new("COUNTIFS", 2, int.MaxValue, (args, context) => CountIfs(args, context)),
            ["SUMIFS"] = new("SUMIFS", 3, int.MaxValue, (args, context) => SumIfs(args, context)),
            ["AVERAGEIFS"] = new("AVERAGEIFS", 3, int.MaxValue, (args, context) => AverageIfs(args, context)),
            ["MINIFS"] = new("MINIFS", 3, int.MaxValue, (args, context) => MinMaxIfs(args, context, minimum: true)),
            ["MAXIFS"] = new("MAXIFS", 3, int.MaxValue, (args, context) => MinMaxIfs(args, context, minimum: false)),
            ["MATCH"] = new("MATCH", 2, 3, (args, context) => MatchLookup(args, context)),
            ["INDEX"] = new("INDEX", 2, 3, (args, context) => IndexLookup(args, context)),
            ["VLOOKUP"] = new("VLOOKUP", 3, 4, (args, context) => LookupInTable(args, context, vertical: true)),
            ["HLOOKUP"] = new("HLOOKUP", 3, 4, (args, context) => LookupInTable(args, context, vertical: false)),
            ["ROW"] = new("ROW", 1, 1, (args, _) => args[0] is FormulaRange r ? (double)r.FirstRow : throw new FormulaErrorException(FormulaError.Value)),
            ["COLUMN"] = new("COLUMN", 1, 1, (args, _) => args[0] is FormulaRange r ? (double)r.FirstColumn : throw new FormulaErrorException(FormulaError.Value)),
            ["ROWS"] = new("ROWS", 1, 1, (args, _) => args[0] is FormulaRange r ? (double)(r.LastRow - r.FirstRow + 1) : throw new FormulaErrorException(FormulaError.Value)),
            ["COLUMNS"] = new("COLUMNS", 1, 1, (args, _) => args[0] is FormulaRange r ? (double)(r.LastColumn - r.FirstColumn + 1) : throw new FormulaErrorException(FormulaError.Value)),
            ["LARGE"] = new("LARGE", 2, 2, (args, context) => LargeSmall(args, context, largest: true)),
            ["SMALL"] = new("SMALL", 2, 2, (args, context) => LargeSmall(args, context, largest: false)),
            ["SUMPRODUCT"] = new("SUMPRODUCT", 1, int.MaxValue, (args, context) => SumProduct(args, context)),
            ["MEDIAN"] = new("MEDIAN", 1, int.MaxValue, (args, context) =>
            {
                List<double> numbers = Numbers(args, context);
                if (numbers.Count == 0)
                {
                    throw new FormulaErrorException(FormulaError.Number);
                }

                numbers.Sort();
                int mid = numbers.Count / 2;
                return numbers.Count % 2 == 0 ? (numbers[mid - 1] + numbers[mid]) / 2d : numbers[mid];
            }),
            ["MODE.SNGL"] = new("MODE.SNGL", 1, int.MaxValue, (args, context) =>
            {
                List<double> numbers = Numbers(args, context);
                if (numbers.Count == 0)
                {
                    throw new FormulaErrorException(FormulaError.Number);
                }

                Dictionary<double, int> counts = [];
                foreach (double n in numbers)
                {
                    counts[n] = counts.TryGetValue(n, out int c) ? c + 1 : 1;
                }

                int best = 0;
                double mode = 0;
                foreach (double n in numbers)
                {
                    if (counts[n] > best)
                    {
                        best = counts[n];
                        mode = n;
                    }
                }

                if (best <= 1)
                {
                    throw new FormulaErrorException(FormulaError.NotAvailable);
                }

                return mode;
            }),
            ["VAR.S"] = new("VAR.S", 1, int.MaxValue, (args, context) => Variance(Numbers(args, context), sample: true)),
            ["VAR.P"] = new("VAR.P", 1, int.MaxValue, (args, context) => Variance(Numbers(args, context), sample: false)),
            ["STDEV.S"] = new("STDEV.S", 1, int.MaxValue, (args, context) => Math.Sqrt(Variance(Numbers(args, context), sample: true))),
            ["STDEV.P"] = new("STDEV.P", 1, int.MaxValue, (args, context) => Math.Sqrt(Variance(Numbers(args, context), sample: false))),
            ["AND"] = new("AND", 1, int.MaxValue, (args, context) => Booleans(args, context).All(value => value)),
            ["OR"] = new("OR", 1, int.MaxValue, (args, context) => Booleans(args, context).Any(value => value)),
            ["NOT"] = new("NOT", 1, 1, (args, _) => !FormulaValues.ToBoolean(args[0])),
            ["ABS"] = new("ABS", 1, 1, (args, _) => Math.Abs(FormulaValues.ToNumber(args[0]))),
            ["INT"] = new("INT", 1, 1, (args, _) => Math.Truncate(FormulaValues.ToNumber(args[0]))),
            ["SQRT"] = new("SQRT", 1, 1, (args, _) =>
            {
                double value = FormulaValues.ToNumber(args[0]);
                if (value < 0d)
                {
                    throw new FormulaErrorException(FormulaError.Number);
                }

                return Math.Sqrt(value);
            }),
            ["ROUND"] = new("ROUND", 1, 2, (args, _) => Round(FormulaValues.ToNumber(args[0]), Digits(args, 1), MidpointRounding.AwayFromZero)),
            ["ROUNDUP"] = new("ROUNDUP", 1, 2, (args, _) => RoundUp(FormulaValues.ToNumber(args[0]), Digits(args, 1))),
            ["ROUNDDOWN"] = new("ROUNDDOWN", 1, 2, (args, _) => RoundDown(FormulaValues.ToNumber(args[0]), Digits(args, 1))),
            ["MOD"] = new("MOD", 2, 2, (args, _) =>
            {
                double number = FormulaValues.ToNumber(args[0]);
                double divisor = FormulaValues.ToNumber(args[1]);
                if (divisor == 0d)
                {
                    throw new FormulaErrorException(FormulaError.DivideByZero);
                }

                return number - (divisor * Math.Floor(number / divisor));
            }),
            ["POWER"] = new("POWER", 2, 2, (args, _) => Math.Pow(FormulaValues.ToNumber(args[0]), FormulaValues.ToNumber(args[1]))),
            ["CONCATENATE"] = new("CONCATENATE", 1, int.MaxValue, (args, _) =>
                string.Concat(args.Select(FormulaValues.ToText))),
            ["LEN"] = new("LEN", 1, 1, (args, _) => (double)FormulaValues.ToText(args[0]).Length),
            ["LEFT"] = new("LEFT", 1, 2, (args, _) => Left(FormulaValues.ToText(args[0]), Digits(args, 1))),
            ["RIGHT"] = new("RIGHT", 1, 2, (args, _) => Right(FormulaValues.ToText(args[0]), Digits(args, 1))),
            ["MID"] = new("MID", 3, 3, (args, _) =>
            {
                string text = FormulaValues.ToText(args[0]);
                int start = (int)FormulaValues.ToNumber(args[1]);
                int length = (int)FormulaValues.ToNumber(args[2]);
                if (start < 1 || length < 0)
                {
                    throw new FormulaErrorException(FormulaError.Value);
                }

                if (start > text.Length)
                {
                    return string.Empty;
                }

                return text.Substring(start - 1, Math.Min(length, text.Length - start + 1));
            }),
            ["UPPER"] = new("UPPER", 1, 1, (args, _) => FormulaValues.ToText(args[0]).ToUpperInvariant()),
            ["LOWER"] = new("LOWER", 1, 1, (args, _) => FormulaValues.ToText(args[0]).ToLowerInvariant()),
            ["TRIM"] = new("TRIM", 1, 1, (args, _) => Trim(FormulaValues.ToText(args[0]))),
            ["REPT"] = new("REPT", 2, 2, (args, _) =>
            {
                string text = FormulaValues.ToText(args[0]);
                int count = (int)FormulaValues.ToNumber(args[1]);
                if (count < 0)
                {
                    throw new FormulaErrorException(FormulaError.Value);
                }

                if (count == 0 || text.Length == 0)
                {
                    return string.Empty;
                }

                StringBuilder builder = new(text.Length * count);
                for (int i = 0; i < count; i++)
                {
                    builder.Append(text);
                }

                return builder.ToString();
            }),
            ["EXACT"] = new("EXACT", 2, 2, (args, _) => string.Equals(FormulaValues.ToText(args[0]), FormulaValues.ToText(args[1]), StringComparison.Ordinal)),
            ["SUBSTITUTE"] = new("SUBSTITUTE", 3, 4, (args, _) =>
            {
                string text = FormulaValues.ToText(args[0]);
                string oldText = FormulaValues.ToText(args[1]);
                string newText = FormulaValues.ToText(args[2]);
                if (oldText.Length == 0)
                {
                    return text;
                }

                if (args.Length == 4)
                {
                    int instance = (int)FormulaValues.ToNumber(args[3]);
                    if (instance < 1)
                    {
                        throw new FormulaErrorException(FormulaError.Value);
                    }

                    int index = -1;
                    int from = 0;
                    for (int i = 0; i < instance; i++)
                    {
                        index = text.IndexOf(oldText, from, StringComparison.Ordinal);
                        if (index < 0)
                        {
                            return text;
                        }

                        from = index + oldText.Length;
                    }

                    return string.Concat(text.AsSpan(0, index), newText, text.AsSpan(index + oldText.Length));
                }

                return text.Replace(oldText, newText, StringComparison.Ordinal);
            }),
            ["FIND"] = new("FIND", 2, 3, (args, _) => FindText(args, caseInsensitive: false)),
            ["SEARCH"] = new("SEARCH", 2, 3, (args, _) => FindText(args, caseInsensitive: true)),
            ["REPLACE"] = new("REPLACE", 4, 4, (args, _) =>
            {
                string oldText = FormulaValues.ToText(args[0]);
                int start = (int)FormulaValues.ToNumber(args[1]);
                int count = (int)FormulaValues.ToNumber(args[2]);
                string newText = FormulaValues.ToText(args[3]);
                if (start < 1 || count < 0)
                {
                    throw new FormulaErrorException(FormulaError.Value);
                }

                int index = Math.Min(start - 1, oldText.Length);
                int remove = Math.Min(count, oldText.Length - index);
                return string.Concat(oldText.AsSpan(0, index), newText, oldText.AsSpan(index + remove));
            }),
            ["VALUE"] = new("VALUE", 1, 1, (args, _) =>
            {
                string text = FormulaValues.ToText(args[0]).Trim();
                if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
                {
                    return number;
                }

                throw new FormulaErrorException(FormulaError.Value);
            }),
            ["T"] = new("T", 1, 1, (args, _) => args[0] is string text ? text : string.Empty),
            ["N"] = new("N", 1, 1, (args, _) => args[0] switch
            {
                double number => number,
                bool boolean => boolean ? 1d : 0d,
                FormulaError error => error,
                _ => 0d,
            }, acceptsErrors: true),
            ["ISBLANK"] = new("ISBLANK", 1, 1, (args, _) => args[0] is null),
            ["ISNUMBER"] = new("ISNUMBER", 1, 1, (args, _) => args[0] is double),
            ["ISTEXT"] = new("ISTEXT", 1, 1, (args, _) => args[0] is string),
            ["ISERROR"] = new("ISERROR", 1, 1, (args, _) => args[0] is FormulaError, acceptsErrors: true),
            ["ISERR"] = new("ISERR", 1, 1, (args, _) => args[0] is FormulaError error && !ReferenceEquals(error, FormulaError.NotAvailable), acceptsErrors: true),
            ["ISNA"] = new("ISNA", 1, 1, (args, _) => ReferenceEquals(args[0], FormulaError.NotAvailable), acceptsErrors: true),
        };

    /// <summary>Gets the names of the functions this engine understands, in a stable order.</summary>
    internal static IReadOnlyList<string> Names { get; } =
        [.. Functions.Keys
            .Concat(["IF", "IFERROR", "IFNA"])
            .Concat(FormulaNames.SpanishAliases)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(name => name, StringComparer.Ordinal)];

    /// <summary>Runs a function with its arguments already evaluated.</summary>
    internal static object? Invoke(string name, object?[] arguments, IFormulaContext context)
    {
        if (!Functions.TryGetValue(name, out FormulaFunction? function))
        {
            throw new FormulaErrorException(FormulaError.UnknownName);
        }

        if (arguments.Length < function.MinimumArguments
            || (function.MaximumArguments != int.MaxValue && arguments.Length > function.MaximumArguments))
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        if (!function.AcceptsErrors)
        {
            foreach (object? argument in arguments)
            {
                if (argument is FormulaError error)
                {
                    return error;
                }
            }
        }

        return function.Implementation(arguments, context);
    }

    private static List<double> Numbers(object?[] arguments, IFormulaContext context)
    {
        List<double> numbers = [];
        foreach (object? argument in arguments)
        {
            if (argument is FormulaRange range)
            {
                foreach (object? value in FormulaRanges.Values(range, context))
                {
                    if (value is double number)
                    {
                        numbers.Add(number);
                    }
                }

                continue;
            }

            if (argument is bool flag)
            {
                numbers.Add(flag ? 1d : 0d);
                continue;
            }

            if (argument is string text)
            {
                if (text.Trim().Length == 0)
                {
                    continue;
                }

                numbers.Add(FormulaValues.ToNumber(text));
                continue;
            }

            if (argument is null)
            {
                continue;
            }

            numbers.Add(FormulaValues.ToNumber(argument));
        }

        return numbers;
    }

    private static List<bool> Booleans(object?[] arguments, IFormulaContext context)
    {
        List<bool> booleans = [];
        foreach (object? argument in arguments)
        {
            if (argument is FormulaRange range)
            {
                foreach (object? value in FormulaRanges.Values(range, context))
                {
                    if (value is bool flag)
                    {
                        booleans.Add(flag);
                    }
                    else if (value is double number)
                    {
                        booleans.Add(number != 0d);
                    }
                }

                continue;
            }

            booleans.Add(FormulaValues.ToBoolean(argument));
        }

        return booleans;
    }

    private static int CountNumbers(object?[] arguments, IFormulaContext context)
    {
        int count = 0;
        foreach (object? argument in arguments)
        {
            if (argument is FormulaRange range)
            {
                foreach (object? value in FormulaRanges.Values(range, context))
                {
                    if (value is double)
                    {
                        count++;
                    }
                }

                continue;
            }

            if (argument is bool or double)
            {
                count++;
                continue;
            }

            if (argument is string text
                && double.TryParse(text.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out _))
            {
                count++;
            }
        }

        return count;
    }

    private static int CountValues(object?[] arguments, IFormulaContext context)
    {
        int count = 0;
        foreach (object? argument in arguments)
        {
            if (argument is FormulaRange range)
            {
                foreach (object? value in FormulaRanges.Values(range, context))
                {
                    if (value is not null)
                    {
                        count++;
                    }
                }

                continue;
            }

            if (argument is not null)
            {
                count++;
            }
        }

        return count;
    }

    private static int CountBlanks(object?[] arguments, IFormulaContext context)
    {
        int count = 0;
        foreach (object? argument in arguments)
        {
            if (argument is FormulaRange range)
            {
                foreach (object? value in FormulaRanges.Values(range, context))
                {
                    if (value is null || (value is string text && text.Length == 0))
                    {
                        count++;
                    }
                }

                continue;
            }

            if (argument is null || (argument is string textValue && textValue.Length == 0))
            {
                count++;
            }
        }

        return count;
    }

    private static int Digits(object?[] arguments, int index)
        => index < arguments.Length ? (int)FormulaValues.ToNumber(arguments[index]) : 0;

    private static double Round(double value, int digits, MidpointRounding mode)
        => Math.Round(value, Math.Clamp(digits, -15, 15), mode);

    private static double RoundUp(double value, int digits)
    {
        double factor = Math.Pow(10d, Math.Clamp(digits, -15, 15));
        double scaled = value * factor;
        double result = scaled >= 0d ? Math.Ceiling(scaled) : Math.Floor(scaled);
        return result / factor;
    }

    private static double RoundDown(double value, int digits)
    {
        double factor = Math.Pow(10d, Math.Clamp(digits, -15, 15));
        double scaled = value * factor;
        double result = scaled >= 0d ? Math.Floor(scaled) : Math.Ceiling(scaled);
        return result / factor;
    }

    private static string Left(string text, int count)
    {
        if (count <= 0)
        {
            return string.Empty;
        }

        return count >= text.Length ? text : text[..count];
    }

    private static string Right(string text, int count)
    {
        if (count <= 0)
        {
            return string.Empty;
        }

        return count >= text.Length ? text : text[^count..];
    }

    private static string Trim(string text)
    {
        ReadOnlySpan<char> span = text.AsSpan().Trim();
        bool previousWasSpace = false;
        StringBuilder builder = new();
        foreach (char character in span)
        {
            bool isSpace = char.IsWhiteSpace(character);
            if (isSpace && previousWasSpace)
            {
                continue;
            }

            builder.Append(character);
            previousWasSpace = isSpace;
        }

        return builder.ToString();
    }

    private static double FindText(object?[] arguments, bool caseInsensitive)
    {
        string find = FormulaValues.ToText(arguments[0]);
        string within = FormulaValues.ToText(arguments[1]);
        int start = arguments.Length == 3 ? (int)FormulaValues.ToNumber(arguments[2]) : 1;
        if (start < 1 || start > within.Length + 1)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        int index = caseInsensitive
            ? IndexOfSearch(within, find, start - 1)
            : within.IndexOf(find, start - 1, StringComparison.Ordinal);
        if (index < 0)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        return index + 1;
    }

    private static int IndexOfSearch(string within, string find, int startIndex)
    {
        if (find.Length == 0)
        {
            return startIndex;
        }

        bool hasWildcard = find.Contains('*') || find.Contains('?');
        for (int i = startIndex; i <= within.Length - (hasWildcard ? 0 : find.Length); i++)
        {
            if (hasWildcard)
            {
                if (MatchWildcardPrefix(within.AsSpan(i), find.AsSpan()))
                {
                    return i;
                }
            }
            else if (string.Compare(within, i, find, 0, find.Length, StringComparison.OrdinalIgnoreCase) == 0)
            {
                return i;
            }
        }

        return -1;
    }

    private static bool MatchWildcardPrefix(ReadOnlySpan<char> text, ReadOnlySpan<char> pattern)
    {
        int t = 0;
        int p = 0;
        int starText = -1;
        int starPattern = -1;
        while (p < pattern.Length)
        {
            if (p < pattern.Length && pattern[p] == '*')
            {
                starPattern = p++;
                starText = t;
                continue;
            }

            if (t < text.Length && (pattern[p] == '?' || char.ToUpperInvariant(pattern[p]) == char.ToUpperInvariant(text[t])))
            {
                t++;
                p++;
                continue;
            }

            if (starPattern >= 0)
            {
                p = starPattern + 1;
                t = ++starText;
                if (t > text.Length)
                {
                    return false;
                }

                continue;
            }

            return false;
        }

        return true;
    }

    private static double CountIf(object?[] arguments, IFormulaContext context)
    {
        if (arguments[0] is not FormulaRange range)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        Func<object?, bool> matches = CreateCriteria(arguments[1]);
        int count = 0;
        foreach (object? value in FormulaRanges.Values(range, context))
        {
            if (matches(value))
            {
                count++;
            }
        }

        return count;
    }

    private static double SumIf(object?[] arguments, IFormulaContext context)
    {
        if (arguments[0] is not FormulaRange range)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        FormulaRange sumRange = arguments.Length == 3
            ? arguments[2] as FormulaRange ?? throw new FormulaErrorException(FormulaError.Value)
            : range;

        Func<object?, bool> matches = CreateCriteria(arguments[1]);
        double sum = 0d;
        for (int rowOffset = 0; rowOffset <= range.LastRow - range.FirstRow; rowOffset++)
        {
            for (int columnOffset = 0; columnOffset <= range.LastColumn - range.FirstColumn; columnOffset++)
            {
                context.TryGetCellValue(range.SheetName, range.FirstRow + rowOffset, range.FirstColumn + columnOffset, out object? candidate);
                if (!matches(candidate))
                {
                    continue;
                }

                int sumRow = sumRange.FirstRow + rowOffset;
                int sumColumn = sumRange.FirstColumn + columnOffset;
                if (sumRow > sumRange.LastRow || sumColumn > sumRange.LastColumn)
                {
                    continue;
                }

                context.TryGetCellValue(sumRange.SheetName, sumRow, sumColumn, out object? value);
                if (value is double number)
                {
                    sum += number;
                }
            }
        }

        return sum;
    }

    private static double AverageIf(object?[] arguments, IFormulaContext context)
    {
        if (arguments[0] is not FormulaRange range)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        FormulaRange averageRange = arguments.Length == 3
            ? arguments[2] as FormulaRange ?? throw new FormulaErrorException(FormulaError.Value)
            : range;

        Func<object?, bool> matches = CreateCriteria(arguments[1]);
        double sum = 0d;
        int count = 0;
        for (int rowOffset = 0; rowOffset <= range.LastRow - range.FirstRow; rowOffset++)
        {
            for (int columnOffset = 0; columnOffset <= range.LastColumn - range.FirstColumn; columnOffset++)
            {
                context.TryGetCellValue(range.SheetName, range.FirstRow + rowOffset, range.FirstColumn + columnOffset, out object? candidate);
                if (!matches(candidate))
                {
                    continue;
                }

                int valueRow = averageRange.FirstRow + rowOffset;
                int valueColumn = averageRange.FirstColumn + columnOffset;
                if (valueRow > averageRange.LastRow || valueColumn > averageRange.LastColumn)
                {
                    continue;
                }

                context.TryGetCellValue(averageRange.SheetName, valueRow, valueColumn, out object? value);
                if (value is double number)
                {
                    sum += number;
                    count++;
                }
            }
        }

        if (count == 0)
        {
            throw new FormulaErrorException(FormulaError.DivideByZero);
        }

        return sum / count;
    }

    private static double CountIfs(object?[] arguments, IFormulaContext context)
    {
        if (arguments.Length % 2 != 0)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        List<(FormulaRange Range, Func<object?, bool> Matches)> criteria = ReadCriteriaPairs(arguments, 0, context);
        return CountMatching(criteria, context);
    }

    private static double SumIfs(object?[] arguments, IFormulaContext context)
    {
        if (arguments.Length % 2 != 1 || arguments[0] is not FormulaRange sumRange)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        List<(FormulaRange Range, Func<object?, bool> Matches)> criteria = ReadCriteriaPairs(arguments, 1, context);
        return SumMatching(sumRange, criteria, context, out _);
    }

    private static double AverageIfs(object?[] arguments, IFormulaContext context)
    {
        if (arguments.Length % 2 != 1 || arguments[0] is not FormulaRange averageRange)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        List<(FormulaRange Range, Func<object?, bool> Matches)> criteria = ReadCriteriaPairs(arguments, 1, context);
        double sum = SumMatching(averageRange, criteria, context, out int count);
        if (count == 0)
        {
            throw new FormulaErrorException(FormulaError.DivideByZero);
        }

        return sum / count;
    }

    private static double MinMaxIfs(object?[] arguments, IFormulaContext context, bool minimum)
    {
        if (arguments.Length % 2 != 1 || arguments[0] is not FormulaRange target)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        List<(FormulaRange Range, Func<object?, bool> Matches)> criteria = ReadCriteriaPairs(arguments, 1, context);
        FormulaRange first = criteria[0].Range;
        bool found = false;
        double result = minimum ? double.MaxValue : double.MinValue;
        for (int rowOffset = 0; rowOffset <= first.LastRow - first.FirstRow; rowOffset++)
        {
            for (int columnOffset = 0; columnOffset <= first.LastColumn - first.FirstColumn; columnOffset++)
            {
                if (!MatchesAll(criteria, rowOffset, columnOffset, context))
                {
                    continue;
                }

                int row = target.FirstRow + rowOffset;
                int column = target.FirstColumn + columnOffset;
                if (row > target.LastRow || column > target.LastColumn)
                {
                    continue;
                }

                context.TryGetCellValue(target.SheetName, row, column, out object? value);
                if (value is not double number)
                {
                    continue;
                }

                if (!found || (minimum ? number < result : number > result))
                {
                    result = number;
                }

                found = true;
            }
        }

        return found ? result : 0d;
    }

    private static double LargeSmall(object?[] arguments, IFormulaContext context, bool largest)
    {
        List<double> numbers = Numbers([arguments[0]], context);
        int k = (int)FormulaValues.ToNumber(arguments[1]);
        if (k < 1 || k > numbers.Count)
        {
            throw new FormulaErrorException(FormulaError.Number);
        }

        numbers.Sort();
        return largest ? numbers[numbers.Count - k] : numbers[k - 1];
    }

    private static double SumProduct(object?[] arguments, IFormulaContext context)
    {
        if (arguments[0] is not FormulaRange first)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        int rows = first.LastRow - first.FirstRow + 1;
        int cols = first.LastColumn - first.FirstColumn + 1;
        for (int i = 1; i < arguments.Length; i++)
        {
            if (arguments[i] is not FormulaRange range
                || range.LastRow - range.FirstRow + 1 != rows
                || range.LastColumn - range.FirstColumn + 1 != cols)
            {
                throw new FormulaErrorException(FormulaError.Value);
            }
        }

        double sum = 0;
        for (int rowOffset = 0; rowOffset < rows; rowOffset++)
        {
            for (int colOffset = 0; colOffset < cols; colOffset++)
            {
                double product = 1;
                foreach (object? arg in arguments)
                {
                    FormulaRange range = (FormulaRange)arg!;
                    context.TryGetCellValue(range.SheetName, range.FirstRow + rowOffset, range.FirstColumn + colOffset, out object? value);
                    product *= value is double number ? number : 0d;
                }

                sum += product;
            }
        }

        return sum;
    }

    private static double Variance(List<double> numbers, bool sample)
    {
        int denom = sample ? numbers.Count - 1 : numbers.Count;
        if (denom <= 0)
        {
            throw new FormulaErrorException(FormulaError.DivideByZero);
        }

        double mean = numbers.Sum() / numbers.Count;
        double sum = 0;
        foreach (double n in numbers)
        {
            double d = n - mean;
            sum += d * d;
        }

        return sum / denom;
    }

    private static double MatchLookup(object?[] arguments, IFormulaContext context)
    {
        object? lookup = arguments[0];
        if (arguments[1] is not FormulaRange range)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        int matchType = arguments.Length == 3 ? (int)FormulaValues.ToNumber(arguments[2]) : 1;
        bool rowVector = range.FirstRow == range.LastRow;
        bool colVector = range.FirstColumn == range.LastColumn;
        if (!rowVector && !colVector)
        {
            throw new FormulaErrorException(FormulaError.NotAvailable);
        }

        int count = rowVector ? (range.LastColumn - range.FirstColumn + 1) : (range.LastRow - range.FirstRow + 1);
        int best = -1;
        for (int i = 0; i < count; i++)
        {
            int row = rowVector ? range.FirstRow : range.FirstRow + i;
            int column = rowVector ? range.FirstColumn + i : range.FirstColumn;
            context.TryGetCellValue(range.SheetName, row, column, out object? value);
            int cmp = CompareLookup(value, lookup);
            if (matchType == 0)
            {
                if (cmp == 0)
                {
                    return i + 1;
                }
            }
            else if (matchType == 1)
            {
                if (cmp <= 0)
                {
                    best = i;
                }
                else
                {
                    break;
                }
            }
            else if (matchType == -1)
            {
                if (cmp >= 0)
                {
                    best = i;
                }
                else
                {
                    break;
                }
            }
            else
            {
                throw new FormulaErrorException(FormulaError.Value);
            }
        }

        if (best >= 0)
        {
            return best + 1;
        }

        throw new FormulaErrorException(FormulaError.NotAvailable);
    }

    private static object? IndexLookup(object?[] arguments, IFormulaContext context)
    {
        if (arguments[0] is not FormulaRange range)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        int rowNum = (int)FormulaValues.ToNumber(arguments[1]);
        int colNum = arguments.Length == 3 ? (int)FormulaValues.ToNumber(arguments[2]) : 0;
        int rowCount = range.LastRow - range.FirstRow + 1;
        int colCount = range.LastColumn - range.FirstColumn + 1;

        if (colNum == 0)
        {
            if (rowCount == 1)
            {
                colNum = rowNum;
                rowNum = 1;
            }
            else if (colCount == 1)
            {
                colNum = 1;
            }
            else
            {
                throw new FormulaErrorException(FormulaError.Value);
            }
        }

        if (rowNum < 1 || rowNum > rowCount || colNum < 1 || colNum > colCount)
        {
            throw new FormulaErrorException(FormulaError.Reference);
        }

        context.TryGetCellValue(range.SheetName, range.FirstRow + rowNum - 1, range.FirstColumn + colNum - 1, out object? value);
        return value;
    }

    private static object? LookupInTable(object?[] arguments, IFormulaContext context, bool vertical)
    {
        object? lookup = arguments[0];
        if (arguments[1] is not FormulaRange range)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        int index = (int)FormulaValues.ToNumber(arguments[2]);
        bool approximate = arguments.Length == 4 ? FormulaValues.ToBoolean(arguments[3]) : true;
        int maxIndex = vertical ? (range.LastColumn - range.FirstColumn + 1) : (range.LastRow - range.FirstRow + 1);
        int count = vertical ? (range.LastRow - range.FirstRow + 1) : (range.LastColumn - range.FirstColumn + 1);
        if (index < 1 || index > maxIndex)
        {
            throw new FormulaErrorException(FormulaError.Reference);
        }

        int best = -1;
        for (int i = 0; i < count; i++)
        {
            int row = vertical ? range.FirstRow + i : range.FirstRow;
            int column = vertical ? range.FirstColumn : range.FirstColumn + i;
            context.TryGetCellValue(range.SheetName, row, column, out object? value);
            int cmp = CompareLookup(value, lookup);
            if (cmp == 0)
            {
                best = i;
                break;
            }

            if (approximate)
            {
                if (cmp < 0)
                {
                    best = i;
                }
                else
                {
                    break;
                }
            }
        }

        if (best < 0)
        {
            throw new FormulaErrorException(FormulaError.NotAvailable);
        }

        int resultRow = vertical ? range.FirstRow + best : range.FirstRow + index - 1;
        int resultColumn = vertical ? range.FirstColumn + index - 1 : range.FirstColumn + best;
        context.TryGetCellValue(range.SheetName, resultRow, resultColumn, out object? result);
        return result;
    }

    private static int CompareLookup(object? left, object? right)
    {
        if (left is double ln && right is double rn)
        {
            return ln.CompareTo(rn);
        }

        if (left is string ls && right is string rs)
        {
            return string.Compare(ls, rs, StringComparison.OrdinalIgnoreCase);
        }

        if (left is bool lb && right is bool rb)
        {
            return lb.CompareTo(rb);
        }

        // Different types: numbers < text < bool in Excel; keep simple ordering.
        return LookupOrder(left).CompareTo(LookupOrder(right));
    }

    private static int LookupOrder(object? value) => value switch
    {
        double => 0,
        string => 1,
        bool => 2,
        _ => -1,
    };

    private static List<(FormulaRange Range, Func<object?, bool> Matches)> ReadCriteriaPairs(object?[] arguments, int start, IFormulaContext context)
    {
        List<(FormulaRange Range, Func<object?, bool> Matches)> pairs = [];
        for (int i = start; i < arguments.Length; i += 2)
        {
            if (arguments[i] is not FormulaRange range)
            {
                throw new FormulaErrorException(FormulaError.Value);
            }

            pairs.Add((range, CreateCriteria(arguments[i + 1])));
        }

        if (pairs.Count == 0)
        {
            throw new FormulaErrorException(FormulaError.Value);
        }

        FormulaRange first = pairs[0].Range;
        foreach ((FormulaRange range, _) in pairs)
        {
            if (range.LastRow - range.FirstRow != first.LastRow - first.FirstRow
                || range.LastColumn - range.FirstColumn != first.LastColumn - first.FirstColumn)
            {
                throw new FormulaErrorException(FormulaError.Value);
            }
        }

        return pairs;
    }

    private static int CountMatching(List<(FormulaRange Range, Func<object?, bool> Matches)> criteria, IFormulaContext context)
    {
        FormulaRange first = criteria[0].Range;
        int count = 0;
        for (int rowOffset = 0; rowOffset <= first.LastRow - first.FirstRow; rowOffset++)
        {
            for (int columnOffset = 0; columnOffset <= first.LastColumn - first.FirstColumn; columnOffset++)
            {
                if (MatchesAll(criteria, rowOffset, columnOffset, context))
                {
                    count++;
                }
            }
        }

        return count;
    }

    private static double SumMatching(FormulaRange target, List<(FormulaRange Range, Func<object?, bool> Matches)> criteria, IFormulaContext context, out int count)
    {
        FormulaRange first = criteria[0].Range;
        double sum = 0d;
        count = 0;
        for (int rowOffset = 0; rowOffset <= first.LastRow - first.FirstRow; rowOffset++)
        {
            for (int columnOffset = 0; columnOffset <= first.LastColumn - first.FirstColumn; columnOffset++)
            {
                if (!MatchesAll(criteria, rowOffset, columnOffset, context))
                {
                    continue;
                }

                int row = target.FirstRow + rowOffset;
                int column = target.FirstColumn + columnOffset;
                if (row > target.LastRow || column > target.LastColumn)
                {
                    continue;
                }

                context.TryGetCellValue(target.SheetName, row, column, out object? value);
                if (value is double number)
                {
                    sum += number;
                    count++;
                }
            }
        }

        return sum;
    }

    private static bool MatchesAll(List<(FormulaRange Range, Func<object?, bool> Matches)> criteria, int rowOffset, int columnOffset, IFormulaContext context)
    {
        foreach ((FormulaRange range, Func<object?, bool> matches) in criteria)
        {
            context.TryGetCellValue(range.SheetName, range.FirstRow + rowOffset, range.FirstColumn + columnOffset, out object? candidate);
            if (!matches(candidate))
            {
                return false;
            }
        }

        return true;
    }

    private static Func<object?, bool> CreateCriteria(object? criteria)
    {
        if (criteria is double or bool)
        {
            double expected = FormulaValues.ToNumber(criteria);
            return value => value is double number && number == expected;
        }

        if (criteria is not string text)
        {
            return _ => false;
        }

        string op = "=";
        string operand = text;
        if (text.StartsWith("<>", StringComparison.Ordinal))
        {
            op = "<>";
            operand = text[2..];
        }
        else if (text.StartsWith(">=", StringComparison.Ordinal))
        {
            op = ">=";
            operand = text[2..];
        }
        else if (text.StartsWith("<=", StringComparison.Ordinal))
        {
            op = "<=";
            operand = text[2..];
        }
        else if (text.StartsWith('>'))
        {
            op = ">";
            operand = text[1..];
        }
        else if (text.StartsWith('<'))
        {
            op = "<";
            operand = text[1..];
        }
        else if (text.StartsWith('='))
        {
            op = "=";
            operand = text[1..];
        }

        if (double.TryParse(operand, NumberStyles.Float, CultureInfo.InvariantCulture, out double numeric))
        {
            return value => value is double number && Compare(number, numeric, op);
        }

        if (bool.TryParse(operand, out bool boolValue))
        {
            return value => value is bool b && CompareBool(b, boolValue, op);
        }

        return value => value is string s && CompareText(s, operand, op);
    }

    private static bool Compare(double left, double right, string op) => op switch
    {
        "=" => left == right,
        "<>" => left != right,
        ">" => left > right,
        "<" => left < right,
        ">=" => left >= right,
        "<=" => left <= right,
        _ => false,
    };

    private static bool CompareBool(bool left, bool right, string op) => op switch
    {
        "=" => left == right,
        "<>" => left != right,
        _ => false,
    };

    private static bool CompareText(string left, string right, string op)
    {
        if (op is "=" or "<>" && (right.Contains('*') || right.Contains('?')))
        {
            bool match = MatchWildcard(left.AsSpan(), right.AsSpan());
            return op == "=" ? match : !match;
        }

        int cmp = string.Compare(left, right, StringComparison.OrdinalIgnoreCase);
        return op switch
        {
            "=" => cmp == 0,
            "<>" => cmp != 0,
            ">" => cmp > 0,
            "<" => cmp < 0,
            ">=" => cmp >= 0,
            "<=" => cmp <= 0,
            _ => false,
        };
    }

    private static bool MatchWildcard(ReadOnlySpan<char> text, ReadOnlySpan<char> pattern)
    {
        int t = 0;
        int p = 0;
        int starText = -1;
        int starPattern = -1;
        while (t < text.Length)
        {
            if (p < pattern.Length && (pattern[p] == '?' || char.ToUpperInvariant(pattern[p]) == char.ToUpperInvariant(text[t])))
            {
                t++;
                p++;
                continue;
            }

            if (p < pattern.Length && pattern[p] == '*')
            {
                starPattern = p++;
                starText = t;
                continue;
            }

            if (starPattern >= 0)
            {
                p = starPattern + 1;
                t = ++starText;
                continue;
            }

            return false;
        }

        while (p < pattern.Length && pattern[p] == '*')
        {
            p++;
        }

        return p == pattern.Length;
    }
}
