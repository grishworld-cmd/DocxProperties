using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace DocxProperties;

// The lexer preserves lexemes for strings and names. Streams are represented by byte slices.
internal abstract record PdfValue;
internal sealed record PdfAtom(string Raw, string? Name = null) : PdfValue;
internal sealed record PdfReference(int Number, int Generation) : PdfValue;
internal sealed record PdfArray(List<PdfValue> Values) : PdfValue;
internal sealed record PdfField(PdfAtom Key, PdfValue Value);
internal sealed record PdfDictionary(List<PdfField> Fields) : PdfValue
{
    /// <summary>Finds a decoded dictionary key, including names escaped as #xx.</summary>
    internal PdfValue? Get(string key)
    {
        foreach (PdfField field in Fields)
            if (field.Key.Name == key)
                return field.Value;
        return null;
    }

    internal bool IsName(string key, string name) => Get(key) is PdfAtom atom && atom.Name == name;
}
internal sealed record PdfStream(PdfDictionary Properties, ArraySegment<byte> Bytes) : PdfValue;

/// <summary>Bounded reader for the PDF object grammar. It never interprets page content streams.</summary>
internal sealed class PdfSyntax
{
    internal static readonly Encoding BytesEncoding = Encoding.GetEncoding(28591);
    private readonly byte[] bytes;
    private readonly int end;
    internal int Position { get; private set; }

    internal PdfSyntax(byte[] bytes, int start, int? end = null)
    {
        this.bytes = bytes;
        this.end = end ?? bytes.Length;
        Position = start;
        if (start < 0 || start > this.end || this.end > bytes.Length)
            throw Invalid();
    }

    /// <summary>Reports a malformed or unsupported PDF without guessing its object boundaries.</summary>
    internal static InvalidDataException Invalid() => new("PDF 的文件结构不完整或不受支持。");

    internal static bool IsSpace(byte value) => value == 0 || value == 9 || value == 10 || value == 12 || value == 13 || value == 32;

    private static bool IsDelimiter(byte value) => value == '(' || value == ')' || value == '<' || value == '>'
        || value == '[' || value == ']' || value == '{' || value == '}' || value == '/' || value == '%';

    /// <summary>Skips PDF whitespace and end-of-line comments.</summary>
    internal void Skip()
    {
        while (Position < end)
        {
            if (IsSpace(bytes[Position]))
                Position++;
            else if (bytes[Position] == '%')
            {
                while (Position < end && bytes[Position] != '\n' && bytes[Position] != '\r')
                    Position++;
            }
            else
                return;
        }
    }

    /// <summary>Reads a bare word or number.</summary>
    internal string Word()
    {
        Skip();
        int mark = Position;
        while (Position < end && !IsSpace(bytes[Position]) && !IsDelimiter(bytes[Position]))
            Position++;
        if (mark == Position || Position - mark > 128)
            throw Invalid();
        return Text(mark);
    }

    /// <summary>Consumes an exact keyword if present while leaving other tokens untouched.</summary>
    internal bool Take(string keyword)
    {
        int mark = Position;
        Skip();
        bool matches = keyword.Length <= end - Position;
        for (int i = 0; matches && i < keyword.Length; i++)
            matches = bytes[Position + i] == keyword[i];
        int next = Position + keyword.Length;
        if (matches && (next == end || IsSpace(bytes[next]) || IsDelimiter(bytes[next])))
        {
            Position = next;
            return true;
        }
        Position = mark;
        return false;
    }

    internal void Expect(string keyword)
    {
        if (!Take(keyword))
            throw Invalid();
    }

    internal int Integer() => Integer(Word());

    internal static int Integer(string token)
    {
        if (!int.TryParse(token, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int result))
            throw Invalid();
        return result;
    }

    internal static int Integer(PdfValue? value) => value is PdfAtom atom && atom.Name is null
        ? Integer(atom.Raw) : throw Invalid();

    /// <summary>Reads the literal stream bytes given a validated /Length.</summary>
    internal ArraySegment<byte> StreamBytes(int length)
    {
        // Only horizontal space may precede the required end of line after the keyword.
        while (Position < end && (bytes[Position] == 32 || bytes[Position] == 9))
            Position++;
        if (Position == end)
            throw Invalid();
        if (bytes[Position] == '\r')
        {
            Position++;
            if (Position < end && bytes[Position] == '\n')
                Position++;
        }
        else if (bytes[Position++] != '\n')
            throw Invalid();
        if (length < 0 || length > end - Position)
            throw Invalid();
        var result = new ArraySegment<byte>(bytes, Position, length);
        Position += length;
        Expect("endstream");
        return result;
    }

    /// <summary>Parses a single PDF value and validates container and string delimiters.</summary>
    internal PdfValue Value(int depth = 0)
    {
        if (depth > 128)
            throw Invalid();
        Skip();
        if (Position >= end)
            throw Invalid();

        switch ((char)bytes[Position])
        {
            case '/':
                return Name();
            case '(':
                return Literal();
            case '<':
                if (Position + 1 < end && bytes[Position + 1] == '<')
                    return Dictionary(depth);
                return HexString();
            case '[':
                Position++;
                var values = new List<PdfValue>();
                while (!TakeDelimiter(']'))
                {
                    if (values.Count >= 1_000_000)
                        throw Invalid();
                    values.Add(Value(depth + 1));
                }
                return new PdfArray(values);
        }

        string token = Word();
        if (token == "null" || token == "true" || token == "false")
            return new PdfAtom(token);
        if (!IsNumber(token))
            throw Invalid();
        if (int.TryParse(token, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int number) && number > 0)
        {
            int mark = Position;
            if (TryUnsigned(out int generation) && Take("R"))
            {
                if (generation > 65535)
                    throw Invalid();
                return new PdfReference(number, generation);
            }
            Position = mark;
        }
        return new PdfAtom(token);
    }

    private PdfDictionary Dictionary(int depth)
    {
        Position += 2;
        var fields = new List<PdfField>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        while (true)
        {
            Skip();
            if (Position + 1 < end && bytes[Position] == '>' && bytes[Position + 1] == '>')
            {
                Position += 2;
                return new PdfDictionary(fields);
            }
            PdfAtom key = Name();
            if (!names.Add(key.Name!) || fields.Count >= 100_000)
                throw Invalid();
            fields.Add(new PdfField(key, Value(depth + 1)));
        }
    }

    private PdfAtom Name()
    {
        if (Position >= end || bytes[Position] != '/')
            throw Invalid();
        int mark = Position++;
        while (Position < end && !IsSpace(bytes[Position]) && !IsDelimiter(bytes[Position]))
            Position++;
        if (Position - mark > 4096)
            throw Invalid();
        string raw = Text(mark);
        if (raw.IndexOf('#') < 0)
            return new PdfAtom(raw, raw.Substring(1));
        var decoded = new StringBuilder(raw.Length - 1);
        for (int i = 1; i < raw.Length; i++)
        {
            if (raw[i] == '#' && i + 2 < raw.Length && TryHex(raw[i + 1], out int high) && TryHex(raw[i + 2], out int low))
            {
                decoded.Append((char)(high * 16 + low));
                i += 2;
            }
            else
                decoded.Append(raw[i]);
        }
        return new PdfAtom(raw, decoded.ToString());
    }

    private PdfAtom Literal()
    {
        int mark = Position++;
        int levels = 1;
        while (Position < end)
        {
            byte value = bytes[Position++];
            if (value == '\\')
            {
                if (Position < end)
                    Position++;
            }
            else if (value == '(')
                levels++;
            else if (value == ')' && --levels == 0)
                return new PdfAtom(Text(mark));
        }
        throw Invalid();
    }

    private PdfAtom HexString()
    {
        int mark = Position++;
        while (Position < end)
        {
            byte value = bytes[Position++];
            if (value == '>')
                return new PdfAtom(Text(mark));
            if (!IsSpace(value) && !TryHex((char)value, out _))
                throw Invalid();
        }
        throw Invalid();
    }

    private bool TakeDelimiter(char delimiter)
    {
        Skip();
        if (Position >= end || bytes[Position] != delimiter)
            return false;
        Position++;
        return true;
    }

    private bool TryUnsigned(out int result)
    {
        Skip();
        int mark = Position;
        while (Position < end && bytes[Position] >= '0' && bytes[Position] <= '9')
            Position++;
        result = 0;
        return Position != mark && (Position == end || IsSpace(bytes[Position]) || IsDelimiter(bytes[Position]))
            && int.TryParse(Text(mark), NumberStyles.None, CultureInfo.InvariantCulture, out result);
    }

    private string Text(int mark) => BytesEncoding.GetString(bytes, mark, Position - mark);

    private static bool IsNumber(string token)
    {
        bool digit = false;
        bool decimalPoint = false;
        int start = token[0] == '+' || token[0] == '-' ? 1 : 0;
        for (int i = start; i < token.Length; i++)
        {
            char ch = token[i];
            if (ch >= '0' && ch <= '9') digit = true;
            else if (ch == '.' && !decimalPoint) decimalPoint = true;
            else return false;
        }
        return digit;
    }

    internal static bool TryHex(char ch, out int value)
    {
        if (ch >= '0' && ch <= '9') value = ch - '0';
        else if (ch >= 'A' && ch <= 'F') value = ch - 'A' + 10;
        else if (ch >= 'a' && ch <= 'f') value = ch - 'a' + 10;
        else { value = 0; return false; }
        return true;
    }
}
