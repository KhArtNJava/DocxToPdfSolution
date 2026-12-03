using System.Text;

namespace DocxToPdf.Html;

/// <summary>
/// Часть MHTML-архива (RFC 2557) для записи: тип содержимого, кодировка,
/// адрес ресурса (Content-Location / Content-ID) и тело.
/// </summary>
public sealed class MhtmlPart
{
    /// <summary>Тип содержимого (text/html, image/png …).</summary>
    public string ContentType = "text/html";
    /// <summary>Параметр charset в Content-Type (для текстовых частей).</summary>
    public string? Charset;
    /// <summary>Content-Transfer-Encoding: quoted-printable, base64 или 7bit; null — заголовок не выводится.</summary>
    public string? Encoding;
    /// <summary>Content-Location: адрес ресурса (URL).</summary>
    public string? Location;
    /// <summary>Content-ID: ресурс ссылается из разметки как <c>cid:…</c>.</summary>
    public string? ContentId;
    /// <summary>Тело части (в уже выбранной кодировке).</summary>
    public byte[] Data = [];
}

/// <summary>
/// Запись MHTML-архива (RFC 2557, «веб-страница, один файл»): MIME-сообщение multipart/related,
/// части адресуются по Content-Location и Content-ID. Результат читают Word, браузеры и
/// <see cref="MhtmlArchive"/> (тот же формат, что и у «Сохранить как: веб-страница, один файл» в Word).
/// </summary>
public sealed class MhtmlWriter
{
    /// <summary>Граница multipart (RFC 2046).</summary>
    public const string Boundary = "----=_NextPart_MIME";

    /// <summary>Части архива в порядке вывода (обычно сначала HTML-страница, потом ресурсы).</summary>
    public List<MhtmlPart> Parts { get; } = [];
    /// <summary>Дополнительные верхнеуровневые заголовки (Subject, Content-Location, X-…) — выводятся после MIME-Version и Content-Type.</summary>
    public List<(string Name, string Value)> Headers { get; } = [];

    /// <summary>Собирает архив в байты (концы строк CRLF, как в RFC 822).</summary>
    public byte[] Build()
    {
        var m = new MemoryStream();
        Line(m, "MIME-Version: 1.0");
        Line(m, "Content-Type: multipart/related; boundary=\"" + Boundary + "\"");
        foreach (var (name, value) in Headers) Line(m, name + ": " + value);
        Line(m, "");
        foreach (var p in Parts)
        {
            Line(m, "--" + Boundary);
            Line(m, "Content-Type: " + p.ContentType + (p.Charset != null ? "; charset=\"" + p.Charset + "\"" : ""));
            if (p.Encoding != null) Line(m, "Content-Transfer-Encoding: " + p.Encoding);
            if (p.Location != null) Line(m, "Content-Location: " + p.Location);
            if (p.ContentId != null) Line(m, "Content-ID: <" + p.ContentId + ">");
            Line(m, "");
            m.Write(p.Data);
            Line(m, "");
        }
        Line(m, "--" + Boundary + "--");
        return m.ToArray();
    }

    /// <summary>Записывает архив в файл <paramref name="path"/>.</summary>
    public void Save(string path) => File.WriteAllBytes(path, Build());

    /// <summary>Текст в quoted-printable (UTF-8): строки не длиннее 76 байт, мягкие переносы, не-PASCII-байты — <c>=XX</c>.</summary>
    public static byte[] QuotedPrintable(string text)
    {
        var d = Encoding.UTF8.GetBytes(text);
        var m = new MemoryStream(d.Length + 64);
        int line = 0;
        void SoftBreak()
        {
            m.WriteByte((byte)'='); m.WriteByte((byte)'\r'); m.WriteByte((byte)'\n');
            line = 0;
        }
        for (int i = 0; i < d.Length; i++)
        {
            byte b = d[i];
            if (b == '\r')
            {
                if (i + 1 < d.Length && d[i + 1] == '\n') { m.WriteByte((byte)'\r'); m.WriteByte((byte)'\n'); i++; line = 0; }
                else { if (line > 69) SoftBreak(); m.WriteByte((byte)'='); m.WriteByte((byte)'0'); m.WriteByte((byte)'D'); line += 3; }
                continue;
            }
            if (b == '\n') { m.WriteByte((byte)'\n'); line = 0; continue; }
            if (b is >= 33 and <= 126 && b != (byte)'=')
            {
                if (line >= 72) SoftBreak();
                m.WriteByte(b); line++;
            }
            else
            {
                if (line >= 69) SoftBreak();
                m.WriteByte((byte)'='); m.WriteByte(HexUp(b >> 4)); m.WriteByte(HexUp(b & 15)); line += 3;
            }
        }
        return m.ToArray();
    }

    /// <summary>Двоичные данные в base64 (строки не длиннее 76 символов, CRLF).</summary>
    public static byte[] Base64(byte[] data)
    {
        string s = Convert.ToBase64String(data);
        var m = new MemoryStream(s.Length + 32);
        int start = 0;
        while (start < s.Length)
        {
            int len = Math.Min(76, s.Length - start);
            m.Write(Encoding.ASCII.GetBytes(s, start, len));
            start += len;
            if (start < s.Length) { m.WriteByte((byte)'\r'); m.WriteByte((byte)'\n'); }
        }
        return m.ToArray();
    }

    static byte HexUp(int v) => (byte)(v < 10 ? '0' + v : 'A' + v - 10);

    static void Line(MemoryStream m, string s)
    {
        m.Write(Encoding.Latin1.GetBytes(s));
        m.WriteByte((byte)'\r');
        m.WriteByte((byte)'\n');
    }
}
