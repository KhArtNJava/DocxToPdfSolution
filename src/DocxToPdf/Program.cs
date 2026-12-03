using System.Diagnostics;
using DocxToPdf.Docx;
using DocxToPdf.Fonts;
using DocxToPdf.Html;
using DocxToPdf.Layout;
using DocxToPdf.Pdf;

namespace DocxToPdf;

/// <summary>Точка входа библиотеки: конвертация документа в PDF.</summary>
public static class Converter
{
    /// <summary>Конвертирует DOCX-, ODT-, RTF-, HTML- или MHTML-файл в PDF (формат определяется по содержимому).</summary>
    /// <param name="input">Путь к исходному файлу (.docx/.docm/.dotx, .odt/.ott/.fodt, .rtf, .html/.htm, .mht/.mhtml).</param>
    /// <param name="output">Путь к создаваемому PDF.</param>
    /// <param name="fonts">Шрифты (см. <see cref="FontManager"/>).</param>
    /// <param name="htmlOptions">Настройки для HTML и MHTML (размер страницы, поля, номера страниц) или null.</param>
    /// <param name="docxOptions">Настройки для DOCX, ODT и RTF (исправления, примечания) или null.</param>
    /// <returns>Число страниц в PDF.</returns>
    /// <exception cref="NotSupportedException">Формат файла не поддерживается (например, таблица или презентация OpenDocument).</exception>
    /// <remarks>Метод можно вызывать из разных потоков: конвертации выполняются по очереди (общие кэши шрифтов и словарей).</remarks>
    public static int Convert(string input, string output, FontManager fonts, HtmlOptions? htmlOptions = null, DocxOptions? docxOptions = null)
    {
        lock (Gate) return ConvertCore(input, output, fonts, htmlOptions, docxOptions);
    }

    static readonly object Gate = new();

    /// <summary>Конвертирует DOCX-файл в MHTML (текст «веб-страница, один файл», RFC 2557) без вёрстки в PDF.</summary>
    /// <param name="input">Путь к DOCX (.docx/.docm/.dotx).</param>
    /// <param name="output">Путь к создаваемому MHTML (.mht/.mhtml).</param>
    /// <param name="docxOptions">Настройки DOCX (исправления, примечания) или null.</param>
    public static void ConvertMhtml(string input, string output, DocxOptions? docxOptions = null)
        => DocxToMhtml.Convert(input, output, docxOptions);

    static int ConvertCore(string input, string output, FontManager fonts, HtmlOptions? htmlOptions, DocxOptions? docxOptions)
    {
        if (IsZip(input) && Odt.OdtReader.OtherOdfKind(input) is { } kind)
            throw new NotSupportedException($"документ OpenDocument типа «{kind}» не поддерживается (поддерживаются текстовые документы .odt/.ott/.fodt)");
        var doc = Rtf.RtfReader.IsRtf(input) ? Rtf.RtfReader.Read(input, docxOptions)
            : Odt.OdtReader.IsOdt(input) ? Odt.OdtReader.Read(input, docxOptions)
            : IsZip(input) ? DocxReader.Read(input, docxOptions) : HtmlReader.Read(input, fonts, htmlOptions);
        var ctx = new LayoutContext(doc, fonts);
        // Объекты с обтеканием, привязанные к странице/полям, уточняются повторной вёрсткой (до 4 проходов)
        var paginator = new Paginator(ctx);
        var pages = paginator.Run();
        for (int pass = 0; pass < 3 && paginator.ApplyFloatAdjustments(); pass++)
        {
            paginator = new Paginator(ctx);
            pages = paginator.Run();
        }
        var pdf = new PdfDocument { Title = doc.Title, Author = doc.Author, Subject = doc.Subject, FontManager = fonts };
        Paginator.Render(pages, pdf, paginator.Destinations);
        foreach (var (name, (page, x, y)) in paginator.Destinations) pdf.Destinations[name] = (page, x, y);
        pdf.Save(output);
        return pages.Count;
    }

    internal static bool IsZip(string path)
    {
        using var fs = File.OpenRead(path);
        return fs.ReadByte() == 'P' && fs.ReadByte() == 'K';
    }
}

public static class Program
{
    public static int Main(string[] args)
    {
        var inputs = new List<string>();
        var fontDirs = new List<string>();
        string? output = null;
        var html = new HtmlOptions();
        var docx = new DocxOptions();
        for (int i = 0; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "-o" or "--output" when i + 1 < args.Length: output = args[++i]; break;
                case "--fonts" when i + 1 < args.Length: fontDirs.Add(args[++i]); break;
                case "--page-size" when i + 1 < args.Length:
                    (html.PageWidth, html.PageHeight) = args[++i].ToLowerInvariant() switch
                    {
                        "a3" => (841.9, 1190.6), "a5" => (419.5, 595.3), "letter" => (612.0, 792.0), "legal" => (612.0, 1008.0), _ => (595.3, 841.9)
                    };
                    break;
                case "--landscape": html.Landscape = true; break;
                case "--margin" when i + 1 < args.Length:
                    if (double.TryParse(args[++i], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var mm))
                        html.MarginTop = html.MarginBottom = html.MarginLeft = html.MarginRight = mm * 72 / 25.4;
                    break;
                case "--page-numbers": html.PageNumbers = true; break;
                case "--no-remote": html.AllowRemote = false; break;
                case "--revisions" when i + 1 < args.Length: docx.Revisions = args[++i].ToLowerInvariant(); break;
                case "--comments" when i + 1 < args.Length: docx.Comments = args[++i].ToLowerInvariant(); break;
                case "-h" or "--help": PrintUsage(); return 0;
                default: inputs.Add(args[i]); break;
            }
        }
        if (inputs.Count == 0) { PrintUsage(); return 1; }
        if (output != null && inputs.Count > 1 && !Directory.Exists(output))
        {
            Console.Error.WriteLine("При нескольких входных файлах -o должен указывать на существующий каталог.");
            return 1;
        }

        FontManager fonts;
        try { fonts = new FontManager(fontDirs); }
        catch (Exception e) { Console.Error.WriteLine("Ошибка: " + e.Message); return 2; }

        int failed = 0;
        foreach (var input in inputs)
        {
            string? forcedExt = output is { } o && !Directory.Exists(o) ? Path.GetExtension(o).ToLowerInvariant() : ".pdf";
            bool toMhtml = forcedExt is ".mht" or ".mhtml";
            string target = output == null
                ? Path.ChangeExtension(input, ".pdf")
                : Directory.Exists(output) ? Path.Combine(output, Path.GetFileNameWithoutExtension(input) + forcedExt!) : output;
            if (string.Equals(Path.GetFullPath(input), Path.GetFullPath(target), StringComparison.Ordinal))
            {
                failed++;
                Console.Error.WriteLine($"{input}: ошибка: выходной файл совпадает с входным");
                continue;
            }
            var sw = Stopwatch.StartNew();
            try
            {
                if (toMhtml)
                {
                    if (!Converter.IsZip(input)) throw new NotSupportedException("экспорт в MHTML поддерживается только для DOCX");
                    Converter.ConvertMhtml(input, target, docx);
                    Console.WriteLine($"{input} -> {target}: MHTML, {sw.ElapsedMilliseconds} мс");
                }
                else
                {
                    int pages = Converter.Convert(input, target, fonts, html, docx);
                    Console.WriteLine($"{input} -> {target}: {pages} стр., {sw.ElapsedMilliseconds} мс");
                }
            }
            catch (Exception e)
            {
                failed++;
                Console.Error.WriteLine($"{input}: ошибка: {e.Message}");
#if DEBUG
                Console.Error.WriteLine(e);
#endif
            }
        }
        return failed == 0 ? 0 : 3;
    }

    static void PrintUsage()
    {
        Console.WriteLine("""
            docx2pdf — конвертер DOCX, ODT, RTF, HTML и MHTML в PDF и DOCX в MHTML, без сторонних библиотек

            Использование:
              docx2pdf <файл.docx|файл.odt|файл.rtf|файл.html|файл.mht> [ещё ...] [-o <выход.pdf | каталог>] [опции]

            Опции:
              -o, --output     Выходной PDF (или каталог для нескольких файлов).
                               По умолчанию — рядом с исходным файлом.
                               DOCX: расширение .mht/.mhtml у выходного файла — экспорт в MHTML
                               (текстовый формат «веб-страница, один файл» RFC 2557, читаемый Word).
              --fonts <dir>    Дополнительный каталог со шрифтами TTF/OTF/TTC (можно несколько раз).

            Только для DOCX, ODT и RTF:
              --revisions <auto|final|markup>   Исправления: как в настройках документа (по умолчанию — с разметкой),
                               итоговый вид или с разметкой (вставки, удаления, черта на поле).
              --comments <auto|balloons|end|none>   Примечания: выноски на правом поле (если поле ≥ 2,5 см),
                               список в конце документа или не выводить.

            Только для HTML и MHTML (CSS @page имеет приоритет):
              --page-size <A3|A4|A5|Letter|Legal>   Размер страницы (по умолчанию A4).
              --landscape      Альбомная ориентация.
              --margin <мм>    Поля страницы в миллиметрах (по умолчанию 20).
              --page-numbers   Номера страниц внизу ("1 / 5").
              --no-remote      Не загружать картинки и стили по http(s).
            """);
    }
}
