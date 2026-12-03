using System.Globalization;
using System.Text;
using DocxToPdf.Html;

namespace DocxToPdf.Docx;

/// <summary>
/// Конвертация DOCX в MHTML («веб-страница, один файл», RFC 2557) — формат, который Word выдаёт
/// в «Сохранить как: веб-страница, один файл»: HTML-страница + ресурсы (картинки) как части
/// MIME-архива, адресуемые по <c>cid:</c>. Результат читают Word, браузеры и собственный
/// <see cref="MhtmlArchive"/> (MHTML → PDF). Оформление — inline-CSS (пункты), размеры как в модели.
/// </summary>
public static class DocxToMhtml
{
    /// <summary>
    /// Конвертирует файл DOCX в файл MHTML (.mht/.mhtml).
    /// <paramref name="options"/> — те же настройки исправлений и примечаний, что и для PDF.
    /// </summary>
    public static void Convert(string docx, string outputMht, DocxOptions? options = null)
        => Write(DocxReader.Read(docx, options), outputMht);

    /// <summary>Записывает уже прочитанный документ в MHTML в файл <paramref name="output"/>.</summary>
    public static void Write(DocxDocument doc, string output) => new Writer(doc).Save(output);

    /// <summary>Вывод модели документа в HTML и MIME-части архива.</summary>
    sealed class Writer
    {
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        const string NL = "\r\n";

        readonly DocxDocument _doc;
        readonly StringBuilder _html = new();
        readonly List<Resource> _resources = [];
        readonly Dictionary<string, string> _mediaIds = new(StringComparer.OrdinalIgnoreCase);
        readonly List<(string Mark, List<Block> Blocks)> _footnotes = [];
        readonly List<CommentInfo> _comments = [];
        int _mediaN;

        record Resource(string Cid, string Type, byte[] Data);

        public Writer(DocxDocument doc) { _doc = doc; }

        // ============================ документ ============================

        void BuildHtml()
        {
            _html.Append("<html xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns=\"http://www.w3.org/TR/REC-html40\">" + NL);
            _html.Append("<head>" + NL);
            _html.Append("<meta http-equiv=\"Content-Type\" content=\"text/html; charset=utf-8\">" + NL);
            _html.Append("<meta name=ProgId content=Word.Document>" + NL);
            _html.Append("<meta name=Generator content=docx2pdf>" + NL);
            _html.Append("<meta name=Originator content=docx2pdf>" + NL);
            if (!string.IsNullOrEmpty(_doc.Title)) _html.Append("<title>").Append(Esc(_doc.Title!)).Append("</title>" + NL);
            _html.Append("<style>" + NL);
            if (_doc.Sections.Count > 0)
            {
                // Первый раздел — безымянная @page (её понимают и Word, и собственные HTML-чтение);
                // остальные — именованные страницы (размер/поля/рамка могут отличаться).
                _html.Append("@page { ").Append(PageCss(_doc.Sections[0].Props)).Append(" }" + NL);
                for (int i = 1; i < _doc.Sections.Count; i++)
                {
                    _html.Append("@page sec" + i + " { ").Append(PageCss(_doc.Sections[i].Props)).Append(" }" + NL);
                    _html.Append("div.sec" + i + " { page:sec" + i + "; }" + NL);
                }
            }
            if (_doc.Background != null) _html.Append("body { background-color:").Append(Color(_doc.Background.Value)).Append("; }" + NL);
            _html.Append("table { border-collapse:collapse; border-spacing:0; }" + NL);
            _html.Append("</style>" + NL);
            _html.Append("</head>" + NL);
            _html.Append("<body>" + NL);
            for (int i = 0; i < _doc.Sections.Count; i++)
            {
                var sec = _doc.Sections[i];
                if (i > 0 && (sec.Props.Type ?? "nextPage") != "continuous")
                    _html.Append("<div style=\"page-break-before:always\"></div>" + NL);
                _html.Append("<div class=\"").Append(i == 0 ? "WordSection1" : "sec" + i).Append('"');
                if (sec.Props.Columns > 1)
                    _html.Append(" style=\"column-count:").Append(sec.Props.Columns).Append(";column-gap:").Append(N(sec.Props.ColumnSpace)).Append("pt\"");
                _html.Append(">" + NL);
                // Колонтитулы — все существующие варианты раздела (как у Word): выбор «первой/чётной»
                // страницы делает Word при печати; собственный HTML-чтение показывает их в начале раздела.
                HeaderFooter(sec.Props.HeaderFirst, "header");
                HeaderFooter(sec.Props.HeaderEven, "header");
                HeaderFooter(sec.Props.HeaderDefault, "header");
                foreach (var b in sec.Blocks) RenderBlock(b);
                HeaderFooter(sec.Props.FooterFirst, "footer");
                HeaderFooter(sec.Props.FooterEven, "footer");
                HeaderFooter(sec.Props.FooterDefault, "footer");
                _html.Append("</div>" + NL);
            }
            EndNotes();
            _html.Append("</body>" + NL);
            _html.Append("</html>" + NL);
        }

        /// <summary>Колонтитул: у Word — <c>mso-element:header|footer</c>, в браузере — просто блок в теле.</summary>
        void HeaderFooter(HeaderFooter? hf, string kind)
        {
            if (hf == null || hf.Blocks.Count == 0) return;
            _html.Append("<div style=\"mso-element:").Append(kind).Append("\">" + NL);
            foreach (var b in hf.Blocks) RenderBlock(b);
            _html.Append("</div>" + NL);
        }

        /// <summary>Сноски и примечания — списком в конце (в MHTML нет «низа страницы»).</summary>
        void EndNotes()
        {
            if (_footnotes.Count > 0)
            {
                _html.Append("<div style=\"page-break-before:always\"></div>" + NL);
                foreach (var (mark, blocks) in _footnotes)
                    _html.Append("<p style=\"margin:0\"><span style=\"vertical-align:super;font-size:75%\">")
                         .Append(Esc(mark)).Append("</span>&nbsp;").Append(NotesText(blocks)).Append("</p>" + NL);
            }
            if (_comments.Count > 0)
            {
                _html.Append("<div style=\"page-break-before:always\"></div>" + NL);
                _html.Append("<p style=\"margin:12pt 0 6pt\"><b>Примечания</b></p>" + NL);
                foreach (var c in _comments)
                    _html.Append("<p style=\"margin:0 0 6pt\"><span style=\"vertical-align:super;font-size:75%\">")
                         .Append(c.Number).Append("</span>&nbsp;<b>").Append(Esc(c.Author)).Append(":</b> ")
                         .Append(NotesText(c.Blocks)).Append("</p>" + NL);
            }
        }

        static string NotesText(List<Block> blocks) =>
            string.Join(" ", blocks.Select(TextOf).Where(t => t.Length > 0)).Trim();

        static string TextOf(Block b) => b switch
        {
            Paragraph p => string.Concat(p.Inlines.Select(i => i switch
            {
                TextInline t => t.Text,
                BreakInline bk => bk.Kind == BreakKind.Line ? " " : "",
                FieldInline f => f.Cached ?? "",
                FootnoteInline fn => fn.Mark,
                _ => ""
            })),
            _ => ""
        };

        // ============================ блоки ============================

        void RenderBlock(Block b)
        {
            switch (b)
            {
                case MasonryBlock m: Table(m); break;
                case FlexLinesBlock fl: foreach (var t in fl.Lines) Table(t); break;
                case Table t: Table(t); break;
                case Paragraph p: Para(p); break;
                case FloatBlock f: Float(f); break;
                case PositionedBlock pb: Positioned(pb); break;
                // Преобразование (в т.ч. 3D) в HTML не выражается — содержимое выводится без него
                case TransformBlock tb: foreach (var inner in tb.Blocks) RenderBlock(inner); break;
                default: break;   // служебные блоки (AnchorBlock, AnchorEndBlock)
            }
        }

        void Para(Paragraph p)
        {
            string style = ParaStyle(p);
            _html.Append("<p");
            if (style.Length > 0) _html.Append(" style=\"").Append(style).Append('"');
            _html.Append('>');
            RenderInlines(p.Inlines, style);
            _html.Append("</p>");
        }

        string ParaStyle(Paragraph p)
        {
            var s = new List<string>
            {
                p.Align switch
                {
                    "center" => "text-align:center",
                    "right" => "text-align:right",
                    "both" or "distribute" => "text-align:justify",
                    _ => "text-align:left"
                }
            };
            if (p.IndLeft > 0.001) s.Add("margin-left:" + Pt(p.IndLeft));
            if (p.IndRight > 0.001) s.Add("margin-right:" + Pt(p.IndRight));
            if (p.IndFirst > 0.001) s.Add("text-indent:" + Pt(p.IndFirst));
            else if (p.IndFirst < -0.001) s.Add("text-indent:-" + Pt(-p.IndFirst));
            if (p.SpaceBefore > 0.001) s.Add("margin-top:" + Pt(p.SpaceBefore));
            if (p.SpaceAfter > 0.001) s.Add("margin-bottom:" + Pt(p.SpaceAfter));
            if (p.LineRule == "exact") s.Add("line-height:" + Pt(p.LineValue));
            else if (p.LineRule == "atLeast" && p.LineValue > 0) s.Add("line-height:" + Pt(p.LineValue));
            else if (p.LineRule == "auto" && Math.Abs(p.LineValue - 240) > 0.5)
                s.Add("line-height:" + (p.LineValue / 240.0).ToString("0.###", Inv));
            if (p.Shading != null) s.Add("background-color:" + Color(p.Shading.Value));
            if (p.BorderTop != null) s.Add("border-top:" + BorderCss(p.BorderTop));
            if (p.BorderBottom != null) s.Add("border-bottom:" + BorderCss(p.BorderBottom));
            if (p.BorderLeft != null) s.Add("border-left:" + BorderCss(p.BorderLeft));
            if (p.BorderRight != null) s.Add("border-right:" + BorderCss(p.BorderRight));
            if (p.Rtl) { s.Add("direction:rtl"); s.Add("unicode-bidi:embed"); }
            return string.Join(";", s);
        }

        void RenderInlines(IReadOnlyList<Inline> inlines, string pStyle)
        {
            int i = 0;
            while (i < inlines.Count)
            {
                var inl = inlines[i];
                switch (inl)
                {
                    case TextInline t:
                        // Смежные фрагменты с одинаковым стилем — один span
                        var sb = new StringBuilder(t.Text);
                        var st = t.Style;
                        int j = i + 1;
                        while (j < inlines.Count && inlines[j] is TextInline t2 && t2.Style == st) { sb.Append(t2.Text); j++; }
                        EmitText(sb.ToString(), st);
                        i = j;
                        continue;
                    case TabInline:
                        _html.Append("\t");
                        break;
                    case BreakInline br:
                        if (br.Kind == BreakKind.Line) _html.Append("<br>");
                        else if (br.Kind == BreakKind.Page) PageBreak(pStyle, "page-break-before:always");
                        else PageBreak(pStyle, "break-before:column");
                        break;
                    case ImageInline ii: EmitImage(ii); break;
                    case FootnoteInline fn:
                        _html.Append("<span style=\"vertical-align:super;font-size:75%\">").Append(Esc(fn.Mark)).Append("</span>");
                        _footnotes.Add((fn.Mark, fn.Blocks));
                        break;
                    case FieldInline f:
                        string cached = f.Cached ?? f.Kind switch { FieldKind.Page or FieldKind.NumPages => "1", _ => "" };
                        EmitText(cached, f.Style);
                        break;
                    case CommentInline c:
                        _comments.Add(c.Info);
                        break;
                    default: break;
                }
                i++;
            }
        }

        void PageBreak(string pStyle, string css)
        {
            _html.Append("</p><div style=\"").Append(css).Append("\"></div><p");
            if (pStyle.Length > 0) _html.Append(" style=\"").Append(pStyle).Append('"');
            _html.Append('>');
        }

        // ============================ символы и текст ============================

        void EmitText(string text, TextStyle s)
        {
            if (text.Length == 0) return;
            string css = RunCss(s);
            string body = css.Length == 0 ? Esc(text) : "<span style=\"" + css + "\">" + Esc(text) + "</span>";
            if (s.Link != null) _html.Append("<a href=\"").Append(Esc(s.Link)).Append("\">").Append(body).Append("</a>");
            else _html.Append(body);
        }

        /// <summary>Свойства фрагмента текста → CSS. Пустая строка — обычный текст (без span).</summary>
        static string RunCss(TextStyle s)
        {
            if (s == new TextStyle()) return "";
            var l = new List<string>
            {
                "font-family:" + FontFamily(s.FontHAnsi),
                "font-size:" + Pt(s.Size)
            };
            if (s.Bold) l.Add("font-weight:bold");
            if (s.Italic) l.Add("font-style:italic");
            if (s.Underline) l.Add(s.DoubleUnderline ? "text-decoration:underline double" : "text-decoration:underline");
            if (s.UnderlineColor != null) l.Add("text-decoration-color:" + Color(s.UnderlineColor.Value));
            if (s.Strike) l.Add(s.DoubleStrike ? "text-decoration:line-through double" : "text-decoration:line-through");
            if (s.Caps) l.Add("text-transform:uppercase");
            if (s.SmallCaps) l.Add("font-variant:small-caps");
            if (s.LetterSpacing > 0.001) l.Add("letter-spacing:" + Pt(s.LetterSpacing));
            if (s.WordSpacing > 0.001) l.Add("word-spacing:" + Pt(s.WordSpacing));
            if (Math.Abs(s.HScale - 1) > 0.001) l.Add("font-stretch:" + (int)Math.Round(s.HScale * 100) + "%");
            if (s.VertAlign == 1) l.Add("vertical-align:super");
            else if (s.VertAlign == -1) l.Add("vertical-align:sub");
            else if (s.Position > 0.001) l.Add("vertical-align:" + Pt(s.Position));
            if (s.Color != Rgb.Black) l.Add("color:" + Color(s.Color));
            if (s.Background != null) l.Add("background-color:" + Color(s.Background.Value));
            if (s.Box is { } box)
            {
                l.Add("display:inline-block");
                if (box.Background != null) l.Add("background-color:" + Color(box.Background.Value));
                if (box.Top != null) l.Add("border-top:" + BorderCss(box.Top));
                if (box.Bottom != null) l.Add("border-bottom:" + BorderCss(box.Bottom));
                if (box.Left != null) l.Add("border-left:" + BorderCss(box.Left));
                if (box.Right != null) l.Add("border-right:" + BorderCss(box.Right));
                if (box.PadLeft + box.PadRight + box.PadTop + box.PadBottom > 0.001)
                    l.Add("padding:" + Pt(box.PadTop) + " " + Pt(box.PadRight) + " " + Pt(box.PadBottom) + " " + Pt(box.PadLeft));
            }
            return string.Join(";", l);
        }

        static string FontFamily(string name)
        {
            if (name.Any(c => char.IsWhiteSpace(c) || c is '<' or '>' or '"' or '&' or ';')) return "\"" + name + "\"";
            return name;
        }

        // ============================ картинки, фигуры, надписи ============================

        void EmitImage(ImageInline ii)
        {
            if (ii.Math != null) { MathHtml(ii.Math); return; }
            if (ii.Chart != null) { EmitChart(ii.Chart, ii.FrameW, ii.FrameH); return; }
            if (ii.PartName.Length > 0 && _doc.Media.TryGetValue(ii.PartName, out _))
            {
                var s = new List<string>();
                if (ii.Width > 0) s.Add("width:" + Pt(ii.Width));
                if (ii.Height > 0) s.Add("height:" + Pt(ii.Height));
                var tf = new List<string>();
                if (ii.Rotation != 0) tf.Add("rotate(" + N(ii.Rotation) + "deg)");
                if (ii.FlipH) tf.Add("scaleX(-1)");
                if (ii.FlipV) tf.Add("scaleY(-1)");
                if (tf.Count > 0) s.Add("transform:" + string.Join(" ", tf));
                if (ii.Opacity < 0.999) s.Add("opacity:" + N(ii.Opacity));
                if (ii.Grayscale) s.Add("filter:grayscale(100%)");
                if (ii.Border != null) s.Add("border:" + BorderCss(ii.Border));
                if (ii.VAlign is "middle" or "top" or "bottom") s.Add("vertical-align:" + ii.VAlign);
                _html.Append("<img src=\"cid:").Append(MediaId(ii.PartName)).Append("\"");
                if (s.Count > 0) _html.Append(" style=\"").Append(string.Join(";", s)).Append('"');
                _html.Append(" alt=\"\">");
                return;
            }
            if (ii.Shape != null) { EmitShape(ii); return; }
            if (ii.Content != null) { EmitTextBox(ii); return; }
            if (ii.Children != null)
            {
                // Группа фигур: позиции детей в HTML не сохраняются — содержимое по порядку
                foreach (var (child, _, _) in ii.Children)
                {
                    if (child.PartName.Length > 0 && _doc.Media.TryGetValue(child.PartName, out _))
                        _html.Append(ImgTag(child.PartName, child.Width, child.Height));
                    else if (child.Shape != null) EmitShape(child);
                    else if (child.Content != null) EmitTextBox(child);
                }
                return;
            }
        }

        string ImgTag(string partName, double w, double h)
        {
            if (!_doc.Media.TryGetValue(partName, out _)) return "";
            var s = new List<string>();
            if (w > 0) s.Add("width:" + Pt(w));
            if (h > 0) s.Add("height:" + Pt(h));
            var tag = "<img src=\"cid:" + MediaId(partName) + "\"";
            if (s.Count > 0) tag += " style=\"" + string.Join(";", s) + "\"";
            return tag + " alt=\"\">";
        }

        /// <summary>Фигура — inline-SVG (браузеры и собственный HTML-вывод SVG понимают).</summary>
        void EmitShape(ImageInline ii)
        {
            var sh = ii.Shape!;
            double w = Math.Max(1, ii.FrameW), h = Math.Max(1, ii.FrameH);
            string fill = sh.Fill != null ? Color(sh.Fill.Value)
                : sh.Gradient is { Count: > 0 } g ? Color(g[0].Color)   // градиент — опорным цветом (ограничение)
                : "none";
            string stroke = sh.Stroke != null ? Color(sh.Stroke.Value) : sh.Geom == "line" ? Color(Rgb.Black) : "none";
            _html.Append("<span style=\"display:inline-block;width:").Append(Pt(w)).Append(";height:").Append(Pt(h)).Append("\">");
            _html.Append("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"").Append(N(w * 96 / 72))
                 .Append("\" height=\"").Append(N(h * 96 / 72)).Append("\" viewBox=\"0 0 ")
                 .Append(N(w)).Append(" ").Append(N(h)).Append("\">");
            _html.Append("<g fill=\"").Append(fill).Append("\" stroke=\"").Append(stroke).Append("\" stroke-width=\"")
                 .Append(N(Math.Max(0.5, sh.StrokeWidth))).Append("\">");
            ShapeGeom(sh, w, h);
            _html.Append("</g>");
            // Надпись в фигуре — текстом SVG (и браузер, и собственный SVG-вывод его понимают)
            var lines = ii.Content?.Select(TextOf).Where(t => t.Length > 0).ToList();
            if (lines is { Count: > 0 })
            {
                double fs = 11, lh = fs * 1.2;
                double y0 = ii.VAnchor switch
                {
                    "ctr" or "middle" => h / 2 - (lines.Count - 1) * lh / 2 + fs * 0.35,
                    "b" or "bottom" => h - 3 - (lines.Count - 1) * lh + fs * 0.35,
                    _ => fs * 0.9,
                };
                for (int li = 0; li < lines.Count; li++)
                    _html.Append("<text x=\"").Append(N(w / 2)).Append("\" y=\"").Append(N(y0 + li * lh))
                         .Append("\" font-size=\"").Append(N(fs)).Append("\" text-anchor=\"middle\">")
                         .Append(Esc(lines[li])).Append("</text>");
            }
            _html.Append("</svg></span>");
        }

        void ShapeGeom(ShapeSpec sh, double w, double h)
        {
            void Poly(params (double X, double Y)[] pts) => _html.Append("<polygon points=\"")
                 .Append(string.Join(" ", pts.Select(t => N(t.X) + " " + N(t.Y)))).Append("\"/>");
            switch (sh.Geom)
            {
                case "rect":
                    Poly((0, 0), (w, 0), (w, h), (0, h));
                    break;
                case "roundRect" or "roundrect" or "flowChartTerminator" or "flowChartAlternateProcess":
                    double r = Math.Min(w, h) * Math.Clamp(sh.Geom == "flowChartTerminator" ? 0.5 : sh.Adj ?? 0.16667, 0, 0.5);
                    _html.Append("<rect x=\"0\" y=\"0\" width=\"").Append(N(w)).Append("\" height=\"").Append(N(h))
                         .Append("\" rx=\"").Append(N(r)).Append("\"/>");
                    break;
                case "ellipse" or "oval" or "flowChartConnector":
                    _html.Append("<ellipse cx=\"").Append(N(w / 2)).Append("\" cy=\"").Append(N(h / 2))
                         .Append("\" rx=\"").Append(N(w / 2)).Append("\" ry=\"").Append(N(h / 2)).Append("\"/>");
                    break;
                case "line" or "straightConnector1" or "connector":
                    _html.Append("<line x1=\"0\" y1=\"0\" x2=\"").Append(N(w)).Append("\" y2=\"").Append(N(h)).Append("\"/>");
                    break;
                case "flowChartDecision": Poly((w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2)); break;
                case "star4" or "star5" or "star6" or "star7" or "star8" or "star10" or "star12":
                {
                    int n = int.Parse(sh.Geom[4..], System.Globalization.CultureInfo.InvariantCulture);
                    double inner = Math.Clamp((sh.Adj ?? n switch { 4 => 0.125, 5 => 0.19098, 6 => 0.28868, _ => 0.375 }) * 2, 0.05, 1);
                    var pts = new (double X, double Y)[n * 2];
                    for (int i = 0; i < n * 2; i++)
                    {
                        double ang = -Math.PI / 2 + i * Math.PI / n, rr = i % 2 == 0 ? 1 : inner;
                        pts[i] = (w / 2 + w / 2 * rr * Math.Cos(ang), h / 2 + h / 2 * rr * Math.Sin(ang));
                    }
                    if (n == 5)
                    {
                        double minY = pts.Min(p => p.Y), maxY = pts.Max(p => p.Y);
                        for (int i = 0; i < pts.Length; i++) pts[i].Y = (pts[i].Y - minY) / (maxY - minY) * h;
                    }
                    Poly(pts);
                    break;
                }
                case "chevron":
                    double d = Math.Min(w, h) * (sh.Adj ?? 0.5);
                    Poly((0, 0), (w - d, 0), (w, h / 2), (w - d, h), (0, h), (d, h / 2));
                    break;
                case "homePlate" or "pentagon":
                    double d2 = Math.Min(w, h) * (sh.Adj ?? 0.5);
                    Poly((0, 0), (w - d2, 0), (w, h / 2), (w - d2, h), (0, h));
                    break;
                case "regularPentagon": Poly((w / 2, 0), (w, h * 0.382), (w * 0.809, h), (w * 0.191, h), (0, h * 0.382)); break;
                case "plus" or "mathPlus" or "cross":
                    double d3 = Math.Min(w, h) * (sh.Adj ?? 0.25);
                    Poly((d3, 0), (w - d3, 0), (w - d3, d3), (w, d3), (w, h - d3), (w - d3, h - d3),
                         (w - d3, h), (d3, h), (d3, h - d3), (0, h - d3), (0, d3), (d3, d3));
                    break;
                case "heart":
                {
                    // Сердце: две кубические кривые от нижней вершины к верхней выемке (как в PDF-выводе)
                    _html.Append("<path d=\"M ").Append(N(w / 2)).Append(" ").Append(N(h * 0.25))
                         .Append(" C ").Append(N(w * 0.62)).Append(" ").Append(N(-h * 0.08)).Append(" ")
                         .Append(N(w * 1.25)).Append(" ").Append(N(h * 0.15)).Append(" ").Append(N(w / 2)).Append(" ").Append(N(h))
                         .Append(" C ").Append(N(-w * 0.25)).Append(" ").Append(N(h * 0.15)).Append(" ")
                         .Append(N(w * 0.38)).Append(" ").Append(N(-h * 0.08)).Append(" ").Append(N(w / 2)).Append(" ").Append(N(h * 0.25))
                         .Append("\"/>");
                    break;
                }
                case "triangle": Poly((w / 2, 0), (w, h), (0, h)); break;
                case "rtTriangle": Poly((0, 0), (w, h), (0, h)); break;
                case "diamond": Poly((w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2)); break;
                case "parallelogram":
                    double o = w * 0.25;
                    Poly((o, 0), (w, 0), (w - o, h), (0, h));
                    break;
                case "hexagon": Poly((w * .25, 0), (w * .75, 0), (w, h / 2), (w * .75, h), (w * .25, h), (0, h / 2)); break;
                case "octagon":
                    double k = Math.Min(w, h) * 0.29;
                    Poly((k, 0), (w - k, 0), (w, k), (w, h - k), (w - k, h), (k, h), (0, h - k), (0, k));
                    break;
                case "rightArrow":
                {
                    double hw = Math.Min(w, h);
                    Poly((0, h * .25), (w - hw / 2, h * .25), (w - hw / 2, 0), (w, h / 2), (w - hw / 2, h), (w - hw / 2, h * .75), (0, h * .75));
                    break;
                }
                case "leftArrow":
                {
                    double hw = Math.Min(w, h);
                    Poly((w, h * .25), (hw / 2, h * .25), (hw / 2, 0), (0, h / 2), (hw / 2, h), (hw / 2, h * .75), (w, h * .75));
                    break;
                }
                case "upArrow":
                {
                    double hh = Math.Min(w, h);
                    Poly((w * .25, h), (w * .25, hh / 2), (0, hh / 2), (w / 2, 0), (w, hh / 2), (w * .75, hh / 2), (w * .75, h));
                    break;
                }
                case "downArrow":
                {
                    double hh = Math.Min(w, h);
                    Poly((w * .25, 0), (w * .75, 0), (w * .75, h - hh / 2), (w, h - hh / 2), (w / 2, h), (0, h - hh / 2), (w * .25, h - hh / 2));
                    break;
                }
                default:
                    if (sh.Paths is { Count: > 0 } paths)
                        foreach (var path in paths)
                        {
                            _html.Append("<path d=\"");
                            foreach (var (cmd, pts) in path.Commands)
                            {
                                switch (cmd)
                                {
                                    case 'M' or 'L': _html.Append(cmd).Append(' ').Append(N(pts[0] * w)).Append(' ').Append(N(pts[1] * h)); break;
                                    case 'C': _html.Append("C ").Append(N(pts[0] * w)).Append(' ').Append(N(pts[1] * h))
                                             .Append(' ').Append(N(pts[2] * w)).Append(' ').Append(N(pts[3] * h))
                                             .Append(' ').Append(N(pts[4] * w)).Append(' ').Append(N(pts[5] * h)); break;
                                    case 'Z': _html.Append("Z"); break;
                                }
                            }
                            _html.Append("\"/>");
                        }
                    else
                        Poly((0, 0), (w, 0), (w, h), (0, h));
                    break;
            }
        }

        /// <summary>Надпись (текстовая рамка) — inline-block с рамкой/фоном и блоками внутри.</summary>
        void EmitTextBox(ImageInline ii)
        {
            var s = new List<string> { "display:inline-block" };
            if (ii.FrameW > 0) s.Add("width:" + Pt(ii.FrameW));
            if (ii.FrameH > 0) s.Add("height:" + Pt(ii.FrameH));
            if (ii.Rotation != 0) s.Add("transform:rotate(" + N(ii.Rotation) + "deg)");
            if (ii.Box is { } box)
            {
                if (box.Background != null) s.Add("background-color:" + Color(box.Background.Value));
                if (box.BorderTop != null) s.Add("border-top:" + BorderCss(box.BorderTop));
                if (box.BorderBottom != null) s.Add("border-bottom:" + BorderCss(box.BorderBottom));
                if (box.BorderLeft != null) s.Add("border-left:" + BorderCss(box.BorderLeft));
                if (box.BorderRight != null) s.Add("border-right:" + BorderCss(box.BorderRight));
                if (box.PadLeft + box.PadRight + box.PadTop + box.PadBottom > 0.001)
                    s.Add("padding:" + Pt(box.PadTop) + " " + Pt(box.PadRight) + " " + Pt(box.PadBottom) + " " + Pt(box.PadLeft));
            }
            _html.Append("<span style=\"").Append(string.Join(";", s)).Append("\">");
            if (ii.Content != null) foreach (var b in ii.Content) RenderBlock(b);
            _html.Append("</span>");
        }

        /// <summary>
        /// Диаграмма — простой inline-SVG (столбцы, линии, области, круговая) по кэшированным значениям:
        /// и браузер, и собственный SVG-вывод его отрисуют. Данные (категории, ряды, заголовок) — текстом.
        /// </summary>
        void EmitChart(ChartSpec ch, double w, double h)
        {
            var series = ch.Series.Where(s => s.Values.Count > 0).ToList();
            var cats = ch.Categories.Where(c => c.Length > 0).ToList();
            if (cats.Count == 0 && series.Count > 0)
                cats = Enumerable.Range(0, Math.Max(1, series.Max(s => s.Values.Count))).Select(i => (i + 1).ToString()).ToList();
            if (cats.Count == 0 || series.Count == 0)
            {
                _html.Append("<span>[диаграмма]</span>");
                return;
            }

            var palette = new[] { (91, 155, 213), (237, 125, 49), (112, 173, 71), (197, 204, 73), (126, 48, 142), (165, 165, 165) };
            string C(Rgb? c, int i)
            {
                if (c != null) return Color(c.Value);
                var p = palette[i % palette.Length];
                return $"#{p.Item1:x2}{p.Item2:x2}{p.Item3:x2}";
            }
            double fs = 8, top = ch.Title != null ? 18 : 6, bot = 20 + (ch.Legend && series.Count > 1 ? 14 : 0);
            double left = 26, right = 8;
            double pw = w - left - right, ph = h - top - bot;
            bool barMode = ch.Type is "bar" or "col" or "bar3D" or "col3D";
            bool stacked = barMode && ch.Grouping is "stacked" or "percentStacked";
            double maxV;
            if (stacked)
            {
                // Сложенные: максимум по сумме значений категорий (иначе столбцы вылезут за поле)
                maxV = 1;
                for (int ci = 0; ci < cats.Count; ci++)
                {
                    double sum = 0;
                    foreach (var s in series) if (ci < s.Values.Count) sum += Math.Abs(s.Values[ci]);
                    maxV = Math.Max(maxV, sum);
                }
            }
            else
                maxV = Math.Max(1, series.Max(s => s.Values.Max(Math.Abs)));

            var body = new System.Text.StringBuilder();
            bool pieMode = ch.Type is "pie" or "doughnut" && series.Count == 1;
            if (pieMode)
            {
                // Круговая: сектора по значению единственного ряда (или суммой категорий)
                var vals = series[0].Values.Take(cats.Count).ToList();
                double total = vals.Where(v => v > 0).Sum();
                if (total <= 0) total = 1;
                double cx = w / 2, cy = top + ph / 2, r = Math.Min(pw, ph) / 2;
                double a0 = -Math.PI / 2;
                for (int i = 0; i < vals.Count; i++)
                {
                    double v = vals[i], a1 = a0 + v / total * 2 * Math.PI;
                    if (a1 - a0 > 1e-9)
                    {
                        string col = C(series[0].PointColors.TryGetValue(i, out var pc) ? pc : series[0].Color, i);
                        body.Append($"<path d=\"M {N(cx)} {N(cy)} L {N(cx + r * Math.Cos(a0))} {N(cy + r * Math.Sin(a0))} A {N(r)} {N(r)} 0 {((a1 - a0) > Math.PI ? 1 : 0)} 1 {N(cx + r * Math.Cos(a1))} {N(cy + r * Math.Sin(a1))} Z\" fill=\"{col}\" stroke=\"white\" stroke-width=\"0.75\"/>");
                    }
                    a0 = a1;
                }
                // Подписи категорий — легендой снизу
                string legend = string.Join("  ", cats.Select((c, i) => c));
                body.Append($"<text x=\"{N(w / 2)}\" y=\"{N(h - 4)}\" font-size=\"{N(fs)}\" text-anchor=\"middle\">{Esc(legend)}</text>");
            }
            else
            {
                bool horizontal = ch.Type is "bar" or "bar3D";
                double band = pw / cats.Count;
                body.Append($"<line x1=\"{N(left)}\" y1=\"{N(top + ph)}\" x2=\"{N(w - right)}\" y2=\"{N(top + ph)}\" stroke=\"#666666\" stroke-width=\"0.75\"/>");
                body.Append($"<line x1=\"{N(left)}\" y1=\"{N(top)}\" x2=\"{N(left)}\" y2=\"{N(top + ph)}\" stroke=\"#666666\" stroke-width=\"0.75\"/>");
                if (horizontal)
                {
                    // Бары: значения по X (снизу), категории по Y (слева)
                    body.Append($"<text x=\"{N(w - right - 2)}\" y=\"{N(top + ph)}\" font-size=\"{N(fs)}\" text-anchor=\"end\">{Esc(Math.Round(maxV).ToString())}</text>");
                    body.Append($"<text x=\"{N(left - 3)}\" y=\"{N(top + ph)}\" font-size=\"{N(fs)}\" text-anchor=\"end\">0</text>");
                    double bh = ph / cats.Count;
                    for (int ci = 0; ci < cats.Count; ci++)
                        body.Append($"<text x=\"{N(left - 3)}\" y=\"{N(top + bh * (ci + 0.5) + 3)}\" font-size=\"{N(fs)}\" text-anchor=\"end\">{Esc(cats[ci])}</text>");
                }
                else
                {
                    // Столбцы/линии: значения по Y (слева), категории по X (снизу)
                    body.Append($"<text x=\"{N(left - 3)}\" y=\"{N(top + 6)}\" font-size=\"{N(fs)}\" text-anchor=\"end\">{Esc(Math.Round(maxV).ToString())}</text>");
                    body.Append($"<text x=\"{N(left - 3)}\" y=\"{N(top + ph)}\" font-size=\"{N(fs)}\" text-anchor=\"end\">0</text>");
                    for (int ci = 0; ci < cats.Count; ci++)
                        body.Append($"<text x=\"{N(left + band * (ci + 0.5))}\" y=\"{N(h - bot + 14)}\" font-size=\"{N(fs)}\" text-anchor=\"middle\">{Esc(cats[ci])}</text>");
                }

                int nS = series.Count;
                if (barMode)
                {
                    // Накопитель (для stacked) — всегда по категориям: в каждом столбце/строке ряды
                    // укладываются друг на друга по порядку серии.
                    double[] acc = new double[cats.Count];
                    for (int si = 0; si < nS; si++)
                    {
                        string col = C(series[si].Color, si);
                        for (int ci = 0; ci < Math.Min(cats.Count, series[si].Values.Count); ci++)
                        {
                            double v = series[si].Values[ci];
                            double v0 = stacked ? acc[ci] : 0, v1 = v0 + v;
                            if (stacked) acc[ci] = v1;
                            if (horizontal)
                            {
                                // Горизонтальные бары: нулевая отметка слева, значения растут вправо
                                double x0 = left + pw * v0 / maxV, x1 = left + pw * v1 / maxV;
                                double y = top + ph * (ci + (stacked ? 0.2 : 0.2 + 0.6 * si / nS)) / cats.Count;
                                double hh = ph * (stacked ? 0.6 : 0.6 / nS) / cats.Count;
                                body.Append($"<rect x=\"{N(Math.Min(x0, x1))}\" y=\"{N(y)}\" width=\"{N(Math.Max(0.1, Math.Abs(x1 - x0)))}\" height=\"{N(hh)}\" fill=\"{col}\"/>");
                            }
                            else
                            {
                                double y0 = top + ph * (1 - v0 / maxV), y1 = top + ph * (1 - v1 / maxV);
                                double bw = band * (stacked ? 0.7 : 0.7 / nS);
                                double x = left + band * ci + band * 0.15 + (stacked ? 0 : bw * si);
                                body.Append($"<rect x=\"{N(x)}\" y=\"{N(Math.Min(y0, y1))}\" width=\"{N(bw)}\" height=\"{N(Math.Max(0.1, Math.Abs(y1 - y0)))}\" fill=\"{col}\"/>");
                            }
                        }
                    }
                }
                else
                {
                    // line / area / scatter: точки, линия (и заливка)
                    for (int si = 0; si < nS; si++)
                    {
                        string col = C(series[si].Color, si);
                        int n = Math.Min(cats.Count, series[si].Values.Count);
                        double Ptx(int ci) => horizontal ? left + pw * series[si].Values[ci] / maxV : left + band * (ci + 0.5);
                        double Pty(int ci) => horizontal ? top + ph * (ci + 0.5) / cats.Count : top + ph * (1 - series[si].Values[ci] / maxV);
                        var pts = new System.Text.StringBuilder();
                        for (int ci = 0; ci < n; ci++)
                            pts.Append(N(Ptx(ci))).Append(' ').Append(N(Pty(ci))).Append(ci == n - 1 ? "" : " ");
                        if (ch.Type is "area" or "area3D")
                        {
                            // замыкаем полигон на нулевой отметке у первой и последней точки
                            if (horizontal)
                            {
                                body.Append($"<polygon points=\"{N(left)} {N(top + ph * 0.5 / cats.Count)} {pts} {N(left)} {N(top + ph * (n - 0.5) / cats.Count)}\" fill=\"{col}\" fill-opacity=\"0.5\"/>");
                            }
                            else
                            {
                                double x0 = Ptx(0), x1 = Ptx(n - 1);
                                body.Append($"<polygon points=\"{N(x0)} {N(top + ph)} {pts} {N(x1)} {N(top + ph)}\" fill=\"{col}\" fill-opacity=\"0.5\"/>");
                            }
                        }
                        body.Append($"<polyline points=\"{pts}\" fill=\"none\" stroke=\"{col}\" stroke-width=\"1.25\"/>");
                        for (int ci = 0; ci < n; ci++)
                            body.Append($"<circle cx=\"{N(Ptx(ci))}\" cy=\"{N(Pty(ci))}\" r=\"1.8\" fill=\"{col}\"/>");
                    }
                }
            }
            // Заголовок и легенда
            if (ch.Title != null)
                body.Append($"<text x=\"{N(w / 2)}\" y=\"12\" font-size=\"10\" text-anchor=\"middle\">{Esc(ch.Title)}</text>");
            if (ch.Legend && !pieMode)
            {
                double lx = left + 4;
                for (int si = 0; si < series.Count; si++)
                {
                    string col = C(series[si].Color, si);
                    body.Append($"<rect x=\"{N(lx)}\" y=\"{N(h - 10)}\" width=\"7\" height=\"5\" fill=\"{col}\"/>");
                    lx += 10;
                    if (series[si].Name.Length > 0)
                    {
                        body.Append($"<text x=\"{N(lx)}\" y=\"{N(h - 6)}\" font-size=\"{N(fs)}\">{Esc(series[si].Name)}</text>");
                        lx += series[si].Name.Length * 4.5 + 8;
                    }
                }
            }

            _html.Append("<span style=\"display:inline-block;width:").Append(Pt(w)).Append(";height:").Append(Pt(h)).Append("\">");
            _html.Append("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"").Append(N(w * 96 / 72))
                 .Append("\" height=\"").Append(N(h * 96 / 72)).Append("\" viewBox=\"0 0 ")
                 .Append(N(w)).Append(" ").Append(N(h)).Append("\">").Append(body).Append("</svg></span>");
        }

        // ============================ формулы ============================

        /// <summary>OMML → HTML (текстовая вёрстка: дроби и под-/верхние индексы — super/sub).</summary>
        void MathHtml(MathNode n)
        {
            switch (n)
            {
                case MRow row: foreach (var x in row.Items) MathHtml(x); break;
                case MText t:
                    if (t.Text.Length == 0) break;
                    _html.Append(t.Plain ? Esc(t.Text) : "<i>" + Esc(t.Text) + "</i>");
                    break;
                case MFrac f:
                    _html.Append("<sup>"); MathHtml(f.Num); _html.Append("</sup>⁄<sub>"); MathHtml(f.Den); _html.Append("</sub>");
                    break;
                case MScript sc:
                    void SubSup(MathNode? sup, MathNode? sub)
                    {
                        if (sup != null) { _html.Append("<sup>"); MathHtml(sup); _html.Append("</sup>"); }
                        if (sub != null) { _html.Append("<sub>"); MathHtml(sub); _html.Append("</sub>"); }
                    }
                    if (sc.Pre) SubSup(sc.Sup, sc.Sub);
                    MathHtml(sc.Base);
                    if (!sc.Pre) SubSup(sc.Sup, sc.Sub);
                    break;
                case MRad r:
                    if (r.Deg != null) MathHtml(r.Deg);
                    _html.Append("√<span style=\"border-top:0.75pt solid\">"); MathHtml(r.E); _html.Append("</span>");
                    break;
                case MNary na:
                    _html.Append(Esc(na.Chr));
                    if (na.Sup != null) { _html.Append("<sup>"); MathHtml(na.Sup); _html.Append("</sup>"); }
                    if (na.Sub != null) { _html.Append("<sub>"); MathHtml(na.Sub); _html.Append("</sub>"); }
                    MathHtml(na.E);
                    break;
                case MDelim d:
                    _html.Append(Esc(d.Beg));
                    for (int i = 0; i < d.Items.Count; i++) { if (i > 0) _html.Append(Esc(d.Sep)); MathHtml(d.Items[i]); }
                    _html.Append(Esc(d.End));
                    break;
                case MMatrix mat:
                    _html.Append("<table style=\"border:none\">" + NL);
                    foreach (var r2 in mat.Rows)
                    {
                        _html.Append("<tr>");
                        foreach (var cell in r2) { _html.Append("<td style=\"border:none;padding:0 3pt\">"); MathHtml(cell); _html.Append("</td>"); }
                        _html.Append("</tr>" + NL);
                    }
                    _html.Append("</table>");
                    break;
                case MFunc fn:
                    MathHtml(fn.Name);
                    _html.Append("<span style=\"border-top:0.75pt solid\">"); MathHtml(fn.E); _html.Append("</span>");
                    break;
                case MAcc acc: MathHtml(acc.E); break;
                case MBar bar:
                    _html.Append(bar.Top ? "<span style=\"text-decoration:overline\">" : "<span style=\"text-decoration:underline\">");
                    MathHtml(bar.E);
                    _html.Append("</span>");
                    break;
                case MGroupChr g: MathHtml(g.E); break;
                case MLim lim:
                    MathHtml(lim.E);
                    if (lim.Upper) { _html.Append("<sup>"); MathHtml(lim.Lim); _html.Append("</sup>"); }
                    else { _html.Append("<sub>"); MathHtml(lim.Lim); _html.Append("</sub>"); }
                    break;
                case MEqArr eq:
                    for (int i = 0; i < eq.Rows.Count; i++) { if (i > 0) _html.Append("<br>"); MathHtml(eq.Rows[i]); }
                    break;
                case MBox bx:
                    if (bx.Border) _html.Append("<span style=\"border:0.75pt solid\">");
                    MathHtml(bx.E);
                    if (bx.Border) _html.Append("</span>");
                    break;
                default: break;
            }
        }

        // ============================ плавающие и позиционные блоки ============================

        void Float(FloatBlock f)
        {
            var s = new List<string> { "float:" + f.Side };
            if (f.Width > 0) s.Add("width:" + Pt(f.Width));
            if (f.MarginTop > 0.001) s.Add("margin-top:" + Pt(f.MarginTop));
            if (f.MarginBottom > 0.001) s.Add("margin-bottom:" + Pt(f.MarginBottom));
            if (f.MarginLeft > 0.001) s.Add("margin-left:" + Pt(f.MarginLeft));
            if (f.MarginRight > 0.001) s.Add("margin-right:" + Pt(f.MarginRight));
            _html.Append("<span style=\"").Append(string.Join(";", s)).Append("\">" + NL);
            foreach (var b in f.Blocks) RenderBlock(b);
            _html.Append("</span>" + NL);
        }

        void Positioned(PositionedBlock pb)
        {
            var s = new List<string> { "position:absolute" };
            if (pb.Left != null) s.Add("left:" + Pt(pb.Left.Value));
            if (pb.Top != null) s.Add("top:" + Pt(pb.Top.Value));
            if (pb.Width > 0) s.Add("width:" + Pt(pb.Width));
            if (pb.ZIndex > 0) s.Add("z-index:" + pb.ZIndex);
            if (pb.Box.Background != null) s.Add("background-color:" + Color(pb.Box.Background.Value));
            if (pb.Box.BorderTop != null) s.Add("border-top:" + BorderCss(pb.Box.BorderTop));
            if (pb.Box.BorderBottom != null) s.Add("border-bottom:" + BorderCss(pb.Box.BorderBottom));
            if (pb.Box.BorderLeft != null) s.Add("border-left:" + BorderCss(pb.Box.BorderLeft));
            if (pb.Box.BorderRight != null) s.Add("border-right:" + BorderCss(pb.Box.BorderRight));
            _html.Append("<span style=\"").Append(string.Join(";", s)).Append("\">" + NL);
            foreach (var b in pb.Blocks) RenderBlock(b);
            _html.Append("</span>" + NL);
        }

        // ============================ таблицы ============================

        void Table(Table t)
        {
            var s = new List<string>();
            if (t.CellSpacing > 0.001) s.Add("border-collapse:separate;border-spacing:" + Pt(t.CellSpacing));
            else s.Add("border-collapse:collapse");
            if (t.WidthPct != null) s.Add("width:" + (t.WidthPct.Value * 100).ToString("0.#", Inv) + "%");
            else if (t.Width != null) s.Add("width:" + Pt(t.Width.Value));
            else if (t.Grid.Count > 0) s.Add("width:" + Pt(t.Grid.Sum()));
            if (t.Align == "center") s.Add("margin:0 auto");
            else if (t.Align == "right") s.Add("margin-left:auto");
            if (t.Indent > 0.001) s.Add("margin-left:" + Pt(t.Indent));
            if (t.SpaceBefore > 0.001) s.Add("margin-top:" + Pt(t.SpaceBefore));
            if (t.SpaceAfter > 0.001) s.Add("margin-bottom:" + Pt(t.SpaceAfter));
            if (t.Rtl) { s.Add("direction:rtl"); s.Add("unicode-bidi:embed"); }
            _html.Append("<table style=\"").Append(string.Join(";", s)).Append("\">");
            if (t.Grid.Count > 0)
            {
                _html.Append("<colgroup>");
                for (int i = 0; i < t.Grid.Count; i++) _html.Append("<col style=\"width:" + Pt(t.Grid[i]) + "\">");
                _html.Append("</colgroup>");
            }
            for (int r = 0; r < t.Rows.Count; r++) Row(t, r);
            _html.Append("</table>");
        }

        void Row(Table t, int r)
        {
            var row = t.Rows[r];
            var s = new List<string>();
            if (row.Height > 0.001) s.Add("height:" + Pt(row.Height));
            _html.Append("<tr");
            if (s.Count > 0) _html.Append(" style=\"").Append(string.Join(";", s)).Append('"');
            _html.Append('>');
            int col = 0;
            foreach (var cell in row.Cells)
            {
                if (cell.VMerge == VMerge.Continue) continue;   // покрыта rowspan'ом сверху
                var cs = new List<string>();
                double? w = cell.Width;
                if (w == null && col < t.Grid.Count)
                {
                    w = 0;
                    for (int k = 0; k < cell.GridSpan && col + k < t.Grid.Count; k++) w += t.Grid[col + k];
                }
                if (w != null) cs.Add("width:" + Pt(w.Value));
                if ((cell.Borders?.Top ?? t.Borders.Top) is { } bt && !bt.IsNone) cs.Add("border-top:" + BorderCss(bt));
                if ((cell.Borders?.Bottom ?? t.Borders.Bottom) is { } bb && !bb.IsNone) cs.Add("border-bottom:" + BorderCss(bb));
                if ((cell.Borders?.Left ?? t.Borders.Left) is { } bl && !bl.IsNone) cs.Add("border-left:" + BorderCss(bl));
                if ((cell.Borders?.Right ?? t.Borders.Right) is { } br && !br.IsNone) cs.Add("border-right:" + BorderCss(br));
                if (cell.Shading != null) cs.Add("background-color:" + Color(cell.Shading.Value));
                double pl = cell.Margins?.Left ?? t.CellMargins.Left ?? 0;
                double pr = cell.Margins?.Right ?? t.CellMargins.Right ?? 0;
                double pt = cell.Margins?.Top ?? t.CellMargins.Top ?? 0;
                double pb = cell.Margins?.Bottom ?? t.CellMargins.Bottom ?? 0;
                if (pl + pr + pt + pb > 0.001) cs.Add("padding:" + Pt(pt) + " " + Pt(pr) + " " + Pt(pb) + " " + Pt(pl));
                cs.Add(cell.VAlign switch { "middle" => "vertical-align:middle", "bottom" => "vertical-align:bottom", _ => "vertical-align:top" });
                if (cell.TextDirection is "btLr" or "tbRl") cs.Add("writing-mode:vertical-rl");
                if (cell.GridSpan > 1) cs.Add("colspan:" + cell.GridSpan);
                if (cell.VMerge == VMerge.Restart)
                {
                    int span = 1;
                    for (int r2 = r + 1; r2 < t.Rows.Count; r2++)
                    {
                        var c2 = CellAt(t, r2, col);
                        if (c2 != null && c2.VMerge == VMerge.Continue) span++;
                        else break;
                    }
                    if (span > 1) cs.Add("rowspan:" + span);
                }
                _html.Append("<td style=\"").Append(string.Join(";", cs)).Append("\">");
                if (cell.Blocks.Count > 0)
                {
                    foreach (var b in cell.Blocks) RenderBlock(b);
                }
                else _html.Append("&nbsp;");
                _html.Append("</td>");
                col += cell.GridSpan;
            }
            _html.Append("</tr>");
        }

        static TableCell? CellAt(Table t, int row, int col)
        {
            if (row >= t.Rows.Count) return null;
            int c = 0;
            foreach (var cell in t.Rows[row].Cells)
            {
                if (c <= col && col < c + cell.GridSpan) return cell;
                c += cell.GridSpan;
            }
            return null;
        }

        // ============================ ресурсы (MIME-части) ============================

        string MediaId(string partName)
        {
            if (_mediaIds.TryGetValue(partName, out var cid)) return cid;
            _mediaN++;
            cid = "image" + _mediaN.ToString("000") + "@docx2pdf";
            _mediaIds.Add(partName, cid);
            _resources.Add(new Resource(cid, Mime(partName), _doc.Media[partName]));
            return cid;
        }

        static string Mime(string name)
        {
            string ext = Path.GetExtension(name).TrimStart('.').ToLowerInvariant();
            return ext switch
            {
                "png" => "image/png",
                "jpg" or "jpeg" => "image/jpeg",
                "gif" => "image/gif",
                "tiff" or "tif" => "image/tiff",
                "bmp" or "dib" => "image/bmp",
                "emf" => "image/x-emf",
                "wmf" => "image/x-wmf",
                "svg" or "svgz" => "image/svg+xml",
                "ico" => "image/vnd.microsoft.icon",
                "html" or "htm" => "text/html",
                _ => "application/octet-stream"
            };
        }

        // ============================ сборка архива ============================

        public void Save(string path)
        {
            BuildHtml();
            string url = FileUrl(path);
            var w = new MhtmlWriter();
            if (!string.IsNullOrEmpty(_doc.Title)) w.Headers.Add(("Subject", Rfc2047(_doc.Title!)));
            w.Headers.Add(("Content-Location", url));
            w.Parts.Add(new MhtmlPart
            {
                ContentType = "text/html",
                Charset = "utf-8",
                Encoding = "quoted-printable",
                Location = url,
                Data = MhtmlWriter.QuotedPrintable(_html.ToString()),
            });
            foreach (var r in _resources)
                w.Parts.Add(new MhtmlPart
                {
                    ContentType = r.Type,
                    Encoding = "base64",
                    ContentId = r.Cid,
                    Data = MhtmlWriter.Base64(r.Data),
                });
            w.Save(path);
        }

        /// <summary>Заголовок Subject: RFC 2047, если есть не-ASCII-символы.</summary>
        static string Rfc2047(string s)
        {
            if (s.All(c => (c >= '!' && c <= '~') && c != '=' && c != '?' && c != '_')) return s;
            return "=?utf-8?B?" + System.Convert.ToBase64String(Encoding.UTF8.GetBytes(s)) + "?=";
        }

        /// <summary>file://-адрес файла (для Content-Location), как в архивах Word.</summary>
        static string FileUrl(string path)
        {
            string p = Path.GetFullPath(path).Replace('\\', '/');
            if (p.Length >= 2 && p[1] == ':') p = "/" + p;
            else if (!p.StartsWith("/")) p = "/" + p;
            var sb = new StringBuilder(p.Length + 8);
            foreach (char c in p)
            {
                bool safe = (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9')
                            || c is '-' or '.' or '_' or '~' or '/' or ':';
                if (safe) sb.Append(c);
                else
                    foreach (byte b in Encoding.UTF8.GetBytes(new[] { c })) sb.Append('%').Append(b.ToString("X2", Inv));
            }
            return "file://" + sb.ToString();
        }

        // ============================ утилиты ============================

        static string PageCss(SectionProps p)
        {
            var l = new List<string>
            {
                "size:" + N(p.PageWidth) + "pt " + N(p.PageHeight) + "pt",
                "margin:" + N(p.MarginTop) + "pt " + N(p.MarginRight) + "pt " + N(p.MarginBottom) + "pt " + N(p.MarginLeft) + "pt"
            };
            if (p.PageBorderTop != null) l.Add("border-top:" + BorderCss(p.PageBorderTop));
            if (p.PageBorderBottom != null) l.Add("border-bottom:" + BorderCss(p.PageBorderBottom));
            if (p.PageBorderLeft != null) l.Add("border-left:" + BorderCss(p.PageBorderLeft));
            if (p.PageBorderRight != null) l.Add("border-right:" + BorderCss(p.PageBorderRight));
            return string.Join(";", l);
        }

        static string N(double v) => v.ToString("0.##", Inv);
        static string Pt(double v) => v.ToString("0.##", Inv) + "pt";

        static string Color(Rgb c) => "#"
            + ((int)Math.Round(c.R * 255)).ToString("x2", Inv)
            + ((int)Math.Round(c.G * 255)).ToString("x2", Inv)
            + ((int)Math.Round(c.B * 255)).ToString("x2", Inv);

        static string BorderVal(string v) => v switch
        {
            "double" => "double",
            "dotted" => "dotted",
            "dashed" => "dashed",
            "triple" => "double",
            _ => "solid"   // single, thick, thin, medium…
        };

        static string BorderCss(BorderDef b) => BorderVal(b.Val) + " " + N(b.Width) + "pt " + Color(b.Color);

        static string Esc(string s)
        {
            if (s.IndexOfAny(new[] { '&', '<', '>', '"' }) < 0) return s;
            var sb = new StringBuilder(s.Length);
            foreach (char c in s)
                switch (c)
                {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    default: sb.Append(c); break;
                }
            return sb.ToString();
        }
    }
}
