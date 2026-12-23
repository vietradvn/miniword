namespace MiniSoftware
{
    using DocumentFormat.OpenXml;
    using DocumentFormat.OpenXml.Packaging;
    using DocumentFormat.OpenXml.Wordprocessing;
    using System;
    using System.Collections.Generic;
    using System.Globalization;
    using System.Linq;
    using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

    /// <summary>
    /// Quan hệ ảnh theo phần chứa thẻ, mã riêng cho hình neo và căn giữa hình neo.
    /// </summary>
    public static partial class MiniWord
    {
        /// <summary>Tên tạm của hình neo vừa chèn; ký tự ngay sau là <c>C</c> (căn giữa) hoặc <c>N</c>.</summary>
        private const string PendingAnchorName = "MiniWord.PendingAnchor:";

        /// <summary>Lề trong mặc định hai bên ô bảng của Word (twip).</summary>
        private const int DefaultCellMargin = 108;

        private const int EmuPerTwip = 635;

        private static ImagePart AddImagePart(OpenXmlPart owner, PartTypeInfo type)
        {
            if (owner is HeaderPart header) return header.AddImagePart(type);
            if (owner is FooterPart footer) return footer.AddImagePart(type);
            return ((MainDocumentPart)owner).AddImagePart(type);
        }

        /// <summary>
        /// Chạy sau khi mọi thẻ đã điền: lúc đó hàng bảng đã nằm trong bảng và không còn bản sao nào được nhân thêm,
        /// nên đọc được bề rộng cột và cấp được mã không trùng. Ảnh cùng dòng không bị đụng tới.
        /// </summary>
        private static void FinishPictureAnchors(MainDocumentPart main)
        {
            var roots = new List<OpenXmlPartRootElement>();
            roots.AddRange(main.HeaderParts.Select(p => (OpenXmlPartRootElement)p.Header));
            roots.AddRange(main.FooterParts.Select(p => (OpenXmlPartRootElement)p.Footer));
            roots.Add(main.Document);

            var drawings = roots.SelectMany(r => r.Descendants<DW.DocProperties>()).ToList();
            var pending = drawings.Where(IsPendingAnchor).ToList();
            if (pending.Count == 0) return;

            var used = new HashSet<uint>(drawings.Where(d => !IsPendingAnchor(d) && d.Id != null).Select(d => d.Id.Value));
            uint id = 1; // 1 là mã của mọi ảnh cùng dòng do MiniWord chèn
            foreach (var properties in pending)
            {
                do id++;
                while (used.Contains(id));

                var centre = properties.Name.Value.EndsWith("C", StringComparison.Ordinal);
                properties.Id = id;
                properties.Name = $"Picture {Guid.NewGuid()}";

                if (!(properties.Parent is DW.Anchor anchor)) continue;
                anchor.AnchorId = (0x20000000U + id).ToString("X8", CultureInfo.InvariantCulture);
                if (centre) CentreAnchor(anchor, main);
            }
        }

        private static bool IsPendingAnchor(DW.DocProperties properties) =>
            properties.Name?.Value?.StartsWith(PendingAnchorName, StringComparison.Ordinal) == true;

        /// <summary>
        /// Thụt lề hai bên bằng nhau (kể cả không thụt) thì để Word tự căn giữa theo cột — trong ô bảng, "cột" là vùng chữ
        /// của ô. Thụt lệch thì Word không có kiểu căn tương ứng nên phải tính tọa độ từ bề rộng vùng chữ; không biết
        /// chắc bề rộng thì cũng căn giữa theo cột, không đoán (đoán sai hình văng ra ngoài trang).
        /// </summary>
        private static void CentreAnchor(DW.Anchor anchor, MainDocumentPart main)
        {
            var position = anchor.GetFirstChild<DW.HorizontalPosition>();
            if (position == null) return;

            var offset = CentreOffset(anchor, main);
            position.RemoveAllChildren();
            if (offset == null)
                position.Append(new DW.HorizontalAlignment("center"));
            else
                position.Append(new DW.PositionOffset(offset.Value.ToString(CultureInfo.InvariantCulture)));
        }

        /// <returns>Tọa độ so với cột (EMU), hoặc <c>null</c> khi căn giữa theo cột là đúng / là cách duy nhất.</returns>
        private static long? CentreOffset(DW.Anchor anchor, MainDocumentPart main)
        {
            var paragraph = anchor.Ancestors<Paragraph>().FirstOrDefault();
            var extent = anchor.GetFirstChild<DW.Extent>();
            if (paragraph == null || extent?.Cx == null) return null;

            ResolveIndent(paragraph, main, out var left, out var right);
            if (left == right) return null;

            var width = TextWidth(paragraph, main);
            if (width == null || width.Value - left - right <= 0) return null;

            // Tâm vùng chữ của đoạn: left + (width - left - right) / 2.
            return (width.Value + left - right) * (long)EmuPerTwip / 2 - extent.Cx.Value / 2;
        }

        /// <summary>
        /// Thụt lề hiệu lực của dòng chứa hình: trực tiếp trên đoạn, rồi style (kể cả basedOn), rồi mặc định tài liệu;
        /// mỗi thuộc tính lấy ở mức gần nhất có khai. Thụt dòng đầu / treo cộng vào lề trái. Không đọc thụt lề của danh
        /// sách đánh số và của table style.
        /// </summary>
        private static void ResolveIndent(Paragraph paragraph, MainDocumentPart main, out int left, out int right)
        {
            int? foundLeft = null, foundRight = null, firstLine = null;
            foreach (var indent in IndentLevels(paragraph, main))
            {
                if (indent == null) continue;
                var declaredLeft = indent.Left?.Value ?? indent.Start?.Value;
                var declaredRight = indent.Right?.Value ?? indent.End?.Value;
                if (foundLeft == null && declaredLeft != null) foundLeft = ParseTwips(declaredLeft);
                if (foundRight == null && declaredRight != null) foundRight = ParseTwips(declaredRight);

                // Treo và thụt dòng đầu loại trừ nhau: mức gần nhất khai một trong hai thì quyết định.
                if (firstLine == null && indent.Hanging?.Value != null) firstLine = -ParseTwips(indent.Hanging.Value);
                if (firstLine == null && indent.FirstLine?.Value != null) firstLine = ParseTwips(indent.FirstLine.Value);
            }

            left = (foundLeft ?? 0) + (firstLine ?? 0);
            right = foundRight ?? 0;
        }

        private static IEnumerable<Indentation> IndentLevels(Paragraph paragraph, MainDocumentPart main)
        {
            yield return paragraph.ParagraphProperties?.Indentation;

            var styles = main.StyleDefinitionsPart?.Styles;
            if (styles == null) yield break;

            var styleId = paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
            foreach (var style in StyleChain(styles, styleId, StyleValues.Paragraph))
                yield return style.StyleParagraphProperties?.Indentation;

            yield return styles.DocDefaults?.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle?.Indentation;
        }

        /// <summary>Style có mã <paramref name="styleId"/> (hoặc style mặc định của loại đó) và các style nó dựa trên.</summary>
        private static IEnumerable<Style> StyleChain(Styles styles, string styleId, StyleValues type)
        {
            var style = styleId != null
                ? styles.Elements<Style>().FirstOrDefault(s => s.StyleId?.Value == styleId)
                : styles.Elements<Style>().FirstOrDefault(s => s.Type != null && s.Type.Value == type && s.Default?.Value == true);
            var seen = new HashSet<Style>();
            while (style != null && seen.Add(style))
            {
                yield return style;
                var basedOn = style.BasedOn?.Val?.Value;
                style = basedOn == null ? null : styles.Elements<Style>().FirstOrDefault(s => s.StyleId?.Value == basedOn);
            }
        }

        /// <summary>
        /// Bề rộng vùng chữ chứa đoạn (twip); <c>null</c> khi không xác định được. Không có nhánh cho khung chữ: ảnh của
        /// thẻ nằm trong khung chữ được gắn vào run bên ngoài (đoạn chứa khung), nên hình neo không bao giờ ở trong khung.
        /// </summary>
        private static int? TextWidth(Paragraph paragraph, MainDocumentPart main)
        {
            var cell = paragraph.Ancestors<TableCell>().FirstOrDefault();
            return cell != null ? CellTextWidth(cell, main) : SectionTextWidth(paragraph, main);
        }

        private static int? CellTextWidth(TableCell cell, MainDocumentPart main)
        {
            var row = cell.Parent as TableRow;
            var table = cell.Ancestors<Table>().FirstOrDefault();
            if (row == null || table == null) return null;

            var width = GridWidth(table, row, cell) ?? DeclaredWidth(cell);
            if (width == null) return null;

            var cellMargins = cell.TableCellProperties?.TableCellMargin;
            var tableProperties = table.GetFirstChild<TableProperties>();
            var margins = new List<OpenXmlElement> { cellMargins, tableProperties?.TableCellMarginDefault };
            var styles = main.StyleDefinitionsPart?.Styles;
            if (styles != null)
                margins.AddRange(StyleChain(styles, tableProperties?.TableStyle?.Val?.Value, StyleValues.Table)
                    .Select(s => (OpenXmlElement)s.StyleTableProperties?.GetFirstChild<TableCellMarginDefault>()));

            var text = width.Value - Margin(margins, "left", "start") - Margin(margins, "right", "end");
            return text > 0 ? text : (int?)null;
        }

        /// <summary>Tổng các cột lưới mà ô chiếm.</summary>
        private static int? GridWidth(Table table, TableRow row, TableCell cell)
        {
            var columns = table.GetFirstChild<TableGrid>()?.Elements<GridColumn>().ToList();
            if (columns == null) return null;

            var first = row.TableRowProperties?.GetFirstChild<GridBefore>()?.Val?.Value ?? 0;
            first += row.Elements<TableCell>().TakeWhile(c => c != cell).Sum(Span);
            var span = Span(cell);
            if (first < 0 || first + span > columns.Count) return null;

            var total = 0;
            foreach (var column in columns.Skip(first).Take(span))
            {
                var width = ParseTwips(column.Width?.Value);
                if (width <= 0) return null;
                total += width;
            }

            return total;
        }

        private static int Span(TableCell cell) => cell.TableCellProperties?.GridSpan?.Val?.Value ?? 1;

        private static int? DeclaredWidth(TableCell cell)
        {
            var declared = cell.TableCellProperties?.TableCellWidth;
            if (declared == null || declared.Type != null && declared.Type.Value != TableWidthUnitValues.Dxa) return null;
            var width = ParseTwips(declared.Width?.Value);
            return width > 0 ? width : (int?)null;
        }

        /// <summary>Lề một bên của ô: mức gần nhất có khai (ô, bảng, table style), không có thì mặc định của Word.</summary>
        private static int Margin(IEnumerable<OpenXmlElement> levels, string side, string logicalSide)
        {
            foreach (var level in levels)
            {
                var margin = level?.ChildElements.FirstOrDefault(c => c.LocalName == side || c.LocalName == logicalSide);
                var width = margin?.GetAttributes().FirstOrDefault(a => a.LocalName == "w").Value;
                if (width != null) return ParseTwips(width);
            }

            return DefaultCellMargin;
        }

        /// <summary>Bề rộng cột của section chứa đoạn; đầu / chân trang dùng trọn bề ngang của section trỏ tới nó.</summary>
        private static int? SectionTextWidth(Paragraph paragraph, MainDocumentPart main)
        {
            var body = main.Document.Body;
            var root = paragraph.Ancestors().LastOrDefault();
            var headerFooter = root is Header || root is Footer;

            SectionProperties section = null;
            if (headerFooter)
            {
                var part = root is Header header ? (OpenXmlPart)header.HeaderPart : ((Footer)root).FooterPart;
                var id = main.GetIdOfPart(part);
                var sections = body.Descendants<SectionProperties>().ToList();
                section = sections.FirstOrDefault(s => s.ChildElements.Any(c =>
                              c is HeaderReference h && h.Id?.Value == id || c is FooterReference f && f.Id?.Value == id))
                          ?? sections.LastOrDefault();
            }
            else
            {
                OpenXmlElement block = paragraph;
                while (block.Parent != null && block.Parent != body) block = block.Parent;
                for (; block != null && section == null; block = block.NextSibling())
                    section = block as SectionProperties ?? (block as Paragraph)?.ParagraphProperties?.SectionProperties;
            }

            var page = section?.GetFirstChild<PageSize>();
            if (page?.Width == null) return null;

            var margin = section.GetFirstChild<PageMargin>();
            var width = (int)page.Width.Value - (int)(margin?.Left?.Value ?? 1440U) - (int)(margin?.Right?.Value ?? 1440U)
                        - (int)(margin?.Gutter?.Value ?? 0U);

            var columns = headerFooter ? null : section.GetFirstChild<Columns>();
            var count = columns?.ColumnCount?.Value ?? 1;
            if (count > 1)
            {
                if (columns.EqualWidth?.Value == false) return null;
                var space = columns.Space?.Value == null ? 720 : ParseTwips(columns.Space.Value);
                width = (width - space * (count - 1)) / count;
            }

            return width > 0 ? width : (int?)null;
        }
    }
}
