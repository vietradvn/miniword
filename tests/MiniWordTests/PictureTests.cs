using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;
using MiniSoftware.Common.Enums;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace MiniWordTests
{
    /// <summary>Ảnh đặt bằng thẻ ở đầu / chân trang, hình neo căn giữa và mã của hình neo.</summary>
    public class PictureTests
    {
        private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>A4, lề 1134 hai bên: vùng chữ rộng 9638 twip.</summary>
        private const string Page =
            "<w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1134\" w:right=\"1134\" w:bottom=\"1134\" w:left=\"1134\" " +
            "w:header=\"567\" w:footer=\"567\" w:gutter=\"0\"/>";

        private const int PageText = 9638;

        /// <summary>Ảnh 60 px = 571500 EMU.</summary>
        private const long HalfPicture = 571500 / 2;

        // PNG 1×1.
        private static readonly byte[] Png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpjNwAAAABJRU5ErkJggg==");

        private static MiniWordPicture Inline() => new MiniWordPicture(Png, Extension.Png, 60, 60);

        private static MiniWordPicture Anchored(bool centre = true) => new MiniWordPicture(Png, Extension.Png, 60, 60)
        {
            WrappingType = MiniWordPictureWrappingType.Anchor,
            BehindDoc = true,
            AllowOverlap = true,
            CenterHorizontally = centre,
        };

        private static string P(string text, string pPr = "") =>
            (pPr.Length == 0 ? "<w:p>" : $"<w:p><w:pPr>{pPr}</w:pPr>") + $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

        private static string Ind(string attributes) => $"<w:ind {attributes}/>";

        private static string Cell(string content, string tcPr = "<w:tcW w:w=\"4500\" w:type=\"dxa\"/>") =>
            $"<w:tc><w:tcPr>{tcPr}</w:tcPr>{content}</w:tc>";

        private static string Table(string rows, string tblPr = "", string grid = "4500,4500") =>
            $"<w:tbl><w:tblPr>{tblPr}<w:tblW w:w=\"9000\" w:type=\"dxa\"/></w:tblPr>" +
            (grid == null ? "" : "<w:tblGrid>" + string.Concat(grid.Split(',').Select(c => $"<w:gridCol w:w=\"{c}\"/>")) + "</w:tblGrid>") +
            rows + "</w:tbl>";

        private static byte[] Build(string body, string header = null, string footer = null, string styles = null,
            string sectionExtra = "")
        {
            using var stream = new MemoryStream();
            using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = document.AddMainDocumentPart();
                var references = "";
                if (header != null)
                {
                    Feed(main.AddNewPart<HeaderPart>("rIdHeader"), $"<w:hdr xmlns:w=\"{W}\">{header}</w:hdr>");
                    references += "<w:headerReference w:type=\"default\" r:id=\"rIdHeader\"/>";
                }

                if (footer != null)
                {
                    Feed(main.AddNewPart<FooterPart>("rIdFooter"), $"<w:ftr xmlns:w=\"{W}\">{footer}</w:ftr>");
                    references += "<w:footerReference w:type=\"default\" r:id=\"rIdFooter\"/>";
                }

                if (styles != null)
                    Feed(main.AddNewPart<StyleDefinitionsPart>(), $"<w:styles xmlns:w=\"{W}\">{styles}</w:styles>");

                Feed(main, $"<w:document xmlns:w=\"{W}\" xmlns:r=\"{R}\"><w:body>{body}" +
                           $"<w:sectPr>{references}{Page}{sectionExtra}</w:sectPr></w:body></w:document>");
            }

            return stream.ToArray();
        }

        private static void Feed(OpenXmlPart part, string xml) =>
            part.FeedData(new MemoryStream(Encoding.UTF8.GetBytes(xml)));

        private static WordprocessingDocument Fill(byte[] template, Dictionary<string, object> data)
        {
            var stream = new MemoryStream();
            MiniWord.SaveAsByTemplate(stream, template, data);
            stream.Position = 0;
            return WordprocessingDocument.Open(stream, false);
        }

        private static Dictionary<string, object> Data(string key, object value) =>
            new Dictionary<string, object> { [key] = value };

        /// <summary>Mỗi ảnh của phần trỏ tới một ảnh thuộc chính phần đó.</summary>
        private static int ResolvedPictures(OpenXmlPart part)
        {
            var blips = part.RootElement.Descendants<A.Blip>().ToList();
            foreach (var blip in blips)
                Assert.IsType<ImagePart>(part.GetPartById(blip.Embed.Value));
            return blips.Count;
        }

        [Fact]
        public void PicturesInHeaderAndFooterBelongToThatPart()
        {
            using var document = Fill(Build(P("{{pic}}"), header: P("{{pic}}"), footer: P("{{pic}}")), Data("pic", Inline()));
            var main = document.MainDocumentPart;

            Assert.Equal(1, ResolvedPictures(main.HeaderParts.Single()));
            Assert.Equal(1, ResolvedPictures(main.FooterParts.Single()));
            Assert.Equal(1, ResolvedPictures(main));
            // Thân không giữ ảnh của đầu / chân trang.
            Assert.Single(main.ImageParts);
        }

        [Fact]
        public void PicturesInRepeatedRowsAndForeachInHeaderAndFooterBelongToThatPart()
        {
            var items = new List<Dictionary<string, object>>
            {
                new Dictionary<string, object> { ["photo"] = Inline() },
                new Dictionary<string, object> { ["photo"] = Inline() },
            };
            var header = Table("<w:tr>" + Cell(P("{{TableStart:items}}{{items.photo}}{{TableEnd:items}}")) + "</w:tr>", grid: "4500") + P("");
            var footer = P("@foreach {{items}}") + P("{{photo}}") + P("@endforeach") + P("");

            using var document = Fill(Build(P("Thân"), header, footer), Data("items", items));
            var main = document.MainDocumentPart;

            Assert.Equal(2, ResolvedPictures(main.HeaderParts.Single()));
            Assert.Equal(2, ResolvedPictures(main.FooterParts.Single()));
            Assert.Empty(main.ImageParts);
        }

        [Fact]
        public void PictureListInHeaderBelongsToThatPart()
        {
            using var document = Fill(Build(P("Thân"), header: P("{{pics}}")),
                Data("pics", new List<MiniWordPicture> { Inline(), Inline() }));

            Assert.Equal(2, ResolvedPictures(document.MainDocumentPart.HeaderParts.Single()));
            Assert.Empty(document.MainDocumentPart.ImageParts);
        }

        [Fact]
        public void InlinePictureIdsAreUnchanged()
        {
            using var document = Fill(Build(P("{{pic}} {{pic}}"), header: P("{{pic}}")), Data("pic", Inline()));
            var main = document.MainDocumentPart;

            var ids = main.Document.Descendants<DW.DocProperties>()
                .Concat(main.HeaderParts.Single().Header.Descendants<DW.DocProperties>())
                .Select(d => d.Id.Value);
            Assert.Equal(new uint[] { 1, 1, 1 }, ids);
        }

        [Fact]
        public void AnchorIsNotCentredByDefault()
        {
            var picture = Anchored(centre: false);
            picture.HorizontalPositionOffset = 10;
            using var document = Fill(Build(P("{{pic}}", Ind("w:left=\"4536\""))), Data("pic", picture));

            var position = document.MainDocumentPart.Document.Descendants<DW.HorizontalPosition>().Single();
            Assert.Equal(DW.HorizontalRelativePositionValues.Column, position.RelativeFrom.Value);
            Assert.Equal("95250", position.PositionOffset.Text);
            Assert.Null(position.HorizontalAlignment);
        }

        [Fact]
        public void AnchorIdsAreUniqueAcrossPartsAndRepeatedRows()
        {
            var items = new List<Dictionary<string, object>>
            {
                new Dictionary<string, object> { ["photo"] = Anchored() },
                new Dictionary<string, object> { ["photo"] = Anchored() },
            };
            var rows = Table("<w:tr>" + Cell(P("{{TableStart:items}}{{items.photo}}{{TableEnd:items}}")) + "</w:tr>", grid: "4500");
            // Mẫu đã có sẵn một hình mang mã 2.
            const string existing =
                "<w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\">" +
                "<wp:extent cx=\"10\" cy=\"10\"/><wp:docPr id=\"2\" name=\"Có sẵn\"/></wp:inline></w:drawing></w:r></w:p>";
            var data = new Dictionary<string, object> { ["items"] = items, ["pic"] = Anchored(), ["inline"] = Inline() };

            using var document = Fill(
                Build(existing + rows + P("{{pic}} {{inline}}"), header: rows + P(""), footer: P("{{pic}}")), data);
            var main = document.MainDocumentPart;
            var roots = new OpenXmlElement[]
                { main.Document, main.HeaderParts.Single().Header, main.FooterParts.Single().Footer };

            var anchors = roots.SelectMany(r => r.Descendants<DW.Anchor>()).ToList();
            var anchorIds = anchors.Select(a => a.GetFirstChild<DW.DocProperties>().Id.Value).ToList();
            Assert.Equal(6, anchorIds.Count);
            Assert.Equal(anchorIds.Count, anchorIds.Distinct().Count());
            Assert.DoesNotContain(1U, anchorIds);
            Assert.DoesNotContain(2U, anchorIds);
            Assert.Equal(anchors.Count, anchors.Select(a => a.AnchorId.Value).Distinct().Count());
            Assert.All(roots.SelectMany(r => r.Descendants<DW.DocProperties>()),
                d => Assert.DoesNotContain("PendingAnchor", d.Name.Value));
        }

        private static string Position(WordprocessingDocument document, OpenXmlElement root = null)
        {
            var position = (root ?? document.MainDocumentPart.Document).Descendants<DW.HorizontalPosition>().Single();
            Assert.Equal(DW.HorizontalRelativePositionValues.Column, position.RelativeFrom.Value);
            return position.HorizontalAlignment?.Text ?? position.PositionOffset.Text;
        }

        /// <summary>Tọa độ để tâm hình trùng tâm vùng chữ rộng <paramref name="width"/> có thụt lề trái / phải.</summary>
        private static string Offset(int width, int left, int right = 0) =>
            ((width + left - right) * 635L / 2 - HalfPicture).ToString();

        [Theory]
        [InlineData("")]
        [InlineData("<w:ind w:left=\"700\" w:right=\"700\"/>")]
        public void EvenIndentUsesColumnCentre(string indent)
        {
            using var document = Fill(Build(P("{{pic}}", indent)), Data("pic", Anchored()));
            Assert.Equal("center", Position(document));
        }

        [Theory]
        [InlineData("w:left=\"4536\"", 4536, 0)]
        [InlineData("w:start=\"4000\" w:end=\"800\"", 4000, 800)]
        [InlineData("w:left=\"4000\" w:firstLine=\"900\"", 4900, 0)]
        [InlineData("w:left=\"4000\" w:hanging=\"500\"", 3500, 0)]
        public void UnevenIndentIsComputedFromPageWidth(string indent, int left, int right)
        {
            using var document = Fill(Build(P("{{pic}}", Ind(indent))), Data("pic", Anchored()));
            Assert.Equal(Offset(PageText, left, right), Position(document));
        }

        [Fact]
        public void IndentComesFromStyleChainAndEachSideIsInheritedSeparately()
        {
            const string styles =
                "<w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:pPr><w:ind w:left=\"4536\" w:right=\"900\"/></w:pPr></w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"Sign\"><w:basedOn w:val=\"Base\"/></w:style>";
            // Đoạn chỉ khai lề phải: lề trái vẫn lấy của style gốc.
            var body = P("{{pic}}", "<w:pStyle w:val=\"Sign\"/><w:ind w:right=\"200\"/>");

            using var document = Fill(Build(body, styles: styles), Data("pic", Anchored()));
            Assert.Equal(Offset(PageText, 4536, 200), Position(document));
        }

        [Fact]
        public void HeaderAndFooterUseTheWidthOfTheSectionThatReferencesThem()
        {
            using var document = Fill(
                Build(P("Thân"), header: P("{{pic}}", Ind("w:left=\"5000\"")), footer: P("{{pic}}", Ind("w:left=\"3000\""))),
                Data("pic", Anchored()));
            var main = document.MainDocumentPart;

            Assert.Equal(Offset(PageText, 5000), Position(document, main.HeaderParts.Single().Header));
            Assert.Equal(Offset(PageText, 3000), Position(document, main.FooterParts.Single().Footer));
        }

        [Fact]
        public void EachSectionUsesItsOwnPageWidth()
        {
            const string landscape =
                "<w:sectPr><w:pgSz w:w=\"16838\" w:h=\"11906\"/><w:pgMar w:left=\"1000\" w:right=\"838\" w:top=\"1\" w:bottom=\"1\" w:header=\"1\" w:footer=\"1\" w:gutter=\"0\"/></w:sectPr>";
            var body = P("{{first}}", landscape + Ind("w:left=\"6000\"")) + P("{{second}}", Ind("w:left=\"6000\""));
            // sectPr phải đứng cuối pPr.
            body = body.Replace(landscape + Ind("w:left=\"6000\""), Ind("w:left=\"6000\"") + landscape);

            using var document = Fill(Build(body),
                new Dictionary<string, object> { ["first"] = Anchored(), ["second"] = Anchored() });
            var positions = document.MainDocumentPart.Document.Descendants<DW.HorizontalPosition>()
                .Select(p => p.PositionOffset.Text).ToArray();

            Assert.Equal(new[] { Offset(15000, 6000), Offset(PageText, 6000) }, positions);
        }

        [Fact]
        public void ColumnWidthIsUsedInMultiColumnSection()
        {
            using var document = Fill(
                Build(P("{{pic}}", Ind("w:left=\"1000\"")), sectionExtra: "<w:cols w:num=\"2\" w:space=\"638\"/>"),
                Data("pic", Anchored()));

            Assert.Equal(Offset((PageText - 638) / 2, 1000), Position(document));
        }

        [Theory]
        // Lề trong mặc định 108 mỗi bên.
        [InlineData("", "<w:tcW w:w=\"4500\" w:type=\"dxa\"/>", "4500,4500", 4284)]
        // Lề của bảng, rồi lề riêng của ô (đè lề bảng).
        [InlineData("<w:tblCellMar><w:left w:w=\"300\" w:type=\"dxa\"/><w:right w:w=\"200\" w:type=\"dxa\"/></w:tblCellMar>",
            "<w:tcW w:w=\"4500\" w:type=\"dxa\"/>", "4500,4500", 4000)]
        [InlineData("<w:tblCellMar><w:left w:w=\"300\" w:type=\"dxa\"/><w:right w:w=\"200\" w:type=\"dxa\"/></w:tblCellMar>",
            "<w:tcW w:w=\"4500\" w:type=\"dxa\"/><w:tcMar><w:left w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tcMar>",
            "4500,4500", 4500)]
        // Ô gộp hai cột.
        [InlineData("", "<w:gridSpan w:val=\"2\"/>", "4000,3000", 6784)]
        // Lưới cột thắng bề rộng khai ở ô; không có lưới thì dùng bề rộng khai.
        [InlineData("", "<w:tcW w:w=\"2000\" w:type=\"dxa\"/>", "4500", 4284)]
        [InlineData("", "<w:tcW w:w=\"5000\" w:type=\"dxa\"/>", null, 4784)]
        public void UnevenIndentInCellIsComputedFromCellTextWidth(string tblPr, string tcPr, string grid, int width)
        {
            var body = Table("<w:tr>" + Cell(P("{{pic}}", Ind("w:left=\"900\"")), tcPr) + "</w:tr>", tblPr, grid) + P("");

            using var document = Fill(Build(body), Data("pic", Anchored()));
            Assert.Equal(Offset(width, 900), Position(document));
        }

        [Fact]
        public void CellAfterSkippedColumnsUsesItsOwnColumn()
        {
            var body = Table(
                "<w:tr><w:trPr><w:gridBefore w:val=\"1\"/></w:trPr>" + Cell(P("x")) +
                Cell(P("{{pic}}", Ind("w:left=\"900\""))) + "</w:tr>", grid: "1000,2000,6000") + P("");

            using var document = Fill(Build(body), Data("pic", Anchored()));
            Assert.Equal(Offset(6000 - 216, 900), Position(document));
        }

        [Fact]
        public void TableStyleCellMarginsAreUsed()
        {
            const string styles =
                "<w:style w:type=\"table\" w:styleId=\"Grid\"><w:tblPr><w:tblCellMar>" +
                "<w:left w:w=\"50\" w:type=\"dxa\"/><w:right w:w=\"50\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>";
            var body = Table("<w:tr>" + Cell(P("{{pic}}", Ind("w:left=\"900\""))) + "</w:tr>",
                "<w:tblStyle w:val=\"Grid\"/>") + P("");

            using var document = Fill(Build(body, styles: styles), Data("pic", Anchored()));
            Assert.Equal(Offset(4400, 900), Position(document));
        }

        [Fact]
        public void UnknownCellWidthFallsBackToColumnCentre()
        {
            var body = Table("<w:tr>" + Cell(P("{{pic}}", Ind("w:left=\"900\"")), "<w:tcW w:w=\"2500\" w:type=\"pct\"/>") + "</w:tr>",
                grid: null) + P("");

            using var document = Fill(Build(body), Data("pic", Anchored()));
            Assert.Equal("center", Position(document));
        }

        [Fact]
        public void RepeatedRowIsMeasuredInItsTable()
        {
            var items = new List<Dictionary<string, object>>
            {
                new Dictionary<string, object> { ["photo"] = Anchored() },
            };
            var body = Table("<w:tr>" + Cell(P("{{TableStart:items}}{{items.photo}}{{TableEnd:items}}", Ind("w:left=\"900\""))) +
                             "</w:tr>") + P("");

            using var document = Fill(Build(body), Data("items", items));
            Assert.Equal(Offset(4284, 900), Position(document));
        }

        [Fact]
        public void AnchoredPicturesAreValidOpenXml()
        {
            var table = Table("<w:tr>" + Cell(P("{{pic}}", Ind("w:left=\"900\""))) + Cell(P("{{pic}}")) + "</w:tr>");

            using var document = Fill(Build(table + P("{{pic}}"), header: P("{{pic}}"), footer: P("{{pic}}")),
                Data("pic", Anchored()));

            var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document)
                .Select(e => $"{e.Part?.Uri}: {e.Description}");
            Assert.Empty(errors);
        }
    }
}
