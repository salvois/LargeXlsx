/*
LargeXlsx - Minimalistic .net library to write large XLSX files

Copyright 2020-2026 Salvatore ISAJA. All rights reserved.

Redistribution and use in source and binary forms, with or without
modification, are permitted provided that the following conditions are met:

1. Redistributions of source code must retain the above copyright notice,
this list of conditions and the following disclaimer.

2. Redistributions in binary form must reproduce the above copyright notice,
this list of conditions and the following disclaimer in the documentation
and/or other materials provided with the distribution.

THIS SOFTWARE IS PROVIDED THE COPYRIGHT HOLDER ``AS IS'' AND ANY EXPRESS
OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED WARRANTIES
OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE DISCLAIMED. IN
NO EVENT SHALL THE COPYRIGHT HOLDER BE LIABLE FOR ANY DIRECT,
INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES
(INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES;
LOSS OF USE, DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND
ON ANY THEORY OF LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT
(INCLUDING NEGLIGENCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF
THIS SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.
*/
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using NUnit.Framework;
using Shouldly;
using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace LargeXlsx.Tests;

public static class ImageTest
{
    // 1x1 transparent PNG
    private static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
    // Minimal JPEG-like payload: only the signature matters for the package structure
    private static readonly byte[] Jpeg = [0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x10, 0x4A, 0x46, 0x49, 0x46, 0x00, 0xFF, 0xD9];

    private static XlsxWriter CreateWriter(Stream stream) =>
#if NETCOREAPP2_1_OR_GREATER
        new(stream);
#else
        // ZIP64 does not work with DocumentFormat.OpenXml on .NET Framework
        new(new SharpCompressZipWriter(stream, XlsxCompressionLevel.Fastest, useZip64: false));
#endif

    private static WorksheetPart GetWorksheetPart(SpreadsheetDocument document, string name)
    {
        var sheetId = document.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().Single(s => s.Name == name).Id!.ToString()!;
        return (WorksheetPart)document.WorkbookPart!.GetPartById(sheetId);
    }

    private static void ShouldBeValid(SpreadsheetDocument document)
    {
        var errors = new OpenXmlValidator().Validate(document).Select(e => $"{e.Path?.XPath}: {e.Description}").ToList();
        errors.ShouldBeEmpty();
    }

    private static string[] GetZipEntries(Stream stream)
    {
        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        return archive.Entries.Select(e => e.FullName).ToArray();
    }

    [Test]
    public static void WriteImageFillsCurrentCell()
    {
        using var stream = new MemoryStream();
        using (var xlsxWriter = CreateWriter(stream))
        {
            xlsxWriter
                .BeginWorksheet("Sheet1")
                .BeginRow().Write("A1").WriteImage(XlsxImage.FromBytes(Png)).Write("C1");
            xlsxWriter.CurrentColumnNumber.ShouldBe(4);
        }

        using var document = SpreadsheetDocument.Open(stream, false);
        ShouldBeValid(document);
        var worksheetPart = GetWorksheetPart(document, "Sheet1");
        worksheetPart.Worksheet!.Descendants<Cell>().Select(c => c.CellReference!.Value).ShouldBe(["A1", "B1", "C1"]);
        var anchor = worksheetPart.DrawingsPart!.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>().Single();
        anchor.FromMarker!.ColumnId!.Text.ShouldBe("1");
        anchor.FromMarker!.RowId!.Text.ShouldBe("0");
        anchor.ToMarker!.ColumnId!.Text.ShouldBe("2");
        anchor.ToMarker!.RowId!.Text.ShouldBe("1");
        var imagePart = worksheetPart.DrawingsPart!.ImageParts.Single();
        imagePart.ContentType.ShouldBe("image/png");
        using var imageStream = imagePart.GetStream();
        using var imageCopy = new MemoryStream();
        imageStream.CopyTo(imageCopy);
        imageCopy.ToArray().ShouldBe(Png);
    }

    [Test]
    public static void WriteImageWithSpans()
    {
        using var stream = new MemoryStream();
        using (var xlsxWriter = CreateWriter(stream))
        {
            xlsxWriter
                .BeginWorksheet("Sheet1")
                .SkipRows(2)
                .BeginRow().SkipColumns(1).WriteImage(XlsxImage.FromBytes(Png), columnSpan: 3, rowSpan: 2).Write("E3");
        }

        using var document = SpreadsheetDocument.Open(stream, false);
        ShouldBeValid(document);
        var worksheetPart = GetWorksheetPart(document, "Sheet1");
        worksheetPart.Worksheet!.Descendants<Cell>().Select(c => c.CellReference!.Value).ShouldBe(["B3", "C3", "D3", "E3"]);
        var anchor = worksheetPart.DrawingsPart!.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>().Single();
        anchor.FromMarker!.ColumnId!.Text.ShouldBe("1");
        anchor.FromMarker!.RowId!.Text.ShouldBe("2");
        anchor.ToMarker!.ColumnId!.Text.ShouldBe("4");
        anchor.ToMarker!.RowId!.Text.ShouldBe("4");
    }

    [Test]
    public static void AddImageDoesNotWriteCells()
    {
        using var stream = new MemoryStream();
        using (var xlsxWriter = CreateWriter(stream))
        {
            xlsxWriter
                .BeginWorksheet("Sheet1")
                .AddImage(XlsxImage.FromBytes(Png), fromRow: 5, fromColumn: 3, rowCount: 4, columnCount: 2)
                .BeginRow().Write("A1");
            xlsxWriter.CurrentColumnNumber.ShouldBe(2);
        }

        using var document = SpreadsheetDocument.Open(stream, false);
        ShouldBeValid(document);
        var worksheetPart = GetWorksheetPart(document, "Sheet1");
        worksheetPart.Worksheet!.Descendants<Cell>().Select(c => c.CellReference!.Value).ShouldBe(["A1"]);
        var anchor = worksheetPart.DrawingsPart!.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>().Single();
        anchor.FromMarker!.ColumnId!.Text.ShouldBe("2");
        anchor.FromMarker!.RowId!.Text.ShouldBe("4");
        anchor.ToMarker!.ColumnId!.Text.ShouldBe("4");
        anchor.ToMarker!.RowId!.Text.ShouldBe("8");
    }

    [Test]
    public static void SameImageIsStoredOnce()
    {
        var image = XlsxImage.FromBytes(Png);
        using var stream = new MemoryStream();
        using (var xlsxWriter = CreateWriter(stream))
        {
            xlsxWriter.BeginWorksheet("Sheet1");
            for (var i = 0; i < 100; i++)
                xlsxWriter.BeginRow().Write(i).WriteImage(image);
            xlsxWriter
                .BeginWorksheet("Sheet2")
                .BeginRow().WriteImage(image);
        }

        GetZipEntries(stream).Count(e => e.StartsWith("xl/media/")).ShouldBe(1);
        using var document = SpreadsheetDocument.Open(stream, false);
        ShouldBeValid(document);
        GetWorksheetPart(document, "Sheet1").DrawingsPart!.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>().Count().ShouldBe(100);
        GetWorksheetPart(document, "Sheet2").DrawingsPart!.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>().Count().ShouldBe(1);
    }

    [Test]
    public static void MultipleFormats()
    {
        using var stream = new MemoryStream();
        using (var xlsxWriter = CreateWriter(stream))
        {
            xlsxWriter
                .BeginWorksheet("Sheet1")
                .BeginRow().WriteImage(XlsxImage.FromBytes(Png)).WriteImage(XlsxImage.FromBytes(Jpeg));
        }

        GetZipEntries(stream).Where(e => e.StartsWith("xl/media/")).OrderBy(e => e).ShouldBe(["xl/media/image1.png", "xl/media/image2.jpeg"]);
        using var document = SpreadsheetDocument.Open(stream, false);
        ShouldBeValid(document);
        GetWorksheetPart(document, "Sheet1").DrawingsPart!.ImageParts.Select(p => p.ContentType).OrderBy(t => t).ShouldBe(["image/jpeg", "image/png"]);
    }

    [Test]
    public static void SheetsWithoutImagesHaveNoDrawings()
    {
        using var stream = new MemoryStream();
        using (var xlsxWriter = CreateWriter(stream))
        {
            xlsxWriter
                .BeginWorksheet("Sheet1").BeginRow().Write("A1")
                .BeginWorksheet("Sheet2").BeginRow().WriteImage(XlsxImage.FromBytes(Png))
                .BeginWorksheet("Sheet3").BeginRow().Write("A1");
        }

        GetZipEntries(stream).Where(e => e.Contains("drawing")).OrderBy(e => e).ShouldBe(["xl/drawings/_rels/drawing2.xml.rels", "xl/drawings/drawing2.xml"]);
        using var document = SpreadsheetDocument.Open(stream, false);
        ShouldBeValid(document);
        GetWorksheetPart(document, "Sheet1").DrawingsPart.ShouldBeNull();
        GetWorksheetPart(document, "Sheet2").DrawingsPart.ShouldNotBeNull();
        GetWorksheetPart(document, "Sheet3").DrawingsPart.ShouldBeNull();
    }

    [Test]
    public static void ImageAfterOtherWorksheetElements()
    {
        using var stream = new MemoryStream();
        using (var xlsxWriter = CreateWriter(stream))
        {
            xlsxWriter
                .BeginWorksheet("Sheet1")
                .BeginRow().Write("A1", columnSpan: 2).WriteImage(XlsxImage.FromBytes(Png))
                .SetAutoFilter(1, 1, 1, 3)
                .AddDataValidation(1, 1, 1, 1, new XlsxDataValidation(validationType: XlsxDataValidation.ValidationType.Whole))
                .SetHeaderFooter(new XlsxHeaderFooter(oddHeader: "&CHeader"))
                .AddRowPageBreakBefore(2)
                .AddColumnPageBreakBefore(2);
        }

        using var document = SpreadsheetDocument.Open(stream, false);
        ShouldBeValid(document);
    }

    [Test]
    public static void FromStreamReadsImmediately()
    {
        IXlsxImage image;
        using (var imageStream = new MemoryStream(Png))
            image = XlsxImage.FromStream(imageStream);
        image.Format.ShouldBe(XlsxImageFormat.Png);

        using var stream = new MemoryStream();
        using (var xlsxWriter = CreateWriter(stream))
            xlsxWriter.BeginWorksheet("Sheet1").BeginRow().WriteImage(image);

        using var document = SpreadsheetDocument.Open(stream, false);
        ShouldBeValid(document);
    }

    [Test]
    public static async Task FromStreamAsyncReadsImmediately()
    {
        IXlsxImage image;
        using (var imageStream = new MemoryStream(Jpeg))
            image = await XlsxImage.FromStreamAsync(imageStream);
        image.Format.ShouldBe(XlsxImageFormat.Jpeg);
    }

    [Test]
    public static void FromFileStreamsContentOnDispose()
    {
        var path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.bin");
        try
        {
            File.WriteAllBytes(path, Png);
            var image = XlsxImage.FromFile(path);
            image.Format.ShouldBe(XlsxImageFormat.Png);

            using var stream = new MemoryStream();
            using (var xlsxWriter = CreateWriter(stream))
                xlsxWriter.BeginWorksheet("Sheet1").BeginRow().WriteImage(image);

            using var document = SpreadsheetDocument.Open(stream, false);
            ShouldBeValid(document);
            using var imageStream = GetWorksheetPart(document, "Sheet1").DrawingsPart!.ImageParts.Single().GetStream();
            using var imageCopy = new MemoryStream();
            imageStream.CopyTo(imageCopy);
            imageCopy.ToArray().ShouldBe(Png);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Test]
    public static void FromFileNotFound()
    {
        Should.Throw<FileNotFoundException>(() => XlsxImage.FromFile(Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.png")));
    }

    [TestCase(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00 }, XlsxImageFormat.Png)]
    [TestCase(new byte[] { 0xFF, 0xD8, 0xFF, 0xDB }, XlsxImageFormat.Jpeg)]
    [TestCase(new byte[] { 0x47, 0x49, 0x46, 0x38, 0x39, 0x61 }, XlsxImageFormat.Gif)]
    [TestCase(new byte[] { 0x42, 0x4D, 0x00, 0x00 }, XlsxImageFormat.Bmp)]
    [TestCase(new byte[] { 0x49, 0x49, 0x2A, 0x00 }, XlsxImageFormat.Tiff)]
    [TestCase(new byte[] { 0x4D, 0x4D, 0x00, 0x2A }, XlsxImageFormat.Tiff)]
    public static void DetectFormat(byte[] data, XlsxImageFormat expected)
    {
        XlsxImage.FromBytes(data).Format.ShouldBe(expected);
    }

    [Test]
    public static void UnknownFormat()
    {
        Should.Throw<ArgumentException>(() => XlsxImage.FromBytes([1, 2, 3]));
        XlsxImage.FromBytes([1, 2, 3], XlsxImageFormat.Gif).Format.ShouldBe(XlsxImageFormat.Gif);
    }

    [Test]
    public static void InvalidArguments()
    {
        using var stream = new MemoryStream();
        using var xlsxWriter = new XlsxWriter(stream);
        var image = XlsxImage.FromBytes(Png);
        Should.Throw<InvalidOperationException>(() => xlsxWriter.WriteImage(image));
        xlsxWriter.BeginWorksheet("Sheet1");
        Should.Throw<InvalidOperationException>(() => xlsxWriter.WriteImage(image));
        xlsxWriter.BeginRow();
        Should.Throw<ArgumentNullException>(() => xlsxWriter.WriteImage(null!));
        Should.Throw<ArgumentOutOfRangeException>(() => xlsxWriter.WriteImage(image, columnSpan: 0));
        Should.Throw<ArgumentOutOfRangeException>(() => xlsxWriter.WriteImage(image, rowSpan: 0));
        Should.Throw<ArgumentOutOfRangeException>(() => xlsxWriter.AddImage(image, 0, 1));
        Should.Throw<ArgumentOutOfRangeException>(() => xlsxWriter.AddImage(image, 1, 0));
        Should.Throw<ArgumentOutOfRangeException>(() => xlsxWriter.AddImage(image, Limits.MaxRowCount, 1, rowCount: 2));
        Should.Throw<ArgumentOutOfRangeException>(() => xlsxWriter.AddImage(image, 1, Limits.MaxColumnCount, columnCount: 2));
        xlsxWriter.CurrentColumnNumber.ShouldBe(1);
    }
}
