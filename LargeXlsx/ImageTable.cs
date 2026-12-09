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
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace LargeXlsx
{
    /// <summary>
    /// Workbook-wide registry of images, deduplicated by instance, together with their placements on worksheets.
    /// Saves the xl/media parts and, for each worksheet with images, its drawing part and relationships.
    /// </summary>
    internal sealed class ImageTable
    {
        private readonly Dictionary<IXlsxImage, ImageContainer> _containers = [];
        private int _anchorCount;

        public IEnumerable<XlsxImageFormat> UsedFormats => _containers.Values.Select(c => c.Image.Format).Distinct();

        public bool HasDrawing(int sheetId) => _containers.Values.Any(c => c.Anchors.Any(a => a.SheetId == sheetId));

        public void AddAnchor(int sheetId, IXlsxImage image, int fromRow, int fromColumn, int rowCount, int columnCount)
        {
            if (image == null) throw new ArgumentNullException(nameof(image));
            if (!_containers.TryGetValue(image, out var container))
            {
                container = new ImageContainer(_containers.Count + 1, image);
                _containers.Add(image, container);
            }
            container.Anchors.Add(new ImageAnchor(sheetId, _anchorCount++, fromRow, fromColumn, rowCount, columnCount));
        }

        public async Task Save(IZipWriter zipWriter, CustomWriter customWriter)
        {
            foreach (var container in _containers.Values)
            {
#if NETCOREAPP2_1_OR_GREATER
                await using var stream = zipWriter.CreateEntry($"xl/media/{container.FileName}");
#else
                using var stream = zipWriter.CreateEntry($"xl/media/{container.FileName}");
#endif
                await container.Image.WriteToAsync(stream).ConfigureAwait(false);
            }

            var sheetIds = _containers.Values.SelectMany(c => c.Anchors).Select(a => a.SheetId).Distinct().OrderBy(id => id);
            foreach (var sheetId in sheetIds)
            {
                await SaveDrawing(zipWriter, customWriter, sheetId).ConfigureAwait(false);
                await SaveDrawingRels(zipWriter, customWriter, sheetId).ConfigureAwait(false);
                await SaveWorksheetRels(zipWriter, customWriter, sheetId).ConfigureAwait(false);
            }
        }

        private async Task SaveDrawing(IZipWriter zipWriter, CustomWriter customWriter, int sheetId)
        {
#if NETCOREAPP2_1_OR_GREATER
            await using var stream = zipWriter.CreateEntry($"xl/drawings/drawing{sheetId}.xml");
#else
            using var stream = zipWriter.CreateEntry($"xl/drawings/drawing{sheetId}.xml");
#endif
            customWriter.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"u8
                                + "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\""u8
                                + " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\""u8
                                + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n"u8);
            // Pictures are written in insertion order, which determines their z-order
            var placements = _containers.Values
                .SelectMany(c => c.Anchors.Where(a => a.SheetId == sheetId).Select(a => (Container: c, Anchor: a)))
                .OrderBy(p => p.Anchor.Order);
            var index = 0;
            foreach (var (container, anchor) in placements)
            {
                index++;
                // Anchor coordinates are zero-based; the "to" marker is the top-left corner of the cell after the range,
                // so that the picture fills the cell range exactly and is moved and resized together with the cells.
                await customWriter
                    .Append("<xdr:twoCellAnchor><xdr:from><xdr:col>"u8)
                    .Append(anchor.FromColumn - 1)
                    .Append("</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>"u8)
                    .Append(anchor.FromRow - 1)
                    .Append("</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>"u8)
                    .Append(anchor.FromColumn - 1 + anchor.ColumnCount)
                    .Append("</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>"u8)
                    .Append(anchor.FromRow - 1 + anchor.RowCount)
                    .Append("</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"u8)
                    .Append("<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\""u8)
                    .Append(index + 1)
                    .Append("\" name=\"Picture "u8)
                    .Append(index)
                    .Append("\"/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr>"u8)
                    .Append("<xdr:blipFill><a:blip r:embed=\"RidImg"u8)
                    .Append(container.Id)
                    .Append("\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>"u8)
                    .Append("<xdr:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"u8)
                    .Append("</xdr:pic><xdr:clientData/></xdr:twoCellAnchor>\n"u8)
                    .TryFlushToAsync(stream).ConfigureAwait(false);
            }
            await customWriter.Append("</xdr:wsDr>"u8).FlushToAsync(stream).ConfigureAwait(false);
        }

        private async Task SaveDrawingRels(IZipWriter zipWriter, CustomWriter customWriter, int sheetId)
        {
#if NETCOREAPP2_1_OR_GREATER
            await using var stream = zipWriter.CreateEntry($"xl/drawings/_rels/drawing{sheetId}.xml.rels");
#else
            using var stream = zipWriter.CreateEntry($"xl/drawings/_rels/drawing{sheetId}.xml.rels");
#endif
            customWriter.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"u8
                                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"u8);
            foreach (var container in _containers.Values.Where(c => c.Anchors.Any(a => a.SheetId == sheetId)))
            {
                await customWriter
                    .Append("<Relationship Id=\"RidImg"u8)
                    .Append(container.Id)
                    .Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/"u8)
                    .AppendEscapedXmlString(container.FileName, false)
                    .Append("\"/>\n"u8)
                    .TryFlushToAsync(stream).ConfigureAwait(false);
            }
            await customWriter.Append("</Relationships>"u8).FlushToAsync(stream).ConfigureAwait(false);
        }

        private static async Task SaveWorksheetRels(IZipWriter zipWriter, CustomWriter customWriter, int sheetId)
        {
#if NETCOREAPP2_1_OR_GREATER
            await using var stream = zipWriter.CreateEntry($"xl/worksheets/_rels/sheet{sheetId}.xml.rels");
#else
            using var stream = zipWriter.CreateEntry($"xl/worksheets/_rels/sheet{sheetId}.xml.rels");
#endif
            await customWriter
                .Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"u8
                        + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"u8
                        + "<Relationship Id=\"RidDr1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing"u8)
                .Append(sheetId)
                .Append(".xml\"/></Relationships>"u8)
                .FlushToAsync(stream).ConfigureAwait(false);
        }

        private sealed class ImageAnchor
        {
            public int SheetId { get; }
            public int Order { get; }
            public int FromRow { get; }
            public int FromColumn { get; }
            public int RowCount { get; }
            public int ColumnCount { get; }

            public ImageAnchor(int sheetId, int order, int fromRow, int fromColumn, int rowCount, int columnCount)
            {
                SheetId = sheetId;
                Order = order;
                FromRow = fromRow;
                FromColumn = fromColumn;
                RowCount = rowCount;
                ColumnCount = columnCount;
            }
        }

        private sealed class ImageContainer
        {
            public int Id { get; }
            public IXlsxImage Image { get; }
            public string FileName { get; }
            public List<ImageAnchor> Anchors { get; } = [];

            public ImageContainer(int id, IXlsxImage image)
            {
                Id = id;
                Image = image;
                FileName = $"image{id}.{XlsxImage.GetExtension(image.Format)}";
            }
        }
    }
}
