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
using System.IO;
using LargeXlsx;

namespace Examples;

public static class Images
{
    // A 16x16 gradient PNG, to keep the example self-contained
    private const string PngBase64 = "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAIAAACQkWg2AAABlklEQVR42g3LQQEAIQgAQSMQwQhEIIIRjEAEIhjBCETguU8jGMEId/Of1hrS6A1tWGM0ZsMb0ViN3chGNU7jNl6jNUGELqhgwhCm4EIIS9hCCiUc4QpP/tCRTu9oxzqjMzveic7q7E52qnM6t/P6HxRRuqKKKUOZiiuhLGUrqZRylKs8/YMhRjfUMGMY03AjjGVsI40yjnGNZ38YyKAPdGCDMZgDH8RgDfYgBzU4gzt44w8TmfSJTmwyJnPik5isyZ7kpCZncidv/sERpzvqmDOc6bgTznK2k045x7nO8z8EEvRAAwtGMAMPIljBDjKo4AQ3ePGHhSz6Qhe2GIu58EUs1mIvclGLs7iLt/6wkU3f6MY2YzM3vonN2uxNbmpzNnfz9h8SSXqiiSUjmYknkaxkJ5lUcpKbvPxDIUUvtLBiFLPwIopV7CKLKk5xi1d/OMihH/Rgh3GYBz/EYR32IQ91OId7eOcPF7n0i17sMi7z4pe4rMu+5KUu53Iv7/7hIY/+0Ic9xmM+/BGP9diPfNTjPO7jPT6GdLgQ8hjYogAAAABJRU5ErkJggg==";

    public static void Run()
    {
        var pngBytes = Convert.FromBase64String(PngBase64);
        var imagePath = Path.Combine(Path.GetTempPath(), $"{nameof(Images)}.png");
        File.WriteAllBytes(imagePath, pngBytes);

        // The same instance placed many times is stored only once in the file
        var fromBytes = XlsxImage.FromBytes(pngBytes);
        // The file is read only when the writer is disposed, thus it must exist until then
        var fromFile = XlsxImage.FromFile(imagePath);
        // The stream is read immediately, thus it can be disposed right away
        IXlsxImage fromStream;
        using (var imageStream = new MemoryStream(pngBytes))
            fromStream = XlsxImage.FromStream(imageStream);

        using (var stream = new FileStream($"{nameof(Images)}.xlsx", FileMode.Create, FileAccess.Write))
        using (var xlsxWriter = new XlsxWriter(stream))
        {
            xlsxWriter
                .BeginWorksheet("Images", columns: [XlsxColumn.Formatted(width: 20), XlsxColumn.Formatted(width: 6)])
                .BeginRow().Write("Source").Write("Image");
            xlsxWriter.BeginRow(height: 30).Write("FromBytes").WriteImage(fromBytes);
            xlsxWriter.BeginRow(height: 30).Write("FromFile").WriteImage(fromFile);
            xlsxWriter.BeginRow(height: 30).Write("FromStream").WriteImage(fromStream);
            xlsxWriter.BeginRow().Write("Spanning 3x3").WriteImage(fromBytes, columnSpan: 3, rowSpan: 3);
            xlsxWriter.SkipRows(2);
            xlsxWriter.AddImage(fromFile, fromRow: 2, fromColumn: 5, rowCount: 4, columnCount: 2);
            for (var i = 0; i < 1000; i++)
                xlsxWriter.BeginRow().Write($"Row {i}").WriteImage(fromBytes);
        }

        File.Delete(imagePath);
    }
}
