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
using System.Threading.Tasks;

namespace LargeXlsx
{
    /// <summary>Factory methods for <see cref="IXlsxImage"/>.</summary>
    public static class XlsxImage
    {
        private const int HeaderLength = 8;

        /// <summary>
        /// Creates an image from an in-memory buffer. The buffer is not copied, thus it must not be modified
        /// until the <see cref="XlsxWriter"/> is disposed.
        /// </summary>
        /// <param name="data">The image data.</param>
        /// <param name="format">The image format, or null to detect it from the data.</param>
        public static IXlsxImage FromBytes(byte[] data, XlsxImageFormat? format = null)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            return new BytesImage(data, format ?? DetectFormat(data, data.Length));
        }

        /// <summary>
        /// Creates an image reading the whole content of a stream, from its current position.
        /// The stream is read immediately, thus it may be disposed as soon as this method returns.
        /// </summary>
        /// <param name="stream">The stream to read the image data from.</param>
        /// <param name="format">The image format, or null to detect it from the data.</param>
        public static IXlsxImage FromStream(Stream stream, XlsxImageFormat? format = null)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));
            using var memoryStream = new MemoryStream();
            stream.CopyTo(memoryStream);
            return FromBytes(memoryStream.ToArray(), format);
        }

        /// <summary>
        /// Creates an image reading the whole content of a stream asynchronously, from its current position.
        /// The stream is read immediately, thus it may be disposed as soon as the returned task completes.
        /// </summary>
        /// <param name="stream">The stream to read the image data from.</param>
        /// <param name="format">The image format, or null to detect it from the data.</param>
        public static async Task<IXlsxImage> FromStreamAsync(Stream stream, XlsxImageFormat? format = null)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));
            using var memoryStream = new MemoryStream();
            await stream.CopyToAsync(memoryStream).ConfigureAwait(false);
            return FromBytes(memoryStream.ToArray(), format);
        }

        /// <summary>
        /// Creates an image backed by a file. Only the header of the file is read immediately (to detect the format, if needed);
        /// the content is streamed to the resulting package when the <see cref="XlsxWriter"/> is disposed,
        /// thus the file must exist until then.
        /// </summary>
        /// <param name="path">Path of the image file.</param>
        /// <param name="format">The image format, or null to detect it from the file content.</param>
        public static IXlsxImage FromFile(string path, XlsxImageFormat? format = null)
        {
            if (path == null) throw new ArgumentNullException(nameof(path));
            if (!File.Exists(path)) throw new FileNotFoundException("Image file not found", path);
            if (format.HasValue)
                return new FileImage(path, format.Value);
            var header = new byte[HeaderLength];
            int length;
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                length = ReadAtMost(stream, header);
            return new FileImage(path, DetectFormat(header, length));
        }

        internal static XlsxImageFormat DetectFormat(byte[] data, int length)
        {
            if (StartsWith(data, length, 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A))
                return XlsxImageFormat.Png;
            if (StartsWith(data, length, 0xFF, 0xD8, 0xFF))
                return XlsxImageFormat.Jpeg;
            if (StartsWith(data, length, (byte)'G', (byte)'I', (byte)'F', (byte)'8'))
                return XlsxImageFormat.Gif;
            if (StartsWith(data, length, (byte)'B', (byte)'M'))
                return XlsxImageFormat.Bmp;
            if (StartsWith(data, length, (byte)'I', (byte)'I', 0x2A, 0x00) || StartsWith(data, length, (byte)'M', (byte)'M', 0x00, 0x2A))
                return XlsxImageFormat.Tiff;
            throw new ArgumentException("Unable to detect the image format, please specify it explicitly");
        }

        internal static string GetExtension(XlsxImageFormat format)
        {
            switch (format)
            {
                case XlsxImageFormat.Png: return "png";
                case XlsxImageFormat.Jpeg: return "jpeg";
                case XlsxImageFormat.Gif: return "gif";
                case XlsxImageFormat.Bmp: return "bmp";
                case XlsxImageFormat.Tiff: return "tiff";
                default: throw new ArgumentOutOfRangeException(nameof(format), format, null);
            }
        }

        internal static string GetContentType(XlsxImageFormat format) =>
            "image/" + GetExtension(format);

        private static bool StartsWith(byte[] data, int length, params byte[] signature)
        {
            if (length < signature.Length)
                return false;
            for (var i = 0; i < signature.Length; i++)
                if (data[i] != signature[i])
                    return false;
            return true;
        }

        private static int ReadAtMost(Stream stream, byte[] buffer)
        {
            var total = 0;
            int read;
            while (total < buffer.Length && (read = stream.Read(buffer, total, buffer.Length - total)) > 0)
                total += read;
            return total;
        }

        private sealed class BytesImage : IXlsxImage
        {
            private readonly byte[] _data;

            public XlsxImageFormat Format { get; }

            public BytesImage(byte[] data, XlsxImageFormat format)
            {
                _data = data;
                Format = format;
            }

            public Task WriteToAsync(Stream destination) =>
                destination.WriteAsync(_data, 0, _data.Length);
        }

        private sealed class FileImage : IXlsxImage
        {
            private const int BufferSize = 81920;
            private readonly string _path;

            public XlsxImageFormat Format { get; }

            public FileImage(string path, XlsxImageFormat format)
            {
                _path = path;
                Format = format;
            }

            public async Task WriteToAsync(Stream destination)
            {
                using var source = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.Read, BufferSize, useAsync: true);
                await source.CopyToAsync(destination, BufferSize).ConfigureAwait(false);
            }
        }
    }
}
