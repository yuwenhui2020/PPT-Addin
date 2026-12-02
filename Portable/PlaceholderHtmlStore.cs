using Microsoft.Office.Interop.PowerPoint;
using System;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;

namespace PPTAddinPortable
{
    /// <summary>
    /// 网页占位符的“完整 HTML 源码”存储器。
    ///
    /// 设计要点（务必保留）：
    /// 1. PowerPoint 会把 Shape.Tags 的【值】按大写形式保存（微软官方文档明确说明），
    ///    因此 HTML 原文、Base64 等大小写敏感的文本都不能直接写入 Tag。
    ///    本类先把 HTML 以 UTF-8 → GZip 压缩 → RFC4648 Base32（仅 A-Z2-7，大小写不敏感）
    ///    再分片写入形状 Tag，从而在大写转换后仍能完整还原源码。
    /// 2. HTML 随 PPT 文件一起保存，不依赖外部 html 文件；URL 仍独立保留，作为未启用
    ///    内置 HTML 时的回退内容。
    /// 3. 保存 SHA256 指纹，读取时校验，防止误改 Tag 后加载损坏内容。
    /// </summary>
    internal static class PlaceholderHtmlStore
    {
        private const string TagVersion = "WEBVIEWHTMLVER";
        private const string TagChunkCount = "WEBVIEWHTMLCHUNKS";
        private const string TagHash = "WEBVIEWHTMLSHA";
        private const string TagChunkPrefix = "WEBVIEWHTML_";
        private const string TagUrlLegacy = "WEBVIEWURL";
        private const string TagUrlEncoded = "WEBVIEWURLB32";
        private const string Version = "1";
        // PowerPoint 对单个 Tag 值的长度没有明确文档保证，取 180 字符可安全覆盖常见上限 255。
        private const int ChunkLength = 180;
        // 防止损坏的 Tag 导致构造巨大字符串。
        private const int MaxChunks = 2000;
        // 解压炸弹防护：限制解压后 HTML 上限（8MB），超过即视为恶意内容拒绝加载。
        private const int MaxDecompressedBytes = 8 * 1024 * 1024;
        private const string Base32Alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";

        public static bool HasHtml(Shape shape)
        {
            return !string.IsNullOrEmpty(ReadHtml(shape));
        }

        /// <summary>
        /// 读取网址：优先读大小写安全编码，兼容读取旧版直接保存的 Tag。
        /// PowerPoint 会把 Tag 值转成大写，直接保存的 URL 路径大小写可能已损坏，
        /// 因此新版同时保存 Base32 编码，编辑保存后即可恢复精确大小写。
        /// </summary>
        public static string GetUrl(Shape shape)
        {
            if (shape == null) return null;
            string encoded = GetTag(shape, TagUrlEncoded);
            if (!string.IsNullOrEmpty(encoded))
            {
                try { return Encoding.UTF8.GetString(Base32Decode(encoded)); }
                catch { }
            }
            return GetTag(shape, TagUrlLegacy);
        }

        /// <summary>同时写入兼容用的原始 URL Tag 与大小写安全的编码 URL Tag。</summary>
        public static void SetUrl(Shape shape, string url)
        {
            if (shape == null) return;
            SetTag(shape, TagUrlLegacy, url);
            if (string.IsNullOrEmpty(url))
            {
                SetTag(shape, TagUrlEncoded, null);
                return;
            }
            SetTag(shape, TagUrlEncoded, Base32Encode(Encoding.UTF8.GetBytes(url)));
        }

        /// <summary>
        /// 读取占位符中的完整 HTML；没有内置 HTML 或内容损坏时返回 null。
        /// </summary>
        public static string ReadHtml(Shape shape)
        {
            if (shape == null) return null;
            try
            {
                string version = GetTag(shape, TagVersion);
                if (!string.Equals(version, Version, StringComparison.OrdinalIgnoreCase)) return null;

                string countText = GetTag(shape, TagChunkCount);
                int count;
                if (!int.TryParse(countText, out count) || count <= 0 || count > MaxChunks) return null;

                var encoded = new StringBuilder(count * ChunkLength);
                for (int i = 1; i <= count; i++)
                {
                    string chunk = GetTag(shape, TagChunkPrefix + i.ToString("D4"));
                    if (string.IsNullOrEmpty(chunk)) return null;
                    chunk = chunk.Trim();
                    // 单个分片不得超过约定的 180 字符，防止超长 Tag 放大解压炸弹输入。
                    if (chunk.Length > ChunkLength) return null;
                    encoded.Append(chunk);
                }

                byte[] compressed = Base32Decode(encoded.ToString());
                byte[] utf8 = GZipDecompress(compressed);
                string html = Encoding.UTF8.GetString(utf8);

                string expected = GetTag(shape, TagHash);
                // 强制要求指纹存在且匹配：缺失指纹的占位符一律拒绝，防止篡改内容被加载。
                if (string.IsNullOrEmpty(expected) ||
                    !string.Equals(expected, Fingerprint(html), StringComparison.OrdinalIgnoreCase))
                {
                    PortableTrace.WriteLine("[占位符HTML] 校验失败，忽略损坏内容 Shape=" + shape.Name);
                    return null;
                }

                PortableTrace.WriteLine($"[占位符HTML] 读取成功 Shape={shape.Name} 原文={utf8.Length}字节 压缩={compressed.Length}字节 分片={count}");
                return html;
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[占位符HTML] 读取失败: " + ex.Message);
                return null;
            }
        }

        /// <summary>
        /// 把完整 HTML 写入占位符形状。传入 null/空串表示清除内置 HTML，回退到 URL。
        /// </summary>
        public static void WriteHtml(Shape shape, string html)
        {
            if (shape == null) return;
            try
            {
                ClearHtml(shape);
                if (string.IsNullOrEmpty(html)) return;

                byte[] utf8 = Encoding.UTF8.GetBytes(html);
                byte[] compressed = GZipCompress(utf8);
                string encoded = Base32Encode(compressed);

                int count = (int)Math.Ceiling(encoded.Length / (double)ChunkLength);
                if (count > MaxChunks)
                    throw new InvalidOperationException("网页代码过大，无法保存到占位符（请精简代码或改用网址）。");

                SetTag(shape, TagVersion, Version);
                SetTag(shape, TagChunkCount, count.ToString());
                SetTag(shape, TagHash, Fingerprint(html));
                for (int i = 0; i < count; i++)
                {
                    string name = TagChunkPrefix + (i + 1).ToString("D4");
                    SetTag(shape, name, encoded.Substring(i * ChunkLength,
                        Math.Min(ChunkLength, encoded.Length - i * ChunkLength)));
                }

                PortableTrace.WriteLine($"[占位符HTML] 写入成功 Shape={shape.Name} 原文={utf8.Length}字节 压缩={compressed.Length}字节 分片={count}");
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[占位符HTML] 写入失败: " + ex.Message);
                throw;
            }
        }

        /// <summary>
        /// 删除该形状上所有内置 HTML 相关 Tag，不影响 URL/尺寸等其它 Tag。
        /// </summary>
        public static void ClearHtml(Shape shape)
        {
            if (shape == null) return;
            try
            {
                var tags = OfficeComRetry.Run(() => shape.Tags, "Shape.Tags");
                int count = OfficeComRetry.Run(() => tags.Count, "Tags.Count");
                for (int i = count; i >= 1; i--)
                {
                    string name = OfficeComRetry.Run(() => tags.Name(i), "Tags.Name");
                    if (!string.IsNullOrEmpty(name) &&
                        name.StartsWith("WEBVIEWHTML", StringComparison.OrdinalIgnoreCase))
                    {
                        OfficeComRetry.Run(() => tags.Delete(name), "Tags.Delete");
                    }
                }
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[占位符HTML] 清理失败: " + ex.Message);
            }
        }

        /// <summary>
        /// 安全的 Tag 写入：先删后加，避免同名 Tag 已存在时 Add 抛异常。
        /// 名称统一使用大写，因为 PowerPoint 会把 Tag 名称与值都按大写保存。
        /// </summary>
        public static void SetTag(Shape shape, string name, string value)
        {
            if (shape == null || string.IsNullOrEmpty(name)) return;
            try
            {
                var tags = OfficeComRetry.Run(() => shape.Tags, "Shape.Tags");
                int count = OfficeComRetry.Run(() => tags.Count, "Tags.Count");
                for (int i = count; i >= 1; i--)
                {
                    string oldName = OfficeComRetry.Run(() => tags.Name(i), "Tags.Name");
                    if (string.Equals(oldName, name, StringComparison.OrdinalIgnoreCase))
                        OfficeComRetry.Run(() => tags.Delete(oldName), "Tags.Delete");
                }
                if (!string.IsNullOrEmpty(value))
                    OfficeComRetry.Run(() => tags.Add(name.ToUpperInvariant(), value), "Tags.Add");
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine($"[占位符HTML] 写Tag失败 {name}: {ex.Message}");
                throw;
            }
        }

        public static string GetTag(Shape shape, string name)
        {
            if (shape == null || string.IsNullOrEmpty(name)) return null;
            try { return OfficeComRetry.Run(() => shape.Tags[name], "Tags.Item"); }
            catch { return null; }
        }

        /// <summary>HTML 内容指纹，供 WebView2 判断是否真的需要重新导航。</summary>
        public static string Fingerprint(string html)
        {
            if (html == null) html = string.Empty;
            using (var sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(html));
                var sb = new StringBuilder(hash.Length * 2);
                foreach (byte b in hash) sb.Append(b.ToString("X2"));
                return sb.ToString();
            }
        }

        private static byte[] GZipCompress(byte[] raw)
        {
            using (var ms = new MemoryStream())
            {
                using (var gz = new GZipStream(ms, CompressionMode.Compress, true))
                {
                    gz.Write(raw, 0, raw.Length);
                }
                return ms.ToArray();
            }
        }

        private static byte[] GZipDecompress(byte[] compressed)
        {
            using (var input = new MemoryStream(compressed))
            using (var gz = new GZipStream(input, CompressionMode.Decompress))
            using (var output = new MemoryStream())
            {
                var buffer = new byte[81920];
                int n;
                long total = 0;
                // 有界解压：边读边计数，超过上限立即抛异常，避免 GZip 炸弹耗尽内存。
                while ((n = gz.Read(buffer, 0, buffer.Length)) > 0)
                {
                    total += n;
                    if (total > MaxDecompressedBytes)
                        throw new InvalidDataException("内置网页内容超过安全大小上限，已拒绝加载。");
                    output.Write(buffer, 0, n);
                }
                return output.ToArray();
            }
        }

        private static string Base32Encode(byte[] data)
        {
            var sb = new StringBuilder((data.Length + 4) / 5 * 8);
            int buffer = 0, bits = 0;
            foreach (byte b in data)
            {
                buffer = (buffer << 8) | b;
                bits += 8;
                while (bits >= 5)
                {
                    bits -= 5;
                    sb.Append(Base32Alphabet[(buffer >> bits) & 31]);
                }
            }
            if (bits > 0) sb.Append(Base32Alphabet[(buffer << (5 - bits)) & 31]);
            return sb.ToString();
        }

        private static byte[] Base32Decode(string text)
        {
            var output = new MemoryStream();
            int buffer = 0, bits = 0;
            foreach (char raw in text)
            {
                char c = char.ToUpperInvariant(raw);
                if (c == '=' || char.IsWhiteSpace(c)) continue;
                int index = Base32Alphabet.IndexOf(c);
                if (index < 0) throw new FormatException("内置网页代码包含非法字符: " + c);
                buffer = (buffer << 5) | index;
                bits += 5;
                if (bits >= 8)
                {
                    bits -= 8;
                    output.WriteByte((byte)((buffer >> bits) & 0xFF));
                }
            }
            return output.ToArray();
        }
    }
}
