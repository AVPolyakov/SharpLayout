using System;
using System.Collections.Concurrent;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using SharpLayout.NativePdf;

namespace SharpLayout
{
    public class FontSlot
    {
        private readonly ConcurrentDictionary<string, FontFamilyInfo> _cache = new();

        public FontFamilyInfo FamilyInfo(string familyName)
        {
            // Fast path (zero allocations, compatible with netstandard2.0)
            if (_cache.TryGetValue(familyName, out var info))
                return info;

            return _cache.GetOrAdd(familyName, name => new FontFamilyInfo(
                this, 
                name: name));
        }

        public TrueTypeMetrics GetMetrics(string familyName, bool isBold, bool isItalic)
        {
            var key = new FontResolutionKey(familyName, isBold, isItalic);
            if (_metricsDictionary.TryGetValue(key, out var metrics))
                return metrics;

            if (_metricsDictionary.TryGetValue(new FontResolutionKey(familyName, isBold: false, isItalic: false), out var regularMetrics))
                return _metricsDictionary.GetOrAdd(key, _ => new TrueTypeMetrics(regularMetrics.Bytes, simulateBold: isBold, simulateItalic: isItalic));

            var defaultFamilyInfo = DefaultFontFamilies.Roboto;
            return defaultFamilyInfo.Slot.GetMetrics(defaultFamilyInfo.Name, isBold, isItalic);
        }

        public byte[] GetBytes(string familyName, bool isBold, bool isItalic)
        {
            return GetMetrics(familyName, isBold, isItalic).Bytes;
        }

        private readonly ConcurrentDictionary<FontResolutionKey, TrueTypeMetrics> _metricsDictionary = new();
        
        public void Install(IHandler<Stream> streamHandler)
        {
            var metrics = streamHandler.Handle(
                stream => new TrueTypeMetrics(ReadAllBytes(stream), simulateBold: false, simulateItalic: false));
            
            var familyName = FamilyInfo(metrics.FontFamily).Name;
            _metricsDictionary.TryAdd(
                new FontResolutionKey(familyName, metrics.IsBold, metrics.IsItalic),
                metrics);
        }

        public void Install(Type anchorType)
        {
            foreach (var resourceName in anchorType.Assembly.GetManifestResourceNames())
                if (resourceName.StartsWith(anchorType.Namespace))
                    Install(resourceName, anchorType.Assembly);
        }

        public void Install(string resourceName, Assembly assembly)
        {
            Install(new StreamHandler(resourceName, assembly));
        }

        private class StreamHandler: IHandler<Stream>
        {
            private readonly string resourceName;
            private readonly Assembly assembly;

            public StreamHandler(string resourceName, Assembly assembly)
            {
                this.resourceName = resourceName;
                this.assembly = assembly;
            }

            public TResult Handle<TResult>(Func<Stream, TResult> func)
            {
                using (var resourceStream = assembly.GetManifestResourceStream(resourceName))
                {
                    var extension = Path.GetExtension(resourceName);
                    if (".gz".Equals(extension, StringComparison.InvariantCultureIgnoreCase))
                    {
                        using (var gZipStream = new GZipStream(resourceStream, CompressionMode.Decompress))
                        using (var memoryStream = new MemoryStream())
                        {
                            gZipStream.CopyTo(memoryStream);
                            memoryStream.Position = 0;
                            return func(memoryStream);
                        }
                    }
                    else
                    {
                        return func(resourceStream);
                    }
                }
            }
        }
        
        internal static byte[] ReadAllBytes(Stream stream)
        {
            if (stream.CanSeek)
            {
                var bytes = new byte[stream.Length - stream.Position];
                int totalRead = 0;
                while (totalRead < bytes.Length)
                {
                    int read = stream.Read(bytes, totalRead, bytes.Length - totalRead);
                    if (read == 0)
                        throw new EndOfStreamException();
                    totalRead += read;
                }
                return bytes;
            }

            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            return ms.ToArray();
        }
    }
}
