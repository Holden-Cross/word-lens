using SharpVectors.Converters;
using SharpVectors.Renderers.Wpf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace WordLens.Viewer {
    internal static class TablerIcons {
        private static readonly Dictionary<string, DrawingImage> cache = new Dictionary<string, DrawingImage>();

        public static Image Create(string name, double size) {
            return new Image { Source = Load(name), Width = size, Height = size, Stretch = Stretch.Uniform, IsHitTestVisible = false, Focusable = false };
        }

        private static DrawingImage Load(string name) {
            lock (cache) {
                if (cache.TryGetValue(name, out var cached)) {
                    return cached;
                }
                string resource = "WordLens.Viewer.Assets.Icons." + name + ".svg";
                using (var stream = typeof(TablerIcons).Assembly.GetManifestResourceStream(resource)) {
                    if (stream == null) {
                        throw new InvalidOperationException("Missing Tabler icon: " + resource);
                    }
                    using (var text = new StreamReader(stream))
                    // Keep the upstream SVG intact; resolve currentColor for the white viewer controls.
                    using (var svg = new StringReader(text.ReadToEnd().Replace("currentColor", "#ffffff")))
                    using (var reader = new FileSvgReader(new WpfDrawingSettings { IncludeRuntime = false, TextAsGeometry = true })) {
                        var drawing = reader.Read(svg);
                        if (drawing == null || drawing.Bounds.IsEmpty) {
                            throw new InvalidOperationException("Empty Tabler icon: " + name);
                        }
                        // DrawingImage otherwise sizes to the painted bounds, losing the SVG's 24x24 padding.
                        var viewport = new DrawingGroup();
                        viewport.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(new Rect(0, 0, 24, 24))));
                        viewport.Children.Add(drawing);
                        var source = new DrawingImage(viewport);
                        source.Freeze();
                        cache.Add(name, source);
                        return source;
                    }
                }
            }
        }
    }
}