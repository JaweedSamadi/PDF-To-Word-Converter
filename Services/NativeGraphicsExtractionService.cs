using PdfToWordConverter.Models;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Graphics;

namespace PdfToWordConverter.Services
{
    public class NativeGraphicsExtractionService
    {
        public IList<NativeImageModel> ExtractImages(Page page)
        {
            var result = new List<NativeImageModel>();
            if (page == null)
                return result;

            IEnumerable images = GetPageImages(page);
            if (images == null)
                return result;

            int order = 1;
            foreach (object image in images)
            {
                if (image == null)
                    continue;

                var model = new NativeImageModel
                {
                    ImageNumber = order,
                    SourceOrder = order,
                    PixelWidth = GetIntProperty(image, "WidthInSamples"),
                    PixelHeight = GetIntProperty(image, "HeightInSamples"),
                    RawBytes = GetBytesProperty(image, "RawBytes"),
                    PngBytes = TryGetPngBytes(image),
                    ColorSpace = GetStringProperty(image, "ColorSpaceDetails"),
                    Description = image.ToString() ?? ""
                };

                PdfRectangle bounds;
                if (TryGetRectangleProperty(image, out bounds, "Bounds", "BoundingBox"))
                    ApplyBounds(model, bounds);

                result.Add(model);
                order++;
            }

            return result;
        }

        public IList<VectorPathModel> ExtractVectorPaths(Page page)
        {
            var result = new List<VectorPathModel>();
            if (page == null || page.Paths == null)
                return result;

            int order = 1;
            foreach (PdfPath path in page.Paths)
            {
                if (path == null)
                    continue;

                var model = new VectorPathModel
                {
                    PathNumber = order,
                    SourceOrder = order,
                    IsFilled = path.IsFilled,
                    IsStroked = path.IsStroked,
                    FillColor = path.FillColor == null ? "" : path.FillColor.ToString(),
                    StrokeColor = path.StrokeColor == null ? "" : path.StrokeColor.ToString(),
                    LineWidth = path.LineWidth
                };

                PdfRectangle? bounds = path.GetBoundingRectangle();
                if (bounds.HasValue)
                    ApplyBounds(model, bounds.Value);

                int subPathNumber = 1;
                foreach (PdfSubpath subPath in path)
                {
                    var subPathModel = BuildSubPath(subPath, subPathNumber);
                    model.SubPaths.Add(subPathModel);
                    subPathNumber++;
                }

                result.Add(model);
                order++;
            }

            return result;
        }

        private static VectorSubPathModel BuildSubPath(PdfSubpath subPath, int subPathNumber)
        {
            var model = new VectorSubPathModel
            {
                SubPathNumber = subPathNumber,
                IsClosed = subPath != null && subPath.IsClosed(),
                IsDrawnAsRectangle = subPath != null && subPath.IsDrawnAsRectangle
            };

            if (subPath == null)
                return model;

            PdfRectangle? bounds = subPath.GetBoundingRectangle();
            if (bounds.HasValue)
                ApplyBounds(model, bounds.Value);

            if (subPath.Commands != null)
            {
                foreach (object command in subPath.Commands)
                {
                    if (command == null)
                        continue;

                    model.Commands.Add(command.GetType().Name);
                    AddCommandPoints(command, model.Points);
                }
            }

            return model;
        }

        private static IEnumerable GetPageImages(Page page)
        {
            MethodInfo method = typeof(Page).GetMethod("GetImages", BindingFlags.Public | BindingFlags.Instance);
            if (method == null)
                return null;

            return method.Invoke(page, null) as IEnumerable;
        }

        private static void AddCommandPoints(object command, IList<VectorPointModel> points)
        {
            foreach (PropertyInfo property in command.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (property.GetIndexParameters().Length != 0)
                    continue;

                object value;
                try
                {
                    value = property.GetValue(command, null);
                }
                catch
                {
                    continue;
                }

                AddPointValue(value, points);
            }
        }

        private static void AddPointValue(object value, IList<VectorPointModel> points)
        {
            if (value == null || points == null)
                return;

            double x;
            double y;
            if (TryReadPoint(value, out x, out y))
            {
                points.Add(new VectorPointModel { X = x, Y = y });
                return;
            }

            var enumerable = value as IEnumerable;
            if (enumerable == null || value is string)
                return;

            foreach (object item in enumerable)
            {
                if (item != null && TryReadPoint(item, out x, out y))
                    points.Add(new VectorPointModel { X = x, Y = y });
            }
        }

        private static bool TryReadPoint(object value, out double x, out double y)
        {
            x = 0;
            y = 0;
            if (value == null)
                return false;

            Type type = value.GetType();
            PropertyInfo xProperty = type.GetProperty("X", BindingFlags.Public | BindingFlags.Instance);
            PropertyInfo yProperty = type.GetProperty("Y", BindingFlags.Public | BindingFlags.Instance);
            if (xProperty == null || yProperty == null)
                return false;

            try
            {
                x = Convert.ToDouble(xProperty.GetValue(value, null));
                y = Convert.ToDouble(yProperty.GetValue(value, null));
                return true;
            }
            catch
            {
                x = 0;
                y = 0;
                return false;
            }
        }

        private static bool TryGetRectangleProperty(object source, out PdfRectangle rectangle, params string[] names)
        {
            rectangle = default(PdfRectangle);
            if (source == null || names == null)
                return false;

            Type type = source.GetType();
            foreach (string name in names)
            {
                PropertyInfo property = type.GetProperty(name, BindingFlags.Public | BindingFlags.Instance);
                if (property == null || property.GetIndexParameters().Length != 0)
                    continue;

                object value;
                try
                {
                    value = property.GetValue(source, null);
                }
                catch
                {
                    continue;
                }

                if (TryReadRectangle(value, out rectangle))
                    return true;
            }

            return false;
        }

        private static bool TryReadRectangle(object value, out PdfRectangle rectangle)
        {
            rectangle = default(PdfRectangle);
            if (value == null)
                return false;

            if (value is PdfRectangle)
            {
                rectangle = (PdfRectangle)value;
                return true;
            }

            double left;
            double bottom;
            double width;
            double height;
            if (!TryReadDoubleProperty(value, "Left", out left) ||
                !TryReadDoubleProperty(value, "Bottom", out bottom) ||
                !TryReadDoubleProperty(value, "Width", out width) ||
                !TryReadDoubleProperty(value, "Height", out height))
            {
                return false;
            }

            rectangle = new PdfRectangle(left, bottom, left + width, bottom + height);
            return true;
        }

        private static bool TryReadDoubleProperty(object source, string name, out double value)
        {
            value = 0;
            if (source == null)
                return false;

            PropertyInfo property = source.GetType().GetProperty(name, BindingFlags.Public | BindingFlags.Instance);
            if (property == null || property.GetIndexParameters().Length != 0)
                return false;

            try
            {
                value = Convert.ToDouble(property.GetValue(source, null));
                return true;
            }
            catch
            {
                value = 0;
                return false;
            }
        }

        private static int GetIntProperty(object source, string name)
        {
            if (source == null)
                return 0;

            PropertyInfo property = source.GetType().GetProperty(name, BindingFlags.Public | BindingFlags.Instance);
            if (property == null || property.GetIndexParameters().Length != 0)
                return 0;

            try
            {
                return Convert.ToInt32(property.GetValue(source, null));
            }
            catch
            {
                return 0;
            }
        }

        private static string GetStringProperty(object source, string name)
        {
            if (source == null)
                return "";

            PropertyInfo property = source.GetType().GetProperty(name, BindingFlags.Public | BindingFlags.Instance);
            if (property == null || property.GetIndexParameters().Length != 0)
                return "";

            try
            {
                object value = property.GetValue(source, null);
                return value == null ? "" : value.ToString();
            }
            catch
            {
                return "";
            }
        }

        private static byte[] GetBytesProperty(object source, string name)
        {
            if (source == null)
                return new byte[0];

            PropertyInfo property = source.GetType().GetProperty(name, BindingFlags.Public | BindingFlags.Instance);
            if (property == null || property.GetIndexParameters().Length != 0)
                return new byte[0];

            try
            {
                return ToByteArray(property.GetValue(source, null));
            }
            catch
            {
                return new byte[0];
            }
        }

        private static byte[] TryGetPngBytes(object image)
        {
            if (image == null)
                return new byte[0];

            MethodInfo method = image.GetType()
                .GetMethods(BindingFlags.Public | BindingFlags.Instance)
                .FirstOrDefault(m =>
                {
                    if (!string.Equals(m.Name, "TryGetPng", StringComparison.Ordinal))
                        return false;

                    ParameterInfo[] parameters = m.GetParameters();
                    return parameters.Length == 1 && parameters[0].ParameterType == typeof(byte[]).MakeByRefType();
                });

            if (method == null)
                return new byte[0];

            try
            {
                object[] args = new object[] { null };
                object value = method.Invoke(image, args);
                if (value is bool && (bool)value && args[0] is byte[])
                    return (byte[])args[0];
            }
            catch
            {
            }

            return new byte[0];
        }

        private static byte[] ToByteArray(object value)
        {
            if (value == null)
                return new byte[0];

            if (value is byte[])
                return (byte[])value;

            var segment = value as ArraySegment<byte>?;
            if (segment.HasValue)
                return segment.Value.ToArray();

            MethodInfo toArray = value.GetType().GetMethod("ToArray", BindingFlags.Public | BindingFlags.Instance, null, Type.EmptyTypes, null);
            if (toArray != null && toArray.ReturnType == typeof(byte[]))
                return (byte[])toArray.Invoke(value, null);

            return new byte[0];
        }

        private static void ApplyBounds(NativeImageModel model, PdfRectangle bounds)
        {
            model.X = bounds.Left;
            model.Y = bounds.Bottom;
            model.Width = Math.Max(0, bounds.Width);
            model.Height = Math.Max(0, bounds.Height);
        }

        private static void ApplyBounds(VectorPathModel model, PdfRectangle bounds)
        {
            model.X = bounds.Left;
            model.Y = bounds.Bottom;
            model.Width = Math.Max(0, bounds.Width);
            model.Height = Math.Max(0, bounds.Height);
        }

        private static void ApplyBounds(VectorSubPathModel model, PdfRectangle bounds)
        {
            model.X = bounds.Left;
            model.Y = bounds.Bottom;
            model.Width = Math.Max(0, bounds.Width);
            model.Height = Math.Max(0, bounds.Height);
        }
    }
}
