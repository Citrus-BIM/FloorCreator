#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;

namespace FloorCreator
{
    internal sealed class FinishRequest
    {
        // Each finish request is one object. Its fields can be scalars, a flat ID array, or flat options.
        // The framework JSON reader alone can join adjacent values, e.g. [1 2] into ID 12.
        private const string Space = @"[ \t\r\n]*";
        private const string JsonString = @"""(?:[^""\\\x00-\x1f]|\\(?:[""\\/bfnrt]|u[0-9A-Fa-f]{4}))*""";
        private const string JsonNumber = @"-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?";
        private const string Scalar = "(?:" + JsonString + "|" + JsonNumber + "|true|false|null)";
        private const string FieldName = JsonString + Space + ":" + Space;

        private static readonly Regex RequestSyntax = new Regex(@"\A" + Space + Collection("{", FieldName + "(?:" +
            Scalar + "|" + Collection("[", Scalar, "]") + "|" + Collection("{", FieldName + Scalar, "}") + ")", "}") +
            Space + @"\z", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));

        private static string Collection(string open, string item, string close) =>
            Regex.Escape(open) + Space + "(?:" + item + "(?:" + Space + "," + Space + item + ")*" + Space + ")?" + Regex.Escape(close);

        internal Document Host { get; }
        private readonly Dictionary<string, XElement> options;
        internal List<ElementId> Ids { get; }

        internal FinishRequest(UIApplication app, string json, params string[] optionNames)
        {
            Host = app?.ActiveUIDocument?.Document ?? throw new InvalidOperationException("Откройте проект Revit.");
            if (Host.IsFamilyDocument || Host.IsReadOnly || Host.IsModifiable)
                throw new InvalidOperationException("Для отделки необходим доступный для записи проект без открытой транзакции.");
            if (json == null || json.Length > 131072 || !RequestSyntax.IsMatch(json))
                throw new ArgumentException("Требуется корректный JSON-объект с ids и options.");

            XElement? root;
            try
            {
                using (var reader = JsonReaderWriterFactory.CreateJsonReader(Encoding.UTF8.GetBytes(json),
                    new XmlDictionaryReaderQuotas { MaxDepth = 64 }))
                    root = XDocument.Load(reader).Root;
            }
            catch (XmlException ex)
            {
                throw new ArgumentException("Некорректный JSON запроса.", ex);
            }

            var input = ReadFields(root, "ids", "options", "linkInstanceId");
            if (!input.TryGetValue("options", out var settings))
                throw new ArgumentException("Ожидался объект options.");
            options = ReadFields(settings, optionNames);
            if (!input.TryGetValue("ids", out var ids) || (string?)ids.Attribute("type") != "array" || !ids.HasElements)
                throw new ArgumentException("Передайте явный непустой список ids.");
            Ids = ids.Elements().Select(item => Id(item, "ids")).ToList();
            if (Ids.Distinct().Count() != Ids.Count)
                throw new ArgumentException("Список ids содержит повторы.");
            if (input.TryGetValue("linkInstanceId", out var link) && (string?)link.Attribute("type") != "null")
                throw new ArgumentException("Этот модуль принимает только элементы активного файла.");
        }

        private static Dictionary<string, XElement> ReadFields(XElement? node, params string[] allowed)
        {
            if (node == null || (string?)node.Attribute("type") != "object")
                throw new ArgumentException("Ожидался объект JSON.");
            var fields = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (var field in node.Elements())
            {
                // The framework JSON reader puts escaped property names in the item attribute.
                string key = (string?)field.Attribute("item") ?? field.Name.LocalName;
                if (!allowed.Contains(key, StringComparer.Ordinal) || fields.ContainsKey(key))
                    throw new ArgumentException("Неизвестный или повторный параметр " + key);
                fields.Add(key, field);
            }
            return fields;
        }

        internal bool HasOption(string key) => options.ContainsKey(key);

        private XElement? Option(string key) => options.TryGetValue(key, out var value) ? value : null;

        private static ElementId Id(XElement? value, string key)
        {
            if (value == null || (string?)value.Attribute("type") != "number" ||
                !long.TryParse(value.Value, NumberStyles.None, CultureInfo.InvariantCulture, out long id) || id <= 0)
                throw new ArgumentException("Требуется положительный целочисленный Revit ID: " + key);
#if R2019 || R2020 || R2021 || R2022 || R2023
            return new ElementId(checked((int)id));
#else
            return new ElementId(id);
#endif
        }

        internal T Existing<T>(string key) where T : Element
        {
            return Host.GetElement(Id(Option(key), key)) as T
                ?? throw new ArgumentException("В активном файле не найден элемент подходящего типа для " + key);
        }

        internal bool Flag(string key, bool fallback = false)
        {
            var value = Option(key);
            if (value == null) return fallback;
            if ((string?)value.Attribute("type") != "boolean") throw new ArgumentException("Требуется true/false для " + key);
            return XmlConvert.ToBoolean(value.Value);
        }

        internal double Millimeters(string key)
        {
            var value = Option(key);
            if (value == null || (string?)value.Attribute("type") != "number")
                throw new ArgumentException("Укажите " + key + " числом в миллиметрах.");
            if (!double.TryParse(value.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double mm) ||
                double.IsNaN(mm) || double.IsInfinity(mm))
                throw new ArgumentException("Недопустимая длина " + key);
            return mm / 304.8;
        }

        internal List<T> Targets<T>(Document source) where T : Element
        {
            return Ids.Select(id => source.GetElement(id) as T
                ?? throw new ArgumentException("Не найден подходящий элемент " + id + " в выбранном документе.")).ToList();
        }
    }

    internal sealed class FinishFailures : IFailuresPreprocessor
    {
        internal string Error { get; private set; } = "";
        internal List<string> Warnings { get; } = new List<string>();
        public FailureProcessingResult PreprocessFailures(FailuresAccessor accessor)
        {
            foreach (var failure in accessor.GetFailureMessages())
            {
                if (failure.GetSeverity() == FailureSeverity.Warning)
                {
                    Warnings.Add(failure.GetDescriptionText());
                    accessor.DeleteWarning(failure);
                }
                else Error = failure.GetDescriptionText();
            }
            return Error.Length == 0 ? FailureProcessingResult.Continue : FailureProcessingResult.ProceedWithRollBack;
        }
    }
}
