using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace FloorCreator
{
    internal sealed class FinishRequest
    {
        internal Document Host { get; }
        internal JObject Options { get; }
        internal List<ElementId> Ids { get; }

        internal FinishRequest(UIApplication app, string json, params string[] optionNames)
        {
            Host = app?.ActiveUIDocument?.Document ?? throw new InvalidOperationException("Откройте проект Revit.");
            if (Host.IsFamilyDocument || Host.IsReadOnly || Host.IsModifiable)
                throw new InvalidOperationException("Для отделки необходим доступный для записи проект без открытой транзакции.");
            var input = JObject.Parse(json, new JsonLoadSettings { DuplicatePropertyNameHandling = DuplicatePropertyNameHandling.Error });
            CheckKeys(input, new[] { "ids", "options", "linkInstanceId" });
            Options = input["options"] as JObject ?? throw new ArgumentException("Ожидался объект options.");
            CheckKeys(Options, optionNames);
            var ids = input["ids"] as JArray;
            if (ids == null || ids.Count == 0)
                throw new ArgumentException("Передайте явный непустой список ids.");
            Ids = ids.Select(token => Id(token, "ids")).ToList();
            if (Ids.Distinct().Count() != Ids.Count)
                throw new ArgumentException("Список ids содержит повторы.");
            var link = input["linkInstanceId"];
            if (link != null && link.Type != JTokenType.Null)
                throw new ArgumentException("Этот модуль принимает только элементы активного файла.");
        }

        private static void CheckKeys(JObject value, IEnumerable<string> allowed)
        {
            var unknown = value.Properties().FirstOrDefault(p => !allowed.Contains(p.Name, StringComparer.Ordinal));
            if (unknown != null) throw new ArgumentException("Неизвестный параметр " + unknown.Name);
        }

        private static ElementId Id(JToken? value, string key)
        {
            if (value == null || value.Type != JTokenType.Integer || !long.TryParse(value.ToString(), out long id) || id <= 0)
                throw new ArgumentException("Требуется положительный целочисленный Revit ID: " + key);
#if R2019 || R2020 || R2021 || R2022 || R2023
            return new ElementId(checked((int)id));
#else
            return new ElementId(id);
#endif
        }

        internal T Existing<T>(string key) where T : Element
        {
            return Host.GetElement(Id(Options[key], key)) as T
                ?? throw new ArgumentException("В активном файле не найден элемент подходящего типа для " + key);
        }

        internal bool Flag(string key, bool fallback = false)
        {
            var value = Options[key];
            if (value == null) return fallback;
            if (value.Type != JTokenType.Boolean) throw new ArgumentException("Требуется true/false для " + key);
            return (bool)value;
        }

        internal double Millimeters(string key)
        {
            var value = Options[key];
            if (value == null || (value.Type != JTokenType.Float && value.Type != JTokenType.Integer))
                throw new ArgumentException("Укажите " + key + " числом в миллиметрах.");
            double mm = (double)value;
            if (double.IsNaN(mm) || double.IsInfinity(mm)) throw new ArgumentException("Недопустимая длина " + key);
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
