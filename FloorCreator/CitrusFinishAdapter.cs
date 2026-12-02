using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using Autodesk.Revit.DB;
using Autodesk.Revit.DB.Architecture;
using Autodesk.Revit.UI;

namespace FloorCreator
{
    public static class CitrusFinishAdapter
    {
        public static string Describe() =>
            """
            {
                "ids": "Explicit Revit Room IDs in the active project.",
                "options": {
                    "floorTypeId": "Existing host FloorType ID. Model parameter must equal Пол or Полы. Omit with typeFromRoom=true.",
                    "typeFromRoom": "Boolean, default false. Match each room's Floor Finish exactly to one existing type mark.",
                    "offsetMm": "Required signed top-of-floor offset from room level, in mm.",
                    "fillDoorPatches": "Boolean, default false. Include door threshold profiles.",
                    "doorPhaseFilterId": "Optional existing PhaseFilter ID for threshold processing."
                },
                "constraints": "Revit 2019+. Create only. No removal of existing finishes. Linked rooms are unsupported."
            }
            """;

        public static string Run(UIApplication app, string requestJson)
            => Run(app, requestJson, () => { });

        public static string Run(UIApplication app, string requestJson, Action beforeCommit)
        {
            if (beforeCommit == null) throw new ArgumentNullException(nameof(beforeCommit));
            var request = new FinishRequest(app, requestJson, "floorTypeId", "typeFromRoom", "offsetMm", "fillDoorPatches", "doorPhaseFilterId");
            var doc = request.Host;
            bool doors = request.Flag("fillDoorPatches");
            var phaseFilter = request.HasOption("doorPhaseFilterId") ? request.Existing<PhaseFilter>("doorPhaseFilterId") : null;
            if (phaseFilter != null && !doors)
                throw new ArgumentException("doorPhaseFilterId применяется только при fillDoorPatches=true.");
            double offset = request.Millimeters("offsetMm");
            var rooms = request.Targets<Room>(doc);
            var types = ResolveTypes(request, rooms);
            var command = new FloorCreatorCommand();
            var failures = new FinishFailures();
            using (var tx = new Transaction(doc, "Отделочные полы по помещениям"))
            {
                if (tx.Start() != TransactionStatus.Started) throw new InvalidOperationException("Не удалось начать транзакцию.");
                tx.SetFailureHandlingOptions(tx.GetFailureHandlingOptions().SetFailuresPreprocessor(failures)
                    .SetClearAfterRollback(true).SetForcedModalHandling(true));
                foreach (Room room in rooms)
                {
                    using (var boundaryOptions = new SpatialElementBoundaryOptions())
                    {
                        var loops = room.GetBoundarySegments(boundaryOptions);
                        if (room.Level == null || room.Area <= 0 || loops == null || loops.Count == 0)
                            throw new ArgumentException("Не удалось определить уровень или замкнутую границу помещения " + room.Id);
                        command.CreateFinish(doc, room, loops, types[room.Id], offset, doors, phaseFilter);
                    }
                }
                beforeCommit();
                if (tx.Commit() != TransactionStatus.Committed)
                    throw new InvalidOperationException("Revit отклонил создание отделки. " + failures.Error);
            }
            var receipt = new Receipt
            {
                Affected = rooms.Count,
                Message = "Создано полов: " + rooms.Count,
                Warnings = failures.Warnings.Distinct().ToArray(),
                Types = types.Values.GroupBy(type => type.Id).Select(group => new TypeSummary
                {
                    TypeId = group.Key.ToString(),
                    Name = group.First().Name,
                    Rooms = group.Count()
                }).ToArray()
            };
            using var stream = new MemoryStream();
            new DataContractJsonSerializer(typeof(Receipt)).WriteObject(stream, receipt);
            return Encoding.UTF8.GetString(stream.ToArray());
        }

        [DataContract]
        private sealed class Receipt
        {
            [DataMember(Name = "affected", Order = 0)] public int Affected;
            [DataMember(Name = "message", Order = 1)] public string Message = string.Empty;
            [DataMember(Name = "warnings", Order = 2)] public string[] Warnings = Array.Empty<string>();
            [DataMember(Name = "types", Order = 3)] public TypeSummary[] Types = Array.Empty<TypeSummary>();
        }

        [DataContract]
        private sealed class TypeSummary
        {
            [DataMember(Name = "typeId", Order = 0)] public string TypeId = string.Empty;
            [DataMember(Name = "name", Order = 1)] public string Name = string.Empty;
            [DataMember(Name = "rooms", Order = 2)] public int Rooms;
        }

        private static Dictionary<ElementId, FloorType> ResolveTypes(FinishRequest request, List<Room> rooms)
        {
            if (!request.Flag("typeFromRoom"))
            {
                var type = request.Existing<FloorType>("floorTypeId");
                if (!IsFinishType(type))
                    throw new ArgumentException("Выберите тип пола со значением «Пол» или «Полы» в параметре «Модель».");
                return rooms.ToDictionary(room => room.Id, room => type);
            }
            if (request.HasOption("floorTypeId"))
                throw new ArgumentException("Передайте floorTypeId или typeFromRoom=true, но не оба параметра.");
            var marks = new FilteredElementCollector(request.Host).OfClass(typeof(FloorType))
                .OfCategory(BuiltInCategory.OST_Floors).WhereElementIsElementType().Cast<FloorType>().Where(IsFinishType)
                .ToLookup(t => t.get_Parameter(BuiltInParameter.WINDOW_TYPE_ID)?.AsString(), StringComparer.Ordinal);
            var result = new Dictionary<ElementId, FloorType>();
            foreach (var room in rooms)
            {
                var mark = room.get_Parameter(BuiltInParameter.ROOM_FINISH_FLOOR)?.AsString();
                if (string.IsNullOrWhiteSpace(mark))
                    throw new ArgumentException("У помещения " + room.Id + " не заполнен параметр отделки пола.");
                var candidates = marks[mark].Take(2).ToArray();
                if (candidates.Length != 1)
                    throw new ArgumentException("Для помещения " + room.Id + " требуется один существующий тип с маркой «" + mark + "». Укажите floorTypeId явно.");
                result.Add(room.Id, candidates[0]);
            }
            return result;
        }

        private static bool IsFinishType(FloorType type)
        {
            var model = type.get_Parameter(BuiltInParameter.ALL_MODEL_MODEL)?.AsString();
            return !type.IsFoundationSlab && (model == "Пол" || model == "Полы");
        }
    }

    partial class FloorCreatorCommand
    {
        internal void CreateFinish(Document doc, Room room, IList<IList<BoundarySegment>> boundary, FloorType type,
            double offset, bool doors, PhaseFilter phaseFilter)
        {
            double tolerance = doc.Application.ShortCurveTolerance;
            double creationTolerance = tolerance * 1.05;
            var edges = GetFilteredRoomCurves(boundary, tolerance, creationTolerance);
            if (doors)
                edges = ApplyDoorPatchesToRoomCurves(doc, room, boundary, edges, tolerance, creationTolerance, phaseFilter, phaseFilter != null);
            if (!TryPrepareFloorProfile(edges, tolerance, creationTolerance, out var outer))
                throw new ArgumentException("Некорректный контур пола помещения " + room.Id);

            // Keep opening loops separate. A round column can have only two boundary arcs.
            var openings = boundary.Skip(1).Select(loop => loop.Select(segment => segment.GetCurve()).ToList()).ToList();
            var phaseId = room.get_Parameter(BuiltInParameter.ROOM_PHASE_ID)?.AsElementId();
            if (phaseId == null || !(doc.GetElement(phaseId) is Phase))
                throw new ArgumentException("Не определена стадия помещения " + room.Id);
#if R2019 || R2020 || R2021
            var floor = doc.Create.NewFloor(ToCurveArray(outer), type, room.Level, false);
#else
            var loops = new List<CurveLoop> { CurveLoop.Create(outer) };
            loops.AddRange(openings.Select(CurveLoop.Create));
            if (!BoundaryValidation.IsValidHorizontalBoundary(loops))
                throw new ArgumentException("Границы пола не образуют горизонтальный профиль помещения " + room.Id);
            var floor = Floor.Create(doc, loops, type.Id, room.LevelId);
#endif
            if (!Equals(floor.DesignOption?.Id, room.DesignOption?.Id))
                throw new InvalidOperationException("Вариант конструкции новой отделки не совпадает с вариантом выбранного элемента " + room.Id);
            if (floor.CreatedPhaseId != phaseId)
            {
                if (!floor.IsPhaseCreatedValid(phaseId))
                    throw new InvalidOperationException("Нельзя назначить полу стадию помещения " + room.Id);
                floor.CreatedPhaseId = phaseId;
            }
#if R2019 || R2020 || R2021
            doc.Regenerate();
            foreach (var hole in openings)
                doc.Create.NewOpening(floor, ToCurveArray(hole), true);
#endif
            var parameter = floor.get_Parameter(BuiltInParameter.FLOOR_HEIGHTABOVELEVEL_PARAM);
            if (parameter == null || (Math.Abs(parameter.AsDouble() - offset) > 1e-9 &&
                (parameter.IsReadOnly || !parameter.Set(offset))))
                throw new InvalidOperationException("Revit отклонил смещение пола помещения " + room.Id);
        }
    }
}
