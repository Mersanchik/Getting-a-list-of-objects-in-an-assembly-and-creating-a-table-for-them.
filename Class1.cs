using Microsoft.Office.Interop.Word; // Для работы с Word
using Microsoft.VisualBasic;
using SolidWorks.Interop.sldworks; // Основное API SolidWorks
using SolidWorks.Interop.swconst; // Добавляем пространство имен для констант
using SolidWorks.Interop.swpublished; // Для ISwAddin
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

namespace SolidWorksAddInWord
{
    /// <summary>
    /// DTO для хранения данных об объекте
    /// </summary>
    public class ComponentDto
    {
        public string Designation { get; set; } // Обозначение
        public string Name { get; set; } // Наименование
        public int Quantity { get; set; } // Количество
        public double Mass { get; set; } // Масса

        public bool IsPatternOriginal { get; set; } // Флаг, указывающий что это оригинал массива
        public string ComponentId { get; set; } // Новое поле для идентификации компонента
        public string FileName { get; set; } // Добавим имя файла для отладки
        public Component2 OriginalComponent { get; set; } // Ссылка на оригинальный компонент
        public string BaseName { get; set; }
    }

    [ComVisible(true)]
    [Guid("AE523A13-5683-40FA-9934-8616599DD7BB")]
    public class MyAddInWord : ISwAddin
    {
        #region Переменные
        private ISldWorks swApp; //Основной объект SolidWorks
        private int addInID; //ID плагина 
        private CommandManager cmdMgr;   // Менеджер команд для создания кнопок
        private const int mainCmdGroupID = 5;
        private const int mainCmdID = 1;
        private const string ADDIN_TITLE = "Creating a word document"; // Название плагина

        // Новое: выбранная пользователем папка для сохранения (кешируется на время работы плагина)
        private string cachedSaveFolder = null;
        #endregion

        //Регитсрация COM-интерфейса
        [ComRegisterFunction]
        private static void RegisterFunction(Type t)
        {
            Microsoft.Win32.RegistryKey key = Microsoft.Win32.Registry
                .LocalMachine
                .CreateSubKey($@"SOFTWARE\SolidWorks\AddIns\{t.GUID:B}");
            key.SetValue(null, 1);
            key.SetValue("Title", ADDIN_TITLE);
            key.SetValue("Description", "Пример плагина SolidWorks");
        }

        // Удаление COM-регистрации
        [ComUnregisterFunction]
        private static void UnregisterFunction(Type t)
        {
            Microsoft.Win32.Registry.LocalMachine
                .DeleteSubKey($@"SOFTWARE\SolidWorks\AddIns\{t.GUID:B}");
        }

        #region Основные методы плагина
        /// <summary>
        /// Вызывается при подключении плагина
        /// </summary>
        public bool ConnectToSW(object ThisSW, int Cookie)
        {
            swApp = (ISldWorks)ThisSW;
            addInID = Cookie;

            // Регистрация плагина в SolidWorks
            swApp.SetAddinCallbackInfo2(0, this, addInID);

            cmdMgr = swApp.GetCommandManager(addInID);
            if (cmdMgr == null)
            {
                MessageBox.Show("Не удалось получить CommandManager", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false; // Не подключаемся, если не получили CommandManager
            }

            // Создание кнопки в интерфейсе
            AddCommandManager();

            return true;
        }
        /// <summary>
        /// Вызывается при отключении плагина
        /// </summary>
        public bool DisconnectFromSW()
        {
            // Очистка ресурсов
            Marshal.ReleaseComObject(swApp);
            swApp = null;
            GC.Collect();

            return true;
        }
        #endregion

        #region Создание и удаление кнопки
        private void AddCommandManager()
        {
            int errors = 0;
            var cmdGroup = cmdMgr.CreateCommandGroup2(
                mainCmdGroupID,
                "Создание документации по сборке",
                "List all features",
                "",
                -1,
                false,
                ref errors);

            int cmdIndex = cmdGroup.AddCommandItem2(
                "Заполнение таблицы",
                -1,
                "Список объектов сборки", // tooltip
                "Update Assembly List", // отображаемое имя
                0,
                "ShowObjects", //тут метод, который будет вызываться
                "",
                mainCmdID,
                (int)(swCommandItemType_e.swMenuItem | swCommandItemType_e.swToolbarItem));
            cmdGroup.HasToolbar = true;
            cmdGroup.HasMenu = true;
            cmdGroup.Activate();
        }
        #endregion

        #region Основная логика
        public void ShowObjects()
        {
            try
            {
                ModelDoc2 doc = swApp.ActiveDoc as ModelDoc2;
                if (doc == null || doc.GetType() != (int)swDocumentTypes_e.swDocASSEMBLY)
                {
                    MessageBox.Show("Откройте сборку перед запуском", "Информация");
                    return;
                }

                string saveFolder = GetSaveFolder(doc);
                if (string.IsNullOrEmpty(saveFolder))
                {
                    MessageBox.Show("Папка для сохранения не выбрана. Операция отменена.", "Информация");
                    return;
                }

                AssemblyDoc assembly = (AssemblyDoc)doc;
                object[] allCompsObj = assembly.GetComponents(true) as object[] ?? new object[0];
                var allComps = allCompsObj.OfType<Component2>().ToList();

                // Создаем список всех активных компонентов
                var activeComps = allComps.Where(c =>
                {
                    try
                    {
                        return !c.IsHidden(true) && !c.IsSuppressed();
                    }
                    catch { return false; }
                }).ToList();

                // ПРОСТАЯ ГРУППИРОВКА: группируем по пути и конфигурации
                var groupedComponents = SimpleGroupComponents(activeComps);

                // Создаем документы для папок
                var folderFeatures = CollectFolderFeatures(doc);
                var componentsInAllFolders = new HashSet<string>();

                foreach (var folder in folderFeatures)
                {
                    string folderName = SafeFeatureName(folder) ?? "Папка";
                    var comps = CollectComponentsFromFolderRecursive(folder);

                    foreach (var c in comps)
                    {
                        try { componentsInAllFolders.Add(ComponentIdentity(c)); } catch { }
                    }

                    var folderComponents = groupedComponents.Where(p =>
                        comps.Any(c => ComponentIdentity(c) == p.ComponentId)).ToList();

                    double totalMass = CalculateTotalMass(folderComponents);
                    string fileBase = $"{MakeSafeFilename(folderName)}";
                    CreateDocForParts(folderComponents, totalMass, fileBase, saveFolder, doc);
                }

                // Компоненты вне папок
                var outsideComps = activeComps.Where(c => !componentsInAllFolders.Contains(ComponentIdentity(c))).ToList();
                var outsideComponents = groupedComponents.Where(p =>
                    outsideComps.Any(c => ComponentIdentity(c) == p.ComponentId)).ToList();

                if (outsideComponents.Count > 0)
                {
                    double outsideMass = CalculateTotalMass(outsideComponents);
                    string fileBase = $"Вне папки";
                    CreateDocForParts(outsideComponents, outsideMass, fileBase, saveFolder, doc);
                }

                swApp.SendMsgToUser2("Документы сформированы. Проверьте выбранную папку.",
                    (int)swMessageBoxIcon_e.swMbInformation, (int)swMessageBoxBtn_e.swMbOk);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка ShowObjects: {ex.Message}\n{ex.StackTrace}", "Ошибка");
            }
        }

        private List<ComponentDto> SimpleGroupComponents(List<Component2> components)
        {
            var result = new List<ComponentDto>();
            var componentGroups = new Dictionary<string, List<Component2>>();

            // Группируем компоненты по пути и конфигурации
            foreach (var comp in components)
            {
                try
                {
                    string path = "";
                    try { path = comp.GetPathName() ?? ""; } catch { }
                    string cfg = "";
                    try { cfg = comp.ReferencedConfiguration ?? ""; } catch { }

                    string groupKey = $"{path}|{cfg}";

                    if (!componentGroups.ContainsKey(groupKey))
                        componentGroups[groupKey] = new List<Component2>();

                    componentGroups[groupKey].Add(comp);
                }
                catch { }
            }

            // Создаем DTO для каждой группы
            foreach (var group in componentGroups)
            {
                var groupComponents = group.Value;
                var firstComp = groupComponents[0];
                var dto = CreateComponentDto(firstComp);

                if (dto != null)
                {
                    // Если в группе больше одного компонента - это массив
                    if (groupComponents.Count > 1)
                    {
                        dto.Quantity = groupComponents.Count;
                        dto.IsPatternOriginal = true;
                    }
                    else
                    {
                        dto.Quantity = 1;
                    }

                    result.Add(dto);
                }
            }

            return result;
        }
        #endregion

        #region Поиск папок и компонентов
        private List<Feature> CollectFolderFeatures(ModelDoc2 doc)
        {
            var res = new List<Feature>();
            try
            {
                Feature feat = doc.FirstFeature();
                while (feat != null)
                {
                    string tname = SafeFeatureTypeName(feat);
                    string fname = SafeFeatureName(feat);
                    if (!string.IsNullOrEmpty(tname) && tname.Equals("FtrFolder", StringComparison.OrdinalIgnoreCase)
                        && !string.IsNullOrEmpty(fname) && !fname.Contains("EndTag"))
                    {
                        res.Add(feat);
                    }
                    feat = feat.GetNextFeature();
                }
            }
            catch (Exception ex) { }
            return res;
        }

        private string SafeFeatureTypeName(Feature f)
        {
            if (f == null) return null;
            try { return f.GetTypeName2(); } catch { }
            try { return f.GetTypeName(); } catch { }
            return null;
        }

        private string SafeFeatureName(Feature f)
        {
            if (f == null) return null;
            try { return f.Name; } catch { return null; }
        }

        private List<Component2> CollectComponentsFromFolderRecursive(Feature folder)
        {
            var list = new List<Component2>();
            if (folder == null) return list;

            try
            {
                // Пробуем разные методы получения компонентов из папки
                var methodsToTry = new List<Func<Feature, List<Component2>>>
                {
                    GetComponentsViaSpecificFeature,
                    GetComponentsViaGetChildren,
                    GetComponentsViaFirstNext
                };

                foreach (var method in methodsToTry)
                {
                    try
                    {
                        var result = method(folder);
                        if (result.Count > 0)
                        {
                            list.AddRange(result);
                            break;
                        }
                    }
                    catch { }
                }
            }
            catch { }

            return list.Distinct().ToList();
        }

        private List<Component2> GetComponentsViaSpecificFeature(Feature folder)
        {
            var list = new List<Component2>();
            try
            {
                object specificObj = folder.GetSpecificFeature2();
                if (specificObj is FeatureFolder featFolder)
                {
                    object[] features = featFolder.GetFeatures() as object[] ?? new object[0];
                    foreach (var ch in features)
                    {
                        if (ch is Component2 comp)
                            list.Add(comp);
                        else if (ch is Feature feat)
                            list.AddRange(CollectComponentsFromFeature(feat));
                    }
                }
            }
            catch { }
            return list;
        }

        private List<Component2> GetComponentsViaGetChildren(Feature folder)
        {
            var list = new List<Component2>();
            try
            {
                MethodInfo miChildren = folder.GetType().GetMethod("GetChildren");
                if (miChildren != null)
                {
                    var raw = miChildren.Invoke(folder, null) as object[];
                    if (raw != null)
                    {
                        foreach (var ch in raw)
                        {
                            if (ch is Component2 comp)
                                list.Add(comp);
                            else if (ch is Feature feat)
                                list.AddRange(CollectComponentsFromFeature(feat));
                        }
                    }
                }
            }
            catch { }
            return list;
        }

        private List<Component2> GetComponentsViaFirstNext(Feature folder)
        {
            var list = new List<Component2>();
            try
            {
                MethodInfo miFirst = folder.GetType().GetMethod("GetFirstSubFeature");
                MethodInfo miNext = folder.GetType().GetMethod("GetNextSubFeature");
                if (miFirst != null && miNext != null)
                {
                    object cur = miFirst.Invoke(folder, null);
                    while (cur != null)
                    {
                        if (cur is Component2 comp)
                            list.Add(comp);
                        else if (cur is Feature feat)
                            list.AddRange(CollectComponentsFromFeature(feat));

                        cur = miNext.Invoke(cur, null);
                    }
                }
            }
            catch { }
            return list;
        }

        private List<Component2> CollectComponentsFromFeature(Feature feature)
        {
            var list = new List<Component2>();
            if (feature == null) return list;

            try
            {
                // Если это папка, рекурсивно обрабатываем
                string tname = SafeFeatureTypeName(feature);
                if (!string.IsNullOrEmpty(tname) && tname.Equals("FtrFolder", StringComparison.OrdinalIgnoreCase))
                {
                    list.AddRange(CollectComponentsFromFolderRecursive(feature));
                }
                else
                {
                    // Пробуем получить компонент из фичи
                    try
                    {
                        object specific = feature.GetSpecificFeature2();
                        if (specific is Component2 comp)
                        {
                            list.Add(comp);
                        }
                    }
                    catch { }
                }
            }
            catch { }

            return list;
        }

        private string ComponentIdentity(Component2 c)
        {
            try
            {
                string path = "";
                try { path = c.GetPathName(); } catch { path = ""; }
                string cfg = "";
                try { cfg = c.ReferencedConfiguration ?? ""; } catch { cfg = ""; }
                return $"{path}|{cfg}";
            }
            catch { return Guid.NewGuid().ToString(); }
        }
        #endregion

        #region Обработка компонентов
        private ComponentDto CreateComponentDto(Component2 comp)
        {
            ModelDoc2 compModel = null;
            try
            {
                compModel = comp.GetModelDoc2();
                if (compModel == null) return null;

                string fileName = "";
                try { fileName = Path.GetFileName(compModel.GetPathName()) ?? ""; } catch { }

                // Получаем свойства
                string designation = GetComponentProperty(compModel, new[] { "Обозначение", "Part Number", "Designation" })
                                  ?? Path.GetFileNameWithoutExtension(fileName);

                string name = GetComponentProperty(compModel, new[] { "Наименование", "Description", "Name" })
                           ?? Path.GetFileNameWithoutExtension(fileName);

                designation = NormalizeString(designation);
                name = NormalizeString(name);

                double mass = GetMassForComponent(comp);

                return new ComponentDto
                {
                    Designation = designation ?? "",
                    Name = name ?? "",
                    Quantity = 1,
                    Mass = mass,
                    IsPatternOriginal = false,
                    ComponentId = ComponentIdentity(comp),
                    FileName = fileName,
                    OriginalComponent = comp
                };
            }
            finally
            {
                try { if (compModel != null) Marshal.ReleaseComObject(compModel); } catch { }
            }
        }

        private string GetComponentProperty(ModelDoc2 model, string[] propertyNames)
        {
            foreach (string propName in propertyNames)
            {
                try
                {
                    string value = GetCustomProperty(model, propName);
                    if (!string.IsNullOrEmpty(value))
                        return value;
                }
                catch { }
            }
            return null;
        }

        private double GetMassForComponent(Component2 comp)
        {
            try
            {
                ModelDoc2 model = comp.GetModelDoc2();
                if (model == null) return 0.0;

                try
                {
                    string cfg = comp.ReferencedConfiguration;
                    if (!string.IsNullOrEmpty(cfg))
                        model.ShowConfiguration2(cfg);
                }
                catch { }

                try
                {
                    var mp = model.Extension.CreateMassProperty();
                    if (mp != null)
                    {
                        double m = mp.Mass;
                        Marshal.ReleaseComObject(mp);
                        if (m > 0) return m;
                    }
                }
                catch { }

                try
                {
                    int status = 0;
                    object mpObj = model.Extension.GetMassProperties(1, ref status);
                    if (mpObj is object[] arr && arr.Length > 5)
                    {
                        return Convert.ToDouble(arr[5]);
                    }
                }
                catch { }
            }
            catch { }
            return 0.0;
        }

        public double CalculateTotalMass(IEnumerable<ComponentDto> comps)
        {
            return comps.Sum(c => c.Mass * c.Quantity);
        }

        private string GetCustomProperty(ModelDoc2 model, string propName)
        {
            try
            {
                CustomPropertyManager propMgr = model.Extension.CustomPropertyManager[""];
                if (propMgr == null) return null;

                string valOut = null, valResolved = null;
                bool wasResolved = false;
                propMgr.Get5(propName, false, out valOut, out valResolved, out wasResolved);

                return !string.IsNullOrEmpty(valResolved) ? valResolved.Trim() : valOut?.Trim();
            }
            catch { }
            return null;
        }

        private string NormalizeString(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            string t = s.Replace("\r", " ").Replace("\n", " ").Replace("\t", " ");
            t = Regex.Replace(t, @"\s+", " ");
            return t.Trim();
        }
        #endregion

        #region Word: создание документа
        private void CreateDocForParts(List<ComponentDto> parts, double totalMass, string baseFileName, string saveFolder, ModelDoc2 doc)
        {
            Thread t = new Thread(() =>
            {
                try
                {
                    string path = CreateDocument(parts, totalMass, baseFileName, saveFolder, doc);
                    MessageBox.Show("Файл сохранён: " + path, "Готово", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка при создании документа: " + ex.Message, "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            });
            t.SetApartmentState(ApartmentState.STA);
            t.IsBackground = true;
            t.Start();
        }

        private string CreateDocument(List<ComponentDto> parts, double totalMass, string baseFileName, string saveFolder, ModelDoc2 doc)
        {
            string fileName = "Упаковочный лист.docx";
            string templateDir = @"C:\SolidWorksAddins";
            string templatePath = Path.Combine(templateDir, fileName);

            if (!File.Exists(templatePath))
                throw new FileNotFoundException("Шаблон Word не найден: " + templatePath);

            string safeBaseFileName = MakeSafeFilename(baseFileName);
            string destPath = Path.Combine(saveFolder, $"{safeBaseFileName}.docx");

            File.Copy(templatePath, destPath, true);

            Microsoft.Office.Interop.Word.Application wordApp = null;
            Document wordDoc = null;

            try
            {
                wordApp = new Microsoft.Office.Interop.Word.Application();
                wordApp.Visible = false;
                wordDoc = wordApp.Documents.Open(destPath, ReadOnly: false, Visible: false);

                Table table = wordDoc.Tables[1];
                int headerRowIndex = FindHeaderRowIndex(table);
                int footerRowIndex = FindFooterRowIndex(table, headerRowIndex);

                Range templateFormatted = null;
                if (headerRowIndex + 1 <= table.Rows.Count)
                {
                    try { templateFormatted = table.Rows[headerRowIndex + 1].Range.FormattedText; }
                    catch { }
                }

                DeleteRowsBetween(table, headerRowIndex, footerRowIndex);

                footerRowIndex = FindFooterRowIndex(table, headerRowIndex);
                int insertBeforeIndex = footerRowIndex <= table.Rows.Count ? footerRowIndex : table.Rows.Count + 1;

                for (int i = 0; i < parts.Count; i++)
                {
                    var comp = parts[i];

                    Row newRow = (insertBeforeIndex <= table.Rows.Count)
                        ? table.Rows.Add(table.Rows[insertBeforeIndex])
                        : table.Rows.Add();

                    try { if (templateFormatted != null) newRow.Range.FormattedText = templateFormatted; } catch { }

                    SafeSetCellTextByIndex(newRow, 1, (i + 1).ToString());

                    string fullName = comp.Name;
                    if (!string.IsNullOrEmpty(comp.Designation) && comp.Designation != comp.Name)
                    {
                        fullName = $"{comp.Designation} {comp.Name}";
                    }

                    if (comp.IsPatternOriginal && comp.Quantity > 1)
                    {
                        fullName += $" [Массив x{comp.Quantity}]";
                    }

                    SafeSetCellTextByIndex(newRow, 2, fullName);
                    SafeSetCellTextByIndex(newRow, 3, "шт");
                    SafeSetCellTextByIndex(newRow, 4, comp.Quantity.ToString());
                    SafeSetCellTextByIndex(newRow, 5, "");

                    insertBeforeIndex++;
                }

                footerRowIndex = FindFooterRowIndex(table, headerRowIndex);
                insertBeforeIndex = footerRowIndex <= table.Rows.Count ? footerRowIndex : table.Rows.Count + 1;

                Row massRow = (insertBeforeIndex <= table.Rows.Count)
                    ? table.Rows.Add(table.Rows[insertBeforeIndex])
                    : table.Rows.Add();

                try { if (templateFormatted != null) massRow.Range.FormattedText = templateFormatted; } catch { }

                SafeSetCellTextByIndex(massRow, 1, "");
                SafeSetCellTextByIndex(massRow, 2, "Масса нетто:");
                SafeSetCellTextByIndex(massRow, 4, $"{totalMass:F3} кг");

                UpdateDocumentTitle(wordDoc, baseFileName);
                wordDoc.Save();
                return destPath;
            }
            finally
            {
                if (wordDoc != null) { wordDoc.Close(false); Marshal.ReleaseComObject(wordDoc); }
                if (wordApp != null) { wordApp.Quit(false); Marshal.ReleaseComObject(wordApp); }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private string GetSaveFolder(ModelDoc2 doc)
        {
            try
            {
                if (!string.IsNullOrEmpty(cachedSaveFolder) && Directory.Exists(cachedSaveFolder))
                    return cachedSaveFolder;

                using (var dlg = new FolderBrowserDialog())
                {
                    dlg.Description = "Выберите папку для сохранения всех документов";
                    dlg.ShowNewFolderButton = true;

                    try
                    {
                        var assemblyPath = Path.GetDirectoryName(doc.GetPathName());
                        if (!string.IsNullOrEmpty(assemblyPath))
                            dlg.SelectedPath = assemblyPath;
                    }
                    catch { }

                    if (dlg.ShowDialog() == DialogResult.OK && !string.IsNullOrEmpty(dlg.SelectedPath) && Directory.Exists(dlg.SelectedPath))
                    {
                        cachedSaveFolder = dlg.SelectedPath;
                        return cachedSaveFolder;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при выборе папки: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            return null;
        }

        private void UpdateDocumentTitle(Document doc, string title)
        {
            try
            {
                foreach (Paragraph paragraph in doc.Paragraphs)
                {
                    string text = paragraph.Range.Text;
                    if (text.Contains("Упаковочный") && text.Contains("лист"))
                    {
                        paragraph.Range.Text = $"{title}\r";
                        break;
                    }
                }
            }
            catch { }
        }

        private int FindFooterRowIndex(Table table, int startRow)
        {
            for (int r = startRow + 1; r <= table.Rows.Count; r++)
            {
                string rowText = "";
                for (int c = 1; c <= table.Columns.Count; c++)
                {
                    try { rowText += table.Cell(r, c).Range.Text; } catch { }
                }
                rowText = rowText.Replace("\r", "").Replace("\a", "").ToLower();

                if (rowText.Contains("упаковал") || rowText.Contains("подпись") ||
                    rowText.Contains("расшифровка") || rowText.Contains("утверждаю") ||
                    rowText.Contains("согласовано") || (rowText.Contains("масса") && rowText.Contains("нетто")))
                {
                    return r;
                }
            }
            return table.Rows.Count + 1;
        }

        private int FindHeaderRowIndex(Table table)
        {
            for (int r = 1; r <= table.Rows.Count; r++)
            {
                string rowText = "";
                for (int c = 1; c <= table.Columns.Count; c++)
                {
                    try { rowText += table.Cell(r, c).Range.Text; } catch { }
                }
                rowText = rowText.Replace("\r", "").Replace("\a", "").ToLower();
                if (rowText.Contains("наимен") && rowText.Contains("кол") && rowText.Contains("ед"))
                    return r;
            }
            return -1;
        }

        private void DeleteRowsBetween(Table table, int headerRow, int footerRow)
        {
            int last = footerRow <= table.Rows.Count ? footerRow - 1 : table.Rows.Count;
            while (table.Rows.Count > headerRow && headerRow + 1 <= last)
            {
                try { table.Rows[headerRow + 1].Delete(); }
                catch { break; }
                last = footerRow <= table.Rows.Count ? footerRow - 1 : table.Rows.Count;
            }
        }

        private void SafeSetCellTextByIndex(Row row, int colIndex, string text)
        {
            try
            {
                if (row != null && row.Cells != null && colIndex >= 1 && colIndex <= row.Cells.Count)
                    row.Cells[colIndex].Range.Text = text ?? "";
            }
            catch { }
        }

        private string MakeSafeFilename(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "Document";
            foreach (var ch in Path.GetInvalidFileNameChars()) s = s.Replace(ch, '_');
            return s.Trim();
        }
        #endregion
    }
}