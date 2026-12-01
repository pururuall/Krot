using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services.Comparison;

namespace SwExcelBomChecker.Services.SolidWorks
{
    public sealed class SwAssemblyReader : ISwAssemblyReader
    {
        private static readonly Regex TrailingInstanceRegex = new Regex(@"-\d+$", RegexOptions.Compiled);
        private readonly ActiveSolidWorksConnector _connector;

        public SwAssemblyReader(ActiveSolidWorksConnector connector)
        {
            _connector = connector ?? throw new ArgumentNullException(nameof(connector));
        }

        public bool TryGetActiveAssemblyInfo(out string assemblyName, out string configurationName, out string errorMessage)
        {
            assemblyName = string.Empty;
            configurationName = string.Empty;

            if (!_connector.TryGetActiveAssembly(out _, out IModelDoc2 activeDoc, out errorMessage))
            {
                return false;
            }

            string path = activeDoc.GetPathName();
            assemblyName = !string.IsNullOrWhiteSpace(path)
                ? Path.GetFileName(path)
                : activeDoc.GetTitle();

            IConfiguration activeConfig = activeDoc.ConfigurationManager?.ActiveConfiguration;
            configurationName = activeConfig?.Name ?? string.Empty;
            return true;
        }

        public SwAssemblyReadResult ReadActiveAssembly(ComparisonOptions options)
        {
            options = options ?? new ComparisonOptions();

            if (!_connector.TryGetActiveAssembly(out _, out IModelDoc2 activeDoc, out string errorMessage))
            {
                throw new InvalidOperationException(errorMessage);
            }

            string asmPath = activeDoc.GetPathName() ?? string.Empty;
            string asmName = !string.IsNullOrWhiteSpace(asmPath) ? Path.GetFileName(asmPath) : activeDoc.GetTitle();

            IConfigurationManager configManager = activeDoc.ConfigurationManager;
            IConfiguration activeConfig = configManager?.ActiveConfiguration;
            if (activeConfig == null)
            {
                throw new InvalidOperationException("Не удалось определить активную конфигурацию сборки SolidWorks.");
            }

            Component2 rootComponent = activeConfig.GetRootComponent3(true);
            if (rootComponent == null)
            {
                throw new InvalidOperationException("Не удалось получить корневой компонент активной сборки SolidWorks.");
            }

            var result = new SwAssemblyReadResult
            {
                AssemblyName = asmName,
                AssemblyPath = asmPath,
                ConfigurationName = activeConfig.Name ?? string.Empty
            };

            // Локальный кэш метаданных на время одного прохода (критично для Out-of-Process COM).
            var metadataCache = new Dictionary<string, ComponentMetadata>(StringComparer.OrdinalIgnoreCase);
            var aggregated = new Dictionary<string, BomItem>(StringComparer.Ordinal);

            object[] rootChildren = rootComponent.GetChildren() as object[];
            TraverseChildren(rootChildren, options, metadataCache, aggregated, result, isTopLevelCall: true);

            if (result.LightweightCount > 0)
            {
                result.Warnings.Add($"В сборке есть сокращённые (Lightweight) компоненты ({result.LightweightCount} экз.) — свойства могут быть не прочитаны.");
            }

            return result;
        }

        public int SelectComponents(IEnumerable<string> componentIds, out string errorMessage)
        {
            errorMessage = string.Empty;
            var targetIds = new HashSet<string>(
                (componentIds ?? Enumerable.Empty<string>()).Where(s => !string.IsNullOrWhiteSpace(s)),
                StringComparer.OrdinalIgnoreCase);

            if (targetIds.Count == 0)
            {
                errorMessage = "У выбранной позиции нет привязанных компонентов SolidWorks.";
                return 0;
            }

            if (!_connector.TryGetActiveAssembly(out _, out IModelDoc2 activeDoc, out errorMessage))
            {
                return 0;
            }

            IConfiguration activeConfig = activeDoc.ConfigurationManager?.ActiveConfiguration;
            Component2 root = activeConfig?.GetRootComponent3(true);
            if (root == null)
            {
                errorMessage = "Не удалось получить дерево компонентов активной сборки.";
                return 0;
            }

            var matchedComponents = new List<IComponent2>();
            CollectMatchingComponents(root.GetChildren() as object[], targetIds, matchedComponents);

            if (matchedComponents.Count == 0)
            {
                errorMessage = "Компоненты не найдены в активной конфигурации сборки (возможно, сборка изменилась — обновите сверку).";
                return 0;
            }

            activeDoc.ClearSelection2(true);

            int selectedCount = 0;
            foreach (IComponent2 comp in matchedComponents)
            {
                try
                {
                    if (comp.Select4(true, null, false))
                    {
                        selectedCount++;
                    }
                }
                catch
                {
                    // Пропускаем отдельный недоступный экземпляр, не прерывая выделение остальных
                }
            }

            if (selectedCount == 0)
            {
                errorMessage = "Не удалось выделить компоненты в графической области SolidWorks.";
            }

            return selectedCount;
        }

        public void ReleaseConnection()
        {
            _connector.ReleaseConnection();
        }

        private static void TraverseChildren(
            object[] children,
            ComparisonOptions options,
            Dictionary<string, ComponentMetadata> cache,
            Dictionary<string, BomItem> aggregated,
            SwAssemblyReadResult readResult,
            bool isTopLevelCall)
        {
            if (children == null || children.Length == 0)
            {
                return;
            }

            foreach (object rawChild in children)
            {
                if (!(rawChild is IComponent2 comp))
                {
                    continue;
                }

                if (comp.IsSuppressed())
                {
                    continue;
                }

                if (comp.IsEnvelope())
                {
                    continue;
                }

                if (options.RespectExcludeFromBom && comp.ExcludeFromBOM)
                {
                    continue;
                }

                ComponentMetadata meta = GetOrResolveMetadata(comp, options, cache);

                if (meta.IsLightweightFallback)
                {
                    readResult.LightweightCount++;
                }

                if (meta.IsAssembly)
                {
                    switch (meta.BomChildrenOption)
                    {
                        case swChildComponentInBOMOption_e.swChildComponent_Hide:
                            AddComponentOccurrence(comp, meta, options, aggregated, readResult);
                            break;

                        case swChildComponentInBOMOption_e.swChildComponent_Promote:
                            if (options.RecursiveTraversal || isTopLevelCall)
                            {
                                TraverseChildren(comp.GetChildren() as object[], options, cache, aggregated, readResult, isTopLevelCall: false);
                            }
                            break;

                        case swChildComponentInBOMOption_e.swChildComponent_Show:
                        default:
                            AddComponentOccurrence(comp, meta, options, aggregated, readResult);
                            if (options.RecursiveTraversal)
                            {
                                TraverseChildren(comp.GetChildren() as object[], options, cache, aggregated, readResult, isTopLevelCall: false);
                            }
                            break;
                    }
                }
                else
                {
                    AddComponentOccurrence(comp, meta, options, aggregated, readResult);
                }
            }
        }

        private static void AddComponentOccurrence(
            IComponent2 comp,
            ComponentMetadata meta,
            ComparisonOptions options,
            Dictionary<string, BomItem> aggregated,
            SwAssemblyReadResult readResult)
        {
            string normalizedKey = StringNormalizer.Normalize(meta.DisplayKey, options);
            if (string.IsNullOrEmpty(normalizedKey))
            {
                return;
            }

            string groupKey = options.IgnoreCategoryMismatchOnKeyMatch
                ? normalizedKey
                : $"{normalizedKey}|{meta.Category}";

            if (!aggregated.TryGetValue(groupKey, out BomItem item))
            {
                item = new BomItem
                {
                    NormalizedKey = normalizedKey,
                    DisplayName = StringNormalizer.CleanDisplayText(meta.DisplayKey),
                    Category = meta.Category,
                    Unit = "шт"
                };
                aggregated[groupKey] = item;
                readResult.Items.Add(item);
            }

            item.Quantity += 1m;

            string compId = comp.Name2;
            if (!string.IsNullOrWhiteSpace(compId))
            {
                item.SwComponentIds.Add(compId);
            }

            if (meta.IsLightweightFallback)
            {
                const string lwNote = "Сокращённый (Lightweight) компонент — ключ взят по имени файла";
                if (!item.Notes.Contains(lwNote))
                {
                    item.Notes.Add(lwNote);
                }
            }
        }

        private static ComponentMetadata GetOrResolveMetadata(
            IComponent2 comp,
            ComparisonOptions options,
            Dictionary<string, ComponentMetadata> cache)
        {
            string pathName = comp.GetPathName() ?? string.Empty;
            string refConfig = comp.ReferencedConfiguration ?? string.Empty;
            bool isVirtual = comp.IsVirtual;

            string cacheKey;
            if (isVirtual || string.IsNullOrWhiteSpace(pathName))
            {
                string virtualBase = StripInstanceIndex(comp.Name2 ?? string.Empty);
                cacheKey = $"VIRTUAL:{virtualBase.ToLowerInvariant()}|{refConfig}";
            }
            else
            {
                cacheKey = $"{pathName.ToLowerInvariant()}|{refConfig}";
            }

            if (cache.TryGetValue(cacheKey, out ComponentMetadata cached))
            {
                return cached;
            }

            ComponentMetadata resolved = ExtractMetadata(comp, pathName, refConfig, isVirtual, options);
            cache[cacheKey] = resolved;
            return resolved;
        }

        private static ComponentMetadata ExtractMetadata(
            IComponent2 comp,
            string pathName,
            string refConfig,
            bool isVirtual,
            ComparisonOptions options)
        {
            int suppState = comp.GetSuppression2();
            bool isLightweight = suppState == (int)swComponentSuppressionState_e.swComponentLightweight ||
                                 suppState == (int)swComponentSuppressionState_e.swComponentFullyLightweight;

            IModelDoc2 compDoc = null;
            try
            {
                compDoc = comp.GetModelDoc2() as IModelDoc2;
            }
            catch
            {
                compDoc = null;
            }

            bool isAssembly = DetermineIsAssembly(compDoc, pathName);
            string fileBasedName = DeriveFileBaseName(comp, pathName, isVirtual);

            if (compDoc == null)
            {
                return new ComponentMetadata
                {
                    DisplayKey = options.UseConfigurationNameAsFallback && !string.IsNullOrWhiteSpace(refConfig)
                        ? refConfig
                        : fileBasedName,
                    Category = InferCategoryFromPath(pathName, isAssembly, options),
                    IsAssembly = isAssembly,
                    BomChildrenOption = swChildComponentInBOMOption_e.swChildComponent_Show,
                    IsLightweightFallback = true
                };
            }

            string displayKey;
            if (options.UseFileNameOnly)
            {
                displayKey = fileBasedName;
            }
            else
            {
                displayKey = ReadFirstNonEmptyProperty(compDoc, refConfig, options.SwKeyPropertyNames);
                if (string.IsNullOrWhiteSpace(displayKey))
                {
                    displayKey = options.UseConfigurationNameAsFallback && !string.IsNullOrWhiteSpace(refConfig)
                        ? refConfig
                        : fileBasedName;
                }
            }

            ItemCategory category = ResolveCategory(compDoc, refConfig, pathName, isAssembly, options);
            swChildComponentInBOMOption_e bomChildrenOption = swChildComponentInBOMOption_e.swChildComponent_Show;

            if (isAssembly)
            {
                bomChildrenOption = ReadBomChildrenOption(compDoc, refConfig);
            }

            return new ComponentMetadata
            {
                DisplayKey = StringNormalizer.CleanDisplayText(displayKey),
                Category = category,
                IsAssembly = isAssembly,
                BomChildrenOption = bomChildrenOption,
                IsLightweightFallback = false
            };
        }

        private static string ReadFirstNonEmptyProperty(IModelDoc2 doc, string configName, List<string> propertyNames)
        {
            if (doc == null || propertyNames == null || propertyNames.Count == 0)
            {
                return string.Empty;
            }

            IModelDocExtension ext = doc.Extension;
            if (ext == null)
            {
                return string.Empty;
            }

            // Сначала проверяем свойства активной конфигурации, затем общие свойства файла
            string[] scopes = string.IsNullOrWhiteSpace(configName)
                ? new[] { string.Empty }
                : new[] { configName, string.Empty };

            foreach (string scope in scopes)
            {
                ICustomPropertyManager mgr = ext.get_CustomPropertyManager(scope);
                if (mgr == null)
                {
                    continue;
                }

                foreach (string propName in propertyNames)
                {
                    if (string.IsNullOrWhiteSpace(propName))
                    {
                        continue;
                    }

                    try
                    {
                        mgr.Get4(propName.Trim(), false, out string valOut, out string resolvedValOut);
                        string candidate = !string.IsNullOrWhiteSpace(resolvedValOut) ? resolvedValOut : valOut;
                        string cleaned = StringNormalizer.CleanDisplayText(candidate);
                        if (!string.IsNullOrEmpty(cleaned))
                        {
                            return cleaned;
                        }
                    }
                    catch
                    {
                    }
                }
            }

            return string.Empty;
        }

        private static ItemCategory ResolveCategory(
            IModelDoc2 doc,
            string refConfig,
            string pathName,
            bool isAssembly,
            ComparisonOptions options)
        {
            string rawCat = ReadFirstNonEmptyProperty(doc, refConfig, options.SwCategoryPropertyNames);
            if (!string.IsNullOrWhiteSpace(rawCat))
            {
                ItemCategory fromProp = ParseSwPropertyCategory(rawCat);
                if (fromProp != ItemCategory.Unknown)
                {
                    return fromProp;
                }
            }

            if (isAssembly)
            {
                return ItemCategory.Assembly;
            }

            try
            {
                IModelDocExtension ext = doc.Extension;
                if (ext != null && ext.ToolboxPartType != (int)swToolBoxPartType_e.swNotAToolboxPart)
                {
                    return ItemCategory.Purchased;
                }
            }
            catch
            {
            }

            return InferCategoryFromPath(pathName, isAssembly: false, options);
        }

        private static ItemCategory ParseSwPropertyCategory(string rawCat)
        {
            string normalized = StringNormalizer.CleanDisplayText(rawCat).ToLowerInvariant();
            if (string.IsNullOrEmpty(normalized))
            {
                return ItemCategory.Unknown;
            }

            if (normalized.Contains("комплект") ||
                normalized.Contains("прочие") ||
                normalized.Contains("стандарт") ||
                normalized.Contains("покупн"))
            {
                return ItemCategory.Purchased;
            }

            if (normalized.Contains("сбороч") ||
                normalized == "сборка" ||
                normalized.Contains("сб. единица") ||
                normalized == "узел")
            {
                return ItemCategory.Assembly;
            }

            if (normalized.Contains("детал"))
            {
                return ItemCategory.Detail;
            }

            return ItemCategory.Unknown;
        }

        private static ItemCategory InferCategoryFromPath(string pathName, bool isAssembly, ComparisonOptions options)
        {
            if (isAssembly)
            {
                return ItemCategory.Assembly;
            }

            if (!string.IsNullOrWhiteSpace(pathName) && options.SwPurchasedPathKeywords != null)
            {
                foreach (string keyword in options.SwPurchasedPathKeywords)
                {
                    if (!string.IsNullOrWhiteSpace(keyword) &&
                        pathName.IndexOf(keyword.Trim(), StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return ItemCategory.Purchased;
                    }
                }
            }

            return ItemCategory.Detail;
        }

        private static bool DetermineIsAssembly(IModelDoc2 doc, string pathName)
        {
            if (doc != null)
            {
                return doc.GetType() == (int)swDocumentTypes_e.swDocASSEMBLY;
            }

            return !string.IsNullOrWhiteSpace(pathName) &&
                   pathName.EndsWith(".sldasm", StringComparison.OrdinalIgnoreCase);
        }

        private static swChildComponentInBOMOption_e ReadBomChildrenOption(IModelDoc2 asmDoc, string refConfigName)
        {
            try
            {
                IConfiguration config = null;
                if (!string.IsNullOrWhiteSpace(refConfigName))
                {
                    config = asmDoc.GetConfigurationByName(refConfigName) as IConfiguration;
                }

                if (config == null)
                {
                    config = asmDoc.ConfigurationManager?.ActiveConfiguration;
                }

                if (config != null)
                {
                    return (swChildComponentInBOMOption_e)config.ChildComponentDisplayInBOM;
                }
            }
            catch
            {
            }

            return swChildComponentInBOMOption_e.swChildComponent_Show;
        }

        private static string DeriveFileBaseName(IComponent2 comp, string pathName, bool isVirtual)
        {
            if (isVirtual)
            {
                string rawName = comp.Name2 ?? string.Empty;
                int slashIdx = rawName.LastIndexOf('/');
                if (slashIdx >= 0 && slashIdx + 1 < rawName.Length)
                {
                    rawName = rawName.Substring(slashIdx + 1);
                }

                int caretIdx = rawName.IndexOf('^');
                if (caretIdx > 0)
                {
                    rawName = rawName.Substring(0, caretIdx);
                }
                else
                {
                    rawName = StripInstanceIndex(rawName);
                }

                return StringNormalizer.CleanDisplayText(rawName);
            }

            if (!string.IsNullOrWhiteSpace(pathName))
            {
                string fileName = Path.GetFileNameWithoutExtension(pathName);
                int caretIdx = fileName.IndexOf('^');
                if (caretIdx > 0)
                {
                    fileName = fileName.Substring(0, caretIdx);
                }

                return StringNormalizer.CleanDisplayText(fileName);
            }

            string fallback = StripInstanceIndex(comp.Name2 ?? string.Empty);
            int slash = fallback.LastIndexOf('/');
            if (slash >= 0 && slash + 1 < fallback.Length)
            {
                fallback = fallback.Substring(slash + 1);
            }

            int caret = fallback.IndexOf('^');
            if (caret > 0)
            {
                fallback = fallback.Substring(0, caret);
            }

            return StringNormalizer.CleanDisplayText(fallback);
        }

        private static string StripInstanceIndex(string componentName2)
        {
            if (string.IsNullOrWhiteSpace(componentName2))
            {
                return string.Empty;
            }

            return TrailingInstanceRegex.Replace(componentName2, string.Empty);
        }

        private static void CollectMatchingComponents(object[] children, HashSet<string> targetIds, List<IComponent2> results)
        {
            if (children == null)
            {
                return;
            }

            foreach (object rawChild in children)
            {
                if (!(rawChild is IComponent2 comp))
                {
                    continue;
                }

                string name2 = comp.Name2;
                if (!string.IsNullOrWhiteSpace(name2) && targetIds.Contains(name2))
                {
                    results.Add(comp);
                }

                CollectMatchingComponents(comp.GetChildren() as object[], targetIds, results);
            }
        }

        private sealed class ComponentMetadata
        {
            public string DisplayKey { get; set; } = string.Empty;
            public ItemCategory Category { get; set; } = ItemCategory.Unknown;
            public bool IsAssembly { get; set; }
            public swChildComponentInBOMOption_e BomChildrenOption { get; set; } = swChildComponentInBOMOption_e.swChildComponent_Show;
            public bool IsLightweightFallback { get; set; }
        }
    }
}
