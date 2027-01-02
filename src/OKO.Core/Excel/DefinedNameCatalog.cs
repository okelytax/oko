using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OKO.Core.Excel
{
    public sealed class LambdaParameterInfo
    {
        public string Name { get; set; }
        public bool IsOptional { get; set; }
        public string DisplayName => IsOptional ? "[" + Name + "]" : Name;
    }

    public sealed class DefinedNameSpec
    {
        public string Name { get; set; }
        public string Category { get; set; }
        public string Description { get; set; }
        public string Formula { get; set; }
        public string[] Parameters { get; set; } = new string[0];
        public string[] Dependencies { get; set; } = new string[0];
        public bool IsImportedCustom { get; set; }
        public string SourceWorkbook { get; set; }
        public string PackId { get; set; }
        public string PackDisplayName { get; set; }
        public string TemplatePath { get; set; }
        public string TemplateFileName { get; set; }
        public string[] RequiredCompanionSheets { get; set; } = new string[0];
        public bool SupportsStandaloneMode { get; set; } = true;
        public string ExampleFormula { get; set; }

        public bool IsFromPack => !string.IsNullOrWhiteSpace(PackId);
        public bool RequiresCompanionSheet => RequiredCompanionSheets != null && RequiredCompanionSheets.Length > 0 && !SupportsStandaloneMode;
        public bool HasOptionalCompanionSheet => RequiredCompanionSheets != null && RequiredCompanionSheets.Length > 0 && SupportsStandaloneMode;
        public bool IsLambda => !string.IsNullOrWhiteSpace(Formula) &&
            FormulaTransformer.StripXlfnPrefixesForDisplay(Formula).TrimStart('=').TrimStart().StartsWith("LAMBDA(", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Workbook-level defined-name catalogue for all 29 Add Names items (5 constants + 24 LAMBDA functions).
    /// All LAMBDA parameters and LET variables avoid Excel A1 cell addresses and reserved R1C1 names (C, R).
    /// </summary>
    public static class DefinedNameCatalog
    {
        private static readonly HashSet<string> XlfnFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "LAMBDA", "LET", "MAP", "BYROW", "BYCOL", "MAKEARRAY", "REDUCE", "SCAN",
            "XLOOKUP", "XMATCH", "FILTER", "UNIQUE", "SORT", "SORTBY", "SEQUENCE",
            "VSTACK", "HSTACK", "TOCOL", "TOROW", "TEXTSPLIT", "TEXTJOIN", "CONCAT",
            "ISOMITTED", "IFNA", "SWITCH", "IFS", "CHOOSEROWS", "CHOOSECOLS",
            "TAKE", "DROP", "WRAPROWS", "WRAPCOLS", "REGEXTEST", "REGEXEXTRACT", "REGEXREPLACE",
            "FORECAST.ETS.CONFINT"
        };

        private static readonly List<DefinedNameSpec> AllSpecs = BuildCatalog();

        public static IReadOnlyList<DefinedNameSpec> PickerNames => AllSpecs;

        public static List<DefinedNameSpec> GetEffectivePickerNames(CustomNameStore customStore = null, LambdaPackStore packStore = null)
        {
            var merged = new List<DefinedNameSpec>(AllSpecs);
            var store = customStore ?? new CustomNameStore();
            var existing = new HashSet<string>(AllSpecs.Select(s => s.Name), StringComparer.OrdinalIgnoreCase);
            foreach (var custom in store.LoadAsDefinedNameSpecs())
            {
                if (existing.Add(custom.Name))
                {
                    merged.Add(custom);
                }
            }
            if (packStore != null)
            {
                foreach (var packSpec in packStore.LoadAllPackDefinedNameSpecs())
                {
                    if (existing.Add(packSpec.Name))
                    {
                        merged.Add(packSpec);
                    }
                }
            }
            return merged;
        }

        /// <summary>
        /// Parses the outer LAMBDA(param1, [param2], ..., body) parameter list, preserving optionality.
        /// Returns an empty list for constants or non-LAMBDA formulas.
        /// </summary>
        public static List<LambdaParameterInfo> ExtractLambdaParameterSignatures(string formula)
        {
            var parameters = new List<LambdaParameterInfo>();
            if (string.IsNullOrWhiteSpace(formula)) return parameters;

            string clean = WorkbookNameImporter.NormalizeImportedFormula(formula).Trim();
            if (clean.StartsWith("=", StringComparison.Ordinal)) clean = clean.Substring(1).TrimStart();
            if (!clean.StartsWith("LAMBDA(", StringComparison.OrdinalIgnoreCase)) return parameters;

            int argsStart = "LAMBDA(".Length;
            int depth = 1;
            bool inQuotes = false;
            var rawArgs = new List<string>();
            var current = new StringBuilder();
            for (int i = argsStart; i < clean.Length && depth > 0; i++)
            {
                char c = clean[i];
                if (c == '"')
                {
                    inQuotes = !inQuotes;
                    current.Append(c);
                    continue;
                }
                if (!inQuotes)
                {
                    if (c == '(') { depth++; current.Append(c); continue; }
                    if (c == ')')
                    {
                        depth--;
                        if (depth == 0)
                        {
                            rawArgs.Add(current.ToString().Trim());
                            break;
                        }
                        current.Append(c);
                        continue;
                    }
                    if (c == ',' && depth == 1)
                    {
                        rawArgs.Add(current.ToString().Trim());
                        current.Clear();
                        continue;
                    }
                }
                current.Append(c);
            }

            // Final argument is the LAMBDA body; all preceding arguments are parameter declarations
            for (int i = 0; i < rawArgs.Count - 1; i++)
            {
                string token = rawArgs[i].Trim();
                bool isOpt = token.Length >= 2 && token[0] == '[' && token[token.Length - 1] == ']';
                string name = isOpt ? token.Substring(1, token.Length - 2).Trim() : token;
                if (Regex.IsMatch(name, @"^[A-Za-z_][A-Za-z0-9_.]*$"))
                {
                    parameters.Add(new LambdaParameterInfo { Name = name, IsOptional = isOpt });
                }
            }
            return parameters;
        }

        public static List<LambdaParameterInfo> GetEffectiveParameters(DefinedNameSpec spec)
        {
            if (spec == null) return new List<LambdaParameterInfo>();
            var parsed = ExtractLambdaParameterSignatures(spec.Formula);
            if (parsed.Count > 0) return parsed;
            if (spec.Parameters != null && spec.Parameters.Length > 0)
            {
                return spec.Parameters
                    .Where(p => !string.IsNullOrWhiteSpace(p))
                    .Select(p =>
                    {
                        string trimmed = p.Trim();
                        bool opt = trimmed.StartsWith("[", StringComparison.Ordinal) && trimmed.EndsWith("]", StringComparison.Ordinal);
                        return new LambdaParameterInfo
                        {
                            Name = opt ? trimmed.Substring(1, trimmed.Length - 2).Trim() : trimmed,
                            IsOptional = opt
                        };
                    })
                    .ToList();
            }
            return new List<LambdaParameterInfo>();
        }

        public static string FormatSignature(DefinedNameSpec spec)
        {
            if (spec == null || string.IsNullOrWhiteSpace(spec.Name)) return string.Empty;
            var parms = GetEffectiveParameters(spec);
            if (parms.Count == 0 && !spec.IsLambda)
            {
                return "=" + spec.Name;
            }
            return "=" + spec.Name + "(" + string.Join(", ", parms.Select(p => p.DisplayName)) + ")";
        }

        /// <summary>
        /// Builds an Excel formula invocation string from parameter inputs.
        /// Trims trailing omitted arguments while preserving middle omitted placeholders (e.g. =F(A1, , , "STATUS")).
        /// </summary>
        public static string BuildFunctionCallFormula(string name, IList<string> argumentExpressions, bool isConstant)
        {
            if (string.IsNullOrWhiteSpace(name)) return string.Empty;
            string cleanName = name.Trim();
            if (isConstant)
            {
                return "=" + cleanName;
            }
            if (argumentExpressions == null || argumentExpressions.Count == 0)
            {
                return "=" + cleanName + "()";
            }

            int lastNonEmpty = -1;
            for (int i = argumentExpressions.Count - 1; i >= 0; i--)
            {
                if (!string.IsNullOrWhiteSpace(argumentExpressions[i]))
                {
                    lastNonEmpty = i;
                    break;
                }
            }
            if (lastNonEmpty < 0)
            {
                return "=" + cleanName + "()";
            }

            var parts = new List<string>(lastNonEmpty + 1);
            for (int i = 0; i <= lastNonEmpty; i++)
            {
                parts.Add((argumentExpressions[i] ?? string.Empty).Trim());
            }
            return "=" + cleanName + "(" + string.Join(", ", parts) + ")";
        }

        public static bool IsCustomLibraryName(string name, CustomNameStore customStore = null)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            var store = customStore ?? new CustomNameStore();
            return store.LoadAll().Any(e => string.Equals(e.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        public static DefinedNameSpec FindByName(string name)
        {
            return AllSpecs.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        public static List<DefinedNameSpec> ResolveInstallOrder(IEnumerable<string> selectedNames, IEnumerable<DefinedNameSpec> extraSpecs)
        {
            var combined = new Dictionary<string, DefinedNameSpec>(StringComparer.OrdinalIgnoreCase);
            foreach (var s in AllSpecs) combined[s.Name] = s;
            if (extraSpecs != null)
            {
                foreach (var s in extraSpecs)
                {
                    if (s != null && !string.IsNullOrWhiteSpace(s.Name) && !combined.ContainsKey(s.Name))
                    {
                        combined[s.Name] = s;
                    }
                }
            }

            var result = new List<DefinedNameSpec>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            void Visit(string name)
            {
                if (string.IsNullOrWhiteSpace(name) || visited.Contains(name)) return;
                if (!combined.TryGetValue(name, out DefinedNameSpec spec)) return;
                visited.Add(spec.Name);
                foreach (string dep in spec.Dependencies)
                {
                    Visit(dep);
                }
                result.Add(spec);
            }

            foreach (string name in selectedNames) Visit(name);
            return result;
        }

        public static bool IsLibraryNameOrLegacyAlias(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            if (FindByName(name) != null) return true;
            if (name.StartsWith("Okely_", StringComparison.OrdinalIgnoreCase))
            {
                string canonical = "OKO_" + name.Substring("Okely_".Length);
                return FindByName(canonical) != null;
            }
            return false;
        }

        public static List<DefinedNameSpec> ResolveInstallOrder(IEnumerable<string> selectedNames)
        {
            var result = new List<DefinedNameSpec>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            void Visit(string name)
            {
                if (visited.Contains(name)) return;
                DefinedNameSpec spec = FindByName(name);
                if (spec == null) return;
                visited.Add(spec.Name);
                foreach (string dep in spec.Dependencies)
                {
                    Visit(dep);
                }
                result.Add(spec);
            }

            foreach (string name in selectedNames)
            {
                Visit(name);
            }
            return result;
        }

        public static List<string> FindSelectedDependents(string candidateName, IEnumerable<string> currentlySelected, IEnumerable<DefinedNameSpec> extraSpecs = null)
        {
            var selectedSet = new HashSet<string>(currentlySelected, StringComparer.OrdinalIgnoreCase);
            var dependents = new List<string>();
            foreach (string sel in selectedSet)
            {
                if (string.Equals(sel, candidateName, StringComparison.OrdinalIgnoreCase)) continue;
                var closure = extraSpecs == null
                    ? ResolveInstallOrder(new[] { sel })
                    : ResolveInstallOrder(new[] { sel }, extraSpecs);
                if (closure.Any(s => string.Equals(s.Name, candidateName, StringComparison.OrdinalIgnoreCase)))
                {
                    dependents.Add(sel);
                }
            }
            return dependents;
        }

        /// <summary>
        /// Converts clean Excel 365 formula syntax into OOXML _xlfn./_xlpm. representation.
        /// </summary>
        public static string ToExcelComRefersTo(string cleanFormula)
        {
            if (string.IsNullOrWhiteSpace(cleanFormula)) return cleanFormula;
            if (!cleanFormula.StartsWith("=", StringComparison.Ordinal)) return cleanFormula;

            var lambdaParams = ExtractLambdaParameterNames(cleanFormula);
            var sb = new StringBuilder(cleanFormula.Length + 64);
            bool inQuotes = false;
            int i = 0;
            while (i < cleanFormula.Length)
            {
                char ch = cleanFormula[i];
                if (ch == '"')
                {
                    inQuotes = !inQuotes;
                    sb.Append(ch);
                    i++;
                    continue;
                }
                if (!inQuotes && (char.IsLetter(ch) || ch == '_'))
                {
                    int start = i;
                    while (i < cleanFormula.Length && (char.IsLetterOrDigit(cleanFormula[i]) || cleanFormula[i] == '_' || cleanFormula[i] == '.'))
                    {
                        i++;
                    }
                    string ident = cleanFormula.Substring(start, i - start);
                    bool followedByParen = i < cleanFormula.Length && cleanFormula[i] == '(';

                    if (ident.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ||
                        ident.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase))
                    {
                        sb.Append(ident);
                    }
                    else if (followedByParen && XlfnFunctions.Contains(ident))
                    {
                        if (string.Equals(ident, "FILTER", StringComparison.OrdinalIgnoreCase))
                        {
                            sb.Append("_xlfn._xlws.FILTER");
                        }
                        else if (string.Equals(ident, "SORT", StringComparison.OrdinalIgnoreCase))
                        {
                            sb.Append("_xlfn._xlws.SORT");
                        }
                        else
                        {
                            sb.Append("_xlfn.").Append(ident);
                        }
                    }
                    else if (!followedByParen && lambdaParams.Contains(ident))
                    {
                        sb.Append("_xlpm.").Append(ident);
                    }
                    else
                    {
                        sb.Append(ident);
                    }
                    continue;
                }
                sb.Append(ch);
                i++;
            }
            return sb.ToString();
        }

        private static HashSet<string> ExtractLambdaParameterNames(string formula)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int searchFrom = 0;
            while (searchFrom < formula.Length)
            {
                int idx = formula.IndexOf("LAMBDA(", searchFrom, StringComparison.OrdinalIgnoreCase);
                if (idx < 0) break;
                int argsStart = idx + "LAMBDA(".Length;
                int depth = 1;
                bool inQuotes = false;
                var argRanges = new List<string>();
                var current = new StringBuilder();
                for (int i = argsStart; i < formula.Length && depth > 0; i++)
                {
                    char c = formula[i];
                    if (c == '"') { inQuotes = !inQuotes; current.Append(c); continue; }
                    if (!inQuotes)
                    {
                        if (c == '(') { depth++; current.Append(c); continue; }
                        if (c == ')')
                        {
                            depth--;
                            if (depth == 0)
                            {
                                argRanges.Add(current.ToString().Trim());
                                break;
                            }
                            current.Append(c);
                            continue;
                        }
                        if (c == ',' && depth == 1)
                        {
                            argRanges.Add(current.ToString().Trim());
                            current.Clear();
                            continue;
                        }
                    }
                    current.Append(c);
                }

                for (int a = 0; a < argRanges.Count - 1; a++)
                {
                    string p = argRanges[a].Trim('[', ']');
                    if (Regex.IsMatch(p, @"^[A-Za-z_][A-Za-z0-9_]*$"))
                    {
                        names.Add(p);
                    }
                }
                searchFrom = argsStart;
            }
            return names;
        }

        private static List<DefinedNameSpec> BuildCatalog()
        {
            return new List<DefinedNameSpec>
            {
                // -------------------------
                // Constants (5)
                // -------------------------
                new DefinedNameSpec { Name = "_HUNDREDS", Category = "Constants", Description = "Constant 100.", Formula = "=100" },
                new DefinedNameSpec { Name = "_THOUSANDS", Category = "Constants", Description = "Constant 1,000.", Formula = "=1000" },
                new DefinedNameSpec { Name = "_MILLIONS", Category = "Constants", Description = "Constant 1,000,000.", Formula = "=1000000" },
                new DefinedNameSpec { Name = "_BILLIONS", Category = "Constants", Description = "Constant 1,000,000,000.", Formula = "=1000000000" },
                new DefinedNameSpec { Name = "_BasisPoint", Category = "Constants", Description = "Basis-point multiplier 10,000 (0.01 = 100 bps).", Formula = "=10000" },

                // -------------------------
                // Arrays and text (6)
                // -------------------------
                new DefinedNameSpec
                {
                    Name = "OKO_Format_KeepBlank",
                    Category = "Arrays and text",
                    Description = "Preserve array shape, zeros, and errors; return empty text for true blanks.",
                    Parameters = new[] { "values" },
                    Formula = "=LAMBDA(values,MAP(values,LAMBDA(item,IF(ISERROR(item),item,IF(ISBLANK(item),\"\",item)))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Format_RemoveBlankRowsCols",
                    Category = "Arrays and text",
                    Description = "Remove entirely blank/empty rows and columns while preserving zeros and errors.",
                    Parameters = new[] { "data" },
                    Formula = "=LAMBDA(data,LET(non_empty,IFERROR(data<>\"\",TRUE),keep_rows,BYROW(non_empty,LAMBDA(row_vals,OR(row_vals))),keep_cols,BYCOL(non_empty,LAMBDA(col_vals,OR(col_vals))),IF(OR(keep_rows),FILTER(FILTER(data,keep_rows),keep_cols),\"\")))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_SearchContains",
                    Category = "Arrays and text",
                    Description = "Case-insensitive literal substring search in a 1D array (wildcards treated literally). Returns #N/A on miss or empty search text.",
                    Parameters = new[] { "find_text", "lookup_array", "return_array" },
                    Formula = "=LAMBDA(find_text,lookup_array,return_array,IF(ISERROR(find_text),find_text,IF(find_text=\"\",NA(),XLOOKUP(TRUE,ISNUMBER(FIND(LOWER(find_text),LOWER(lookup_array))),return_array))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_SuperXLOOKUP",
                    Category = "Arrays and text",
                    Description = "Orientation-aware lookup returning matching rows or columns with optional fallback, match mode, and search mode.",
                    Parameters = new[] { "lookup_value", "lookup_array", "return_array", "if_not_found", "match_mode", "search_mode" },
                    Formula = "=LAMBDA(lookup_value,lookup_array,return_array,[if_not_found],[match_mode],[search_mode],XLOOKUP(lookup_value,lookup_array,return_array,IF(ISOMITTED(if_not_found),NA(),if_not_found),IF(ISOMITTED(match_mode),0,match_mode),IF(ISOMITTED(search_mode),1,search_mode)))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Format_CleanText",
                    Category = "Arrays and text",
                    Description = "Remove non-printing characters and non-breaking spaces and trim/collapse spaces.",
                    Parameters = new[] { "text_value" },
                    Formula = "=LAMBDA(text_value,MAP(text_value,LAMBDA(item,IF(ISERROR(item),item,IF(ISBLANK(item),\"\",TRIM(CLEAN(SUBSTITUTE(item,CHAR(160),\" \"))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Format_Initials",
                    Category = "Arrays and text",
                    Description = "Derive uppercase initials from a space-delimited name or array of names.",
                    Parameters = new[] { "full_name" },
                    Formula = "=LAMBDA(full_name,MAP(full_name,LAMBDA(item,IF(ISERROR(item),item,LET(cleaned,TRIM(CLEAN(SUBSTITUTE(item,CHAR(160),\" \"))),IF(cleaned=\"\",\"\",UPPER(CONCAT(LEFT(TEXTSPLIT(cleaned,\" \"),1)))))))))"
                },

                // -------------------------
                // Numeric and financial helpers (14)
                // -------------------------
                new DefinedNameSpec
                {
                    Name = "OKO_Percent_Change",
                    Category = "Numeric and financial",
                    Description = "Compute (current_amount - prior_amount) / ABS(prior_amount). Equal inputs return 0; zero-base transitions return directional labels.",
                    Parameters = new[] { "current_amount", "prior_amount" },
                    Formula = "=LAMBDA(current_amount,prior_amount,IF(ISERROR(current_amount),current_amount,IF(ISERROR(prior_amount),prior_amount,IF(OR(ISTEXT(current_amount),ISTEXT(prior_amount)),\"TEXT\",IF(current_amount=prior_amount,0,IF(prior_amount=0,IF(current_amount>0,\"Positive from Zero\",\"Negative from Zero\"),IF(current_amount=0,IF(prior_amount>0,\"Zero from Positive\",\"Zero from Negative\"),(current_amount-prior_amount)/ABS(prior_amount))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Check",
                    Category = "Numeric and financial",
                    Description = "Compare two amounts using symmetric tolerance ROUND(ABS(second - first), -precision) = 0 (precision 0 = nearest 1, 3 = nearest 1,000, -2 = 2 dp). Returns TRUE if within tolerance, else second - first; text returns TEXT.",
                    Parameters = new[] { "first_amount", "second_amount", "precision" },
                    Formula = "=LAMBDA(first_amount,second_amount,[precision],LET(round_power,IF(ISOMITTED(precision),0,precision),IF(ISERROR(first_amount),first_amount,IF(ISERROR(second_amount),second_amount,IF(ISERROR(round_power),round_power,IF(OR(ISTEXT(first_amount),ISTEXT(second_amount),ISTEXT(round_power)),\"TEXT\",IF(ROUND(ABS(second_amount-first_amount),-round_power)=0,TRUE,second_amount-first_amount)))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Forecast_DepartsFromETS",
                    Category = "Numeric and financial",
                    Description = "Return TRUE when ROUND(ABS(actual_amount - comparison_amount), -precision) exceeds the rounded ETS confidence interval; #N/A on error; TEXT on text inputs.",
                    Parameters = new[] { "target_period", "actual_amount", "comparison_amount", "history_amounts", "history_periods", "precision" },
                    Formula = "=LAMBDA(target_period,actual_amount,comparison_amount,history_amounts,history_periods,[precision],LET(round_power,IF(ISOMITTED(precision),0,precision),IF(OR(ISERROR(target_period),ISERROR(actual_amount),ISERROR(comparison_amount),ISERROR(round_power)),NA(),IF(OR(ISTEXT(target_period),ISTEXT(actual_amount),ISTEXT(comparison_amount),ISTEXT(round_power)),\"TEXT\",IFERROR(ROUND(ABS(actual_amount-comparison_amount),-round_power)>ROUND(FORECAST.ETS.CONFINT(target_period,history_amounts,history_periods),-round_power),NA())))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Forecast_WithinETSCI",
                    Category = "Numeric and financial",
                    Description = "Return TRUE when ROUND(ABS(actual_amount - comparison_amount), -precision) is <= the rounded ETS confidence interval; #N/A on error; TEXT on text inputs.",
                    Parameters = new[] { "target_period", "actual_amount", "comparison_amount", "history_amounts", "history_periods", "precision" },
                    Formula = "=LAMBDA(target_period,actual_amount,comparison_amount,history_amounts,history_periods,[precision],LET(round_power,IF(ISOMITTED(precision),0,precision),IF(OR(ISERROR(target_period),ISERROR(actual_amount),ISERROR(comparison_amount),ISERROR(round_power)),NA(),IF(OR(ISTEXT(target_period),ISTEXT(actual_amount),ISTEXT(comparison_amount),ISTEXT(round_power)),\"TEXT\",IFERROR(ROUND(ABS(actual_amount-comparison_amount),-round_power)<=ROUND(FORECAST.ETS.CONFINT(target_period,history_amounts,history_periods),-round_power),NA())))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Finance_MarginOnSellingPrice",
                    Category = "Numeric and financial",
                    Description = "(ABS(selling_price) - ABS(cost)) / ABS(selling_price); returns #N/A on zero selling price and TEXT on text inputs.",
                    Parameters = new[] { "selling_price", "cost" },
                    Formula = "=LAMBDA(selling_price,cost,IF(ISERROR(selling_price),selling_price,IF(ISERROR(cost),cost,IF(OR(ISTEXT(selling_price),ISTEXT(cost)),\"TEXT\",IF(selling_price=0,NA(),(ABS(selling_price)-ABS(cost))/ABS(selling_price))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Finance_MarkupOnCost",
                    Category = "Numeric and financial",
                    Description = "(ABS(selling_price) - ABS(cost)) / ABS(cost); returns #N/A on zero cost and TEXT on text inputs.",
                    Parameters = new[] { "selling_price", "cost" },
                    Formula = "=LAMBDA(selling_price,cost,IF(ISERROR(selling_price),selling_price,IF(ISERROR(cost),cost,IF(OR(ISTEXT(selling_price),ISTEXT(cost)),\"TEXT\",IF(cost=0,NA(),(ABS(selling_price)-ABS(cost))/ABS(cost))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_SafeDivide",
                    Category = "Numeric and financial",
                    Description = "Divide numerator by denominator; return fallback (default empty string) on division error while preserving upstream input errors.",
                    Parameters = new[] { "numerator", "denominator", "fallback" },
                    Formula = "=LAMBDA(numerator,denominator,[fallback],IF(ISERROR(numerator),numerator,IF(ISERROR(denominator),denominator,IFERROR(numerator/denominator,IF(ISOMITTED(fallback),\"\",fallback)))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Percent_Increase_Decrease",
                    Category = "Numeric and financial",
                    Description = "Apply a percentage increase followed by a percentage decrease (omitted rates default to 0).",
                    Parameters = new[] { "amount", "increase_rate", "decrease_rate" },
                    Formula = "=LAMBDA(amount,[increase_rate],[decrease_rate],amount*(1+IF(ISOMITTED(increase_rate),0,increase_rate))*(1-IF(ISOMITTED(decrease_rate),0,decrease_rate)))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Percent_Increase_Decrease_Reverse",
                    Category = "Numeric and financial",
                    Description = "Recover original amount before percentage increase/decrease. Undefined factor returns #N/A.",
                    Parameters = new[] { "final_amount", "increase_rate", "decrease_rate" },
                    Formula = "=LAMBDA(final_amount,[increase_rate],[decrease_rate],LET(factor,(1+IF(ISOMITTED(increase_rate),0,increase_rate))*(1-IF(ISOMITTED(decrease_rate),0,decrease_rate)),IF(factor=0,NA(),final_amount/factor)))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Rolling_Average",
                    Category = "Numeric and financial",
                    Description = "Trailing rolling average of integer window_size (>= 1); earlier positions blank; preserves row orientation for horizontal inputs; returns #N/A for invalid windows.",
                    Parameters = new[] { "values", "window_size" },
                    Formula = "=LAMBDA(values,window_size,IF(IFERROR(OR(ISTEXT(window_size),window_size<1,window_size<>INT(window_size)),TRUE),NA(),LET(is_row,COLUMNS(values)>ROWS(values),series,TOCOL(values),results,MAP(SEQUENCE(ROWS(series)),LAMBDA(pos,IF(pos<window_size,\"\",AVERAGE(CHOOSEROWS(series,SEQUENCE(window_size,1,pos-window_size+1)))))),IF(is_row,TOROW(results),results))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Rolling_Sum",
                    Category = "Numeric and financial",
                    Description = "Trailing rolling sum of integer window_size (>= 1); earlier positions blank; preserves row orientation for horizontal inputs; returns #N/A for invalid windows.",
                    Parameters = new[] { "values", "window_size" },
                    Formula = "=LAMBDA(values,window_size,IF(IFERROR(OR(ISTEXT(window_size),window_size<1,window_size<>INT(window_size)),TRUE),NA(),LET(is_row,COLUMNS(values)>ROWS(values),series,TOCOL(values),results,MAP(SEQUENCE(ROWS(series)),LAMBDA(pos,IF(pos<window_size,\"\",SUM(CHOOSEROWS(series,SEQUENCE(window_size,1,pos-window_size+1)))))),IF(is_row,TOROW(results),results))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_ETR",
                    Category = "Numeric and financial",
                    Description = "Effective tax rate: tax_expense / profit_before_tax for positive PBT; #N/A for 0 PBT; loss_label for negative PBT; flags text inputs.",
                    Parameters = new[] { "tax_expense", "profit_before_tax", "loss_label" },
                    Formula = "=LAMBDA(tax_expense,profit_before_tax,[loss_label],IF(ISERROR(tax_expense),tax_expense,IF(ISERROR(profit_before_tax),profit_before_tax,IF(OR(ISTEXT(tax_expense),ISTEXT(profit_before_tax)),\"TEXT\",IF(profit_before_tax=0,NA(),IF(profit_before_tax<0,IF(ISOMITTED(loss_label),\"Loss / negative PBT\",loss_label),tax_expense/profit_before_tax))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Tax_Amount",
                    Category = "Numeric and financial",
                    Description = "Extract included tax element from gross_amount using supplied tax_rate (gross_amount * tax_rate / (1 + tax_rate)).",
                    Parameters = new[] { "gross_amount", "tax_rate" },
                    Formula = "=LAMBDA(gross_amount,tax_rate,IF(ISERROR(gross_amount),gross_amount,IF(ISERROR(tax_rate),tax_rate,IF(OR(ISTEXT(gross_amount),ISTEXT(tax_rate)),\"TEXT\",IF(1+tax_rate=0,NA(),gross_amount*tax_rate/(1+tax_rate))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Tax_Effect",
                    Category = "Numeric and financial",
                    Description = "Multiply amount by supplied tax_rate and round to optional decimals (default 0); flags text inputs.",
                    Parameters = new[] { "amount", "tax_rate", "decimals" },
                    Formula = "=LAMBDA(amount,tax_rate,[decimals],LET(places,IF(ISOMITTED(decimals),0,decimals),IF(ISERROR(amount),amount,IF(ISERROR(tax_rate),tax_rate,IF(ISERROR(places),places,IF(OR(ISTEXT(amount),ISTEXT(tax_rate),ISTEXT(places)),\"TEXT\",ROUND(amount*tax_rate,places)))))))"
                },

                // -------------------------
                // Materiality and movement (4)
                // -------------------------
                new DefinedNameSpec
                {
                    Name = "OKO_TestThreshold",
                    Category = "Materiality and movement",
                    Description = "Evaluate materiality thresholds across CY/PY/EITHER/DIFF/ALL bases and AMOUNT/PERCENT/ANY/BOTH modes (defaults DIFF/ANY; unknown falls back to DIFF/ANY).",
                    Parameters = new[] { "current_amount", "prior_amount", "amount_threshold", "percent_threshold", "amount_basis", "threshold_mode" },
                    Formula = "=LAMBDA(current_amount,prior_amount,[amount_threshold],[percent_threshold],[amount_basis],[threshold_mode],LET(amt_raw,IF(ISOMITTED(amount_threshold),0,IF(ISBLANK(amount_threshold),0,amount_threshold)),pct_raw,IF(ISOMITTED(percent_threshold),0,IF(ISBLANK(percent_threshold),0,percent_threshold)),IF(ISERROR(current_amount),current_amount,IF(ISERROR(prior_amount),prior_amount,IF(ISERROR(amt_raw),amt_raw,IF(ISERROR(pct_raw),pct_raw,IF(OR(ISTEXT(current_amount),ISTEXT(prior_amount),ISTEXT(amt_raw),ISTEXT(pct_raw)),\"TEXT\",LET(curr,N(current_amount),prior,N(prior_amount),diff,ABS(curr-prior),amt_limit,ABS(N(amt_raw)),pct_limit,ABS(N(pct_raw)),has_amt,amt_limit>0,has_pct,pct_limit>0,basis_key,UPPER(TRIM(IF(ISOMITTED(amount_basis),\"DIFF\",IF(amount_basis=\"\",\"DIFF\",amount_basis)))),mode_key,UPPER(TRIM(IF(ISOMITTED(threshold_mode),\"ANY\",IF(threshold_mode=\"\",\"ANY\",threshold_mode)))),basis_val,SWITCH(basis_key,\"CY\",ABS(curr),\"PY\",ABS(prior),\"EITHER\",MAX(ABS(curr),ABS(prior)),\"ALL\",MAX(ABS(curr),ABS(prior),diff),diff),amt_hit,AND(has_amt,basis_val>=amt_limit),pct_hit,IF(NOT(has_pct),FALSE,IF(prior=0,IF(curr=0,FALSE,NA()),(diff/ABS(prior))>=pct_limit)),SWITCH(mode_key,\"AMOUNT\",IF(has_amt,amt_hit,\"NO THRESHOLD\"),\"PERCENT\",IF(has_pct,pct_hit,\"NO THRESHOLD\"),\"BOTH\",IF(AND(has_amt,has_pct),IF(amt_hit,pct_hit,FALSE),\"NO THRESHOLD\"),IF(OR(has_amt,has_pct),IF(amt_hit,TRUE,pct_hit),\"NO THRESHOLD\"))))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_SignificantMovement",
                    Category = "Materiality and movement",
                    Description = "Return Significant, Not significant, Review: from zero, No materiality, or TEXT. Propagates upstream errors; equal CY and PY returns Not significant.",
                    Parameters = new[] { "current_amount", "prior_amount", "amount_threshold", "percent_threshold", "amount_basis", "threshold_mode" },
                    Dependencies = new[] { "OKO_TestThreshold" },
                    Formula = "=LAMBDA(current_amount,prior_amount,[amount_threshold],[percent_threshold],[amount_basis],[threshold_mode],IF(ISERROR(current_amount),current_amount,IF(ISERROR(prior_amount),prior_amount,LET(result,OKO_TestThreshold(current_amount,prior_amount,amount_threshold,percent_threshold,amount_basis,threshold_mode),IF(AND(ISNA(result),prior_amount=0,current_amount<>0),\"Review: from zero\",IF(ISERROR(result),result,IF(result=\"NO THRESHOLD\",\"No materiality\",IF(ISTEXT(result),result,IF(AND(result,current_amount<>prior_amount),\"Significant\",\"Not significant\")))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Narrative_Movement",
                    Category = "Materiality and movement",
                    Description = "Readable CY/PY movement narrative with label, materiality prefix, unchanged/from-zero phrasing, absolute change, and % change.",
                    Parameters = new[] { "item_label", "current_amount", "prior_amount", "amount_threshold", "percent_threshold", "amount_basis", "threshold_mode" },
                    Dependencies = new[] { "OKO_TestThreshold", "OKO_Percent_Change" },
                    Formula = "=LAMBDA(item_label,current_amount,prior_amount,[amount_threshold],[percent_threshold],[amount_basis],[threshold_mode],IF(ISERROR(current_amount),current_amount,IF(ISERROR(prior_amount),prior_amount,LET(result,OKO_TestThreshold(current_amount,prior_amount,amount_threshold,percent_threshold,amount_basis,threshold_mode),from_zero_na,AND(ISNA(result),prior_amount=0,current_amount<>0),IF(IFERROR(result=\"TEXT\",FALSE),\"TEXT\",IF(AND(ISERROR(result),NOT(from_zero_na)),result,LET(label,IF(TRIM(item_label&\"\")=\"\",\"Amount\",TRIM(item_label&\"\")),curr,N(current_amount),prior,N(prior_amount),change,curr-prior,pct_change,OKO_Percent_Change(curr,prior),prefix,IF(from_zero_na,\"Review: from zero. \",IF(result=\"NO THRESHOLD\",\"\",IF(result,\"Material: \",\"Immaterial: \"))),IF(curr=prior,prefix&label&\" was unchanged at \"&TEXT(curr,\"#,##0.0\"),IF(prior=0,prefix&label&IF(curr>0,\" increased from zero to \",\" decreased from zero to \")&TEXT(curr,\"#,##0.0\"),prefix&label&IF(change>0,\" increased by \",\" decreased by \")&TEXT(ABS(change),\"#,##0.0\")&IF(ISNUMBER(pct_change),\" (\"&TEXT(ABS(pct_change),\"0.0%\")&\")\",\"\"))))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "OKO_Narrative_Analysis",
                    Category = "Materiality and movement",
                    Description = "Defaults to ALL/ANY; returns OKO_Percent_Change when material, else Immaterial, Review: from zero, No materiality, or TEXT.",
                    Parameters = new[] { "current_amount", "prior_amount", "amount_threshold", "percent_threshold", "amount_basis", "threshold_mode" },
                    Dependencies = new[] { "OKO_TestThreshold", "OKO_Percent_Change" },
                    Formula = "=LAMBDA(current_amount,prior_amount,[amount_threshold],[percent_threshold],[amount_basis],[threshold_mode],IF(ISERROR(current_amount),current_amount,IF(ISERROR(prior_amount),prior_amount,LET(basis,IF(ISOMITTED(amount_basis),\"ALL\",amount_basis),result,OKO_TestThreshold(current_amount,prior_amount,amount_threshold,percent_threshold,basis,threshold_mode),IF(AND(ISNA(result),prior_amount=0,current_amount<>0),\"Review: from zero\",IF(ISERROR(result),result,IF(result=\"NO THRESHOLD\",\"No materiality\",IF(result=\"TEXT\",\"TEXT\",IF(result,OKO_Percent_Change(current_amount,prior_amount),\"Immaterial\")))))))))"
                }
            };
        }
    }
}
