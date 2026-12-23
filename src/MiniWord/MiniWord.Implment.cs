namespace MiniSoftware
{
    using DocumentFormat.OpenXml;
    using DocumentFormat.OpenXml.Packaging;
    using DocumentFormat.OpenXml.Wordprocessing;
    using Extensions;
    using Utility;
    using System;
    using System.Collections;
    using System.Collections.Generic;
    using System.IO;
    using System.Linq;
    using System.Text;
    using System.Text.RegularExpressions;
    using A = DocumentFormat.OpenXml.Drawing;
    using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
    using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
    using System.Xml;
    using System.Xml.Linq;
    using DocumentFormat.OpenXml.Drawing.Charts;
    using System.Threading.Tasks;
    using System.Threading;

    public static partial class MiniWord
    {
        private static void SaveAsByTemplateImpl(Stream stream, byte[] template, Dictionary<string, object> data)
        {
            SaveAsByTemplateImplAsync(stream,template,data).GetAwaiter().GetResult();
        }

        private static async Task SaveAsByTemplateImplAsync(Stream stream, byte[] template, Dictionary<string, object> data, CancellationToken token = default(CancellationToken))
        {
            var value = data; //TODO: support dynamic and poco value
            byte[] bytes = null;
            using (var ms = new MemoryStream())
            {
                await ms.WriteAsync(template, 0, template.Length, token).ConfigureAwait(false);
                ms.Position = 0;
                using (var docx = WordprocessingDocument.Open(ms, true))
                {
                    var mainPart = docx.MainDocumentPart;
                    var hc = mainPart.HeaderParts.Count();
                    var fc = mainPart.FooterParts.Count();
                    for (int i = 0; i < hc; i++)
                    {
                        var headerPart = mainPart.HeaderParts.ElementAt(i);
                        headerPart.Header.Generate(docx, headerPart, value);
                    }
                    for (int i = 0; i < fc; i++)
                    {
                        var footerPart = mainPart.FooterParts.ElementAt(i);
                        footerPart.Footer.Generate(docx, footerPart, value);
                    }
                    mainPart.Document.Body.Generate(docx, mainPart, value);
                    FinishPictureAnchors(mainPart);
                    docx.Save();
                }

                bytes = ms.ToArray();
            }

            await stream.WriteAsync(bytes, 0, bytes.Length, token).ConfigureAwait(false);
        }


        /// <param name="owner">Phần chứa <paramref name="xmlElement"/> (thân, một đầu trang, một chân trang). Ảnh phải có quan
        /// hệ từ chính phần này. Truyền xuống tường minh vì hàng bảng lặp được điền khi còn tách khỏi tài liệu.</param>
        private static void Generate(this OpenXmlElement xmlElement, WordprocessingDocument docx, OpenXmlPart owner,
            Dictionary<string, object> tags)
        {
            // avoid {{tag}} like <t>{</t><t>{</t> 
            //AvoidSplitTagText(xmlElement);
            // avoid {{tag}} like <t>aa{</t><t>{</t>  test in...
            AvoidSplitTagText(xmlElement);

            // @foreach循环体
            ReplaceForeachStatements(xmlElement, docx, owner, tags);

            //Tables
            // 忽略table中没有占位符“{{}}”的表格
            var tables = xmlElement.Descendants<Table>().Where(t => t.InnerText.Contains("{{")).ToArray();
            {
                foreach (var table in tables)
                {
                    GenerateTable(table, docx, owner, tags);
                }
            }

            ReplaceIfStatements(xmlElement, tags);

            ReplaceText(xmlElement, docx, owner, tags);
        }

        /// <summary>
        /// 渲染Table
        /// </summary>
        /// <param name="table"></param>
        /// <param name="docx"></param>
        /// <param name="tags"></param>
        /// <exception cref="NotSupportedException"></exception>
        private static void GenerateTable(Table table, WordprocessingDocument docx, OpenXmlPart owner,
            Dictionary<string, object> tags)
        {
            var trs = table.Descendants<TableRow>().ToArray(); // remember toarray or system will loop OOM;

            foreach (var tr in trs)
            {
                // Remove {{TableStart:key}} and {{TableEnd:key}} markers before matching
                // These markers confuse the regex when adjacent to {{key.field}} placeholders
                var innerText = Regex.Replace(tr.InnerText, @"\{\{TableStart:\w+\}\}", "")
                    .Replace("{{foreach", "").Replace("endforeach}}", "")
                    .Replace("{{if(", "").Replace(")if", "").Replace("endif}}", "");
                innerText = Regex.Replace(innerText, @"\{\{TableEnd:\w+\}\}", "");

                // 匹配list数据，格式"Items.PropName"
                //
                // [^{}] chứ KHÔNG phải . — nếu dùng `.*?` thì match được phép đi xuyên qua
                // `}}` rồi `{{`, nên hai placeholder thường nằm hai bên một dấu chấm của văn
                // bản (vd ô có tiêu đề đánh số "2. Van động mạch chủ") bị ghép thành một
                // "list key" giả: `{{a}} 2. text {{b}}` → "a}} 2. text {{b". Hậu quả:
                //   - đủ 3 khoá giả trong một hàng → ném NotSupportedException "more than 2 list";
                //   - hoặc `{{x}}{{Items.Name}}` → khoá thành "x}}{{Items.Name", GetObjVal trả
                //     null → hàng render trống mà không báo lỗi.
                // Giới hạn trong một cặp {{...}} khiến match chỉ còn là placeholder thật.
                var matchs = (Regex.Matches(innerText, @"(?<=\{\{)[^{}]*?\.[^{}]*?(?=\}\})")
                    .Cast<Match>().GroupBy(x => x.Value).Select(varGroup => varGroup.First().Value)).ToArray();
                if (matchs.Length > 0)
                {
                    //var listKeys = matchs.Select(s => s.Split('.')[0]).Distinct().ToArray();
                    //// TODO:
                    //// not support > 2 list in same tr
                    //if (listKeys.Length > 2)
                    //    throw new NotSupportedException("MiniWord doesn't support more than 2 list in same row");
                    //var listKey = listKeys[0];

                    var listLevelKeys = matchs.Select(s => s.Substring(0, s.LastIndexOf('.'))).Distinct().ToArray();

                    // Prefix của thẻ chấm chỉ là KHÔNG GIAN TÊN, không đương nhiên là danh sách.
                    // Chỉ prefix trỏ vào danh sách bản ghi thật mới được nhân bản hàng.
                    //
                    // Trước đây chỗ này chỉ hỏi `tagObj is IEnumerable`, mà Dictionary cũng là
                    // IEnumerable<KeyValuePair> — nên {{patient.name}} đặt trong ô bảng làm hàng
                    // bị NHÂN BẢN THEO SỐ FIELD của object patient (14 field ⇒ 14 hàng), im lặng.
                    // Hậu quả: mọi thẻ chấm đều bị cấm trong ô bảng, và người dựng mẫu buộc phải
                    // viết TransformScript chỉ để copy giá trị ra biến phẳng.
                    //
                    // Giới hạn "2 list mỗi hàng" cũng đếm nhầm vì thế: một hàng tiêu đề có
                    // {{patient.name}} + {{exam.x}} + {{order.y}} là ném NotSupportedException
                    // dù chẳng có danh sách nào. Giờ chỉ đếm danh sách thật.
                    var repeatKeys = listLevelKeys.Where(k => IsRepeatableList(GetObjVal(tags, k))).ToArray();
                    if (repeatKeys.Length > 2)
                        throw new NotSupportedException("MiniWord doesn't support more than 2 list in same row");

                    // Không có danh sách nào ⇒ để nguyên hàng. ReplaceIfStatements + ReplaceText
                    // chạy sau GenerateTable trên toàn bộ tài liệu (xem SaveAsByTemplateImpl) sẽ
                    // điền thẻ chấm y hệt một đoạn văn ngoài bảng.
                    if (repeatKeys.Length == 0) continue;

                    var listLevelKey = repeatKeys[0];
                    var tagObj = GetObjVal(tags, listLevelKey);

                    if (tagObj == null) continue;

                    if (tagObj is IEnumerable)
                    {
                        var list = tagObj as IEnumerable;

                        foreach (var item in list)
                        {
                            var dic = new Dictionary<string, object>(); //TODO: optimize


                            var newTr = tr.CloneNode(true);
                            if (item is IDictionary)
                            {
                                var es = (Dictionary<string, object>)item;
                                foreach (var e in es)
                                {
                                    var dicKey = $"{listLevelKey}.{e.Key}";
                                    dic[dicKey] = e.Value;
                                }
                            }
                            // 支持Obj.A.B.C...
                            else
                            {
                                var props = item.GetType().GetProperties();
                                foreach (var p in props)
                                {
                                    var dicKey = $"{listLevelKey}.{p.Name}";
                                    dic[dicKey] = p.GetValue(item);
                                }
                            }

                            ReplaceIfStatements(newTr, tags: dic);

                            // Remove {{TableStart:key}} and {{TableEnd:key}} tags from the cloned row
                            // These tags are markers, not data placeholders
                            RemoveTableTags(newTr, listLevelKey);

                            ReplaceText(newTr, docx, owner, tags: dic);
                            //Fix #47 The table should be inserted at the template tag position instead of the last row
                            if (table.Contains(tr))
                            {
                                table.InsertBefore(newTr, tr);
                            }
                            else
                            {
                                // If it is a nested table, temporarily append it to the end according to the original plan.
                                table.Append(newTr);
                            }
                        }

                        tr.Remove();
                    }
                    else
                    {
                        var dic = new Dictionary<string, object>(); //TODO: optimize

                        var props = tagObj.GetType().GetProperties();
                        foreach (var p in props)
                        {
                            var dicKey = $"{listLevelKey}.{p.Name}";
                            dic[dicKey] = p.GetValue(tagObj);
                        }

                        ReplaceIfStatements(tr, tags: tagObj.ToDictionary());

                        // Remove {{TableStart:key}} and {{TableEnd:key}} tags
                        RemoveTableTags(tr, listLevelKey);

                        ReplaceText(tr, docx, owner, tags: dic);
                    }
                }
                else
                {
                    // Chỉ dùng .Success để hỏi "hàng này có placeholder nào không" — nhưng vẫn
                    // chặn trong một cặp {{...}} như trên, để không Success nhờ đoạn văn bản
                    // nằm giữa hai placeholder.
                    var matchTxtProp = new Regex(@"(?<=\{\{)[^{}]*?(?=\}\})").Match(innerText);
                    if (!matchTxtProp.Success) continue;

                    ReplaceText(tr, docx, owner, tags);
                }
            }
        }


        /// <summary>
        /// Danh sách bản ghi THẬT (List/array) — khác Dictionary (object lồng, chỉ là không gian
        /// tên của thẻ chấm) và string (IEnumerable&lt;char&gt;, lặp theo ký tự thì vô nghĩa).
        /// </summary>
        // netstandard2.0 của MiniWord build bằng C# 7.3 — không có `is not`.
        private static bool IsRepeatableList(object val)
            => val is IEnumerable && !(val is IDictionary) && !(val is string);

        /// <summary>
        /// 获取Obj对象指定的值
        /// </summary>
        /// <param name="objSource">数据源</param>
        /// <param name="propNames">属性名，如“A.B”</param>
        /// <returns></returns>
        /// <exception cref="Exception"></exception>
        private static object GetObjVal(object objSource, string propNames)
        {
            return GetObjVal(objSource, propNames.Split('.'));
        }

        /// <summary>
        /// 获取Obj对象指定的值
        /// </summary>
        /// <param name="objSource">数据源</param>
        /// <param name="propNames">属性名，如“A.B”即[0]A,[1]B</param>
        /// <returns></returns>
        /// <exception cref="Exception"></exception>
        private static object GetObjVal(object objSource, string[] propNames)
        {
            if (objSource == null) return null;

            var nextPropNames = propNames.Skip(1).ToArray();

            // Hỗ trợ array index: segment "content[0]" trên IList/array (vd {{report.content[0].description}}).
            // Phải xử lý TRƯỚC nhánh IDictionary vì "content[0]" không phải key trong dict.
            var idxOpen = propNames[0].IndexOf('[');
            if (idxOpen > 0 && propNames[0].EndsWith("]"))
            {
                var baseName = propNames[0].Substring(0, idxOpen);
                var indexStr = propNames[0].Substring(idxOpen + 1, propNames[0].Length - idxOpen - 2);
                var listSource = ResolveBase(objSource, baseName);
                var listVal = GetListItem(listSource, indexStr);
                if (propNames.Length > 1)
                    return GetObjVal(listVal, nextPropNames);
                return listVal;
            }

            if (objSource is IDictionary)
            {
                var dict = objSource as IDictionary;
                if (dict.Contains(propNames[0]))
                {
                    var val = dict[propNames[0]];
                    if (propNames.Length > 1)
                        return GetObjVal(dict[propNames[0]], nextPropNames);
                    else
                        return val;
                }

                return null;
            }

            // todo objSource = list
            var prop1 = objSource.GetType().GetProperty(propNames[0]);
            if (prop1 == null)
                return null;

            var prop1Val = prop1.GetValue(objSource);
            // 如果propNames只有一级，则直接返回对应的值
            if (propNames.Length == 1)
                return prop1Val;
            return GetObjVal(prop1Val, nextPropNames);
        }

        /// <summary>
        /// Lấy value cho segment trước index — có thể là property trên object hoặc key trong dict.
        /// </summary>
        private static object ResolveBase(object objSource, string baseName)
        {
            if (objSource is IDictionary dictBase && dictBase.Contains(baseName))
                return dictBase[baseName];

            var prop = objSource.GetType().GetProperty(baseName);
            return prop == null ? null : prop.GetValue(objSource);
        }

        /// <summary>
        /// Lấy phần tử theo index từ IList/array. Null-safe: không phải list, index ngoài phạm vi → null.
        /// </summary>
        private static object GetListItem(object listSource, string indexStr)
        {
            if (listSource == null) return null;
            int index;
            if (!int.TryParse(indexStr, out index)) return null;

            var list = listSource as IList;
            if (list != null)
            {
                if (index >= 0 && index < list.Count)
                    return list[index];
                return null;
            }

            var arr = listSource as Array;
            if (arr != null)
            {
                if (index >= 0 && index < arr.Length)
                    return arr.GetValue(index);
                return null;
            }

            return null;
        }

        private static void AvoidSplitTagText(OpenXmlElement xmlElement)
        {
            var texts = xmlElement.Descendants<Text>().ToList();
            var pool = new List<Text>();
            var sb = new StringBuilder();
            var needAppend = false;
            foreach (var text in texts)
            {
                var clear = false;

                // Bắt đầu gom khi run CÓ THỂ mở đầu một thẻ:
                //   - chứa "{{"        → thẻ bắt đầu ngay trong run này, KỂ CẢ khi có chữ đứng
                //                        trước nó (vd Word cắt thành 'Họ và tên: {{ho_v' + 'a'
                //                        + '_ten}' + '}'), hoặc
                //   - kết thúc bằng "{" → Word cắt đúng giữa hai dấu ngoặc ('…{' + '{tag}}').
                //
                // Điều kiện cũ là run phải MỞ ĐẦU bằng '{', nên thẻ bị cắt mà phía trước có
                // chữ thì không bao giờ được ghép lại → ReplaceText không thấy thẻ nào nguyên
                // vẹn và {{...}} nằm nguyên trong bản in.
                //
                // KHÔNG dùng Contains("{") trơn: một dấu '{' lẻ giữa câu sẽ kéo hàng loạt run
                // không liên quan vào cùng một pool, rồi bị gộp về định dạng của run đầu.
                if (!needAppend && (text.InnerText.Contains("{{") || text.InnerText.EndsWith("{")))
                {
                    needAppend = true;
                }

                if (needAppend)
                {
                    sb.Append(text.InnerText);
                    pool.Add(text);

                    // KHÔNG TrimStart: chữ và khoảng trắng đứng trước thẻ là nội dung thật của
                    // run. Bản cũ trim nên ' {{dia_chi}}' mất dấu cách, in ra dính liền
                    // "Đại chỉ:123 Nguyễn Huệ".
                    var s = sb.ToString();

                    const string foreachTag = "{{foreach";
                    const string endForeachTag = "endforeach}}";
                    const string ifTag = "{{if";
                    const string endifTag = "endif}}";
                    const string tagStart = "{{";
                    const string tagEnd = "}}";

                    var foreachTagContains = s.Split(new[] { foreachTag }, StringSplitOptions.None).Length - 1 ==
                                             s.Split(new[] { endForeachTag }, StringSplitOptions.None).Length - 1;
                    var ifTagContains = s.Split(new[] { ifTag }, StringSplitOptions.None).Length - 1 ==
                                        s.Split(new[] { endifTag }, StringSplitOptions.None).Length - 1;
                    // Thẻ đủ khi có "{{" và một "}}" nằm SAU nó — không còn đòi s phải bắt đầu
                    // bằng "{{" nữa vì s giờ được phép mang phần chữ đứng trước.
                    var tagStartIdx = s.IndexOf(tagStart, StringComparison.Ordinal);
                    var tagContains = tagStartIdx >= 0 &&
                                      s.IndexOf(tagEnd, tagStartIdx + tagStart.Length, StringComparison.Ordinal) >= 0;

                    if (foreachTagContains && ifTagContains && tagContains)
                    {
                        if (sb.Length <= 1000) // avoid too big tag
                        {
                            var first = pool.First();
                            var newText = first.Clone() as Text;
                            newText.Text = s;
                            // Giữ khoảng trắng đầu/cuối — thiếu xml:space="preserve" thì Word
                            // tự nuốt, đúng chỗ dấu cách trước {{...}} hay bị mất.
                            newText.Space = SpaceProcessingModeValues.Preserve;
                            first.Parent.InsertBefore(newText, first);
                            foreach (var t in pool)
                            {
                                t.Text = "";
                            }
                        }

                        clear = true;
                    }
                    else if (sb.Length > 1000)
                    {
                        // Gom mãi không thành thẻ (dấu '{' lẻ, thẻ hỏng…) — buông pool ra để
                        // không nuốt nốt phần còn lại của tài liệu và bỏ sót các thẻ phía sau.
                        clear = true;
                    }
                }

                if (clear)
                {
                    sb.Clear();
                    pool.Clear();
                    needAppend = false;
                }
            }
        }

        private static void AvoidSplitTagText(OpenXmlElement xmlElement, IEnumerable<string> txt)
        {
            foreach (var paragraph in xmlElement.Descendants<Paragraph>())
            {
                foreach (var continuousString in paragraph.GetContinuousString())
                {
                    foreach (var text in txt.Where(o => continuousString.Item1.Contains(o)))
                    {
                        continuousString.Item3.TrimStringToInContinuousString(text);
                    }
                }
            }
        }

        private static List<string> GetReplaceKeys(Dictionary<string, object> tags)
        {
            var keys = new List<string>();
            foreach (var item in tags)
            {
                if (item.Value.IsStrongTypeEnumerable())
                {
                    foreach (var item2 in (IEnumerable)item.Value)
                    {
                        if (item2 is Dictionary<string, object> dic)
                        {
                            foreach (var item3 in dic.Keys)
                            {
                                keys.Add("{{" + item.Key + "." + item3 + "}}");
                            }
                        }

                        break;
                    }
                }
                else
                {
                    keys.Add("{{" + item.Key + "}}");
                }
            }

            return keys;
        }

        private static bool EvaluateStatement(string tagValue, string comparisonOperator, string value)
        {
            var checkStatement = false;

            var tagValueEvaluation = EvaluateValue(tagValue);

            switch (tagValueEvaluation)
            {
                case double dtg when double.TryParse(value, out var doubleNumber):
                    switch (comparisonOperator)
                    {
                        case "==":
                            checkStatement = dtg.Equals(doubleNumber);
                            break;
                        case "!=":
                            checkStatement = !dtg.Equals(doubleNumber);
                            break;
                        case ">":
                            checkStatement = dtg > doubleNumber;
                            break;
                        case "<":
                            checkStatement = dtg < doubleNumber;
                            break;
                        case ">=":
                            checkStatement = dtg >= doubleNumber;
                            break;
                        case "<=":
                            checkStatement = dtg <= doubleNumber;
                            break;
                    }

                    break;
                case int itg when int.TryParse(value, out var intNumber):
                    switch (comparisonOperator)
                    {
                        case "==":
                            checkStatement = itg.Equals(intNumber);
                            break;
                        case "!=":
                            checkStatement = !itg.Equals(intNumber);
                            break;
                        case ">":
                            checkStatement = itg > intNumber;
                            break;
                        case "<":
                            checkStatement = itg < intNumber;
                            break;
                        case ">=":
                            checkStatement = itg >= intNumber;
                            break;
                        case "<=":
                            checkStatement = itg <= intNumber;
                            break;
                    }

                    break;
                case DateTime dttg when DateTime.TryParse(value, out var date):
                    switch (comparisonOperator)
                    {
                        case "==":
                            checkStatement = dttg.Equals(date);
                            break;
                        case "!=":
                            checkStatement = !dttg.Equals(date);
                            break;
                        case ">":
                            checkStatement = dttg > date;
                            break;
                        case "<":
                            checkStatement = dttg < date;
                            break;
                        case ">=":
                            checkStatement = dttg >= date;
                            break;
                        case "<=":
                            checkStatement = dttg <= date;
                            break;
                    }

                    break;
                case string stg:
                    switch (comparisonOperator)
                    {
                        case "==":
                            checkStatement = stg == value;
                            break;
                        case "!=":
                            checkStatement = stg != value;
                            break;
                    }

                    break;
                case bool btg when bool.TryParse(value, out var boolean):
                    switch (comparisonOperator)
                    {
                        case "==":
                            checkStatement = btg != boolean;
                            break;
                        case "!=":
                            checkStatement = btg == boolean;
                            break;
                    }

                    break;
            }

            return checkStatement;
        }

        private static object EvaluateValue(string value)
        {
            if (double.TryParse(value, out var doubleNumber))
                return doubleNumber;
            else if (int.TryParse(value, out var intNumber))
                return intNumber;
            else if (DateTime.TryParse(value, out var date))
                return date;

            return value;
        }

        /// <summary>
        /// 替换单个paragraph属性值
        /// </summary>
        /// <param name="p"></param>
        /// <param name="docx"></param>
        /// <param name="tags"></param>
        private static void ReplaceText(Paragraph p, WordprocessingDocument docx, OpenXmlPart owner,
            Dictionary<string, object> tags)
        {
            // Hàng đợi chứ không phải mảng chụp sẵn: tách thẻ ra run riêng (IsolatePlaceholder) sinh run
            // mới chứa phần chữ sau thẻ — run đó phải được thay thẻ tiếp như mọi run khác.
            var pending = new Queue<Run>(p.Descendants<Run>());

            while (pending.Count > 0)
            {
                var run = pending.Dequeue();
                var texts = run.Descendants<Text>().ToArray();
                if (texts.Length == 0)
                    continue;
                foreach (Text t in texts)
                {
                    // Run sau thẻ (nếu có tách) — các Text còn lại của run đã chuyển sang đó.
                    Run tail = null;
                    foreach (var tag in tags)
                    {
                        // 完全匹配
                        var isFullMatch = t.Text.Contains($"{{{{{tag.Key}}}}}");
                        // 层级匹配，如{{A.B.C.D}} hoặc {{A.B[0].C}} — có thể nhiều placeholder cùng prefix trong 1 đoạn
                        var partRegex = new Regex(@"\{\{(" + tag.Key + @"((\.[A-Za-z0-9_]+)|(\[\d+\]))+)\}\}");
                        var partMatches = partRegex.Matches(t.Text)
                            .Cast<Match>()
                            .Where(m => m.Groups.Count > 1)
                            .ToList();
                        var partMatch = partMatches.FirstOrDefault();

                        if (!isFullMatch && tag.Value is List<MiniWordForeach> forTags)
                        {
                            if (forTags.Any(forTag => forTag.Value.Keys.Any(dictKey =>
                                {
                                    var innerTag = "{{" + tag.Key + "." + dictKey + "}}";
                                    return t.Text.Contains(innerTag);
                                })))
                            {
                                isFullMatch = true;
                            }
                        }

                        if (isFullMatch || (partMatch != null && partMatch.Success))
                        {
                            var key = isFullMatch ? tag.Key : partMatch.Groups[1].Value;
                            var value = isFullMatch ? tag.Value : GetObjVal(tags, key);

                            // Các nhánh dưới đây (link, rich text, chữ màu, ảnh) chèn nội dung vào run rồi
                            // xoá cả <w:t> chứa thẻ. Chữ tĩnh gõ chung <w:t> với thẻ — "KẾT LUẬN: {{ket_luan}}" —
                            // sẽ mất theo, và những gì đứng sau <w:t> trong run bị đẩy ra sau nội dung chèn.
                            // Tách trước để run chỉ còn đúng thẻ.
                            if (IsHyperLink(value)
                                || value is MiniWordRichText || value is MiniWordRichText[]
                                || value is MiniWordColorText || value is MiniWordColorText[]
                                || value is IEnumerable<MiniWordPicture> || value is MiniWordPicture)
                            {
                                tail = IsolatePlaceholder(run, t, "{{" + key + "}}", out var prefixRun) ?? tail;
                                if (prefixRun != null)
                                    pending.Enqueue(prefixRun);
                            }

                            if (value is string[] || value is IList<string> || value is List<string>)
                            {
                                var vs = value as IEnumerable;
                                var currentT = t;
                                var isFirst = true;
                                foreach (var v in vs)
                                {
                                    var newT = t.CloneNode(true) as Text;
                                    // todo
                                    newT.Text = t.Text.Replace($"{{{{{key}}}}}", v?.ToString());
                                    if (isFirst)
                                        isFirst = false;
                                    else
                                        run.Append(new Break());
                                    newT.Text = EvaluateIfStatement(newT.Text);
                                    run.Append(newT);
                                    currentT = newT;
                                }

                                t.Remove();
                            }
                            // todo 未验证嵌套对象的渲染
                            else if (value is List<MiniWordForeach> vs)
                            {
                                var currentT = t;
                                var generatedText = new Text();
                                currentT.Text = currentT.Text.Replace(@"{{foreach", "").Replace(@"endforeach}}", "");

                                var newTexts = new Dictionary<int, string>();
                                for (var i = 0; i < vs.Count; i++)
                                {
                                    var newT = t.CloneNode(true) as Text;

                                    foreach (var vv in vs[i].Value)
                                    {
                                        // todo tag,Key
                                        newT.Text = newT.Text.Replace("{{" + tag.Key + "." + vv.Key + "}}",
                                            vv.Value.ToString());
                                    }

                                    newT.Text = EvaluateIfStatement(newT.Text);

                                    if (!string.IsNullOrEmpty(newT.Text))
                                        newTexts.Add(i, newT.Text);
                                }

                                for (var i = 0; i < newTexts.Count; i++)
                                {
                                    var dict = newTexts.ElementAt(i);
                                    generatedText.Text += dict.Value;

                                    if (i != newTexts.Count - 1)
                                    {
                                        generatedText.Text += vs[dict.Key].Separator;
                                    }
                                }

                                run.Append(generatedText);
                                t.Remove();
                            }
                            else if (IsHyperLink(value))
                            {
                                AddHyperLink(docx, run, value);
                                t.Remove();
                            }
                            else if (value is MiniWordRichText || value is MiniWordRichText[])
                            {
                                var rich = value is MiniWordRichText
                                    ? new[] { (MiniWordRichText)value }
                                    : (MiniWordRichText[])value;
                                AddRichText(run, rich);
                                t.Remove();
                            }
                            else if (value is MiniWordColorText || value is MiniWordColorText[])
                            {
                                if (value is MiniWordColorText)
                                {
                                    AddColorText(run, new[] { (MiniWordColorText)value });
                                }
                                else
                                {
                                    AddColorText(run, (MiniWordColorText[])value);
                                }

                                t.Remove();
                            }
                            else if (value is IEnumerable<MiniWordPicture> pictures)
                            {
                                // 新增一个标签插入图片集合
                                foreach (var pic in pictures)
                                {
                                    byte[] l_Data = null;
                                    if (pic.Path != null) l_Data = File.ReadAllBytes(pic.Path);
                                    if (pic.Bytes != null) l_Data = pic.Bytes;

                                    var imagePart = AddImagePart(owner, pic.GetImagePartType);
                                    using (var stream = new MemoryStream(l_Data))
                                    {
                                        imagePart.FeedData(stream);
                                        if (pic.WrappingType == MiniWordPictureWrappingType.Anchor)
                                        {
                                            AddPictureAnchor(run, owner.GetIdOfPart(imagePart), pic);
                                        }
                                        else
                                        {
                                            AddPicture(run, owner.GetIdOfPart(imagePart), pic);
                                        }
                                        // 每个图片不换行
                                        run.Append(new Text(" "));
                                    }
                                }
                                t.Remove();
                            }
                            else if (value is MiniWordPicture)
                            {
                                var pic = (MiniWordPicture)value;
                                byte[] l_Data = null;
                                if (pic.Path != null)
                                {
                                    l_Data = File.ReadAllBytes(pic.Path);
                                }

                                if (pic.Bytes != null)
                                {
                                    l_Data = pic.Bytes;
                                }

                                var imagePart = AddImagePart(owner, pic.GetImagePartType);
                                using (var stream = new MemoryStream(l_Data))
                                {
                                    imagePart.FeedData(stream);
                                    if (pic.WrappingType == MiniWordPictureWrappingType.Anchor)
                                    {
                                        AddPictureAnchor(run, owner.GetIdOfPart(imagePart), pic);
                                    }
                                    else
                                    {
                                        AddPicture(run, owner.GetIdOfPart(imagePart), pic);
                                    }
                                    
                                }

                                t.Remove();
                            }
                            else
                            {
                                // Thay TẤT CẢ placeholder cùng prefix (vd {{patient.name}} + {{patient.gender}}
                                // trong cùng 1 Text node) — trước đây chỉ thay match đầu tiên.
                                if (partMatches.Count > 0)
                                {
                                    foreach (var pm in partMatches)
                                    {
                                        var nestedKey = pm.Groups[1].Value;
                                        var nestedValue = GetObjVal(tags, nestedKey);
                                        var nestedText = nestedValue is DateTime nestedDt
                                            ? nestedDt.ToString("yyyy-MM-dd HH:mm:ss")
                                            : nestedValue?.ToString();
                                        t.Text = t.Text.Replace($"{{{{{nestedKey}}}}}", nestedText);
                                    }
                                }
                                else
                                {
                                    var newText = value is DateTime
                                        ? ((DateTime)value).ToString("yyyy-MM-dd HH:mm:ss")
                                        : value?.ToString();
                                    t.Text = t.Text.Replace($"{{{{{key}}}}}", newText);
                                }
                            }
                        }
                    }

                    t.Text = EvaluateIfStatement(t.Text);

                    // add breakline
                    {
                        var newText = t.Text;
                        var splits = Regex.Split(newText, "(<[a-zA-Z/].*?>|\n|\r\n)")
                            .Where(o => o != "\n" && o != "\r\n");
                        var currentT = t;
                        var isFirst = true;
                        if (splits.Count() > 1)
                        {
                            foreach (var v in splits)
                            {
                                var newT = t.CloneNode(true) as Text;
                                newT.Text = v?.ToString();
                                if (isFirst)
                                    isFirst = false;
                                else
                                    run.Append(new Break());
                                run.Append(newT);
                                currentT = newT;
                            }

                            t.Remove();
                        }
                    }

                    if (tail != null)
                    {
                        pending.Enqueue(tail);
                        break;
                    }
                }
            }
        }

        /// <summary>
        /// Tách <paramref name="run"/> quanh thẻ <paramref name="placeholder"/> trong <paramref name="t"/> để run chỉ còn
        /// rPr + đúng thẻ: phần đứng trước (phần tử con trước <paramref name="t"/> và chữ trước thẻ) sang run mới chèn
        /// trước, phần đứng sau sang run mới chèn sau. Cả hai mang bản sao rPr gốc nên hiển thị như cũ.
        /// Trả về run phía sau (null nếu không có) để thay thẻ tiếp; <paramref name="prefixRun"/> là run chứa chữ
        /// đứng trước thẻ trong cùng <paramref name="t"/> — có thể còn thẻ chưa thay (thứ tự duyệt tag), nên cũng
        /// phải thay tiếp. Phần tử đứng trước <paramref name="t"/> đã thay xong, tách riêng để không thay lần hai.
        /// </summary>
        private static Run IsolatePlaceholder(Run run, Text t, string placeholder, out Run prefixRun)
        {
            prefixRun = null;
            if (t.Parent != run)
                return null;
            var index = t.Text.IndexOf(placeholder, StringComparison.Ordinal);
            if (index < 0)
                return null;

            var prefixText = t.Text.Substring(0, index);
            var suffixText = t.Text.Substring(index + placeholder.Length);
            var before = t.ElementsBefore().Where(e => !(e is RunProperties)).ToList();
            var after = t.ElementsAfter().ToList();

            if (before.Count > 0)
            {
                var head = CloneRunShell(run);
                foreach (var element in before)
                {
                    element.Remove();
                    head.Append(element);
                }
                run.InsertBeforeSelf(head);
            }

            if (prefixText.Length > 0)
            {
                prefixRun = CloneRunShell(run);
                prefixRun.Append(new Text(prefixText) { Space = SpaceProcessingModeValues.Preserve });
                run.InsertBeforeSelf(prefixRun);
            }

            Run tail = null;
            if (suffixText.Length > 0 || after.Count > 0)
            {
                tail = CloneRunShell(run);
                if (suffixText.Length > 0)
                    tail.Append(new Text(suffixText) { Space = SpaceProcessingModeValues.Preserve });
                foreach (var element in after)
                {
                    element.Remove();
                    tail.Append(element);
                }
                run.InsertAfterSelf(tail);
            }

            t.Text = placeholder;
            return tail;
        }

        private static Run CloneRunShell(Run run)
        {
            var shell = (Run)run.CloneNode(false);
            var runProperties = run.GetFirstChild<RunProperties>();
            if (runProperties != null)
                shell.Append(runProperties.CloneNode(true));
            return shell;
        }

        private static void ReplaceText(OpenXmlElement xmlElement, WordprocessingDocument docx, OpenXmlPart owner,
            Dictionary<string, object> tags)
        {
            var paragraphs = xmlElement.Descendants<Paragraph>().ToArray();
            foreach (var p in paragraphs)
            {
                ReplaceText(p, docx, owner, tags);
            }
        }

        /// <summary>
        /// @foreach元素复制及填充
        /// </summary>
        /// <param name="xmlElement"></param>
        private static void ReplaceForeachStatements(OpenXmlElement xmlElement, WordprocessingDocument docx,
            OpenXmlPart owner, Dictionary<string, object> data)
        {
            // 1. 先获取Foreach的元素
            var beginKey = "@foreach";
            var endKey = "@endforeach";

            var betweenEles = GetBetweenElements(xmlElement, beginKey, endKey, false);
            while (betweenEles?.Any() == true)
            {
                var beginParagraph =
                    xmlElement.Descendants<Paragraph>().FirstOrDefault(p => p.InnerText.Contains(beginKey));
                var endParagraph =
                    xmlElement.Descendants<Paragraph>().FirstOrDefault(p => p.InnerText.Contains(endKey));
                // 获取需循环的数据key
                var match = new Regex(@".*{{(\w+(\.\w+)*)}}.*").Match(beginParagraph.InnerText);
                if (!match.Success) throw new Exception($"@Foreach循环未找到对应数据");
                var foreachDataKey = match.Groups[1].Value;

                // beginParagraph và endParagraph có thể là CÙNG một Paragraph khi người soạn đặt
                // @foreach và @endforeach trên cùng một đoạn (dùng Shift+Enter / dán HTML có <br>
                // thay vì xuống đoạn mới). Khi đó Remove() lần thứ hai chạy trên element đã bị
                // gỡ khỏi cây và ném "The parent of this element is null" — thông báo vô nghĩa
                // với người dùng. Báo lỗi rõ ràng để họ biết phải sửa gì trong file Word.
                if (ReferenceEquals(beginParagraph, endParagraph))
                {
                    throw new InvalidOperationException(
                        "@foreach and @endforeach must be on separate paragraphs. " +
                        "In Word press Enter (new paragraph) instead of Shift+Enter (line break) between them.");
                }

                // 删除关键字文本行
                if (beginParagraph?.Parent != null) beginParagraph.Remove();
                if (endParagraph?.Parent != null) endParagraph.Remove();
                // 循环体最后一个元素，用于新元素插入定位
                var lastEleInLoop = betweenEles.LastOrDefault();
                // Track the element before the foreach block, as a fallback insertion point
                // in case all loop elements are removed by @if processing
                var insertBeforeEle = betweenEles.FirstOrDefault()?.PreviousSibling();
                var copyLoopEles = betweenEles.Select(e => e.CloneNode(true)).ToList();
                // 需要循环的数据
                var foreachList = GetObjVal(data, foreachDataKey);

                if (foreachList is IList list && list.Count > 0)
                {
                    var loopEles = new List<OpenXmlElement>();
                    for (var i = 0; i < list.Count; i++)
                    {
                        var item = list[i];
                        var foreachDataDict = item.ToDictionary();
                        // 2. 渲染替换属性值{{}}，插入循环元素，再替换……
                        // 2.1 替换属性值
                        if (i == 0)
                            loopEles = new List<OpenXmlElement>(betweenEles);
                        foreach (var ele in loopEles)
                        {
                            if (ele is Table table)
                                GenerateTable(table, docx, owner, foreachDataDict);
                            else if (ele is Paragraph p)
                            {
                                ReplaceText(p, docx, owner, foreachDataDict);
                            }
                        }

                        // @if代码块替换
                        ReplaceIfStatements(xmlElement, loopEles, foreachDataDict);

                        // After @if processing, some elements may have been removed from the DOM.
                        // Update lastEleInLoop to ensure it's still a valid insertion point.
                        var remaining = loopEles.Where(e => e.Parent != null).ToList();
                        if (remaining.Count > 0)
                        {
                            lastEleInLoop = remaining.Last();
                        }
                        else if (lastEleInLoop?.Parent == null)
                        {
                            // All loop elements were removed by @if, and lastEleInLoop is detached.
                            // Re-anchor: insert after the element before the foreach block.
                            lastEleInLoop = insertBeforeEle;
                        }

                        // 2.2 新增一个循环体元素
                        if (list.Count - 1 > i)
                        {
                            loopEles.Clear();
                            foreach (var ele in copyLoopEles)
                            {
                                var newEle = ele.CloneNode(true);
                                if (lastEleInLoop != null && lastEleInLoop.Parent != null)
                                {
                                    xmlElement.InsertAfter(newEle, lastEleInLoop);
                                }
                                else
                                {
                                    // Fallback: prepend to body (should rarely happen)
                                    xmlElement.InsertBefore(newEle, xmlElement.FirstChild);
                                }
                                lastEleInLoop = newEle;
                                loopEles.Add(newEle);
                            }
                        }
                    }
                }
                else
                {
                    // 如果没有数据，删除循环元素
                    foreach (var ele in betweenEles)
                    {
                        ele.Remove();
                    }
                }

                betweenEles = GetBetweenElements(xmlElement, beginKey, endKey, false);
            }
        }

        /// <summary>
        /// 获取关键词之间的元素
        /// </summary>
        /// <param name="sourceElement"></param>
        /// <param name="beginKey"></param>
        /// <param name="endKey"></param>
        /// <param name="isCopyEle">是否克隆元素对象。true：返回克隆元素；false：返回原始元素</param>
        /// <returns></returns>
        private static List<OpenXmlElement> GetBetweenElements(OpenXmlElement sourceElement, string beginKey,
            string endKey, bool isCopyEle = true)
        {
            var beginParagraph =
                sourceElement.Descendants<Paragraph>().FirstOrDefault(p => p.InnerText.Contains(beginKey));
            var beginIndex = sourceElement.Elements().ToList().IndexOf(beginParagraph);
            if (beginIndex < 0) return null;

            var result = new List<OpenXmlElement>();
            foreach (var element in sourceElement.Elements().Skip(beginIndex + 1))
            {
                result.Add(isCopyEle ? element.CloneNode(true) : element);
                if (element is Paragraph p && p.InnerText.Contains(endKey))
                {
                    // 移除endKey的paragraph
                    result.RemoveAt(result.Count - 1);
                    return result;
                }
            }

            return result;
        }

        /// <summary>
        /// @if处理逻辑
        /// </summary>
        /// <param name="rootXmlElement">根元素</param>
        /// <param name="elementList">包含@if-@end的元素集合</param>
        /// <param name="tags"></param>
        private static void ReplaceIfStatements(OpenXmlElement rootXmlElement, List<OpenXmlElement> elementList,
            Dictionary<string, object> tags)
        {
            var paragraphs = elementList.Where(e => e is Paragraph).ToList();
            while (paragraphs.Any(s => s.InnerText.Contains("@if")))
            {
                var ifP = paragraphs.First(s => s.InnerText.Contains("@if"));
                var endIfP = paragraphs.First(s => s.InnerText.Contains("@endif"));

                var statement = ifP.InnerText.Split(' ');

                //var tagValue = tags[statement[1]] ?? "NULL";
                var tagValue1 = GetObjVal(tags, statement[1]) ?? "NULL";
                var tagValue2 = statement.Length == 4 ? (GetObjVal(tags, statement[3]) ?? statement[3]) : null;

                var checkStatement = statement.Length == 4
                    ? EvaluateStatement(tagValue1.ToString(), statement[2], tagValue2.ToString())
                    : bool.Parse(tagValue1.ToString());

                if (!checkStatement)
                {
                    var paragraphIfIndex = elementList.FindIndex(a => a == ifP);
                    var paragraphEndIfIndex = elementList.FindIndex(a => a == endIfP);

                    for (int i = paragraphIfIndex + 1; i <= paragraphEndIfIndex - 1; i++)
                    {
                        elementList[i].Remove();
                    }
                }

                // 从paragraphs中移除，防止死循环
                paragraphs.Remove(ifP);
                paragraphs.Remove(endIfP);
                // 从doc元素移除
                if (ifP.Parent != null)
                    ifP.Remove();
                if (endIfP.Parent != null)
                    endIfP.Remove();
            }
        }

        /// <summary>
        /// @if处理逻辑
        /// </summary>
        /// <param name="xmlElement">@if-endif的父元素</param>
        /// <param name="tags"></param>
        private static void ReplaceIfStatements(OpenXmlElement xmlElement, Dictionary<string, object> tags)
        {
            var descendants = xmlElement.Descendants().ToList();

            ReplaceIfStatements(xmlElement, descendants, tags);
        }

        private static string EvaluateIfStatement(string text)
        {
            const string ifStartTag = "{{if(";
            const string ifEndTag = ")if";
            const string endIfTag = "endif}}";

            while (text.Contains(ifStartTag))
            {
                var ifIndex = text.IndexOf(ifStartTag, StringComparison.Ordinal);
                var ifEndIndex = text.IndexOf(")if", ifIndex, StringComparison.Ordinal);

                var statement = text.Substring(ifIndex + ifStartTag.Length, ifEndIndex - (ifIndex + ifStartTag.Length))
                    .Split(',');

                var checkStatement = EvaluateStatement(statement[0], statement[1], statement[2]);

                if (checkStatement)
                {
                    text = text.Remove(ifIndex, ifEndIndex - ifIndex + ifEndTag.Length);
                    var endIfFinalIndex = text.IndexOf(endIfTag, StringComparison.Ordinal);
                    text = text.Remove(endIfFinalIndex, endIfTag.Length);
                }
                else
                {
                    var endIfFinalIndex = text.IndexOf(endIfTag, StringComparison.Ordinal);
                    text = text.Remove(ifIndex, endIfFinalIndex - ifIndex + endIfTag.Length);
                }
            }

            return text;
        }

        private static bool IsHyperLink(object value)
        {
            return value is MiniWordHyperLink ||
                   value is IEnumerable<MiniWordHyperLink>;
        }

        private static void AddHyperLink(WordprocessingDocument docx, Run run, object value)
        {
            List<MiniWordHyperLink> links = new List<MiniWordHyperLink>();

            if (value is MiniWordHyperLink)
            {
                links.Add((MiniWordHyperLink)value);
            }
            else
            {
                links.AddRange((IEnumerable<MiniWordHyperLink>)value);
            }

            foreach (var linkInfo in links)
            {
                var mainPart = docx.MainDocumentPart;
                var hyperlink = GetHyperLink(mainPart, linkInfo);
                run.Append(hyperlink);
                run.Append(new Break());
            }
        }

        private static Hyperlink GetHyperLink(MainDocumentPart mainPart, MiniWordHyperLink linkInfo)
        {
            var hr = mainPart.AddHyperlinkRelationship(new Uri(linkInfo.Url), true);
            Hyperlink xmlHyperLink = new Hyperlink(new RunProperties(
                    new RunStyle { Val = "Hyperlink", },
                    new Underline { Val = linkInfo.UnderLineValue },
                    new Color { ThemeColor = ThemeColorValues.Hyperlink }),
                new Text(linkInfo.Text)
            )
            {
                DocLocation = linkInfo.Url,
                Id = hr.Id,
                TargetFrame = linkInfo.GetTargetFrame()
            };
            return xmlHyperLink;
        }

        private static void AddColorText(Run run, MiniWordColorText[] miniWordColorTextArray)
        {
            RunProperties runPro = null;
            foreach (var miniWordColorText in miniWordColorTextArray)
            {
                runPro = new RunProperties();
                Text text = new Text(miniWordColorText.Text);
                Color color = new Color() { Val = miniWordColorText.FontColor?.Replace("#", "") };
                Shading shading = new Shading() { Fill = miniWordColorText.HighlightColor?.Replace("#", "") };
                runPro.Append(shading);
                runPro.Append(color);
                run.Append(runPro);
                run.Append(text);
            }
        }

        /// <summary>
        /// Thêm chuỗi rich-text (từ BBCode convert) vào paragraph chứa <paramref name="run"/>:
        /// MỖI SEGMENT MỘT <see cref="Run"/> RIÊNG, chèn ngay sau run placeholder.
        ///
        /// Trước đây tất cả segment bị nhồi vào cùng một Run (nhiều rPr + nhiều Text trong 1 run).
        /// OOXML chỉ cho phép tối đa một w:rPr mỗi w:r và nó áp cho TOÀN BỘ text của run, nên:
        ///  - segment không định dạng thừa hưởng rPr của segment trước → định dạng lan sang chữ và
        ///    dòng phía sau (bug TC 14/15/16/18);
        ///  - rPr của segment thứ 2 trở đi nằm SAU Text của segment trước, sai vị trí schema
        ///    (rPr phải là con đầu tiên của run) → định dạng bị bỏ qua hoàn toàn (bug TC 19).
        ///
        /// rPr gốc của run placeholder được clone làm nền cho từng segment để giữ font/cỡ chữ
        /// đã cấu hình trong file DOCX mẫu (bug TC 21 — mất font Times New Roman).
        /// </summary>
        private static void AddRichText(Run run, MiniWordRichText[] segments)
        {
            var baseProps = run.GetFirstChild<RunProperties>();
            var parent = run.Parent;

            // Tách đoạn chỉ khi placeholder nằm thẳng trong một paragraph (không trong hyperlink/field…).
            var placeholderParagraph = parent as Paragraph;
            var splitParagraphs = placeholderParagraph != null && segments.Any(s => s.NewParagraphBefore);
            if (!splitParagraphs)
                ApplyRichTextAlignment(run, segments);

            // Định dạng đoạn GỐC của mẫu, chụp trước khi sửa — đoạn tách ra chép từ bản này.
            var templatePPr = placeholderParagraph?.ParagraphProperties?.CloneNode(true) as ParagraphProperties;
            // Nội dung đứng SAU placeholder trong cùng đoạn (vd chữ tĩnh) phải theo xuống đoạn cuối cùng.
            var trailing = splitParagraphs ? run.ElementsAfter().ToList() : null;
            var currentHasContent = splitParagraphs && run.ElementsBefore().Any(HasVisibleContent);
            var current = placeholderParagraph;
            var created = new List<Paragraph>();

            OpenXmlElement anchor = run;
            foreach (var seg in segments)
            {
                if (splitParagraphs && seg.NewParagraphBefore)
                {
                    // Đoạn hiện tại chưa có chữ (placeholder đứng đầu đoạn) ⇒ dùng luôn, không để lại đoạn trống.
                    if (currentHasContent)
                    {
                        var paragraph = new Paragraph();
                        if (templatePPr != null)
                            paragraph.Append(templatePPr.CloneNode(true));
                        current.InsertAfterSelf(paragraph);
                        current = paragraph;
                        created.Add(paragraph);
                    }
                    ApplyParagraphFormat(current, seg, templatePPr);
                }

                var segRun = new Run();

                // rPr LUÔN là con đầu tiên của run, nền là rPr của placeholder (font/cỡ chữ mẫu).
                var runPro = baseProps != null
                    ? (RunProperties)baseProps.CloneNode(true)
                    : new RunProperties();
                ApplyRichTextFormat(runPro, seg);
                segRun.Append(runPro);

                if (seg.NewLineBefore)
                    segRun.Append(new Break());

                AppendTextWithTabs(segRun, seg.Text ?? string.Empty);

                if (parent == null)
                {
                    // Không có parent (trường hợp lạ) → giữ hành vi cũ để không mất nội dung.
                    run.Append(segRun);
                }
                else if (current != placeholderParagraph)
                {
                    current.Append(segRun);
                }
                else
                {
                    parent.InsertAfter(segRun, anchor);
                    anchor = segRun;
                }
                currentHasContent = true;
            }

            if (created.Count > 0)
            {
                foreach (var element in trailing)
                {
                    element.Remove();
                    created[created.Count - 1].Append(element);
                }
                CollapseSplitSpacing(placeholderParagraph, created);
            }
        }

        private static bool HasVisibleContent(OpenXmlElement element) =>
            !(element is ParagraphProperties)
            && (element.Descendants<Text>().Any(t => t.Text.Length > 0)
                || element.Descendants<Drawing>().Any()
                || element.Descendants<TabChar>().Any());

        /// <summary>"\t" trong text phải thành &lt;w:tab/&gt; — ký tự tab nằm trong &lt;w:t&gt; không được coi là tab.</summary>
        private static void AppendTextWithTabs(Run segRun, string text)
        {
            var parts = text.Split('\t');
            for (var i = 0; i < parts.Length; i++)
            {
                if (i > 0)
                    segRun.Append(new TabChar());
                if (parts[i].Length > 0 || parts.Length == 1)
                    segRun.Append(new Text(parts[i]) { Space = SpaceProcessingModeValues.Preserve });
            }
        }

        /// <summary>
        /// Định dạng riêng của một đoạn tách ra: căn lề, và thụt treo + tab stop cho mục danh sách. Lề thụt cộng
        /// thêm vào lề sẵn có của đoạn mẫu (mẫu thụt cả khối thì danh sách thụt theo).
        /// </summary>
        private static void ApplyParagraphFormat(Paragraph paragraph, MiniWordRichText seg, ParagraphProperties templatePPr)
        {
            var pPr = paragraph.ParagraphProperties;
            if (pPr == null)
            {
                pPr = new ParagraphProperties();
                paragraph.InsertAt(pPr, 0);
            }

            var just = ToJustification(seg.Align);
            if (just != null)
            {
                foreach (var existing in pPr.Elements<Justification>().ToArray())
                    existing.Remove();
                pPr.AddChild(new Justification { Val = just.Value });
            }

            if (seg.IndentLeftTwips is int left)
            {
                var templateLeft = ParseTwips(templatePPr?.Indentation?.Left?.Value ?? templatePPr?.Indentation?.Start?.Value);
                var textLeft = templateLeft + left;
                var hanging = seg.IndentHangingTwips ?? 0;

                foreach (var existing in pPr.Elements<Indentation>().ToArray())
                    existing.Remove();
                pPr.AddChild(new Indentation { Left = textLeft.ToString(), Hanging = hanging.ToString() });

                foreach (var existing in pPr.Elements<Tabs>().ToArray())
                    existing.Remove();
                pPr.AddChild(new Tabs(new TabStop { Val = TabStopValues.Left, Position = textLeft }));
            }
        }

        /// <summary>
        /// Các đoạn tách ra vẫn đọc như MỘT khối liền: bỏ khoảng cách trước/sau GIỮA chúng (kể cả khoảng cách mặc
        /// định của style), chỉ giữ "trước" của đoạn đầu và "sau" của đoạn cuối như đoạn mẫu ban đầu.
        /// </summary>
        private static void CollapseSplitSpacing(Paragraph first, List<Paragraph> created)
        {
            var originalAfter = first.ParagraphProperties?.SpacingBetweenLines?.After?.Value;
            SetSpacing(first, before: null, after: "0");
            for (var i = 0; i < created.Count; i++)
            {
                var isLast = i == created.Count - 1;
                SetSpacing(created[i], before: "0", after: isLast ? originalAfter : "0");
            }
        }

        private static void SetSpacing(Paragraph paragraph, string before, string after)
        {
            var pPr = paragraph.ParagraphProperties;
            if (pPr == null)
            {
                pPr = new ParagraphProperties();
                paragraph.InsertAt(pPr, 0);
            }
            var spacing = pPr.SpacingBetweenLines;
            if (spacing == null)
            {
                spacing = new SpacingBetweenLines();
                pPr.AddChild(spacing);
            }
            if (before != null) spacing.Before = before;
            // after == null ⇒ đoạn mẫu không khai — bỏ để style quyết định như ban đầu.
            if (after != null) spacing.After = after;
            else spacing.After = null;
        }

        private static int ParseTwips(string value) =>
            int.TryParse(value, out var twips) ? twips : 0;

        private static JustificationValues? ToJustification(string align)
        {
            switch (align?.ToLowerInvariant())
            {
                case "center": return JustificationValues.Center;
                case "right": return JustificationValues.Right;
                case "justify": return JustificationValues.Both;
                case "left": return JustificationValues.Left;
                default: return null;
            }
        }

        /// <summary>
        /// Áp bold/italic/underline/strike/color của segment lên rPr đã clone từ placeholder.
        /// Xóa phần tử cùng loại có sẵn trước khi thêm — tránh trùng thẻ khi mẫu DOCX đã in đậm sẵn.
        /// </summary>
        private static void ApplyRichTextFormat(RunProperties runPro, MiniWordRichText seg)
        {
            RemoveRunProperty<Bold>(runPro);
            RemoveRunProperty<Italic>(runPro);
            RemoveRunProperty<Underline>(runPro);
            RemoveRunProperty<Strike>(runPro);

            if (seg.Bold)
                runPro.Append(new Bold());
            if (seg.Italic)
                runPro.Append(new Italic());
            if (seg.Underline)
                runPro.Append(new Underline() { Val = UnderlineValues.Single });
            if (seg.Strike)
                runPro.Append(new Strike());
            if (!string.IsNullOrEmpty(seg.Color))
            {
                RemoveRunProperty<Color>(runPro);
                runPro.Append(new Color() { Val = seg.Color.Replace("#", "") });
            }
            if (!string.IsNullOrEmpty(seg.FontFamily))
            {
                RemoveRunProperty<RunFonts>(runPro);
                var fonts = new RunFonts
                {
                    Ascii = seg.FontFamily,
                    HighAnsi = seg.FontFamily,
                    ComplexScript = seg.FontFamily,
                    EastAsia = seg.FontFamily,
                };
                // rFonts đứng ngay sau rStyle (hoặc đầu rPr) theo schema — Word báo file hỏng nếu sai thứ tự.
                var style = runPro.GetFirstChild<RunStyle>();
                if (style != null)
                    style.InsertAfterSelf(fonts);
                else
                    runPro.PrependChild(fonts);
            }
        }

        private static void RemoveRunProperty<T>(RunProperties runPro) where T : OpenXmlElement
        {
            foreach (var existing in runPro.Elements<T>().ToArray())
                existing.Remove();
        }

        /// <summary>
        /// Đặt căn lề cho paragraph chứa placeholder. Alignment là thuộc tính paragraph nên không
        /// thể biểu diễn ở mức run — segment đầu tiên có Align quyết định cả đoạn.
        /// </summary>
        private static void ApplyRichTextAlignment(Run run, MiniWordRichText[] segments)
        {
            string align = null;
            foreach (var seg in segments)
            {
                if (!string.IsNullOrEmpty(seg.Align))
                {
                    align = seg.Align;
                    break;
                }
            }
            if (align == null)
                return;

            var paragraph = run.Ancestors<Paragraph>().FirstOrDefault();
            if (paragraph == null)
                return;

            JustificationValues just;
            switch (align.ToLowerInvariant())
            {
                case "center": just = JustificationValues.Center; break;
                case "right": just = JustificationValues.Right; break;
                case "justify": just = JustificationValues.Both; break;
                case "left": just = JustificationValues.Left; break;
                default: return;
            }

            var pPr = paragraph.GetFirstChild<ParagraphProperties>();
            if (pPr == null)
            {
                pPr = new ParagraphProperties();
                paragraph.InsertAt(pPr, 0);
            }
            foreach (var existing in pPr.Elements<Justification>().ToArray())
                existing.Remove();
            pPr.Append(new Justification() { Val = just });
        }

        private static void AddPicture(OpenXmlElement appendElement, string relationshipId, MiniWordPicture pic)
        {
            // Define the reference of the image.
            var element =
                new Drawing(
                    new DW.Inline(
                        new DW.Extent() { Cx = pic.Cx, Cy = pic.Cy },
                        new DW.EffectExtent()
                        {
                            LeftEdge = 0L,
                            TopEdge = 0L,
                            RightEdge = 0L,
                            BottomEdge = 0L
                        },
                        new DW.DocProperties()
                        {
                            Id = (UInt32Value)1U,
                            Name = $"Picture {Guid.NewGuid().ToString()}"
                        },
                        new DW.NonVisualGraphicFrameDrawingProperties(
                            new A.GraphicFrameLocks() { NoChangeAspect = true }),
                        new A.Graphic(
                            new A.GraphicData(
                                    new PIC.Picture(
                                        new PIC.NonVisualPictureProperties(
                                            new PIC.NonVisualDrawingProperties()
                                            {
                                                Id = (UInt32Value)0U,
                                                Name = $"Image {Guid.NewGuid().ToString()}.{pic.Extension}"
                                            },
                                            new PIC.NonVisualPictureDrawingProperties()),
                                        new PIC.BlipFill(
                                            new A.Blip(
                                                new A.BlipExtensionList(
                                                    new A.BlipExtension()
                                                    {
                                                        Uri =
                                                            $"{{{Guid.NewGuid().ToString("n")}}}"
                                                    })
                                            )
                                            {
                                                Embed = relationshipId,
                                                CompressionState =
                                                    A.BlipCompressionValues.Print
                                            },
                                            new A.Stretch(
                                                new A.FillRectangle())),
                                        new PIC.ShapeProperties(
                                            new A.Transform2D(
                                                new A.Offset() { X = 0L, Y = 0L },
                                                new A.Extents() { Cx = pic.Cx, Cy = pic.Cy }),
                                            new A.PresetGeometry(
                                                    new A.AdjustValueList()
                                                )
                                                { Preset = A.ShapeTypeValues.Rectangle }))
                                )
                                { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" })
                    )
                    {
                        DistanceFromTop = (UInt32Value)0U,
                        DistanceFromBottom = (UInt32Value)0U,
                        DistanceFromLeft = (UInt32Value)0U,
                        DistanceFromRight = (UInt32Value)0U,
                        EditId = "50D07946"
                    });
            appendElement.Append((element));
        }

        private static void AddPictureAnchor(OpenXmlElement appendElement, string relationshipId, MiniWordPicture pic)
        {
            Drawing drawing13 = new Drawing();

            DW.Anchor anchor3 = new DW.Anchor()
            {
                DistanceFromTop = (UInt32Value)0U, DistanceFromBottom = (UInt32Value)0U,
                DistanceFromLeft = (UInt32Value)114300U, DistanceFromRight = (UInt32Value)114300U,
                SimplePos = false, RelativeHeight = (UInt32Value)0U, BehindDoc = pic.BehindDoc, Locked = false,
                LayoutInCell = true, AllowOverlap = pic.AllowOverlap, EditId = "1EACBECC", AnchorId = "5AF073F3"
            };
            DW.SimplePosition simplePosition3 = new DW.SimplePosition() { X = 0L, Y = 0L };

            DW.HorizontalPosition horizontalPosition3 = new DW.HorizontalPosition()
                { RelativeFrom = DW.HorizontalRelativePositionValues.Column };
            DW.PositionOffset positionOffset5 = new DW.PositionOffset();
            positionOffset5.Text = $"{pic.HorizontalPositionOffset * 9525}";

            horizontalPosition3.Append(positionOffset5);

            DW.VerticalPosition verticalPosition3 = new DW.VerticalPosition()
                { RelativeFrom = DW.VerticalRelativePositionValues.Paragraph };
            DW.PositionOffset positionOffset6 = new DW.PositionOffset();
            positionOffset6.Text = $"{pic.VerticalPositionOffset * 9525}";

            verticalPosition3.Append(positionOffset6);
            DW.Extent extent13 = new DW.Extent() { Cx = pic.Cx, Cy = pic.Cy };


            DW.EffectExtent effectExtent13 = new DW.EffectExtent()
                { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L };
            DW.WrapNone wrapNone3 = new DW.WrapNone();


            DW.DocProperties docProperties13 = new DW.DocProperties()
                // Mã và tên tạm: FinishPictureAnchors đặt lại khi mọi thẻ đã điền xong.
                { Id = (UInt32Value)0U, Name = PendingAnchorName + (pic.CenterHorizontally ? "C" : "N") };

            DW.NonVisualGraphicFrameDrawingProperties nonVisualGraphicFrameDrawingProperties13 =
                new DW.NonVisualGraphicFrameDrawingProperties();

            A.GraphicFrameLocks graphicFrameLocks13 = new A.GraphicFrameLocks() { NoChangeAspect = true };
            graphicFrameLocks13.AddNamespaceDeclaration("a",
                "http://schemas.openxmlformats.org/drawingml/2006/main");

            nonVisualGraphicFrameDrawingProperties13.Append(graphicFrameLocks13);

            A.Graphic graphic13 = new A.Graphic();
            graphic13.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main");

            A.GraphicData graphicData13 = new A.GraphicData()
                { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" };

            PIC.Picture picture13 = new PIC.Picture();
            picture13.AddNamespaceDeclaration("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture");

            PIC.NonVisualPictureProperties nonVisualPictureProperties13 = new PIC.NonVisualPictureProperties();
            PIC.NonVisualDrawingProperties nonVisualDrawingProperties13 = new PIC.NonVisualDrawingProperties()
                { Id = (UInt32Value)0U, Name = $"Image {Guid.NewGuid().ToString()}.{pic.Extension}" };
            PIC.NonVisualPictureDrawingProperties nonVisualPictureDrawingProperties13 =
                new PIC.NonVisualPictureDrawingProperties();

            nonVisualPictureProperties13.Append(nonVisualDrawingProperties13);
            nonVisualPictureProperties13.Append(nonVisualPictureDrawingProperties13);

            PIC.BlipFill blipFill13 = new PIC.BlipFill();

            A.Blip blip13 = new A.Blip()
                { Embed = relationshipId, CompressionState = A.BlipCompressionValues.Print };

            A.BlipExtensionList blipExtensionList11 = new A.BlipExtensionList();
            A.BlipExtension blipExtension11 = new A.BlipExtension() { Uri = $"{{{Guid.NewGuid().ToString("n")}}}" };

            blipExtensionList11.Append(blipExtension11);

            blip13.Append(blipExtensionList11);

            A.Stretch stretch13 = new A.Stretch();
            A.FillRectangle fillRectangle13 = new A.FillRectangle();

            stretch13.Append(fillRectangle13);

            blipFill13.Append(blip13);
            blipFill13.Append(stretch13);

            PIC.ShapeProperties shapeProperties13 = new PIC.ShapeProperties();

            A.Transform2D transform2D13 = new A.Transform2D();
            A.Offset offset13 = new A.Offset() { X = 0L, Y = 0L };
            A.Extents extents13 = new A.Extents() { Cx = pic.Cx, Cy = pic.Cy };

            transform2D13.Append(offset13);
            transform2D13.Append(extents13);

            A.PresetGeometry presetGeometry13 = new A.PresetGeometry() { Preset = A.ShapeTypeValues.Rectangle };
            A.AdjustValueList adjustValueList13 = new A.AdjustValueList();

            presetGeometry13.Append(adjustValueList13);

            shapeProperties13.Append(transform2D13);
            shapeProperties13.Append(presetGeometry13);

            picture13.Append(nonVisualPictureProperties13);
            picture13.Append(blipFill13);
            picture13.Append(shapeProperties13);

            graphicData13.Append(picture13);

            graphic13.Append(graphicData13);

            anchor3.Append(simplePosition3);
            anchor3.Append(horizontalPosition3);
            anchor3.Append(verticalPosition3);
            anchor3.Append(extent13);
            anchor3.Append(effectExtent13);
            anchor3.Append(wrapNone3);
            anchor3.Append(docProperties13);
            anchor3.Append(nonVisualGraphicFrameDrawingProperties13);
            anchor3.Append(graphic13);

            drawing13.Append(anchor3);
            appendElement.Append((drawing13));
        }

        private static byte[] GetBytes(string path)
        {
            return GetByteAsync(path).GetAwaiter().GetResult();
        }

        private static async Task<byte[]> GetByteAsync(string path, CancellationToken token = default(CancellationToken))
        {
            using (var st = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 4096, true))
            using (var ms = new MemoryStream())
            {
                //use default size 81920
                await st.CopyToAsync(ms, 81920, token).ConfigureAwait(false);
                return ms.ToArray();
            }
        }

        /// <summary>
        /// Removes {{TableStart:key}} and {{TableEnd:key}} marker tags from all text runs in an element.
        /// These tags are row markers, not data placeholders — they should not appear in output.
        /// </summary>
        private static void RemoveTableTags(OpenXmlElement element, string key)
        {
            var startTag = $"{{{{TableStart:{key}}}}}";
            var endTag = $"{{{{TableEnd:{key}}}}}";
            foreach (var text in element.Descendants<Text>().ToList())
            {
                if (text.Text.Contains(startTag))
                    text.Text = text.Text.Replace(startTag, "");
                if (text.Text.Contains(endTag))
                    text.Text = text.Text.Replace(endTag, "");
                if (string.IsNullOrEmpty(text.Text))
                    text.Parent?.RemoveChild(text);
            }
        }
    }
}
