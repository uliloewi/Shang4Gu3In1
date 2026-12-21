using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Microsoft.Office.Interop.Word;

namespace Shang4Gu3In1
{
    /// <summary>
    ///    檢查連綿詞擬音阿合理
    /// </summary>
    public class Die5Yuin4
    {
        const string lu5vwn2in1 = "aɛɔəøo";//六元音
        const string ci5vin4uei3 = "ŋkmpntl";//七韻尾
        List<string> shen1mu3 = new List<string>() {
            "ʀk", "ʀg", "ʀx",
            "skʀ", "skʰʀ", "sgʀ", "sxʀ",
            "stʀ", "stʰʀ", "sdʀ",
            "skʰ", "sk", "sg",
            "stʰ", "st", "sd",
            "sx", "sŋ",
            "tʀ", "tʰʀ", "dʀ", "nʀ",
            "sʀ",
            "kl", "kʰl", "gl", "ŋl",
            "xl", "xn", "hl",
             "ɣl", "l",
            "tʰ", "t", "d",
            "n",
            "ʀ",
            "s",
            "pʰ", "p", "b",
            "m",
            "h",
            "x",
            "ɣ",
            "kʰ", "k",  "g",
            "ŋ"};

        const string uen2jän4ja5 = @"D:\MyDocument\音韻學\st sk\探索圓脣無介音W\liänmiän\";
        public static void Main1(string[] args, string uen2jän4ja5)
        {
            Console.OutputEncoding = Encoding.UTF8;
            //Gai3Zhong1Gu3Pin1In1();
            Workbook wk = new Workbook(uen2jän4ja5 + "廣韻字上古音形考.xlsx");
            Worksheet ws = wk.Worksheets[0];

            
            string tong2jia3 = "";
            int sin1hang2 = 0;//新行
            
            foreach (string line in File.ReadLines(uen2jän4ja5 + "dazydiän.txt"))
            {
                bool tong2üän2 = false;
                int idxBlank = line.IndexOf(' ');
                if (idxBlank > 0)
                {
                    string zy = line.Substring(0, idxBlank);
                    if (zy.Contains('('))
                    {
                        tong2üän2 |= true;
                        zy = zy.Replace("(", "").Replace(")", "");
                    }
                    zy += GetTongJia(line, "，同“", ref tong2üän2);
                    zy += GetTongJia(line, "，通“", ref tong2üän2);
                    zy += GetTongJia(line, "本字是“", ref tong2üän2);
                    zy += GetTongJia(line, "寫做“", ref tong2üän2);
                    bool bei4süän3 = false;
                    if (tong2üän2)
                    {
                        Chu4Li3I4Ti3(zy, ws, ref tong2jia3, ref bei4süän3, sin1hang2);
                        if (bei4süän3)
                            sin1hang2++;
                    }
                }
                if (sin1hang2  == 5)
                {
                    sin1hang2=0;
                }
            }
            File.WriteAllText(uen2jän4ja5 + DateTime.Now.ToString("yyMMddHHmm") + "通假異體字.txt", tong2jia3);
            
            Console.WriteLine("異體結束");
            
            string lianmian = "";
            List<string> lm = new List<string>();
            List<string> shr = new List<string>() { "1 ","2 ","3 ","4 ","5 ","❶","❷", "❸", "❹", "❺", "❻", "❼" };
            foreach (string line in File.ReadLines(uen2jän4ja5 + "dazydiän.txt"))
            {
                foreach (var c in shr)
                {
                    var liwnmiwn = GetBetween(line, c.ToString(), "：");
                    if (liwnmiwn.Contains("𢑦") || liwnmiwn.Contains("𡷘"))
                        continue;
                    if (!string.IsNullOrEmpty(liwnmiwn) && shr.All(x=>!liwnmiwn.Contains(x)))
                    {
                        if (liwnmiwn.Contains("【"))
                        {
                            liwnmiwn = liwnmiwn.Replace("【" + GetBetween(liwnmiwn, "【", "】") + "】", "");
                        }
                        if (liwnmiwn.Contains("（"))
                        {
                            liwnmiwn = liwnmiwn.Replace("（" + GetBetween(liwnmiwn, "（", "）") + "）", "");
                        }                        
                        Console.WriteLine(liwnmiwn);
                        var x = liwnmiwn.Split("/");
                        foreach (string s in x)
                        {
                            if (!lm.Contains(s))
                            {
                                bool bei4süän3 = false;
                                if (!Regex.IsMatch(s, "[a-zA-Z]"))
                                {
                                    NeedNotice(s, ws, ref lianmian, ref bei4süän3, sin1hang2);
                                    if (bei4süän3)
                                        sin1hang2++;
                                }
                                lm.Add(s);
                            }
                        }
                    }
                }
                if (sin1hang2 >= 5)
                {
                    sin1hang2 = 0;
                }
            }
            File.WriteAllText(uen2jän4ja5 + DateTime.Now.ToString("yyMMddHHmm")+"每排五個雙聲疊韻連綿字.txt", lianmian);
        }

        static string GetTongJia(string line, string splitter, ref bool tong2üän2)
        {
            string res = "";
            var tong = line.Split(splitter);//如: "，同“"
            if (tong.Length > 1)
            {
                tong2üän2 = true;
                for (int i = 1; i < tong.Length; i++)
                {
                    if (tong[i].IndexOf("”") > 1 && !IsExtChar(tong[i][0]))
                        res += tong[i].Substring(0, 1) + "+" + tong[i].Substring(1, tong[i].IndexOf("”"));
                    else if (tong[i].IndexOf("”") > 0)
                        res += tong[i].Substring(0, tong[i].IndexOf("”"));
                }
            }
            return res;
        }

        static void Chu4Li3I4Ti3(string zy, Worksheet ws, ref string luei4iong2, ref bool bei4süän3, int i3iou3su3 )//處理異體字通假字
        {
            if (zy[0].ToString() == zy[1].ToString()) return;
            bool res = false;
            List<string> listZy = new List<string>();
            for (int j = 0; j < zy.Length; j++)
            {
                string danzy = zy[j].ToString();
                if (j + 1 < zy.Length &&
                    Encoding.UTF8.GetBytes(zy[j].ToString())[0] == Encoding.UTF8.GetBytes(zy[j + 1].ToString())[0] &&
                    Encoding.UTF8.GetBytes(zy[j].ToString())[1] == Encoding.UTF8.GetBytes(zy[j + 1].ToString())[1] &&
                    Encoding.UTF8.GetBytes(zy[j].ToString())[2] == Encoding.UTF8.GetBytes(zy[j + 1].ToString())[2])
                {
                    danzy = zy[j].ToString() + zy[j + 1].ToString();
                    j++;
                }
                listZy.Add(danzy);
            }
            if (listZy.Count > 1 && listZy[0] == listZy[1])
                return;
            Dictionary<string, List<string>> map = ZyDict(listZy);
            Dictionary<string, List<string>> sheng1 = ZyDict(listZy);
            Dictionary<string, List<string>> in1zie5 = ZyDict(listZy);
            Dictionary<string, List<string>> cie5in1 = ZyDict(listZy);

            for (int row = 3; row <= ws.Cells.MaxDataRow; row++)
            {//處理了一字所有古音
                if (ws.Cells["P" + row.ToString()].Value == null || ws.Cells["G" + row.ToString()].Value == null)//"P"列是同聲旁同音字"G"列是上古音
                    continue;
                foreach (var a in listZy)
                {
                    if (ws.Cells["P" + row.ToString()].Value.ToString().Contains(a))//"P"列是同聲旁同音字
                    {
                        map[a].Add(ws.Cells["E" + row.ToString()].Value?.ToString());
                        sheng1[a].Add(ws.Cells["H" + row.ToString()].Value?.ToString());
                        in1zie5[a].Add(ws.Cells["G" + row.ToString()].Value?.ToString());
                        cie5in1[a].Add(ws.Cells["N" + row.ToString()].Value?.ToString());
                    }
                }
            }
            if (listZy.Contains("坳"))
            {
            }
            string hobin = String.Join("", listZy);
            string fanghobin = String.Join(" ", listZy.AsEnumerable().Reverse());
            bool i3iou3= luei4iong2.Contains(hobin)|| luei4iong2.Contains(fanghobin);//已有
            if (!i3iou3  && AllListsShareCommonElement(cie5in1, true))
            {
                var gong4tong2in1 = Gong4Tong2In1(in1zie5, true);
                bei4süän3 = gong4tong2in1.Count > 0;
                if (bei4süän3)//只選中古上古都同音的互通字
                {
                    string ciein = "";
                    for (int i = 0; i < listZy.Count; i++)
                    {
                        if (i3iou3su3 > 0 && i==0)
                            ciein += " ";
                        ciein += listZy[i];                        
                    }
                    for (int i = 0; i < gong4tong2in1.Count; i++)
                    {
                        ciein += " " + gong4tong2in1[i];
                    }
                    Console.WriteLine(ciein);
                    luei4iong2 += ciein;
                    if (i3iou3su3 == 4)
                        luei4iong2 += Environment.NewLine;
                }
            }

            /*
            if ((chu4li3liwn2miwn2 && (Shr4Die5Vin4(in1zie5) || !Shr4Shuang1Shen1(in1zie5))) ||//只選既不叠韻又不雙聲的連綿詞
                (!chu4li3liwn2miwn2 && !(zy.Contains("+") || (!AllListsShareCommonElement(in1zie5, true) && AllListsShareCommonElement(cie5in1, true)))))//只選中古上古都不同音的互通字
            {
                for (int i = 0; i < listZy.Count; i++)
                {

                    Console.Write(listZy[i]);
                    luei4iong2 += listZy[i];
                    Console.Write(string.Join(";", in1zie5[listZy[i]]));
                    luei4iong2 += string.Join(";", in1zie5[listZy[i]]);
                    if (i == listZy.Count - 1)
                    {
                        Console.WriteLine();
                        luei4iong2 += Environment.NewLine;
                    }
                }
                string ciein = "";
                for (int i = 0; i < listZy.Count; i++)
                {
                    ciein += string.Join(";", cie5in1[listZy[i]]) + " && ";
                }
                Console.WriteLine(ciein);
                luei4iong2 += ciein + Environment.NewLine;
            }
            */
        }

        static void NeedNotice(string zy, Worksheet ws, ref string luei4iong2, ref bool bei4süän3, int sin1hang2)
        {
            if ((zy.Length == 2 && zy[0] == zy[1]) || (zy.Length == 4 && zy[0] == zy[2] && zy[1] == zy[3]))
                return;
            bool res = false;
            List<string> listZy = new List<string>();

            for (int j = 0; j < zy.Length; j++)
            {
                string danzy = zy[j].ToString();
                if (j + 1 < zy.Length &&
                    Encoding.UTF8.GetBytes(zy[j].ToString())[0] == Encoding.UTF8.GetBytes(zy[j + 1].ToString())[0] &&
                    Encoding.UTF8.GetBytes(zy[j].ToString())[1] == Encoding.UTF8.GetBytes(zy[j + 1].ToString())[1] &&
                    Encoding.UTF8.GetBytes(zy[j].ToString())[2] == Encoding.UTF8.GetBytes(zy[j + 1].ToString())[2])
                {
                    danzy = zy[j].ToString() + zy[j + 1].ToString();
                    j++;
                }
                listZy.Add(danzy);
            }
            if (listZy.Count > 1 && listZy[0] == listZy[1])
                return;
            Dictionary<string, List<string>> map = ZyDict(listZy);
            Dictionary<string, List<string>> sheng1 = ZyDict(listZy);
            Dictionary<string, List<string>> in1zie5 = ZyDict(listZy);
            Dictionary<string, List<string>> cie5in1 = ZyDict(listZy);

            for (int row = 3; row <= ws.Cells.MaxDataRow; row++)
            {//處理了一字所有古音
                if (ws.Cells["P" + row.ToString()].Value == null || ws.Cells["G" + row.ToString()].Value == null)//"P"列是同聲旁同音字"G"列是上古音
                    continue;
                foreach (var a in listZy)
                {
                    if (ws.Cells["P" + row.ToString()].Value.ToString().Contains(a))//"P"列是同聲旁同音字
                    {
                        map[a].Add(ws.Cells["E" + row.ToString()].Value?.ToString());
                        sheng1[a].Add(ws.Cells["H" + row.ToString()].Value?.ToString());
                        in1zie5[a].Add(ws.Cells["G" + row.ToString()].Value?.ToString());
                        cie5in1[a].Add(ws.Cells["N" + row.ToString()].Value?.ToString());
                    }
                }
            }

            var die5üin4huä5Shuang1shen1=Shr4Die5Vin4II(in1zie5);
            if (die5üin4huä5Shuang1shen1.Count > 0)
            {
                bei4süän3 = true;
                Console.WriteLine(string.Join("", die5üin4huä5Shuang1shen1));
                luei4iong2 += (sin1hang2 > 0 ? " ":"") + string.Join("", ChuLiChongFuIn(die5üin4huä5Shuang1shen1)) + (sin1hang2 == 4 ? Environment.NewLine : "");
            }
            else {
                die5üin4huä5Shuang1shen1 = Shr4Shuang1Shen1II(in1zie5);
                if (die5üin4huä5Shuang1shen1.Count > 0)
                {
                    bei4süän3 = true;                   
                    Console.WriteLine(string.Join("", die5üin4huä5Shuang1shen1));
                    luei4iong2 += (sin1hang2 > 0 ? " " : "") + string.Join("", ChuLiChongFuIn(die5üin4huä5Shuang1shen1)) + (sin1hang2 == 4 ? Environment.NewLine : "");
                }
            }
            /*
            if (chu4li3liwn2miwn2 && (Shr4Die5Vin4(in1zie5) || Shr4Shuang1Shen1(in1zie5))) //只選叠韻連綿詞和雙聲連綿詞
                //(!chu4li3liwn2miwn2 && (zy.Contains("+") || (!AllListsShareCommonElement(in1zie5, true) && AllListsShareCommonElement(cie5in1, true)))))//只選中古上古都不同音的互通字
            {
                for (int i = 0; i < listZy.Count; i++)
                {

                    Console.Write(listZy[i]);
                    luei4iong2 += listZy[i];
                    Console.Write(string.Join(";", in1zie5[listZy[i]]));
                    luei4iong2 += string.Join(";", in1zie5[listZy[i]]);
                    if (i == listZy.Count - 1)
                    {
                        Console.WriteLine();
                        luei4iong2 += Environment.NewLine;
                    }
                }
                string ciein = "";
                for (int i = 0; i < listZy.Count; i++)
                {
                    ciein += string.Join(";", cie5in1[listZy[i]]) + " && ";
                }
                Console.WriteLine(ciein);
                luei4iong2 += ciein + Environment.NewLine;
            }*/
        }

        static List<string> ChuLiChongFuIn(List<string> zyHoIn)
        {
            List<string> res = new List<string>();
            if (zyHoIn.Count > 5)
            {
                if (zyHoIn[1] == zyHoIn[2] && zyHoIn[4] == zyHoIn[5])
                {
                    for (int i = 0; i < zyHoIn.Count; i++)
                    {
                        if (i != 2 && i != 5)
                            res.Add(zyHoIn[i]);
                    }
                }
                else
                {
                    for (int i = 0; i < zyHoIn.Count; i++)
                    {
                        if (i == 2)
                        {
                            res.Add(zyHoIn[3]);
                            res.Add(zyHoIn[4]);
                            res.Add(" " + zyHoIn[0]);
                        }
                        else if (i == 4)
                        {
                            continue;
                        }
                        res.Add(zyHoIn[i]);
                    }
                }
            }
            else if (res.Count==0)
                res = zyHoIn;
            return res;
        }
        static Dictionary<string, List<string>> ZyDict(List<string> listZy)
        {
            Dictionary<string, List<string>> map = new Dictionary<string, List<string>>();
            if (listZy.Count > 1 && listZy[0] != listZy[1])
            {
                foreach (string s in listZy)
                {
                    if (!map.ContainsKey(s))
                        map.Add(s, new List<string>());
                }
            }
            return map;
        }

        static List<string> Gong4Tong2In1(Dictionary<string, List<string>> lists, bool ignoreEmptyList = false)
        {
            List<string> gong4tong2in1 = new List<string>();
            if (lists == null || lists.Count == 0) return gong4tong2in1;
            Dictionary<string, List<string>> dic = new Dictionary<string, List<string>>();
            if (ignoreEmptyList)
            {
                foreach (var l in lists.Where(x => x.Value.Count > 0))
                    dic.Add(l.Key, l.Value);
            }
            else
            {
                dic = lists;
            }

            // Wir starten mit der ersten Liste als Basis für die Schnittmenge
            if (dic.Count == 0)//如：焙𤊷不在字表中
                return gong4tong2in1;
            gong4tong2in1 = Iou3Gong4Tong2Vwn2Su4(dic).ToList();
            return gong4tong2in1;
        }

        static bool AllListsShareCommonElement(Dictionary<string, List<string>> lists, bool ignoreEmptyList = false)
        {
            if (lists == null || lists.Count == 0) return false;
            Dictionary<string, List<string>> dic = new Dictionary<string, List<string>>();
            if (ignoreEmptyList)
            {
                foreach (var l in lists.Where(x => x.Value.Count > 0))
                    dic.Add(l.Key, l.Value);
            }
            else
            {
                dic = lists;
            }

            // Wir starten mit der ersten Liste als Basis für die Schnittmenge
            if (dic.Count == 0)//如：焙𤊷不在字表中
                return true;

            return Iou3Gong4Tong2Vwn2Su4(dic).Any();
        }

        static string GetWord(string input, string a, string b)
        {
            string result = "";
            int end = input.IndexOf(b); // Find the first colon after that space
            if (end > 1)
            {
                string sub = input.Substring(0, end);
                int start = sub.LastIndexOf(a) + 1;

                if (start > 0 && end > start)
                {
                    result = input.Substring(start, end - start);
                }
            }
            return result;
        }

        static bool Shr4Die5Vin4(Dictionary<string, List<string>> lists)//是叠韻
        {
            Dictionary<string, List<string>> uei3zy4mu3 = Duang1String(lists, 3);
            if (Iou3Gong4Tong2Vwn2Su4(uei3zy4mu3).Any())
                return true;
            else
            {
                uei3zy4mu3 = Duang1String(lists, 2);
                if (lu5vwn2in1.Any(v => Iou3Gong4Tong2Vwn2Su4(uei3zy4mu3).Any(x => x.Contains(v))))
                    return true;
                else
                {
                    uei3zy4mu3 = Duang1String(lists, 1);
                    if (lu5vwn2in1.Any(v => Iou3Gong4Tong2Vwn2Su4(uei3zy4mu3).Any(x => x.Contains(v))))
                        return true;
                }
            }
            return false;
        }

        static List<string> Shr4Die5Vin4II(Dictionary<string, List<string>> lists)//是叠韻
        {
            List<string> res = new List<string>();
            Dictionary<string, List<string>> uei3zy4mu3 = Duang1String(lists, 3);
            var gong4tong2üin4 = Iou3Gong4Tong2Vwn2Su4(uei3zy4mu3).ToList();
            if (gong4tong2üin4.Count > 0)
            {
                foreach (var zy in lists.Keys)
                {
                    res.Add(zy);
                    foreach (var g in gong4tong2üin4)
                    {
                        res.Add(lists[zy].FirstOrDefault(x => x.EndsWith(g)));
                    }
                }
                return res;
            }
            else
            {
                uei3zy4mu3 = Duang1String(lists, 2);
                gong4tong2üin4 = Iou3Gong4Tong2Vwn2Su4(uei3zy4mu3).ToList();
                if (lu5vwn2in1.Any(v => gong4tong2üin4.Any(x => x.Contains(v))))
                {
                    if (gong4tong2üin4.Count > 0)
                    {
                        foreach (var zy in lists.Keys)
                        {
                            res.Add(zy);
                            foreach (var g in gong4tong2üin4)
                            {
                                res.Add(lists[zy].FirstOrDefault(x => x.EndsWith(g)));
                            }
                        }
                        return res;
                    }
                }
                else
                {
                    uei3zy4mu3 = Duang1String(lists, 1);
                    gong4tong2üin4 = Iou3Gong4Tong2Vwn2Su4(uei3zy4mu3).ToList();
                    if (lu5vwn2in1.Any(v => gong4tong2üin4.Any(x => x.Contains(v))))
                    {
                        if (gong4tong2üin4.Count > 0)
                        {
                            foreach (var zy in lists.Keys)
                            {
                                res.Add(zy);
                                foreach (var g in gong4tong2üin4)
                                {
                                    res.Add(lists[zy].FirstOrDefault(x => x.EndsWith(g)));
                                }
                            }
                            return res;
                        }

                    }
                }
            }
            return res;
            
        }

        static Dictionary<string, List<string>> Duang1String(Dictionary<string, List<string>> dic, int length, bool zhao3kw1tou2 = false)
        {
            Dictionary<string, List<string>> res = new Dictionary<string, List<string>>();
            foreach (var l in dic)
            {
                res[l.Key] = new List<string>();
                foreach (var inzie in l.Value)
                {
                    if (zhao3kw1tou2)
                        res[l.Key].Add(inzie.Substring(0, length));
                    else if (inzie.Length >= length)
                        res[l.Key].Add(inzie.Substring(inzie.Length - length));
                }
            }
            return res;
        }


        static IEnumerable<string> Iou3Gong4Tong2Vwn2Su4(Dictionary<string, List<string>> dic)//有共同元素
        {
            IEnumerable<string> intersection = dic.First().Value;

            // Wir vergleichen die Basis nacheinander mit jeder weiteren Liste
            for (int i = 1; i < dic.Count; i++)
            {
                intersection = intersection.Intersect(dic.ElementAt(i).Value);
            }

            // Wenn am Ende noch Elemente übrig sind, gibt es ein gemeinsames Element in ALLEN Listen
            return intersection;
        }

        static bool Shr4Shuang1Shen1(Dictionary<string, List<string>> lists)//是雙聲
        {
            return Iou3Gong4Tong2Vwn2Su4(Cv3Sheng1Mu3(lists)).Any();
        }

        static List<string> Shr4Shuang1Shen1II(Dictionary<string, List<string>> lists)//是雙聲
        {   if (lists.Keys.Contains("嵁"))
            {
            }
            List<string> res = new List<string>();
            var gong4tong2üin4 = Iou3Gong4Tong2Vwn2Su4(Cv3Sheng1Mu3(lists)).ToList();
            if (gong4tong2üin4.Count > 0)
            {
                foreach (var zy in lists.Keys)
                {
                    res.Add(zy);
                    string gq = "";
                    foreach (var g in gong4tong2üin4)
                    {
                        if (g.Length == 1 || g.EndsWith("ʰ") || g.EndsWith("ʷ") || g.EndsWith("ʷ"))
                        {
                            gq = g + "ˤ";
                            var in1 = lists[zy].FirstOrDefault(x => x.StartsWith(gq));
                            if (in1!=null)
                                res.Add(in1);
                            else
                            {
                                in1 = lists[zy].FirstOrDefault(x => x.StartsWith(g));
                                if (in1 != null)
                                    res.Add(in1);
                            }

                        }
                        else
                        {
                            var in1 = lists[zy].FirstOrDefault(x => x.StartsWith(g));
                            if (in1 != null)
                                res.Add(in1);
                        }
                    }
                }
            }
            return res;
        }

        static string GetOnset(string in1zie5, bool checkRK = false)//sgat->sg
        {
            List<string> vin4mu3lie5bao3 = new List<string>();//所有上古韻母
            foreach (var item in lu5vwn2in1)
            {
                vin4mu3lie5bao3.Add("ˤ" + item);
                vin4mu3lie5bao3.Add(item.ToString());
            }
            string res = "";
            foreach (var v in vin4mu3lie5bao3)
            {
                if (in1zie5.IndexOf(v) > 0)
                {
                    res = in1zie5.Substring(0, in1zie5.IndexOf(v));
                }
            }
            return checkRK ? res.Replace("tʀ", "rk").Replace("dʀ", "rg").Replace("tʰʀ", "rx").Replace("nʀ", "rŋ") : res;
        }

        static Dictionary<string, List<string>> Cv3Sheng1Mu3(Dictionary<string, List<string>> dic)//取聲母
        {
            Dictionary<string, List<string>> res = new Dictionary<string, List<string>>();
            foreach (var l in dic)
            {
                res[l.Key] = new List<string>();
                foreach (var inzie in l.Value)
                {
                    var shenmu = GetOnset(inzie);                 
                    res[l.Key].Add(shenmu.Replace("ʷ", "").Replace("ˤ", ""));
                    if (shenmu.Length>1 && shenmu.Replace("ˤ", "").EndsWith("ʀ"))
                    {
                        res[l.Key].Add(shenmu.Replace("ʷ", "").Replace("ˤ", "").Replace("ʀ", ""));
                    }

                }
            }
            return res;
        }

        static void Gai3Zhong1Gu3Pin1In1()
        {
            Workbook wk = new Workbook(uen2jän4ja5 + "Guangyun_Langjin_pulish_Alphabetic.2.0.xlsx");
            var gu3vin4 = Fang3Cie5Duei4Pin1In1(wk, "H", "K");
            wk = new Workbook(uen2jän4ja5 + "Guangyun_Langjin_Zhonggu.3.0.xlsx");
            var guang3tong1 = Fang3Cie5Duei4Pin1In1(wk, "I", "K");
            Dictionary<string, string> dic = new Dictionary<string, string>();
            foreach (var l in gu3vin4)
            {
                if (l.Key != "十合" && l.Key != "辝纂")
                    dic[l.Value] = guang3tong1[l.Key.Replace("愽", "博").Replace("别", "別").Replace("没", "沒")
                        .Replace("卧", "臥").Replace("鑒", "鑑").Replace("居帋", "居氏").Replace("叉万", "初万").Replace("博耗", "博秏")];//key:mox,value:mó
            }
            /*
            using (WordprocessingDocument doc = WordprocessingDocument.Open(uen2jän4ja5 + "m.docx", true))
            {
                var body = doc.MainDocumentPart.Document.Body;

                // Wir suchen nach allen "Text"-Elementen im Dokument
                foreach (var textElement in body.Descendants<Text>())
                {
                    foreach (var d in dic.OrderByDescending(x => x.Key.Length))
                    {
                        // Wichtig: Wir ändern NUR die .Text Eigenschaft.
                        // Die übergeordneten RunProperties (Style, Size, etc.) bleiben unberührt.
                        textElement.Text = textElement.Text.Replace(d.Key, d.Value);
                    }
                }

                doc.MainDocumentPart.Document.Save();
            }*/

            Application wordApp = new Application();
            Microsoft.Office.Interop.Word.Document wordDoc = wordApp.Documents.Open(uen2jän4ja5 + "dazydiän.docx");
            for (int i = 1; i < wordDoc.Paragraphs.Count; i++)
            {
                var txt = wordDoc.Paragraphs[i].Range.Text;
                /*if (txt.EndsWith("；")|| txt.EndsWith(";"))
                    Console.WriteLine(txt);*/
                int idx = txt.IndexOf("中古音：");
                if (idx > 0)
                {
                    var in1zie5 = txt.Substring(idx + 4).Replace("\r", "");
                    var in1 = in1zie5.Split("；");
                    foreach (var cie5fa1in1 in in1)
                    {
                        var k = cie5fa1in1.Split("切");//莫六“切”miuk
                        if (k.Length > 1)
                        {
                            if (dic.Keys.Contains(k[1]))
                                txt = txt.Replace(k[1], dic[k[1]]);
                            else
                                Console.WriteLine(k[1] + " no mapping");
                        }
                    }
                    if (txt.EndsWith(";"))
                        txt = txt.Substring(0, txt.Length - 1);
                    wordDoc.Paragraphs[i].Range.Text = txt;
                    wordDoc.Paragraphs[i].Range.Font.Size = 10;
                    var fen1zy4tou2 = txt.Split(" ");
                    var firstPart = wordDoc.Range(wordDoc.Paragraphs[i].Range.Start, wordDoc.Paragraphs[i].Range.Start + fen1zy4tou2[0].Length);
                    firstPart.Font.Size = 21;
                }
            }
            wordDoc.Save();
        }


        static Dictionary<string, string> Fang3Cie5Duei4Pin1In1(Workbook wk, string colCie, string colPinIn)
        {
            Worksheet ws = wk.Worksheets[0];
            Dictionary<string, string> vs = new Dictionary<string, string>();
            for (int row = 2; row <= ws.Cells.MaxDataRow; row++)
            {
                if (ws.Cells[colCie + row.ToString()].Value != null && ws.Cells[colPinIn + row.ToString()].Value != null)
                    vs.Add(ws.Cells[colCie + row.ToString()].Value.ToString().Trim(), ws.Cells[colPinIn + row.ToString()].Value.ToString().Trim());
            }
            return vs;
        }

        static bool IsExtChar(char c)
        {
            return ((short)c) > -20000 && ((short)c) < 0;
        }

        static string GetBetween(string text, string shr, string zhong)
        {
            string res=string.Empty;
            int start = text.IndexOf(shr) + 1;
            int end = text.IndexOf(zhong, start);

            if (start > 0 && end > start)
            {
                string ko3len2zhr5= text.Substring(start, end - start);
                if (!ko3len2zhr5.Contains("|") && !ko3len2zhr5.Contains("子") && !ko3len2zhr5.Contains("河"))
                    res = ko3len2zhr5.Trim();
            }
            return res;
        }

    }
}