// 하나은행 다계좌이체 규칙 — WorkTool 웹판(transfer.html)과 같아요.
//  - 엑셀 열: 입금은행 | 입금계좌번호 | 입금액(원) | 출금통장표시 | 입금통장표시 | CMS코드
//  - 1억 초과 금액은 1억씩 + 나머지로 자동 분할 (최대 100건)
//  - 파일명: 하나은행_다계좌이체_YYYYMMDD_HHMM_차량번호_금액.xlsx
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace HanaTransfer
{
    static class Rules
    {
        public const long Limit = 100_000_000L;   // 1억
        public const int MaxRows = 100;

        // 하나은행 다계좌이체 코드표 이름과 코드
        public static readonly string[] BankNames =
        {
            "하나", "국민", "신한", "우리", "농협", "기업", "산업", "수협", "SC제일", "한국씨티",
            "iM뱅크(대구)", "부산", "경남", "광주", "전북", "제주", "카카오뱅크", "케이뱅크", "토스뱅크", "새마을금고",
            "신협", "우체국", "저축", "산림조합", "도이치뱅크", "중국", "중국건설", "중국공상", "BNP파리바", "BOA",
            "HSBC", "JP모간", "교보", "다올투자", "대신", "메리츠", "미래에셋", "부국", "삼성", "상상인",
            "신영", "신한투자", "아이엠", "우리투자", "유안타", "유진", "카카오페이", "케이프", "키움", "토스",
            "하나증권", "한국투자", "한화투자", "현대차", "BNK투자", "DB", "IBK투자", "KB", "LS", "NH투자",
            "SK",
        };
        public static readonly string[] BankCodes =
        {
            "081", "004", "088", "020", "011", "003", "002", "007", "023", "027",
            "031", "032", "039", "034", "037", "035", "090", "089", "092", "045",
            "048", "071", "050", "064", "055", "063", "067", "062", "061", "060",
            "054", "057", "261", "227", "267", "287", "238", "290", "240", "221",
            "291", "278", "262", "294", "209", "280", "288", "292", "264", "271",
            "270", "243", "269", "263", "224", "279", "225", "218", "265", "247",
            "266",
        };

        // 별칭 → 코드표 이름 (긴 별칭부터 맞춰요)
        static readonly string[] RawAliases =
        {
            "하나은행", "하나", "KEB하나", "하나", "국민은행", "국민", "KB국민", "국민",
            "국민", "국민", "신한은행", "신한", "신한", "신한", "우리은행", "우리",
            "우리", "우리", "농협은행", "농협", "지역농협", "농협", "단위농협", "농협",
            "농축협", "농협", "NH농협", "농협", "농협", "농협", "기업은행", "기업",
            "IBK기업", "기업", "기업", "기업", "산업은행", "산업", "KDB", "산업",
            "산업", "산업", "수협은행", "수협", "수협", "수협", "SC제일", "SC제일",
            "제일은행", "SC제일", "SC은행", "SC제일", "한국씨티", "한국씨티", "씨티", "한국씨티",
            "시티", "한국씨티", "iM뱅크", "iM뱅크(대구)", "아이엠뱅크", "iM뱅크(대구)", "대구은행", "iM뱅크(대구)",
            "대구", "iM뱅크(대구)", "DGB", "iM뱅크(대구)", "부산은행", "부산", "BNK부산", "부산",
            "부산", "부산", "경남은행", "경남", "BNK경남", "경남", "경남", "경남",
            "광주은행", "광주", "광주", "광주", "전북은행", "전북", "전북", "전북",
            "제주은행", "제주", "제주", "제주", "카카오뱅크", "카카오뱅크", "카뱅", "카카오뱅크",
            "케이뱅크", "케이뱅크", "K뱅크", "케이뱅크", "토스뱅크", "토스뱅크", "새마을금고", "새마을금고",
            "MG새마을", "새마을금고", "새마을", "새마을금고", "신협", "신협", "우체국", "우체국",
            "저축은행", "저축", "저축", "저축", "산림조합", "산림조합", "도이치", "도이치뱅크",
            "중국건설", "중국건설", "중국공상", "중국공상", "중국은행", "중국", "BNP", "BNP파리바",
            "뱅크오브아메리카", "BOA", "BOA", "BOA", "HSBC", "HSBC", "JP모간", "JP모간",
            "JP모건", "JP모간", "교보증권", "교보", "다올투자", "다올투자", "다올", "다올투자",
            "대신증권", "대신", "메리츠증권", "메리츠", "메리츠", "메리츠", "미래에셋", "미래에셋",
            "부국증권", "부국", "삼성증권", "삼성", "상상인증권", "상상인", "상상인", "상상인",
            "신영증권", "신영", "신한투자", "신한투자", "신한금융투자", "신한투자", "아이엠증권", "아이엠",
            "iM증권", "아이엠", "하이투자", "아이엠", "우리투자", "우리투자", "유안타", "유안타",
            "유진투자", "유진", "유진증권", "유진", "카카오페이증권", "카카오페이", "케이프투자", "케이프",
            "케이프", "케이프", "키움", "키움", "토스증권", "토스", "하나증권", "하나증권",
            "하나금융투자", "하나증권", "한국투자", "한국투자", "한투", "한국투자", "한화투자", "한화투자",
            "현대차증권", "현대차", "BNK투자", "BNK투자", "DB금융투자", "DB", "DB투자", "DB",
            "IBK투자", "IBK투자", "KB증권", "KB", "LS증권", "LS", "이베스트", "LS",
            "NH투자", "NH투자", "SK증권", "SK",
        };
        static readonly List<KeyValuePair<string, string>> Aliases = BuildAliases();

        static List<KeyValuePair<string, string>> BuildAliases()
        {
            var list = new List<KeyValuePair<string, string>>();
            for (int i = 0; i + 1 < RawAliases.Length; i += 2)
                list.Add(new KeyValuePair<string, string>(RawAliases[i].ToLowerInvariant(), RawAliases[i + 1]));
            // 코드표 이름 자체도 그대로 인식 (예: "KB", "토스")
            foreach (var n in BankNames) list.Add(new KeyValuePair<string, string>(n.ToLowerInvariant(), n));
            return list.OrderByDescending(a => a.Key.Length).ToList();
        }

        public static readonly Regex PlateFind = new Regex(@"(?<![0-9가-힣])((?:\d{2,3}\s*[가-힣]\s*\d{4})|(?:[가-힣]{2}\s*\d{2}\s*[가-힣]\s*\d{4}))(?![0-9가-힣])");
        public static readonly Regex PlateFull = new Regex(@"^(?:[가-힣]{2})?\d{2,3}[가-힣]\d{4}$");
        static readonly Regex AccountFind = new Regex(@"(?<![\d-])(\d[\d-]{6,}\d)(?![\d-])(?!\s*[원만억천백])");
        const string U = "[0-9영공일이삼사오육칠팔구십백천]+";
        static readonly Regex AmountUnits = new Regex(
            "(" + U + @"\s*억(?:\s*" + U + @"\s*만)?(?:\s*" + U + @"\s*원?)?|" + U + @"\s*만(?:\s*" + U + @"\s*원?)?|" + U + @"\s*원)");

        public static bool IsBankName(string s) => s != null && Array.IndexOf(BankNames, s) >= 0;

        public static string CodeOf(string name)
        {
            int i = name == null ? -1 : Array.IndexOf(BankNames, name);
            return i < 0 ? "" : BankCodes[i];
        }

        public static string BankOf(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return "";
            string z = Regex.Replace(text, @"\s", "").ToLowerInvariant();
            foreach (var a in Aliases)
                if (z.Contains(a.Key)) return a.Value;
            return "";
        }

        // 한 줄에 차량번호가 딱 하나일 때만 돌려줘요.
        public static string FindPlate(string text)
        {
            string found = "";
            foreach (Match m in PlateFind.Matches(text))
            {
                string p = Regex.Replace(m.Groups[1].Value, @"\s", "");
                if (found.Length > 0 && found != p) return "";
                found = p;
            }
            return found;
        }

        // 8~16자리 계좌번호. 날짜(2026-11-17)·금액(15000000원)은 제외해요.
        public static string FindAccount(string text, out string matched)
        {
            matched = "";
            foreach (Match m in AccountFind.Matches(text))
            {
                string v = m.Groups[1].Value;
                if (Regex.IsMatch(v, @"^(?:19|20)\d{2}-\d{1,2}-\d{1,2}$")) continue;
                string digits = v.Replace("-", "");
                if (digits.Length < 8 || digits.Length > 16) continue;
                matched = v;
                return digits;
            }
            return "";
        }

        // "1억 2천만원", "35만", "3만5천원", "1,500,000" → 원 단위 정수. 모르면 0.
        static bool ParseKoInt(string token, out long result)
        {
            result = 0;
            token = token.Replace(" ", "").Replace(",", "");
            if (token.Length == 0) return false;
            const string ko = "영공일이삼사오육칠팔구";
            long sum = 0, pending = 0;
            bool hasPending = false, seen = false;
            foreach (char ch in token)
            {
                int d = -1;
                if (ch >= '0' && ch <= '9') d = ch - '0';
                else
                {
                    int k = ko.IndexOf(ch);
                    if (k >= 0) d = k < 2 ? 0 : k - 1;
                }
                if (d >= 0)
                {
                    if (pending > 100_000_000_000_000L) return false;
                    pending = pending * 10 + d; hasPending = true; seen = true; continue;
                }
                long unit = ch == '십' ? 10 : ch == '백' ? 100 : ch == '천' ? 1000 : 0;
                if (unit == 0) return false;
                sum += (hasPending ? pending : 1) * unit;
                pending = 0; hasPending = false; seen = true;
            }
            if (!seen) return false;
            result = sum + pending;
            return true;
        }

        public static long ParseAmount(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return 0;
            string raw = input.Normalize(NormalizationForm.FormKC).Replace('\u00a0', ' ');
            // 잘못 읽으면 엉뚱한 금액이 되는 표기(소수·음수·분수·쉼표 위치 오류)는 금액으로 보지 않아요.
            if (Regex.IsMatch(raw, @"\d\s*\.\s*\d")) return 0;
            if (Regex.IsMatch(raw, @"[-−–]\s*₩?\s*[0-9영공일이삼사오육칠팔구십백천]")) return 0;
            if (Regex.IsMatch(raw, @"\d\s*/\s*\d|\d[eE][+-]?\d")) return 0;
            foreach (Match m in Regex.Matches(raw, @"\d[\d,]*\d"))
                if (m.Value.Contains(",") && !Regex.IsMatch(m.Value, @"^\d{1,3}(?:,\d{3})+$")) return 0;

            string s = raw.Replace(",", "").Replace("₩", "");
            var ms = AmountUnits.Matches(s);
            if (ms.Count == 0)
            {
                var money = Regex.Match(s, @"(?:금액|입금금액|송금액|이체금액|지급액|비용|주유비|총액|합계)\s*[:：]?\s*(\d{1,12})(?!\d)");
                if (money.Success) return long.Parse(money.Groups[1].Value);
                var plain = Regex.Match(s, @"^\s*(\d{1,12})\s*$");
                return plain.Success ? long.Parse(plain.Groups[1].Value) : 0;
            }
            if (ms.Count != 1) return 0;

            string token = Regex.Replace(ms[0].Groups[1].Value, @"\s", "");
            if (token.EndsWith("원")) token = token.Substring(0, token.Length - 1);
            long total = 0;
            foreach (var (unit, factor) in new[] { ('억', 100_000_000L), ('만', 10_000L) })
            {
                int at = token.IndexOf(unit);
                if (at < 0) continue;
                if (token.IndexOf(unit, at + 1) >= 0) return 0;
                if (!ParseKoInt(token.Substring(0, at), out long n)) return 0;
                total += n * factor;
                token = token.Substring(at + 1);
            }
            if (token.Length > 0)
            {
                if (!ParseKoInt(token, out long rest)) return 0;
                total += rest;
            }
            return total > 0 && total < 1_000_000_000_000_000L ? total : 0;
        }

        // 은행·계좌가 같은 줄에 있을 때만: 숫자 덩어리가 딱 하나면 금액으로 봐요.
        public static long SingleNumber(string s)
        {
            var ms = Regex.Matches(s.Replace(",", ""), @"(?<!\d)\d{1,12}(?!\d)");
            return ms.Count == 1 ? long.Parse(ms[0].Value) : 0;
        }

        public static string AmountText(long v)
        {
            if (v > 0 && v % 10_000 == 0) return (v / 10_000).ToString("N0") + "만원";
            return v.ToString("N0") + "원";
        }

        public static string CleanMemo(string s)
        {
            if (s == null) return "";
            s = Regex.Replace(s, @"[\t\r\n]+", " ");
            s = Regex.Replace(s, @"[\u0000-\u001F\u007F￾￿]", "");
            return s.Trim();
        }

        // 파일명: 3대까지 차량별 금액, 4대 이상은 "첫번호외N대_총금액"
        public static string FileName(IEnumerable<(string Plate, long Amount)> rows, DateTime now)
        {
            var sums = new Dictionary<string, long>();
            var order = new List<string>();
            long none = 0, total = 0;
            foreach (var (p, a) in rows)
            {
                if (p.Length > 0 && !sums.ContainsKey(p)) { sums[p] = 0; order.Add(p); }
                if (a <= 0) continue;
                total += a;
                if (p.Length > 0) sums[p] += a; else none += a;
            }
            var tag = new StringBuilder();
            if (order.Count >= 1 && order.Count <= 3)
            {
                foreach (var p in order) tag.Append("_" + p + "_" + AmountText(sums[p]));
                if (none > 0) tag.Append("_번호없음_" + AmountText(none));
            }
            else if (order.Count > 3) tag.AppendFormat("_{0}외{1}대_총{2}", order[0], order.Count - 1, AmountText(total));
            else if (total > 0) tag.Append("_총" + AmountText(total));
            string name = "하나은행_다계좌이체_" + now.ToString("yyyyMMdd_HHmm") + tag + ".xlsx";
            return Regex.Replace(name, @"[\\/:*?""<>|\s]", "");
        }
    }

    // ──────────────────────────── 텍스트 해석 ────────────────────────────
    sealed class Item
    {
        public string Bank = "", Account = "", Amount = "", Plate = "";
        public string OutMemo, InMemo;   // null이면 차량번호로 채워요
        public bool Empty => Bank.Length == 0 && Account.Length == 0 && Amount.Length == 0;
    }

    static class TextParser
    {
        static string CleanLine(string s)
        {
            s = s.Trim();
            s = Regex.Replace(s, @"^>\s*", "");
            s = Regex.Replace(s, @"^(?:[-–]\s+|•\s*)", "");
            return s.Trim();
        }

        static void Flush(Item cur, string lastPlate, List<Item> list)
        {
            if (cur.Empty) return;
            if (cur.Plate.Length == 0) cur.Plate = lastPlate;
            list.Add(cur);
        }

        // 엑셀에서 복사한 행(탭 구분) 또는 Slack·메모 원문을 읽어요.
        public static List<Item> Parse(string text)
        {
            var list = new List<Item>();
            if (string.IsNullOrEmpty(text)) return list;
            var cur = new Item();
            string lastPlate = "";

            foreach (string rawLine in text.Replace("\r", "").Split('\n'))
            {
                if (rawLine.Contains("\t"))                         // 표 형식
                {
                    Flush(cur, lastPlate, list); cur = new Item();
                    string[] c = rawLine.Split('\t');
                    if (c[0].Contains("입금은행") || c[0].Contains("은행명")) continue;   // 머리글
                    var it = new Item();
                    string b = c[0].Trim();
                    it.Bank = Rules.IsBankName(b) ? b : Rules.BankOf(b);
                    if (c.Length > 1) it.Account = c[1].Trim();
                    if (c.Length > 2) it.Amount = c[2].Trim();
                    if (c.Length > 3) it.OutMemo = c[3].Trim();
                    if (c.Length > 4) it.InMemo = c[4].Trim();
                    string p = it.OutMemo == null ? "" : Regex.Replace(it.OutMemo, @"\s", "");
                    if (Rules.PlateFull.IsMatch(p)) it.Plate = p;
                    if (!it.Empty) list.Add(it);
                    continue;
                }

                string l = CleanLine(rawLine);
                if (l.Length == 0) continue;
                if (Regex.IsMatch(l, @"https?://|www\.", RegexOptions.IgnoreCase)) continue;
                if (Regex.IsMatch(l, @"^(?:예금주|예금주명|받는\s*분|수취인|성명|이름)\s*[:：]?")) continue;

                string rest = l;
                string plate = Rules.FindPlate(l);
                if (plate.Length > 0) { lastPlate = plate; rest = Rules.PlateFind.Replace(rest, " "); }

                string acc = Rules.FindAccount(rest, out string matched);
                if (acc.Length > 0) rest = rest.Replace(matched, " ");
                string bank = rest.Length < 35 ? Rules.BankOf(rest) : "";

                if ((bank.Length > 0 || acc.Length > 0) && cur.Account.Length > 0)   // 다음 건 시작
                {
                    Flush(cur, lastPlate, list); cur = new Item();
                }
                if (bank.Length > 0) cur.Bank = bank;
                if (acc.Length > 0) cur.Account = acc;

                long a = Rules.ParseAmount(rest);
                if (a <= 0 && (bank.Length > 0 || acc.Length > 0)) a = Rules.SingleNumber(rest);
                if (a > 0 && cur.Amount.Length == 0 && (cur.Bank.Length > 0 || cur.Account.Length > 0))
                    cur.Amount = a.ToString();

                if (cur.Bank.Length > 0 && cur.Account.Length > 0 && cur.Amount.Length > 0)
                {
                    Flush(cur, lastPlate, list); cur = new Item();
                }
            }
            Flush(cur, lastPlate, list);
            return list;
        }
    }
}
