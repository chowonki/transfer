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


        // 증권사 코드 (2xx): 은행으로 보내려던 건 아닌지 검토로 알려 줘요.
        public static bool IsSecurities(string name) => CodeOf(name).StartsWith("2");

        static List<KeyValuePair<string, string>> BuildAliases()
        {
            // 짧게 쓰면 은행을 뜻하는 이름: 증권사(KB증권·토스증권 등) 코드표 이름보다 먼저 맞춰요.
            string[] bankFirst =
            {
                "KB", "국민", "토스", "토스뱅크", "카카오", "카카오뱅크", "카뱅", "카카오뱅크", "케뱅", "케이뱅크",
                "NH", "농협", "IBK", "기업", "SC", "SC제일", "BNK", "부산", "IM", "iM뱅크(대구)", "MG", "새마을금고", "KDB", "산업",
            };
            var list = new List<KeyValuePair<string, string>>();
            for (int i = 0; i + 1 < bankFirst.Length; i += 2)
                list.Add(new KeyValuePair<string, string>(bankFirst[i].ToLowerInvariant(), bankFirst[i + 1]));
            for (int i = 0; i + 1 < RawAliases.Length; i += 2)
                list.Add(new KeyValuePair<string, string>(RawAliases[i].ToLowerInvariant(), RawAliases[i + 1]));
            // 코드표 이름 자체도 그대로 인식 (예: "KB", "토스")
            foreach (var n in BankNames) list.Add(new KeyValuePair<string, string>(n.ToLowerInvariant(), n));
            return list.OrderByDescending(a => a.Key.Length).ToList();
        }

        public static readonly Regex PlateFind = new Regex(@"(?<![0-9가-힣])((?:\d{2,3}\s*[가-힣]\s*\d{4})|(?:[가-힣]{2}\s*\d{2}\s*[가-힣]\s*\d{4}))(?![0-9가-힣])");
        public static readonly Regex PlateFull = new Regex(@"^(?:[가-힣]{2})?\d{2,3}[가-힣]\d{4}$");
        static readonly Regex AccountFind = new Regex(@"(?<![\d-])(\d[\d-]{6,}\d)(?![\d-])(?!\s*[원만억천백])", RegexOptions.ECMAScript);
        // "3333 01 1234567"처럼 공백으로 나눈 계좌 (하이픈 계좌가 없을 때만)
        static readonly Regex SpacedAccountFind = new Regex(@"(?<![0-9])([0-9]{2,6}(?: [0-9]{2,8}){2,4})(?![0-9])(?!\s*[원만억천백])", RegexOptions.ECMAScript);
        static readonly Regex DateDigits = new Regex(@"^(?:19|20)[0-9]{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12][0-9]|3[01])$");

        // 붙여넣은 글 정리: 전각 숫자·기호는 반각으로, 여러 가지 하이픈은 '-'로 바꿔요.
        public static string NormalizeText(string s) =>
            Regex.Replace((s ?? "").Normalize(NormalizationForm.FormKC), "[\u2010\u2011\u2012\u2013\u2014\u2015\u2212\uFE58\uFE63\uFF0D]", "-");

        // 표의 계좌번호 칸 정리: 숫자만 남겨요. 숫자 외 글자가 있으면 그대로 둬서 오류로 보여 줘요.
        public static string NormalizeAccount(string s)
        {
            string t = Regex.Replace(NormalizeText(s), @"[\s-]", "");
            return Regex.IsMatch(t, "^[0-9]+$") ? t : (s ?? "").Trim();
        }
        public static bool IsAccountDigits(string s) => Regex.IsMatch(s ?? "", "^[0-9]{8,16}$");
        const string U = "[0-9영공일이삼사오육칠팔구십백천]+";
        static readonly Regex AmountUnits = new Regex(
            "(" + U + @"\s*억(?:\s*" + U + @"\s*만)?(?:\s*" + U + @"\s*원?)?|" + U + @"\s*만(?:\s*" + U + @"\s*원?)?|" + U + @"\s*원)");

        public static bool IsBankName(string s) => s != null && Array.IndexOf(BankNames, s) >= 0;

        static bool IsLatin(char c) => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');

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
            {
                int at = z.IndexOf(a.Key, StringComparison.Ordinal);
                // 영문 별칭(KB, NH, SC, LS 등)은 영어 단어 속 글자(else, img 등)와 헷갈리지 않게 앞뒤가 영문자가 아닐 때만
                while (at >= 0 && IsLatin(a.Key[0]) && ((at > 0 && IsLatin(z[at - 1])) || (at + a.Key.Length < z.Length && IsLatin(z[at + a.Key.Length]))))
                    at = z.IndexOf(a.Key, at + 1, StringComparison.Ordinal);
                if (at >= 0) return a.Value;
            }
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

        // 한 줄의 계좌번호 후보 (8~16자리). 날짜(2026-11-17, 20261209)·금액(15000000원)은 빼요.
        public static List<(string Digits, string Matched, bool Hyphen)> AccountCandidates(string text)
        {
            var list = new List<(string, string, bool)>();
            foreach (Match m in AccountFind.Matches(text))
            {
                string v = m.Groups[1].Value;
                if (Regex.IsMatch(v, "^(?:19|20)[0-9]{2}-[0-9]{1,2}-[0-9]{1,2}$")) continue;
                string digits = v.Replace("-", "");
                if (digits.Length < 8 || digits.Length > 16 || DateDigits.IsMatch(digits)) continue;
                list.Add((digits, v, v.Contains("-")));
            }
            if (list.Count == 0)
                foreach (Match m in SpacedAccountFind.Matches(text))
                {
                    // 뒤에 단위 없는 금액이 붙어도 계좌에 넣지 않게, 3묶음부터 늘려 가며 10~14자리가 되는 곳에서 끊어요.
                    string[] groups = m.Groups[1].Value.Split(' ');
                    for (int k = 3; k <= groups.Length; k++)
                    {
                        string digits = string.Concat(groups.Take(k));
                        if (digits.Length > 14) break;
                        if (digits.Length >= 10) { list.Add((digits, string.Join(" ", groups.Take(k)), true)); break; }
                    }
                }
            return list;
        }

        // 후보가 여럿이면 하이픈이 있는 것 → 긴 것 순으로 골라요 (단위 없는 금액을 계좌로 읽지 않게).
        public static string FindAccount(string text, out string matched)
        {
            matched = "";
            var best = AccountCandidates(text).OrderByDescending(c => c.Hyphen).ThenByDescending(c => c.Digits.Length).FirstOrDefault();
            if (best.Digits == null) return "";
            matched = best.Matched;
            return best.Digits;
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
        // 차량번호를 정하는 데 쓰는 위치: 문단(빈 줄로 나뉨)·줄 번호, 같은 줄에 있던 차량번호
        public int Para, FirstLine = -1, LastLine = -1;
        public string SamePlate = "";
        public bool FromTable;
        public bool Empty => Bank.Length == 0 && Account.Length == 0 && Amount.Length == 0;
        public bool HasKey => Bank.Length > 0 || Account.Length > 0;
    }

    static class TextParser
    {
        static readonly Regex Holder = new Regex(@"(?:예금주명?|받는\s*분|수취인|성명|이름)\s*[:：]?\s*(?<name>(?:\(주\)|㈜)?[가-힣A-Za-z]{0,20}(?:\(주\)|㈜)?)");
        static string RemoveHolder(string line) =>
            Holder.Replace(line, m => Rules.BankOf(m.Groups["name"].Value).Length > 0 ? " " + m.Groups["name"].Value : " ");
        // 계좌로 읽으면 안 되는 번호가 있는 줄 (은행 이름이 같이 있으면 계좌로 봐요)
        static readonly Regex NotAccountLine = new Regex(@"연락처|전화|휴대폰|핸드폰|폰번호|\bHP\b|\btel\b|사업자|등록번호|주문번호|접수번호|예약번호|차대번호|카드번호", RegexOptions.IgnoreCase);
        // 주소·장소 줄에서는 은행 이름을 찾지 않아요 (예: "출발지: 부산")
        static readonly Regex PlaceLine = new Regex(@"출발|도착|주소|위치|픽업|반납|탁송지|지점|단지|공단|로\s*[0-9]|길\s*[0-9]|[시군구동읍면]\s");
        // 금액만 있는 줄 ("50만원", "금액: 500,000원")
        static readonly Regex AmountOnly = new Regex(@"^(?:(?:입금|송금|이체|지급)?(?:금액|액)|합계|총액|비용)?\s*[:：]?\s*₩?\s*[0-9영공일이삼사오육칠팔구십백천만억,\s]+원?(?:정)?$");

        static string CleanLine(string s)
        {
            s = s.Trim();
            s = Regex.Replace(s, @"^>\s*", "");
            s = Regex.Replace(s, @"^(?:[-*]\s+|[•·▶►▪◦]\s*|\(?[0-9]{1,2}[.)]\s+)", "");
            return s.Trim();
        }

        // 한 줄에 계좌가 둘 이상이면 '/', '|', ';', ', ' 기준으로 나눠요.
        static int SureAccounts(string text) => Rules.AccountCandidates(text).Count(c => c.Hyphen || c.Digits.Length >= 10);

        static IEnumerable<string> SplitMulti(string line)
        {
            if (line.Contains("\t") || SureAccounts(Rules.PlateFind.Replace(line, " ")) < 2) return new[] { line };
            var parts = Regex.Split(line, @"\s*[/|;]\s*|,\s+|\s{2,}").Where(p => p.Trim().Length > 0).ToList();
            return parts.Count(p => SureAccounts(p) > 0) >= 2 ? parts : new List<string> { line };
        }

        static void Flush(Item cur, List<Item> list)
        {
            if (cur.HasKey) list.Add(cur);   // 금액만 있는 줄은 건으로 만들지 않아요
        }

        // 차량번호 정하기
        //  1) 같은 줄에 있으면 그 번호
        //  2) 글 전체에 차량번호가 하나뿐이면 모든 건에 (한 차량 건을 여러 계좌로 보낼 때)
        //  3) 같은 문단 안: 번호가 건보다 먼저 나오는 글이면 바로 위 번호, 건이 먼저 나오는 글이면 바로 아래 번호
        //  4) 번호만 있는 문단(제목) 아래 문단들은 그 번호
        //  5) 정할 수 없으면 비워 둬요 (표에서 "차량번호 없음"으로 보여 줘요)
        static void AssignPlates(List<Item> items, List<(int Para, int Line, string Plate)> plates)
        {
            var distinct = plates.Select(p => p.Plate).Distinct().ToList();
            var parasWithItems = new HashSet<int>(items.Where(i => !i.FromTable).Select(i => i.Para));
            foreach (var it in items)
            {
                if (it.FromTable || it.Plate.Length > 0) continue;
                if (it.SamePlate.Length > 0) { it.Plate = it.SamePlate; continue; }
                if (distinct.Count == 0) continue;
                if (distinct.Count == 1) { it.Plate = distinct[0]; continue; }

                var inPara = plates.Where(p => p.Para == it.Para).OrderBy(p => p.Line).ToList();
                if (inPara.Count > 0)
                {
                    int firstItem = items.Where(i => !i.FromTable && i.Para == it.Para).Min(i => i.FirstLine);
                    bool platesAfter = firstItem < inPara[0].Line;
                    var hit = platesAfter
                        ? inPara.Where(p => p.Line >= it.FirstLine).Select(p => p.Plate).FirstOrDefault()
                        : inPara.Where(p => p.Line <= it.LastLine).Select(p => p.Plate).LastOrDefault();
                    it.Plate = hit ?? "";
                    continue;
                }
                var header = plates.Where(p => p.Para < it.Para).OrderBy(p => p.Line).LastOrDefault();
                if (header.Plate != null && !parasWithItems.Contains(header.Para)) it.Plate = header.Plate;
            }
        }

        // 엑셀에서 복사한 행(탭 구분) 또는 Slack·메모 원문을 읽어요.
        public static List<Item> Parse(string text)
        {
            var list = new List<Item>();
            if (string.IsNullOrEmpty(text)) return list;
            var cur = new Item();
            var plates = new List<(int Para, int Line, string Plate)>();
            int lineNo = -1, para = 0;

            foreach (string rawLine in Rules.NormalizeText(text).Replace("\r", "").Split('\n').SelectMany(SplitMulti))
            {
                lineNo++;
                if (rawLine.Trim().Length == 0) { para++; continue; }
                if (rawLine.Contains("\t"))                         // 표 형식
                {
                    Flush(cur, list); cur = new Item();
                    string[] c = rawLine.Split('\t');
                    if (c[0].Contains("입금은행") || c[0].Contains("은행명") || !Regex.IsMatch(rawLine, "[0-9]")) continue;   // 머리글
                    var it = new Item { FromTable = true, Para = para, FirstLine = lineNo, LastLine = lineNo };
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
                l = RemoveHolder(l).Trim();   // 예금주 이름은 빼고 같은 줄의 은행·계좌·금액은 읽어요
                if (l.Length == 0) continue;
                if (Regex.IsMatch(l, @"^(?:총\s*)?(?:합계|총액|총\s*금액|총\s*[0-9]+\s*건)")) continue;   // 합계 줄은 어느 건의 금액도 아니에요

                string rest = l;
                string plate = Rules.FindPlate(l);
                if (plate.Length > 0) { plates.Add((para, lineNo, plate)); rest = Rules.PlateFind.Replace(rest, " "); }

                string bankHere = Rules.BankOf(rest);
                if (NotAccountLine.IsMatch(rest) && bankHere.Length == 0 && !rest.Contains("계좌")) continue;

                bool numberOnly = Regex.IsMatch(rest.Trim(), "^[0-9][0-9,]*\\s*원?$");
                string matched = "";
                string acc = numberOnly && cur.Account.Length > 0 && cur.Amount.Length == 0 ? "" : Rules.FindAccount(rest, out matched);
                if (acc.Length > 0) rest = rest.Replace(matched, " ");
                bool saysBank = Regex.IsMatch(rest, "은행|뱅크|금고|신협|우체국|증권");
                string bank = rest.Length < 35 && (acc.Length > 0 || saysBank || !PlaceLine.IsMatch(rest)) ? Rules.BankOf(rest) : "";

                // 이미 채운 칸이 또 나오면 다음 건이에요 (계좌 다음 줄에 은행이 와도 같은 건으로 봐요).
                if ((bank.Length > 0 && cur.Bank.Length > 0) || (acc.Length > 0 && cur.Account.Length > 0))
                {
                    Flush(cur, list); cur = new Item();
                }
                bool touched = false;
                if (bank.Length > 0) { cur.Bank = bank; touched = true; }
                if (acc.Length > 0) { cur.Account = acc; touched = true; }

                long a = Rules.ParseAmount(rest);
                if (a <= 0 && (bank.Length > 0 || acc.Length > 0)) a = Rules.SingleNumber(rest);
                bool amountLine = AmountOnly.IsMatch(rest.Trim());
                if (a > 0 && cur.Amount.Length == 0 && (cur.Bank.Length > 0 || cur.Account.Length > 0 || amountLine))
                {
                    cur.Amount = a.ToString(); touched = true;
                }
                if (touched)
                {
                    if (cur.FirstLine < 0) { cur.FirstLine = lineNo; cur.Para = para; }
                    cur.LastLine = lineNo;
                    if (plate.Length > 0) cur.SamePlate = plate;
                }

                if (cur.Bank.Length > 0 && cur.Account.Length > 0 && cur.Amount.Length > 0)
                {
                    Flush(cur, list); cur = new Item();
                }
            }
            Flush(cur, list);
            AssignPlates(list, plates);
            return list;
        }
    }
}
