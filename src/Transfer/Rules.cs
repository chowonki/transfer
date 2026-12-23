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
            // 같은 별칭은 먼저 넣은 뜻만 남겨요 (예: "KB"는 국민)
            var seen = new HashSet<string>();
            return list.Where(a => seen.Add(a.Key)).OrderByDescending(a => a.Key.Length).ToList();
        }

        // 차량번호: 앞 두 글자는 지역 이름일 때만 ("서울12가3456"), 가운데 글자는 번호판에 쓰는 글자만 ("000원2026"은 아니에요)
        const string PlateLetter = "[가나다라마거너더러머버서어저고노도로모보소오조구누두루무부수우주아바사자배하허호육공해국합]";
        const string PlateRegion = "(?:서울|부산|대구|인천|광주|대전|울산|세종|경기|강원|충북|충남|전북|전남|경북|경남|제주)";
        public static readonly Regex PlateFind = new Regex(@"(?<![0-9,가-힣])((?:\d{2,3}\s*" + PlateLetter + @"\s*\d{4})|(?:" + PlateRegion + @"\s*\d{2}\s*" + PlateLetter + @"\s*\d{4}))(?![0-9가-힣])");
        public static readonly Regex PlateFull = new Regex(@"^(?:[가-힣]{2})?\d{2,3}[가-힣]\d{4}$");
        // 숫자 뒤에 금액 단위(원·만·억)가 오면 계좌가 아니라 금액이에요. 단, "원석"·"만수"처럼 이름이 이어지면 계좌예요.
        const string NotAmountAfter = @"(?!\s*[원만억](?:[^가-힣]|$|[정입이요씩을은짜만원으에도까임의가]))";
        static readonly Regex AccountFind = new Regex(@"(?<![\d-])(\d[\d-]{6,}\d)(?![\d-])" + NotAmountAfter, RegexOptions.ECMAScript);
        // "3333 01 1234567"처럼 공백으로 나눈 계좌 (하이픈 계좌가 없을 때만). 새마을금고처럼 끝 묶음이 한 자리일 수도 있어요.
        // 날짜·시각·전화번호(12/9, 14:30, 010-…)나 쉼표 금액(1,500,000)의 앞 숫자는 묶음으로 넣지 않아요.
        static readonly Regex SpacedAccountFind = new Regex(@"(?<![0-9])([0-9]{2,6}(?: [0-9]{2,8}){2,4}(?: [0-9])?)(?![0-9]|[-/:.,][0-9])" + NotAmountAfter, RegexOptions.ECMAScript);
        // 은행 계좌번호를 띄어 쓴 묶음 모양 (하이픈 자리 그대로). 이 모양과 맞으면 10자리가 넘어도 끝 묶음까지 계좌로 봐요.
        //  3-2-6(국민·SC) 3-3-6(신한·케이·신협) 6-2-6(국민·농협·우체국) 4-3-6(우리) 3-6-5(하나) 3-4-4-2(농협·부산)
        //  3-6-2-3(기업) 4-2-7(카카오뱅크) 4-4-4(토스뱅크) 4-4-4-1(새마을금고) 3-2-6-1(대구·수협) 3-2-7(경남)
        static readonly HashSet<string> SpacedAccountShapes = new HashSet<string>
        {
            "3-2-6", "3-3-6", "6-2-6", "4-3-6", "3-6-5", "3-4-4-2", "3-6-2-3", "4-2-7", "4-4-4", "4-4-4-1", "3-2-6-1", "3-2-7",
        };
        // 계좌 끝 묶음 뒤가 금액·대수면 그 묶음은 계좌가 아니에요 ("… 150 000원", "… 3대")
        static readonly Regex SpacedTailNotAccount = new Regex(@"^[1-9][0-9]{0,2}(?: [0-9]{3})+\s*[원만억천]|^[0-9]+\s*[원만억천]|^[0-9]+\s*(?:대|건|번|차|명|개|일|시|분|월|년|호|층|동|박|회|톤|키로)(?![가-힣])|^[0-9]+\s*(?:km|%)", RegexOptions.IgnoreCase);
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
        const string Particles = "원정입이요씩을은짜으에도까임의";
        // 억·만 뒤의 나머지: '원'으로 끝나거나("3만 5000원"), 숫자로 시작해 천·백·십으로 끝날 때("3만5천")만 금액에 붙여요.
        // 뒤에 온 다른 말·숫자("50만 2대", "35만 이체")를 금액으로 붙이지 않으려는 거예요.
        const string Tail = @"(?:\s*" + U + @"\s*원|\s*[0-9]+[0-9천백십]*(?<=[천백십])(?=$|[^0-9가-힣]|[" + Particles + "]))?";
        static readonly Regex AmountUnits = new Regex(
            "(" + U + @"\s*억(?:\s*" + U + @"\s*만)?" + Tail + "|" + U + @"\s*만" + Tail + "|" + U + @"\s*원)");
        const string CountUnit = @"(?:(?:대|건|번|차|명|개|일|시|분|월|년|호|층|동|박|회|키로)(?![가-힣])|km|%)";
        // 억·만 바로 뒤에 금액의 나머지인지 알 수 없는 숫자가 남았어요: "15만 1234", "3만 5000", "5만 오천", "5만 이천 도착"
        static readonly Regex UnclearTail = new Regex(
            @"^\s*(?:[0-9]+(?!\s*" + CountUnit + @")|[일이삼사오육칠팔구]?[천백십](?:[일이삼사오육칠팔구]?[백십])*(?=$|[^가-힣]|[" + Particles + "]))");
        // 한글 숫자로 시작하는 금액이 낱말 속에 있으면 금액이 아니에요: "신입사원"(사원), "이원희"(이원), "이만수"(이만)
        static List<Match> AmountUnitMatches(string s) =>
            AmountUnits.Matches(s).Cast<Match>().Where(m =>
            {
                if (char.IsDigit(m.Value[0])) return true;
                int end = m.Index + m.Length;
                if (m.Index > 0 && IsHangul(s[m.Index - 1])) return false;
                return end >= s.Length || !IsHangul(s[end]) || (Particles + "만").IndexOf(s[end]) >= 0;
            }).ToList();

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

        // ── 원문 한 줄에서 은행 찾기 (BankOf보다 엄격해요) ──
        // 은행 이름이 다른 낱말·회사 이름의 일부이거나, 일반 낱말·지명과 같은 이름이 문장 속에 있으면 은행으로 보지 않아요.
        //   "하나캐피탈", "신한카드", "삼성화재", "카카오T", "SK렌터카", "KB손보", "자신한테", "센텀시티", "부산역"
        //   "우리 회사 차량", "하나 더 있어요", "대신 보내 주세요", "출발 부산", "토스로 송금"

        // 은행 이름 바로 뒤에 붙여 써도 되는 말: 은행·증권 같은 말, 조사
        static readonly Regex GluedTail = new Regex(@"^(?:은행|뱅크|증권|금융|투자|저축은행|금고|중앙회|계좌|통장|지점|(?:으로|로|에서|에|이요|요|입니다|이에요|예요|이고|이며|은|는|이|가|의|도|만)(?![가-힣a-z]))");
        // 바로 뒤(띄어 써도)에 오면 은행이 아닌 회사·서비스 이름이 되는 말
        static readonly Regex OtherCompanyTail = new Regex(@"^(?:카드|캐피탈|캐피털|생명|화재|손해보험|손보|보험|해상|라이프|렌터카|렌트카|렌탈|리스|오토|모터스|모빌리티|택시|대리|내비|네비|맵|톡|페이|엔카|차차차|주유소|충전소|에너지|오일|텔레콤|전자|물산|건설|중공업|자동차|문고|택배|자산운용|운용|지주|홀딩스|그룹|연금|병원|빌딩|타워|공항|터미널|하나로|마트|t(?![a-z]))");
        // 은행이라는 근거가 되는 말 (띄어 써도). "우리 통장·우리 계좌"는 '우리 회사 통장'일 수 있어서 근거로 보지 않아요.
        static readonly Regex BankWordTail = new Regex(@"^(?:은행|뱅크|증권|금융|투자|저축은행|금고|중앙회)");
        // 공백을 사이에 두고 이어 써도 은행 이름 한 덩어리로 보는 뒷부분 ("카카오 뱅크", "하나 증권", "SC 제일")
        static readonly Regex SplitTail = new Regex(@"^(?:은행|뱅크|증권|금융|투자|금고|저축|중앙회|제일|씨티|조합)");
        // 앞에 지역 이름을 붙여 쓰는 은행 ("남양주농협", "OO새마을금고", "SBI저축은행")
        static readonly Regex PrefixedOk = new Regex(@"(?:농협|축협|신협|수협|금고|저축은행|조합|우체국)$");
        // 그 자체로 은행·증권사임이 분명한 이름. 나머지(우리·하나·대신·부산·토스·카카오·KB·SK 등)는 근거가 있어야 은행으로 봐요.
        static readonly Regex ClearKey = new Regex(@"은행|뱅크|증권|금고|투자|금융|조합|중앙회|농협|신협|수협|^(?:국민|신한|카뱅|케뱅|씨티|한국씨티|kb국민|ibk기업|keb하나|mg새마을|bnk부산|bnk경남|sc제일|jp모간|jp모건|hsbc|유안타)$");
        // 은행 이름만 있는 줄인지 볼 때 지우는 말
        static readonly Regex BankLineFiller = new Regex(@"(?:입금|받는|수취|송금)?\s*은행\s*명?|계좌(?:번호)?|금액|입금|[0-9영공일이삼사오육칠팔구십백천만억,원₩]+|[^가-힣a-z]+");

        static bool IsHangul(char c) => c >= '가' && c <= '힣';
        static bool IsLetter(char c) => IsHangul(c) || IsLatin(c);

        // accountAt: 같은 줄에서 계좌번호(전화번호 모양이 아닌)가 시작하는 위치, 없으면 -1.
        //  - 계좌번호가 있으면 일반 낱말과 겹치는 이름도 은행으로 보고, 계좌번호 바로 앞(없으면 바로 뒤)의 이름을 골라요.
        //    ("서울→대구 KB 123-…"는 국민, "현대차 그랜저 우리 1002-…"는 우리)
        //  - 없으면 분명한 이름 → 긴 이름 → 앞에 나온 이름 순으로 골라요.
        public static string FindBank(string text, int accountAt)
        {
            if (string.IsNullOrWhiteSpace(text)) return "";
            string t = text.ToLowerInvariant();
            var map = new List<int>();
            var zb = new StringBuilder();
            for (int i = 0; i < t.Length; i++)
                if (!char.IsWhiteSpace(t[i])) { zb.Append(t[i]); map.Add(i); }
            string z = zb.ToString();

            var found = new List<(string Bank, bool Clear, int KeyLen, int Start, int End)>();
            foreach (var a in Aliases)
            {
                bool clear = ClearKey.IsMatch(a.Key);
                for (int at = z.IndexOf(a.Key, StringComparison.Ordinal); at >= 0; at = z.IndexOf(a.Key, at + 1, StringComparison.Ordinal))
                    if (BankAt(t, map, at, a.Key, clear, accountAt >= 0))
                        found.Add((a.Value, clear, a.Key.Length, map[at], map[at + a.Key.Length - 1] + 1));
            }
            if (found.Count == 0) return "";
            if (accountAt >= 0)
            {
                // "부산 도착 110-… 신한은행"처럼 분명한 은행 이름이 있으면 지명·일반 낱말과 겹치는 이름은 빼요.
                if (found.Any(f => f.Clear)) found = found.Where(f => f.Clear).ToList();
                var before = found.Where(f => f.End <= accountAt).OrderByDescending(f => f.End).ThenByDescending(f => f.KeyLen).ToList();
                if (before.Count > 0) return before[0].Bank;
                return found.OrderBy(f => f.Start).ThenByDescending(f => f.KeyLen).First().Bank;
            }
            return found.OrderByDescending(f => f.Clear).ThenByDescending(f => f.KeyLen).ThenBy(f => f.Start).First().Bank;
        }

        static bool BankAt(string t, List<int> map, int at, string key, bool clear, bool accountOnLine)
        {
            int start = map[at], end = map[at + key.Length - 1] + 1;   // 원래 글에서의 위치 [start, end)
            // 이름 중간의 공백은 "카카오 뱅크", "BNK 경남"처럼 나눠 쓴 경우만
            for (int i = start + 1; i < end; i++)
            {
                if (!char.IsWhiteSpace(t[i]) || char.IsWhiteSpace(t[i - 1])) continue;
                int next = i; while (next < end && char.IsWhiteSpace(t[next])) next++;
                bool scriptChange = IsLatin(t[i - 1]) != IsLatin(t[next]);
                if (!scriptChange && !SplitTail.IsMatch(t.Substring(next, end - next))) return false;
            }
            // 앞: 같은 글자 종류가 붙어 있으면 다른 낱말의 일부예요 ("자신한테", "센텀시티", "300KB"). 지역 이름을 붙이는 농협·금고 등은 괜찮아요.
            if (start > 0)
            {
                char p = t[start - 1];
                bool latinKey = IsLatin(key[0]);
                if (latinKey ? (IsLatin(p) || char.IsDigit(p)) : (IsHangul(p) && !PrefixedOk.IsMatch(key))) return false;
            }
            // 뒤: 글자가 붙어 있으면 은행·증권 같은 말이나 조사만 ("국민은행", "신한으로")
            string after = t.Substring(end);
            if (after.Length > 0 && IsLetter(after[0]) && !GluedTail.IsMatch(after)) return false;
            string next1 = after.TrimStart();
            if (OtherCompanyTail.IsMatch(next1)) return false;
            if (clear) return true;
            // 일반 낱말·지명과 같은 이름: 은행이라는 말이 뒤따르거나, 같은 줄에 계좌번호가 있거나, 줄에 은행 이름만 있을 때
            if (BankWordTail.IsMatch(next1) || accountOnLine) return true;
            string others = t.Substring(0, start) + " " + after;
            return !BankLineFiller.Replace(others, "").Any(IsLetter);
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

        // 계좌가 아닐 때가 많은 번호 (약한 후보): 전화·대표번호, 사업자번호(123-45-67890), 날짜+시각, 하이픈 없는 8~9자리 숫자.
        // 같은 줄에 은행·"계좌"가 있거나, 은행 다음 줄에 번호만 있을 때만 계좌로 봐요 (평생계좌 "카카오뱅크 010-1234-5678").
        static readonly Regex PhoneLike = new Regex(@"^(?:01[016789]-?[0-9]{3,4}-?[0-9]{4}|0(?:2|[3-6][1-5])-?[0-9]{3,4}-?[0-9]{4}|0(?:70|50[0-9]?)-?[0-9]{3,4}-?[0-9]{4}|1[5-9][0-9]{2}-?[0-9]{4})$");
        static readonly Regex BizNumber = new Regex(@"^[0-9]{3}-[0-9]{2}-[0-9]{5}$");
        static readonly Regex DateTimeDigits = new Regex(@"^(?:19|20)[0-9]{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12][0-9]|3[01])(?:[01][0-9]|2[0-3])[0-5][0-9](?:[0-5][0-9])?$");
        static bool IsWeak(string matched, string digits)
        {
            string v = Regex.Replace(matched, @"\s+", "-");
            return PhoneLike.IsMatch(v) || BizNumber.IsMatch(v) || DateTimeDigits.IsMatch(digits) || (!v.Contains("-") && digits.Length <= 9);
        }

        // 영문자에 붙은 번호(L2026-0012345, ORD20261209)는 계좌가 아니에요. 붙여 쓴 영문 은행 이름("KB123-45-678901")은 괜찮아요.
        static bool LatinIdPrefix(string text, int at)
        {
            int i = at;
            while (i > 0 && IsLatin(text[i - 1])) i--;
            if (i == at) return false;
            string word = text.Substring(i, at - i).ToLowerInvariant();
            return !Aliases.Any(a => a.Key == word);
        }

        // 계좌 바로 앞·뒤에 띄어 쓴 0만 있는 묶음("000 2072212345670", "207 22 1234567 000")은 계좌의 일부예요 (경남은행 등).
        // 뒤 묶음 다음에 금액 단위가 오면("… 000원") 붙이지 않아요. 합쳐서 16자리를 넘으면 붙이지 않아요.
        static readonly Regex ZeroGroup = new Regex("^0{1,4}$");
        static readonly Regex ZeroGroupBefore = new Regex(@"(?<![0-9-])0{1,4} $");
        static readonly Regex ZeroGroupAfter = new Regex(@"^ 0{1,4}(?![0-9])(?!\s*[원만억천])");
        static (string V, int At) WithZeroGroups(string text, string v, int at)
        {
            int digits = Regex.Replace(v, "[ -]", "").Length;
            var b = ZeroGroupBefore.Match(text.Substring(0, at));
            if (b.Success && digits + b.Length - 1 <= 16) { v = b.Value + v; at = b.Index; digits += b.Length - 1; }
            var a = ZeroGroupAfter.Match(text.Substring(at + v.Length));
            if (a.Success && digits + a.Length - 1 <= 16) v += a.Value;
            return (v, at);
        }

        // 공백 계좌의 묶음 수: 은행 계좌 모양과 맞는 가장 긴 묶음 수 (없으면 0). 끝 묶음 뒤가 금액·대수면 거기서 멈춰요.
        static int ShapedTake(string text, string[] groups, int start)
        {
            int take = 0;
            for (int k = 3; k <= groups.Length; k++)
            {
                int groupAt = start + string.Join(" ", groups.Take(k - 1)).Length + 1;   // k번째 묶음의 위치
                if (k > 3 && SpacedTailNotAccount.IsMatch(text.Substring(groupAt))) break;
                if (SpacedAccountShapes.Contains(string.Join("-", groups.Take(k).Select(g => g.Length)))) take = k;
            }
            return take;
        }

        // 모양을 모르는 공백 계좌: 3묶음부터 늘려 가며 10~14자리가 되는 곳에서 끊어요 (뒤의 단위 없는 금액을 넣지 않게).
        static int PlainTake(string[] groups)
        {
            for (int k = 3; k <= groups.Length; k++)
            {
                int n = string.Concat(groups.Take(k)).Length;
                if (n > 14) return 0;
                if (n >= 10) return k;
            }
            return 0;
        }

        // 한 줄의 계좌번호 후보 (8~16자리). 날짜(2026-11-17, 20261209)·금액(15000000원)은 빼요. At은 줄에서의 위치예요.
        public static List<(string Digits, string Matched, bool Hyphen, bool Weak, int At)> AccountCandidates(string text)
        {
            var list = new List<(string, string, bool, bool, int)>();
            foreach (Match m in AccountFind.Matches(text))
            {
                string v = m.Groups[1].Value;
                if (Regex.IsMatch(v, "^(?:19|20)[0-9]{2}-[0-9]{1,2}-[0-9]{1,2}$")) continue;
                string digits = v.Replace("-", "");
                if (digits.Length < 8 || digits.Length > 16 || DateDigits.IsMatch(digits) || LatinIdPrefix(text, m.Groups[1].Index)) continue;
                var z = WithZeroGroups(text, v, m.Groups[1].Index);
                list.Add((Regex.Replace(z.V, "[ -]", ""), z.V, v.Contains("-"), IsWeak(v, digits), z.At));
            }
            if (!list.Any(c => !c.Item4))   // 계좌다운 하이픈 번호가 없을 때만 (전화번호만 있어도 찾아봐요)
                foreach (Match m in SpacedAccountFind.Matches(text))
                {
                    // 은행 계좌 모양이면 끝 묶음까지 넣어요 ("352 1234 5678 03" → 13자리, 끝의 03이 빠지지 않게).
                    // 맨 앞이 0만 있는 묶음이면("000 207 22 1234567") 그 묶음을 뺀 모양도 봐요. 뺀 묶음은 아래에서 다시 붙여요.
                    //  모양 → (맨 앞 0 묶음을 뺀) 모양 → 10~14자리 → (뺀) 10~14자리 순으로 골라요.
                    string[] all = m.Groups[1].Value.Split(' ');
                    bool canSkip = all.Length >= 4 && ZeroGroup.IsMatch(all[0]);
                    string[] groups = all;
                    int start = m.Groups[1].Index, take = 0;
                    for (int pass = 0; pass < 4 && take == 0; pass++)
                    {
                        bool skip = pass % 2 == 1;
                        if (skip && !canSkip) continue;
                        groups = skip ? all.Skip(1).ToArray() : all;
                        start = m.Groups[1].Index + (skip ? all[0].Length + 1 : 0);
                        take = pass < 2 ? ShapedTake(text, groups, start) : PlainTake(groups);
                    }
                    if (take == 0 || LatinIdPrefix(text, start)) continue;
                    string sv = string.Join(" ", groups.Take(take)), sd = sv.Replace(" ", "");
                    var sz = WithZeroGroups(text, sv, start);
                    list.Add((sz.V.Replace(" ", ""), sz.V, true, IsWeak(sv, sd), sz.At));
                }
            return list;
        }

        // 후보가 여럿이면 계좌다운 것 → 하이픈이 있는 것 → 긴 것 순으로 골라요 (단위 없는 금액·전화번호를 계좌로 읽지 않게).
        // allowWeak가 아니면 전화번호 모양 같은 약한 후보는 계좌로 보지 않아요.
        public static (string Digits, string Matched, bool Hyphen, bool Weak, int At) BestAccount(string text, bool allowWeak) =>
            AccountCandidates(text).Where(c => allowWeak || !c.Weak)
                .OrderBy(c => c.Weak).ThenByDescending(c => c.Hyphen).ThenByDescending(c => c.Digits.Length).FirstOrDefault();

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
            var ms = AmountUnitMatches(s);
            if (ms.Count == 0)
            {
                var money = Regex.Match(s, @"(?:금액|입금금액|송금액|이체금액|지급액|비용|주유비|총액|합계)\s*[:：]?\s*(\d{1,12})(?!\d)");
                if (money.Success) return long.Parse(money.Groups[1].Value);
                var plain = Regex.Match(s, @"^\s*(\d{1,12})\s*$");
                return plain.Success ? long.Parse(plain.Groups[1].Value) : 0;
            }
            if (ms.Count != 1) return 0;

            string token = Regex.Replace(ms[0].Groups[1].Value, @"\s", "");
            bool won = token.EndsWith("원");
            if (won) token = token.Substring(0, token.Length - 1);
            // 금액인지 알 수 없는 숫자가 바로 뒤에 남으면 짐작하지 않고 오류로 보여 줘요.
            if (!won && UnclearTail.IsMatch(s.Substring(ms[0].Index + ms[0].Length))) return 0;
            // "1억5천"은 1억 5천만일 수도, 1억 5천 원일 수도 있어서 금액으로 보지 않아요 ("1억 5천만", "1억 5천원"으로 써요).
            if (!won && token.Contains("억") && !token.Contains("만") && !token.EndsWith("억")) return 0;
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
        //  - 단위가 붙은 금액을 못 읽은 줄이면 숫자만 떼어 쓰지 않아요 ("35만원" → 35원이 되지 않게)
        //  - 대수·건수·날짜(3대, 2건, 9일), 영문자에 붙은 번호(GV80, K5, 520d), 0으로 시작하는 번호는 빼요
        //  - 1,000원보다 작거나 연도처럼 보이면(1990~2039) 금액으로 보지 않아요
        public static long SingleNumber(string s)
        {
            if (AmountUnitMatches(s).Count > 0) return 0;
            string t = Regex.Replace(s.Replace(",", ""), @"[0-9]+\s*(?:(?:대|건|번|차|명|개|일|시|분|월|년|호|층|동|박|회|키로)(?![가-힣])|km|%)", " ");
            var ms = Regex.Matches(t, @"(?<![0-9A-Za-z])[0-9]{1,12}(?![0-9A-Za-z])");
            if (ms.Count != 1 || ms[0].Value[0] == '0') return 0;
            long v = long.Parse(ms[0].Value);
            return v >= 1000 && !(v >= 1990 && v <= 2039) ? v : 0;   // 연도(2026)도 금액이 아니에요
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
        // WeakAccount: 전화번호 모양 번호를 계좌로 넣었어요 → 다음 줄에 진짜 계좌가 오면 바꿔요.
        // EarlyAmount: 은행·계좌보다 먼저 나온 금액이에요 → 은행·계좌 줄에 금액이 따로 있으면 그걸 써요.
        public bool WeakAccount, EarlyAmount;
        public bool Empty => Bank.Length == 0 && Account.Length == 0 && Amount.Length == 0;
        // 이체로 볼 수 있는 건: 계좌가 있거나, 은행과 금액이 함께 있을 때.
        public bool LooksLikeTransfer => Account.Length > 0 || (Bank.Length > 0 && Amount.Length > 0);
    }

    static class TextParser
    {
        static readonly Regex Holder = new Regex(@"(?:예금주명?|받는\s*분|수취인|성명|이름)\s*[:：]?\s*(?<name>(?:\(주\)|㈜)?[가-힣A-Za-z]{0,20}(?:\(주\)|㈜)?)");
        // 예금주 이름은 지워요. 이름 자리에 은행이 쓰여 있으면("이름 국민") 남겨요. "김하나"·"이유진"·"동해기업"은 이름이에요.
        static string RemoveHolder(string line) =>
            Holder.Replace(line, m => Rules.FindBank(m.Groups["name"].Value, -1).Length > 0 ? " " + m.Groups["name"].Value : " ");
        // 계좌로 읽으면 안 되는 번호가 있는 줄 (은행 이름이 같이 있으면 계좌로 봐요)
        static readonly Regex NotAccountLine = new Regex(@"연락처|전화|휴대폰|핸드폰|폰번호|\bHP\b|\btel\b|사업자|등록번호|주문번호|접수번호|예약번호|차대번호|카드번호", RegexOptions.IgnoreCase);
        // 계좌가 아닌 번호의 이름 (계약번호·사고번호·배차 번호·송장 등, "계좌번호"는 빼고): 같은 줄에 은행이 없으면 번호를 계좌로 보지 않아요. 금액은 읽어요.
        static readonly Regex NotAccountLabel = new Regex(@"(?<=[가-힣A-Za-z]\s*)(?<!(?:계좌|통장)\s*)번호|송장|고객센터|콜센터", RegexOptions.IgnoreCase);
        // 연락처를 뜻하는 말: 이런 줄의 전화번호 모양 번호는 은행 이름이 있어도 계좌로 보지 않아요 ("신한은행 콜센터 1577-8000")
        static readonly Regex ContactWord = new Regex(@"연락|전화|휴대폰|핸드폰|핸폰|폰번호|\bhp\b|h\.p|\btel\b|문의|팩스|\bfax\b|☎|콜센터|고객센터|대표\s*번호|사업자", RegexOptions.IgnoreCase);
        // 장소를 밝힌 줄: 같은 줄에 계좌가 없으면 은행 이름을 찾지 않아요 ("출발지: 부산", "픽업: 국민은행 여의도본점 앞", "서울→부산")
        static readonly Regex PlaceLabel = new Regex(@"출발|도착|주소|위치|픽업|반납|탁송지|상차|하차|경유|→|->");
        // 주소처럼 보이는 줄: "은행·뱅크" 같은 말이 없으면 은행 이름을 찾지 않아요 ("국민은행 강남지점"은 은행으로 봐요)
        static readonly Regex PlaceWord = new Regex(@"지점|단지|공단|로\s*[0-9]|길\s*[0-9]|[시군구동읍면]\s");
        // 금액만 있는 줄 ("50만원", "금액: 500,000원", "탁송비 15만원", "기사 일당 15만원")
        static readonly Regex AmountOnly = new Regex(@"^(?:(?:[가-힣]+\s+)?[가-힣]{0,6}(?:비|금|료|값|임|당)|(?:입금|송금|이체|지급)?(?:금액|액)|합계|총액|비용)?\s*(?:은|는)?\s*[:：]?\s*₩?\s*[0-9영공일이삼사오육칠팔구십백천만억,\s]+원?(?:정)?$");
        // 합계 줄은 어느 건의 금액도 아니에요 ("합계 63만원", "→ 합계 63만원", "소계")
        static readonly Regex TotalLine = new Regex(@"^[^가-힣A-Za-z0-9]*(?:총\s*)?(?:합계|총액|총\s*금액|총\s*[0-9]+\s*건|소계|총계)");
        // 카카오톡·슬랙에서 복사할 때 붙는 이름·시각 ("[김배차] [오후 2:30] ", "2026년 12월 9일 오후 2:30, 김배차 : ")와 이모지 코드(:pray:)
        static readonly Regex ChatPrefix = new Regex(@"^(?:\[[^\[\]]{1,20}\]\s*)?\[(?:오전|오후)\s*[0-9]{1,2}:[0-9]{2}\]\s*|^(?:[0-9]{4}년\s*[0-9]{1,2}월\s*[0-9]{1,2}일|[0-9]{4}\.\s*[0-9]{1,2}\.\s*[0-9]{1,2}\.?)\s*(?:오전|오후)?\s*[0-9]{1,2}:[0-9]{2}(?::[0-9]{2})?\s*,\s*[^:,]{1,20}?\s*:\s*");
        static readonly Regex EmojiCode = new Regex(@":[a-z][a-z0-9_+\-]{1,30}:");
        static readonly Regex Url = new Regex(@"https?://\S+|www\.\S+", RegexOptions.IgnoreCase);

        static string CleanLine(string s)
        {
            s = s.Trim();
            s = Regex.Replace(s, @"^>\s*", "");
            s = ChatPrefix.Replace(s, "");
            s = EmojiCode.Replace(s, " ");
            s = Url.Replace(s, " ");   // 링크는 지우고 같은 줄의 은행·계좌·금액은 읽어요
            s = Regex.Replace(s.Trim(), @"^(?:[-*]\s+|[•·▶►▪◦]\s*|\(?[0-9]{1,2}[.)]\s+)", "");
            return s.Trim();
        }

        // 금액을 읽기 전에 금액이 아닌 숫자를 지워요: 날짜(2026-12-18, 2026. 12. 9., 12/9), 하이픈 번호(전화·사업자·접수번호), 시각(14:30), " - " 구분선.
        // 은행·계좌가 있는 줄이면 맨 앞의 순번("1 국민 …")도 지워요.
        static string AmountText(string s, bool keyLine)
        {
            s = Regex.Replace(s, @"(?:19|20)[0-9]{2}\s*(?:[-./]|년)\s*[0-9]{1,2}\s*(?:[-./]|월)\s*[0-9]{1,2}\s*(?:일|\.)?", " ");
            s = Regex.Replace(s, @"(?<![0-9])[0-9]+(?:-[0-9]+)+(?![0-9])", " ");
            s = Regex.Replace(s, @"(?<![0-9])[0-9]{1,2}:[0-9]{2}(?::[0-9]{2})?(?![0-9])", " ");
            s = Regex.Replace(s, @"(?<![0-9.,/])(?:1[0-2]|0?[1-9])\s*/\s*(?:3[01]|[12][0-9]|0?[1-9])(?![0-9/])", " ");
            s = Regex.Replace(s, @"(?:^|\s)[-–—~]+(?=\s)", " ");
            if (keyLine) s = Regex.Replace(s, @"^\s*[0-9]{1,3}\s+(?=[가-힣A-Za-z])(?![만원억천백])", " ");
            return s;
        }

        // 한 줄에 계좌가 둘 이상이면 '/', '|', ';', '→', ', ' 기준으로 나눠요.
        static int SureAccounts(string text) => Rules.AccountCandidates(text).Count(c => c.Hyphen || c.Digits.Length >= 10);

        static IEnumerable<string> SplitMulti(string line)
        {
            if (line.Contains("\t") || SureAccounts(Rules.PlateFind.Replace(line, " ")) < 2) return new[] { line };
            var parts = Regex.Split(line, @"\s*(?:[/|;]|→|->|⇒)\s*|,\s+|\s{2,}").Where(p => p.Trim().Length > 0).ToList();
            return parts.Count(p => SureAccounts(p) > 0) >= 2 ? parts : new List<string> { line };
        }

        // 이체로 볼 수 있는 것만 건으로 만들어요. 은행 이름만 나온 글("하나캐피탈 반납 건")이나 금액만 있는 줄은 건으로 만들지 않아요.
        static void Flush(Item cur, List<Item> list)
        {
            if (cur.LooksLikeTransfer) list.Add(cur);
        }

        // 엑셀 표의 은행 칸
        static string TableBank(string cell)
        {
            if (Rules.IsBankName(cell)) return cell;
            string b = Rules.FindBank(cell, -1);
            return b.Length > 0 ? b : Rules.BankOf(cell);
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
                    string[] c = rawLine.Split('\t').Select(x => x.Trim().Trim('"').Trim()).ToArray();
                    if (c[0].Contains("입금은행") || c[0].Contains("은행명") || !Regex.IsMatch(rawLine, "[0-9]")) continue;   // 머리글
                    // 앞에 순번·날짜 같은 열이 하나 더 있으면 한 칸 밀어서 읽어요 ("1	국민	123…	350000")
                    int o = c.Length > 2 && Rules.FindBank(c[0], -1).Length == 0 && !Rules.IsBankName(c[0])
                        && (Rules.IsBankName(c[1]) || Rules.FindBank(c[1], -1).Length > 0) ? 1 : 0;
                    var it = new Item { FromTable = true, Para = para, FirstLine = lineNo, LastLine = lineNo };
                    it.Bank = TableBank(c[o]);
                    if (c.Length > o + 1) it.Account = c[o + 1];
                    if (c.Length > o + 2) it.Amount = c[o + 2];
                    if (c.Length > o + 3) it.OutMemo = c[o + 3];
                    if (c.Length > o + 4) it.InMemo = c[o + 4];
                    string p = it.OutMemo == null ? "" : Regex.Replace(it.OutMemo, @"\s", "");
                    if (Rules.PlateFull.IsMatch(p)) it.Plate = p;
                    // 계좌 칸에 숫자가 있거나, 은행과 금액이 있는 행만 (머리글·합계·비용 내역 행은 빼요)
                    if (Regex.IsMatch(it.Account, "[0-9]") || (it.Bank.Length > 0 && it.Amount.Length > 0)) list.Add(it);
                    continue;
                }

                string l = CleanLine(rawLine);
                if (l.Length == 0) continue;
                l = RemoveHolder(l).Trim();   // 예금주 이름은 빼고 같은 줄의 은행·계좌·금액은 읽어요
                if (l.Length == 0 || TotalLine.IsMatch(l)) continue;

                string rest = l;
                string plate = Rules.FindPlate(l);
                if (plate.Length > 0) { plates.Add((para, lineNo, plate)); rest = Rules.PlateFind.Replace(rest, " "); }

                // 은행: 계좌번호가 있으면 그 바로 앞의 은행 이름. 계약번호·송장 같은 번호만 있고 은행이 없는 줄이면 번호를 계좌로 보지 않아요.
                string bankHere = Rules.FindBank(rest, -1);
                bool refNumberLine = NotAccountLabel.IsMatch(rest) && bankHere.Length == 0;
                var strong = refNumberLine ? default : Rules.BestAccount(rest, false);
                if (strong.Digits != null) bankHere = Rules.FindBank(rest, strong.At);
                if (NotAccountLine.IsMatch(rest) && bankHere.Length == 0 && !rest.Contains("계좌")) continue;

                // 전화번호 모양 같은 약한 번호는 연락처 줄이 아니고, 같은 줄에 은행이 있거나 "계좌: 010-…"처럼 계좌라고만 쓴 줄,
                // 또는 은행 다음 줄에 번호만 있을 때만 계좌로 봐요.
                bool allowWeak = !refNumberLine && !ContactWord.IsMatch(rest)
                    && (bankHere.Length > 0 || AccountWordOnly(rest)
                        || (!Regex.IsMatch(rest, "[가-힣A-Za-z]") && cur.Bank.Length > 0 && cur.Account.Length == 0));
                bool numberOnly = Regex.IsMatch(rest.Trim(), "^[0-9][0-9,]*\\s*원?$");
                var found = refNumberLine || (numberOnly && cur.Account.Length > 0 && cur.Amount.Length == 0) ? default : Rules.BestAccount(rest, allowWeak);
                string acc = found.Digits ?? "";
                if (acc.Length > 0) rest = rest.Replace(found.Matched, " ");
                bool saysBank = Regex.IsMatch(rest, "은행|뱅크|금고|신협|우체국|증권");
                string bank = acc.Length > 0 ? bankHere
                    : rest.Length < 35 && !PlaceLabel.IsMatch(rest) && (saysBank || !PlaceWord.IsMatch(rest)) ? bankHere : "";

                // 이미 채운 칸이 또 나오면 다음 건이에요 (계좌 다음 줄에 은행이 와도 같은 건으로 봐요).
                //  - 같은 은행 이름을 다시 쓴 줄("(신한은행 김민수)")은 같은 건이에요.
                //  - 전화번호 모양 번호를 계좌로 넣었는데 진짜 계좌가 오면 바꿔요.
                bool nextByBank = bank.Length > 0 && cur.Bank.Length > 0 && !(bank == cur.Bank && acc.Length == 0);
                bool nextByAccount = acc.Length > 0 && cur.Account.Length > 0 && !(cur.WeakAccount && !found.Weak && (bank.Length == 0 || bank == cur.Bank));
                if (nextByBank || nextByAccount)
                {
                    Flush(cur, list); cur = new Item();
                }
                bool touched = false;
                if (bank.Length > 0) { cur.Bank = bank; touched = true; }
                if (acc.Length > 0) { cur.Account = acc; cur.WeakAccount = found.Weak; touched = true; }

                bool keyLine = bank.Length > 0 || acc.Length > 0;
                string amountText = AmountText(rest, keyLine);
                long a = Rules.ParseAmount(amountText);
                bool guessed = false;   // 단위 없는 숫자 하나를 금액으로 짐작했어요
                if (a <= 0 && keyLine) { a = Rules.SingleNumber(amountText); guessed = a > 0; }
                bool amountLine = AmountOnly.IsMatch(amountText.Trim());
                if (a > 0 && (cur.Amount.Length == 0 || (cur.EarlyAmount && keyLine && !guessed)) && (cur.Bank.Length > 0 || cur.Account.Length > 0 || amountLine))
                {
                    cur.Amount = a.ToString();
                    cur.EarlyAmount = cur.Bank.Length == 0 && cur.Account.Length == 0;
                    touched = true;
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

        // "계좌 010-1234-5678", "평생계좌: 010-…"처럼 번호와 '계좌'라는 말만 있는 줄
        static bool AccountWordOnly(string line) =>
            Regex.IsMatch(line, "계좌|통장")
            && !Regex.Replace(line, @"(?:평생|입금|받는|기사님?|본인)?\s*(?:계좌|통장)\s*(?:번호)?", "").Any(ch => (ch >= '가' && ch <= '힣') || (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z'));
    }
}
