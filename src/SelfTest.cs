// HanaTransfer --selftest <결과 폴더> : 규칙·텍스트 해석·엑셀 쓰기를 확인해요. 실패 건수를 종료 코드로 돌려줘요.
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;

namespace HanaTransfer
{
    static class SelfTest
    {
        static readonly StringBuilder Log = new StringBuilder();
        static int failures;

        static void Expect(bool ok, string what)
        {
            Log.AppendLine((ok ? "ok   " : "FAIL ") + what);
            if (!ok) failures++;
        }
        static void Eq(object actual, object expected, string what)
        {
            bool ok = Equals(actual, expected);
            Expect(ok, ok ? what : $"{what} (값 {actual}, 기대 {expected})");
        }

        public static int Run(string outDir)
        {
            Directory.CreateDirectory(outDir);
            try
            {
                Eq(Rules.BankNames.Length, Rules.BankCodes.Length, "은행 이름·코드 수");
                Eq(Rules.CodeOf("카카오뱅크"), "090", "은행 코드");
                Eq(Rules.BankOf("KB국민은행"), "국민", "은행 별칭");
                Eq(Rules.BankOf("카뱅"), "카카오뱅크", "은행 줄임말");

                Eq(Rules.ParseAmount("150만"), 1_500_000L, "금액: 150만");
                Eq(Rules.ParseAmount("1억5천만원"), 150_000_000L, "금액: 1억5천만원");
                Eq(Rules.ParseAmount("3만5천원"), 35_000L, "금액: 3만5천원");
                Eq(Rules.ParseAmount("1,500,000"), 1_500_000L, "금액: 쉼표");
                Eq(Rules.ParseAmount("천만원"), 10_000_000L, "금액: 천만원");
                Eq(Rules.ParseAmount("35,00원"), 0L, "금액: 쉼표 위치 오류 거절");
                Eq(Rules.ParseAmount("3.5억"), 0L, "금액: 소수 거절");
                Eq(Rules.ParseAmount("-35000원"), 0L, "금액: 음수 거절");
                Eq(Rules.AmountText(1_500_000), "150만원", "금액 글: 만원");
                Eq(Rules.AmountText(1_234_567), "1,234,567원", "금액 글: 원");

                var items = TextParser.Parse("12가3456 탁송 건\n2026-11-17 14:30\n국민은행\n123-45-678901\n예금주 : 홍길동\n1억 2천만원\n\n"
                    + "신한 110-123-456789 35만원\n카카오뱅크 3333-01-1234567 1,500,000\n- 하나 123456789012\n금액: 50000");
                Eq(items.Count, 4, "원문에서 찾은 건수");
                if (items.Count == 4)
                {
                    Expect(items[0].Bank == "국민" && items[0].Account == "12345678901" && items[0].Amount == "120000000" && items[0].Plate == "12가3456", "1건: 국민 · 1억2천만 · 차량번호");
                    Expect(items[1].Bank == "신한" && items[1].Account == "110123456789" && items[1].Amount == "350000", "2건: 한 줄 형식");
                    Expect(items[2].Bank == "카카오뱅크" && items[2].Amount == "1500000", "3건: 단위 없는 금액");
                    Expect(items[3].Bank == "하나" && items[3].Account == "123456789012" && items[3].Amount == "50000", "4건: 다음 줄 금액");
                }
                // 계좌 인식: 실제로 자주 오는 표기들 (은행 계좌 금액)
                var accountCases = new (string Name, string Text, string Want)[]
                {
                    ("공백으로 나눈 계좌", "국민 123 45 678901 50만원", "국민 12345678901 500000"),
                    ("특수 하이픈(‐)", "신한 110\u2010123\u2010456789 30만원", "신한 110123456789 300000"),
                    ("전각 숫자", "우리 １００２-１２３-４５６７８９ 10만원", "우리 1002123456789 100000"),
                    ("계좌 다음 줄에 은행", "123-45-678901\n국민은행\n50만원", "국민 12345678901 500000"),
                    ("금액이 먼저", "50만원\n국민\n123-45-678901", "국민 12345678901 500000"),
                    ("예금주와 같은 줄", "예금주 홍길동 국민 123-45-678901 50만원", "국민 12345678901 500000"),
                    ("번호 목록", "1. 국민 123-45-678901 500000\n2) 신한 110-123-456789 300000", "국민 12345678901 500000|신한 110123456789 300000"),
                    ("한 줄에 두 건", "국민 123-45-678901 50만원 / 신한 110-123-456789 30만원", "국민 12345678901 500000|신한 110123456789 300000"),
                    ("연락처가 섞임", "국민 123-45-678901\n연락처 010-1234-5678\n50만원", "국민 12345678901 500000"),
                    ("날짜 숫자", "20261209 탁송비\n국민 123-45-678901 50만원", "국민 12345678901 500000"),
                    ("출발지에 은행 이름", "신한\n출발지: 부산 해운대구\n110-123-456789 30만원", "신한 110123456789 300000"),
                    ("단위 없는 금액이 계좌 앞", "15000000 신한 110123456789", "신한 110123456789 15000000"),
                    ("괄호 계좌", "신한(110-123-456789) 30만원", "신한 110123456789 300000"),
                    ("항목 이름 표기", "은행: 국민\n계좌번호: 123-45-678901\n금액: 500,000원", "국민 12345678901 500000"),
                    ("합계 줄은 금액이 아님", "국민 123-45-678901\n합계 1,500,000원", "국민 12345678901 "),
                    ("평생계좌(휴대폰 번호)", "카카오뱅크 010-1234-5678 5만원", "카카오뱅크 01012345678 50000"),
                    ("이름 다음에 은행", "이름 국민 123-45-678901 50만원", "국민 12345678901 500000"),
                    ("받는분 다음에 은행", "받는분: 신한 110-123-456789 30만원", "신한 110123456789 300000"),
                    ("공백 계좌 + 단위 없는 금액", "국민 123 45 678901 50000", "국민 12345678901 50000"),
                    ("두 칸 띄우고 큰 금액", "신한 110123456789  15000000", "신한 110123456789 15000000"),
                    ("다음 줄 단위 없는 큰 금액", "신한 110123456789\n15000000", "신한 110123456789 15000000"),
                    ("KB만 쓰면 국민은행", "KB 123-45-678901 50만원", "국민 12345678901 500000"),
                    ("토스만 쓰면 토스뱅크", "토스 1000-1234-5678 5만원", "토스뱅크 100012345678 50000"),
                    ("카카오만 쓰면 카카오뱅크", "카카오 3333-01-1234567 5만원", "카카오뱅크 3333011234567 50000"),
                    ("NH만 쓰면 농협", "NH 302-1234-5678-91 5만원", "농협 3021234567891 50000"),
                    ("KB증권은 증권", "KB증권 12345678901 50만원", "KB 12345678901 500000"),
                    ("토스증권은 증권", "토스증권 12345678901 5만원", "토스 12345678901 50000"),
                    ("별표·가운뎃점 목록", "* 국민 123-45-678901 50만원\n· 신한 110-123-456789 30만원", "국민 12345678901 500000|신한 110123456789 300000"),
                    ("슬랙 서식", "*국민* `123-45-678901` 50만원", "국민 12345678901 500000"),
                    ("엑셀 머리글", "은행\t계좌\t금액\n국민\t123-45-678901\t500000", "국민 123-45-678901 500000"),
                    ("주소 단어(산업단지)", "국민 123-45-678901 50만원\n반월산업단지 앞", "국민 12345678901 500000"),
                    ("영어 단어 속 글자(else)", "else 국민 123-45-678901 5만원", "국민 12345678901 50000"),
                    ("지점 줄 다음 계좌", "국민은행 강남지점\n123-45-678901\n5만원", "국민 12345678901 50000"),
                    ("출발지 다음 은행·계좌", "출발지: 대구 수성구\n우리 1002-123-456789 3만원", "우리 1002123456789 30000"),
                };
                foreach (var c in accountCases)
                {
                    string got = string.Join("|", TextParser.Parse(c.Text).Select(i => $"{i.Bank} {i.Account} {i.Amount}"));
                    Eq(got, c.Want, "계좌 인식: " + c.Name);
                }
                Expect(Rules.IsSecurities("KB") && Rules.IsSecurities("토스") && !Rules.IsSecurities("국민") && !Rules.IsSecurities("토스뱅크"), "증권사 구분");
                // 차량번호: 차량마다 따로
                var plateCases = new (string Name, string Text, string Want)[]
                {
                    ("하나뿐이면 모든 건", "12가3456 탁송 건\n국민 123-45-678901 5만원\n신한 110-123-456789 3만원", "12가3456|12가3456"),
                    ("번호가 먼저 (빈 줄 없음)", "12가3456\n국민 123-45-678901 5만원\n34나5678\n신한 110-123-456789 3만원", "12가3456|34나5678"),
                    ("건이 먼저, 번호가 뒤", "국민 123-45-678901 5만원\n12가3456\n신한 110-123-456789 3만원\n34나5678", "12가3456|34나5678"),
                    ("같은 줄", "국민 123-45-678901 5만원 12가3456\n신한 110-123-456789 3만원 34나5678", "12가3456|34나5678"),
                    ("문단마다", "12가3456\n국민 123-45-678901\n5만원\n\n34나5678\n신한 110-123-456789\n3만원", "12가3456|34나5678"),
                    ("제목 문단 아래", "12가3456\n\n국민 123-45-678901 5만원\n\n34나5678\n\n신한 110-123-456789 3만원", "12가3456|34나5678"),
                    ("한 차량 두 계좌 + 다른 차량", "12가3456\n국민 123-45-678901 5만원\n우리 1002-123-456789 2만원\n34나5678\n신한 110-123-456789 3만원", "12가3456|12가3456|34나5678"),
                    ("정할 수 없으면 비움", "12가3456 국민 123-45-678901 5만원\n\n신한 110-123-456789 3만원\n\n34나5678 하나 123456789012 1만원", "12가3456||34나5678"),
                };
                foreach (var c in plateCases)
                    Eq(string.Join("|", TextParser.Parse(c.Text).Select(i => i.Plate)), c.Want, "차량번호: " + c.Name);

                Eq(Rules.NormalizeAccount("１２３‐４５-６７８９０１"), "12345678901", "표 계좌 칸: 전각·특수 하이픈 정리");
                Expect(!Rules.IsAccountDigits("１２３４５６７８９０１"), "표 계좌 칸: 전각 숫자는 오류");

                var rows = TextParser.Parse("입금은행\t입금계좌번호\t입금액\t출금통장표시\t입금통장표시\n농협\t3021234567891\t1000000\t34나5678\t홍길동");
                Expect(rows.Count == 1 && rows[0].Bank == "농협" && rows[0].Plate == "34나5678" && rows[0].InMemo == "홍길동", "엑셀 행 붙여넣기");

                string name = Rules.FileName(new[] { ("12가3456", 150_000_000L), ("12가3456", 0L), ("", 20_000L) }, new DateTime(2026, 12, 8, 9, 5, 0));
                Eq(name, "하나은행_다계좌이체_20261208_0905_12가3456_15,000만원_번호없음_2만원.xlsx", "파일명 규칙");
                string many = Rules.FileName(new[] { ("11가1111", 10_000L), ("22가2222", 10_000L), ("33가3333", 10_000L), ("44가4444", 15_000L) }, new DateTime(2026, 12, 8, 9, 5, 0));
                Eq(many, "하나은행_다계좌이체_20261208_0905_11가1111외3대_총45,000원.xlsx", "파일명: 4대 이상");

                string path = Path.Combine(outDir, "시험.xlsx");
                Xlsx.Write(path, new List<string[]>
                {
                    new[] { "입금은행", "입금계좌번호", "입금액(원)", "출금통장표시", "입금통장표시", "CMS코드" },
                    new[] { "국민", "0012345678", "100000000", "12가3456", "a<b&c", "" },
                });
                using (var zip = ZipFile.OpenRead(path))
                {
                    string sheet = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml").Open(), Encoding.UTF8).ReadToEnd();
                    Expect(sheet.Contains("<c r=\"C2\"><v>100000000</v></c>"), "엑셀: 금액은 숫자");
                    Expect(sheet.Contains("<t>0012345678</t>"), "엑셀: 계좌번호 앞 0 보존");
                    Expect(sheet.Contains("a&lt;b&amp;c"), "엑셀: 특수문자 처리");
                    string wb = new StreamReader(zip.GetEntry("xl/workbook.xml").Open(), Encoding.UTF8).ReadToEnd();
                    Expect(wb.Contains("name=\"이체검토\""), "엑셀: 시트 이름");
                }

                // 작업 보관: 암호화 → 복원
                var work = new List<WorkRow>
                {
                    new WorkRow { Bank = "국민", Account = "0012345678", Amount = "100,000,000", Plate = "12가3456", OutMemo = "12가3456", InMemo = "탭\t메모", Group = "g3" },
                    new WorkRow { Bank = "", Account = "", Amount = "", Plate = "", OutMemo = "", InMemo = "" },
                };
                byte[] sealedWork = Store.Protect(Store.Serialize(work));
                Expect(!Encoding.UTF8.GetString(sealedWork).Contains("0012345678"), "작업 보관: 계좌번호가 그대로 남지 않음");
                var back = Store.Deserialize(Store.Unprotect(sealedWork));
                Expect(back.Count == 2 && back[0].Account == "0012345678" && back[0].Group == "g3" && back[0].InMemo == "탭 메모" && back[1].Group == null, "작업 보관: 복원");

                // 저장한 이체 기록: 지문만 남고 7일이 지나면 지워져요
                string fp = Store.Fingerprint("국민", "0012345678", 100_000_000);
                Expect(fp.Length == 24 && !fp.Contains("0012345678"), "이체 지문: 계좌번호가 드러나지 않음");
                Expect(fp != Store.Fingerprint("국민", "0012345678", 100_000_001) && fp != Store.Fingerprint("신한", "0012345678", 100_000_000), "이체 지문: 금액·은행이 다르면 다름");
                var today = new DateTime(2026, 12, 8);
                var hist = Store.ParseHistory("2026-12-01\told\n2026-12-02\tkeep\n2026-12-07\t" + fp + "\n2026-12-03\t" + fp + "\n깨진 줄", today);
                Expect(!hist.ContainsKey("old") && hist.ContainsKey("keep") && hist[fp] == new DateTime(2026, 12, 7), "이체 기록: 7일 보관·최근 날짜");
                Expect(Store.ParseHistory(Store.FormatHistory(hist), today).Count == 2, "이체 기록: 다시 읽기");
            }
            catch (Exception ex) { Expect(false, "예외: " + ex); }
            Log.AppendLine($"실패 {failures}건");
            File.WriteAllText(Path.Combine(outDir, "selftest.log"), Log.ToString(), new UTF8Encoding(false));
            return failures;
        }
    }
}
