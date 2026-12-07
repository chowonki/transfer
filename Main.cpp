// 하나은행 다계좌이체 파일 생성기 (C++/CLI WinForms, .NET Framework 4.8)
// WorkTool 웹판(transfer.html)의 규칙을 그대로 따라요.
//  - 엑셀 열: 입금은행 | 입금계좌번호 | 입금액(원) | 출금통장표시 | 입금통장표시 | CMS코드
//  - 1억 초과 금액은 1억씩 + 나머지로 자동 분할 (최대 100건)
//  - 파일명: 하나은행_다계좌이체_YYYYMMDD_HHMM_차량번호_금액.xlsx

using namespace System;
using namespace System::Collections::Generic;
using namespace System::Drawing;
using namespace System::Globalization;
using namespace System::IO;
using namespace System::IO::Compression;
using namespace System::Security;
using namespace System::Text;
using namespace System::Text::RegularExpressions;
using namespace System::Windows::Forms;

namespace HanaTransfer {

// ───────────────────────────── 규칙 ─────────────────────────────
ref class Rules abstract sealed {
public:
    literal Int64 LIMIT = 100000000LL;   // 1억
    literal int MAX_ROWS = 100;

    static array<String^>^ BankNames;    // 하나은행 다계좌이체 코드표 이름
    static array<String^>^ BankCodes;
    static List<KeyValuePair<String^, String^>>^ Aliases;
    static Regex^ PlateFind;
    static Regex^ PlateFull;
    static Regex^ AccountFind;
    static Regex^ AmountUnits;

    static Rules() {
        BankNames = gcnew array<String^>{
            L"하나", L"국민", L"신한", L"우리", L"농협", L"기업", L"산업", L"수협", L"SC제일", L"한국씨티",
            L"iM뱅크(대구)", L"부산", L"경남", L"광주", L"전북", L"제주",
            L"카카오뱅크", L"케이뱅크", L"토스뱅크",
            L"새마을금고", L"신협", L"우체국", L"저축", L"산림조합",
            L"도이치뱅크", L"중국", L"중국건설", L"중국공상", L"BNP파리바", L"BOA", L"HSBC", L"JP모간",
            L"교보", L"다올투자", L"대신", L"메리츠", L"미래에셋", L"부국", L"삼성", L"상상인", L"신영", L"신한투자",
            L"아이엠", L"우리투자", L"유안타", L"유진", L"카카오페이", L"케이프", L"키움", L"토스", L"하나증권",
            L"한국투자", L"한화투자", L"현대차", L"BNK투자", L"DB", L"IBK투자", L"KB", L"LS", L"NH투자", L"SK" };
        BankCodes = gcnew array<String^>{
            L"081", L"004", L"088", L"020", L"011", L"003", L"002", L"007", L"023", L"027",
            L"031", L"032", L"039", L"034", L"037", L"035",
            L"090", L"089", L"092",
            L"045", L"048", L"071", L"050", L"064",
            L"055", L"063", L"067", L"062", L"061", L"060", L"054", L"057",
            L"261", L"227", L"267", L"287", L"238", L"290", L"240", L"221", L"291", L"278",
            L"262", L"294", L"209", L"280", L"288", L"292", L"264", L"271", L"270",
            L"243", L"269", L"263", L"224", L"279", L"225", L"218", L"265", L"247", L"266" };

        // 별칭 → 코드표 이름 (긴 별칭부터 맞춰요)
        array<String^>^ raw = gcnew array<String^>{
            L"하나은행", L"하나", L"KEB하나", L"하나", L"국민은행", L"국민", L"KB국민", L"국민", L"국민", L"국민",
            L"신한은행", L"신한", L"신한", L"신한", L"우리은행", L"우리", L"우리", L"우리",
            L"농협은행", L"농협", L"지역농협", L"농협", L"단위농협", L"농협", L"농축협", L"농협", L"NH농협", L"농협", L"농협", L"농협",
            L"기업은행", L"기업", L"IBK기업", L"기업", L"기업", L"기업", L"산업은행", L"산업", L"KDB", L"산업", L"산업", L"산업",
            L"수협은행", L"수협", L"수협", L"수협", L"SC제일", L"SC제일", L"제일은행", L"SC제일", L"SC은행", L"SC제일",
            L"한국씨티", L"한국씨티", L"씨티", L"한국씨티", L"시티", L"한국씨티",
            L"iM뱅크", L"iM뱅크(대구)", L"아이엠뱅크", L"iM뱅크(대구)", L"대구은행", L"iM뱅크(대구)", L"대구", L"iM뱅크(대구)", L"DGB", L"iM뱅크(대구)",
            L"부산은행", L"부산", L"BNK부산", L"부산", L"부산", L"부산", L"경남은행", L"경남", L"BNK경남", L"경남", L"경남", L"경남",
            L"광주은행", L"광주", L"광주", L"광주", L"전북은행", L"전북", L"전북", L"전북", L"제주은행", L"제주", L"제주", L"제주",
            L"카카오뱅크", L"카카오뱅크", L"카뱅", L"카카오뱅크", L"케이뱅크", L"케이뱅크", L"K뱅크", L"케이뱅크", L"토스뱅크", L"토스뱅크",
            L"새마을금고", L"새마을금고", L"MG새마을", L"새마을금고", L"새마을", L"새마을금고", L"신협", L"신협", L"우체국", L"우체국",
            L"저축은행", L"저축", L"저축", L"저축", L"산림조합", L"산림조합",
            L"도이치", L"도이치뱅크", L"중국건설", L"중국건설", L"중국공상", L"중국공상", L"중국은행", L"중국", L"BNP", L"BNP파리바",
            L"뱅크오브아메리카", L"BOA", L"BOA", L"BOA", L"HSBC", L"HSBC", L"JP모간", L"JP모간", L"JP모건", L"JP모간",
            L"교보증권", L"교보", L"다올투자", L"다올투자", L"다올", L"다올투자", L"대신증권", L"대신", L"메리츠증권", L"메리츠", L"메리츠", L"메리츠",
            L"미래에셋", L"미래에셋", L"부국증권", L"부국", L"삼성증권", L"삼성", L"상상인증권", L"상상인", L"상상인", L"상상인", L"신영증권", L"신영",
            L"신한투자", L"신한투자", L"신한금융투자", L"신한투자", L"아이엠증권", L"아이엠", L"iM증권", L"아이엠", L"하이투자", L"아이엠",
            L"우리투자", L"우리투자", L"유안타", L"유안타", L"유진투자", L"유진", L"유진증권", L"유진", L"카카오페이증권", L"카카오페이",
            L"케이프투자", L"케이프", L"케이프", L"케이프", L"키움", L"키움", L"토스증권", L"토스", L"하나증권", L"하나증권", L"하나금융투자", L"하나증권",
            L"한국투자", L"한국투자", L"한투", L"한국투자", L"한화투자", L"한화투자", L"현대차증권", L"현대차", L"BNK투자", L"BNK투자",
            L"DB금융투자", L"DB", L"DB투자", L"DB", L"IBK투자", L"IBK투자", L"KB증권", L"KB", L"LS증권", L"LS", L"이베스트", L"LS",
            L"NH투자", L"NH투자", L"SK증권", L"SK" };
        Aliases = gcnew List<KeyValuePair<String^, String^>>();
        for (int i = 0; i + 1 < raw->Length; i += 2)
            Aliases->Add(KeyValuePair<String^, String^>(raw[i]->ToLowerInvariant(), raw[i + 1]));
        // 코드표 이름 자체도 그대로 인식 (예: "KB", "토스")
        for each (String^ n in BankNames)
            Aliases->Add(KeyValuePair<String^, String^>(n->ToLowerInvariant(), n));
        Aliases->Sort(gcnew Comparison<KeyValuePair<String^, String^>>(&Rules::LongerFirst));

        PlateFind = gcnew Regex(L"(?<![0-9가-힣])((?:\\d{2,3}\\s*[가-힣]\\s*\\d{4})|(?:[가-힣]{2}\\s*\\d{2}\\s*[가-힣]\\s*\\d{4}))(?![0-9가-힣])");
        PlateFull = gcnew Regex(L"^(?:[가-힣]{2})?\\d{2,3}[가-힣]\\d{4}$");
        AccountFind = gcnew Regex(L"(?<![\\d-])(\\d[\\d-]{6,}\\d)(?![\\d-])(?!\\s*[원만억천백])");
        String^ u = L"[0-9영공일이삼사오육칠팔구십백천]+";
        AmountUnits = gcnew Regex(L"(" + u + L"\\s*억(?:\\s*" + u + L"\\s*만)?(?:\\s*" + u + L"\\s*원?)?|"
                                  + u + L"\\s*만(?:\\s*" + u + L"\\s*원?)?|" + u + L"\\s*원)");
    }

    static int LongerFirst(KeyValuePair<String^, String^> a, KeyValuePair<String^, String^> b) {
        return b.Key->Length - a.Key->Length;
    }

    static bool IsBankName(String^ s) { return s != nullptr && Array::IndexOf(BankNames, s) >= 0; }

    static String^ CodeOf(String^ name) {
        int i = name == nullptr ? -1 : Array::IndexOf(BankNames, name);
        return i < 0 ? L"" : BankCodes[i];
    }

    static String^ BankOf(String^ text) {
        if (String::IsNullOrWhiteSpace(text)) return L"";
        String^ z = Regex::Replace(text, L"\\s", L"")->ToLowerInvariant();
        for each (KeyValuePair<String^, String^> a in Aliases)
            if (z->Contains(a.Key)) return a.Value;
        return L"";
    }

    // 한 줄에 차량번호가 딱 하나일 때만 돌려줘요.
    static String^ FindPlate(String^ text) {
        String^ found = L"";
        for each (Match^ m in PlateFind->Matches(text)) {
            String^ p = Regex::Replace(m->Groups[1]->Value, L"\\s", L"");
            if (found->Length && !String::Equals(found, p)) return L"";
            found = p;
        }
        return found;
    }

    // 8~16자리 계좌번호. 날짜(2026-11-17)·금액(15000000원)은 제외해요.
    static String^ FindAccount(String^ text, String^% matched) {
        matched = L"";
        for each (Match^ m in AccountFind->Matches(text)) {
            String^ v = m->Groups[1]->Value;
            if (Regex::IsMatch(v, L"^(?:19|20)\\d{2}-\\d{1,2}-\\d{1,2}$")) continue;
            String^ digits = v->Replace(L"-", L"");
            if (digits->Length < 8 || digits->Length > 16) continue;
            matched = v;
            return digits;
        }
        return L"";
    }

    // "1억 2천만원", "35만", "3만5천원", "1,500,000" → 원 단위 정수. 모르면 0.
    static bool ParseKoInt(String^ token, Int64% result) {
        token = token->Replace(L" ", L"")->Replace(L",", L"");
        if (token->Length == 0) return false;
        String^ ko = L"영공일이삼사오육칠팔구";
        Int64 sum = 0, pending = 0;
        bool hasPending = false, seen = false;
        for each (wchar_t ch in token) {
            int d = -1;
            if (ch >= L'0' && ch <= L'9') d = ch - L'0';
            else {
                int k = ko->IndexOf(ch);
                if (k >= 0) d = k < 2 ? 0 : k - 1;
            }
            if (d >= 0) {
                if (pending > 100000000000000LL) return false;
                pending = pending * 10 + d; hasPending = true; seen = true; continue;
            }
            Int64 unit = ch == L'십' ? 10 : ch == L'백' ? 100 : ch == L'천' ? 1000 : 0;
            if (unit == 0) return false;
            sum += (hasPending ? pending : 1) * unit;
            pending = 0; hasPending = false; seen = true;
        }
        if (!seen) return false;
        result = sum + pending;
        return true;
    }

    static Int64 ParseAmount(String^ input) {
        if (String::IsNullOrWhiteSpace(input)) return 0;
        String^ raw = input->Normalize(NormalizationForm::FormKC)->Replace(L" ", L" ");
        // 잘못 읽으면 엉뚱한 금액이 되는 표기(소수·음수·분수·쉼표 위치 오류)는 금액으로 보지 않아요.
        if (Regex::IsMatch(raw, L"\\d\\s*\\.\\s*\\d")) return 0;
        if (Regex::IsMatch(raw, L"[-−–]\\s*₩?\\s*[0-9영공일이삼사오육칠팔구십백천]")) return 0;
        if (Regex::IsMatch(raw, L"\\d\\s*/\\s*\\d|\\d[eE][+-]?\\d")) return 0;
        for each (Match^ m in Regex::Matches(raw, L"\\d[\\d,]*\\d"))
            if (m->Value->Contains(L",") && !Regex::IsMatch(m->Value, L"^\\d{1,3}(?:,\\d{3})+$")) return 0;

        String^ s = raw->Replace(L",", L"")->Replace(L"₩", L"");
        MatchCollection^ ms = AmountUnits->Matches(s);
        if (ms->Count == 0) {
            Match^ money = Regex::Match(s, L"(?:금액|입금금액|송금액|이체금액|지급액|비용|주유비|총액|합계)\\s*[:：]?\\s*(\\d{1,12})(?!\\d)");
            if (money->Success) return Int64::Parse(money->Groups[1]->Value);
            Match^ plain = Regex::Match(s, L"^\\s*(\\d{1,12})\\s*$");
            return plain->Success ? Int64::Parse(plain->Groups[1]->Value) : 0;
        }
        if (ms->Count != 1) return 0;

        String^ token = Regex::Replace(ms[0]->Groups[1]->Value, L"\\s", L"");
        if (token->EndsWith(L"원")) token = token->Substring(0, token->Length - 1);
        Int64 total = 0;
        array<wchar_t>^ units = gcnew array<wchar_t>{ L'억', L'만' };
        array<Int64>^ factors = gcnew array<Int64>{ 100000000LL, 10000LL };
        for (int i = 0; i < 2; ++i) {
            int at = token->IndexOf(units[i]);
            if (at < 0) continue;
            if (token->IndexOf(units[i], at + 1) >= 0) return 0;
            Int64 n = 0;
            if (!ParseKoInt(token->Substring(0, at), n)) return 0;
            total += n * factors[i];
            token = token->Substring(at + 1);
        }
        if (token->Length) {
            Int64 rest = 0;
            if (!ParseKoInt(token, rest)) return 0;
            total += rest;
        }
        return total > 0 && total < 1000000000000000LL ? total : 0;
    }

    // 은행·계좌가 같은 줄에 있을 때만: 숫자 덩어리가 딱 하나면 금액으로 봐요.
    static Int64 SingleNumber(String^ s) {
        MatchCollection^ ms = Regex::Matches(s->Replace(L",", L""), L"(?<!\\d)\\d{1,12}(?!\\d)");
        return ms->Count == 1 ? Int64::Parse(ms[0]->Value) : 0;
    }

    static String^ AmountText(Int64 v) {
        if (v > 0 && v % 10000 == 0) { Int64 man = v / 10000; return man.ToString(L"N0") + L"만원"; }
        return v.ToString(L"N0") + L"원";
    }

    static String^ CleanMemo(String^ s) {
        if (s == nullptr) return L"";
        s = Regex::Replace(s, L"[\\t\\r\\n]+", L" ");
        s = Regex::Replace(s, L"[\\u0000-\\u001F\\u007F\\uFFFE\\uFFFF]", L"");
        return s->Trim();
    }
};

// ──────────────────────────── 텍스트 해석 ────────────────────────────
ref class Item {
public:
    String^ Bank; String^ Account; String^ Amount; String^ Plate; String^ OutMemo; String^ InMemo;
    Item() : Bank(L""), Account(L""), Amount(L""), Plate(L""), OutMemo(nullptr), InMemo(nullptr) {}
    bool Empty() { return !Bank->Length && !Account->Length && !Amount->Length; }
};

ref class TextParser abstract sealed {
public:
    static String^ CleanLine(String^ s) {
        s = s->Trim();
        s = Regex::Replace(s, L"^>\\s*", L"");
        s = Regex::Replace(s, L"^(?:[-–]\\s+|•\\s*)", L"");
        return s->Trim();
    }

    static void Flush(Item^ cur, String^ lastPlate, List<Item^>^ list) {
        if (cur->Empty()) return;
        if (!cur->Plate->Length) cur->Plate = lastPlate;
        list->Add(cur);
    }

    // 엑셀에서 복사한 행(탭 구분) 또는 Slack·메모 원문을 읽어요.
    static List<Item^>^ Parse(String^ text) {
        List<Item^>^ list = gcnew List<Item^>();
        if (String::IsNullOrEmpty(text)) return list;
        Item^ cur = gcnew Item();
        String^ lastPlate = L"";

        for each (String^ rawLine in text->Replace(L"\r", L"")->Split(L'\n')) {
            if (rawLine->Contains(L"\t")) {                       // 표 형식
                Flush(cur, lastPlate, list); cur = gcnew Item();
                array<String^>^ c = rawLine->Split(L'\t');
                if (c[0]->Contains(L"입금은행") || c[0]->Contains(L"은행명")) continue;   // 머리글
                Item^ it = gcnew Item();
                String^ b = c[0]->Trim();
                it->Bank = Rules::IsBankName(b) ? b : Rules::BankOf(b);
                if (c->Length > 1) it->Account = c[1]->Trim();
                if (c->Length > 2) it->Amount = c[2]->Trim();
                if (c->Length > 3) it->OutMemo = c[3]->Trim();
                if (c->Length > 4) it->InMemo = c[4]->Trim();
                String^ p = it->OutMemo == nullptr ? L"" : Regex::Replace(it->OutMemo, L"\\s", L"");
                if (Rules::PlateFull->IsMatch(p)) it->Plate = p;
                if (!it->Empty()) list->Add(it);
                continue;
            }

            String^ l = CleanLine(rawLine);
            if (!l->Length) continue;
            if (Regex::IsMatch(l, L"https?://|www\\.", RegexOptions::IgnoreCase)) continue;
            if (Regex::IsMatch(l, L"^(?:예금주|예금주명|받는\\s*분|수취인|성명|이름)\\s*[:：]?")) continue;

            String^ rest = l;
            String^ plate = Rules::FindPlate(l);
            if (plate->Length) { lastPlate = plate; rest = Rules::PlateFind->Replace(rest, L" "); }

            String^ matched;
            String^ acc = Rules::FindAccount(rest, matched);
            if (acc->Length) rest = rest->Replace(matched, L" ");
            String^ bank = rest->Length < 35 ? Rules::BankOf(rest) : L"";

            if ((bank->Length || acc->Length) && cur->Account->Length) {   // 다음 건 시작
                Flush(cur, lastPlate, list); cur = gcnew Item();
            }
            if (bank->Length) cur->Bank = bank;
            if (acc->Length) cur->Account = acc;

            Int64 a = Rules::ParseAmount(rest);
            if (a <= 0 && (bank->Length || acc->Length)) a = Rules::SingleNumber(rest);
            if (a > 0 && !cur->Amount->Length && (cur->Bank->Length || cur->Account->Length))
                cur->Amount = a.ToString();

            if (cur->Bank->Length && cur->Account->Length && cur->Amount->Length) {
                Flush(cur, lastPlate, list); cur = gcnew Item();
            }
        }
        Flush(cur, lastPlate, list);
        return list;
    }
};

// ──────────────────────────── 엑셀 작성 ────────────────────────────
ref class Xlsx abstract sealed {
    static void Put(ZipArchive^ zip, String^ name, String^ content) {
        ZipArchiveEntry^ e = zip->CreateEntry(name, CompressionLevel::Optimal);
        StreamWriter^ w = gcnew StreamWriter(e->Open(), gcnew UTF8Encoding(false));
        try { w->Write(content); } finally { delete w; }
    }
    static String^ Esc(String^ s) { return SecurityElement::Escape(Rules::CleanMemo(s)); }
public:
    // rows[0]은 머리글. 2번째 열(C, 입금액)만 숫자로 적고 나머지는 글자로 적어요(계좌번호 앞 0 보존).
    static void Write(String^ path, List<array<String^>^>^ rows) {
        StringBuilder^ sb = gcnew StringBuilder();
        for (int i = 0; i < rows->Count; ++i) {
            sb->AppendFormat(L"<row r=\"{0}\">", i + 1);
            array<String^>^ r = rows[i];
            for (int j = 0; j < r->Length; ++j) {
                String^ addr = String::Format(L"{0}{1}", (wchar_t)(L'A' + j), i + 1);
                Int64 n;
                if (j == 2 && i > 0 && Int64::TryParse(r[j], n))
                    sb->AppendFormat(L"<c r=\"{0}\"><v>{1}</v></c>", addr, n);
                else
                    sb->AppendFormat(L"<c r=\"{0}\" t=\"inlineStr\"><is><t>{1}</t></is></c>", addr, Esc(r[j]));
            }
            sb->Append(L"</row>");
        }
        String^ head = L"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";
        String^ sheet = head + L"<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            L"<cols><col min=\"1\" max=\"1\" width=\"18\" customWidth=\"1\"/><col min=\"2\" max=\"2\" width=\"24\" customWidth=\"1\"/>"
            L"<col min=\"3\" max=\"3\" width=\"16\" customWidth=\"1\"/><col min=\"4\" max=\"6\" width=\"20\" customWidth=\"1\"/></cols>"
            L"<sheetData>" + sb->ToString() + L"</sheetData></worksheet>";

        String^ tmp = path + L".tmp";
        {
            FileStream^ fs = gcnew FileStream(tmp, FileMode::Create, FileAccess::Write);
            ZipArchive^ zip = gcnew ZipArchive(fs, ZipArchiveMode::Create);
            try {
                Put(zip, L"[Content_Types].xml", head + L"<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                    L"<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                    L"<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                    L"<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                    L"<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
                Put(zip, L"_rels/.rels", head + L"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    L"<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Put(zip, L"xl/workbook.xml", head + L"<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                    L"xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                    L"<sheets><sheet name=\"이체검토\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                Put(zip, L"xl/_rels/workbook.xml.rels", head + L"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    L"<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
                Put(zip, L"xl/worksheets/sheet1.xml", sheet);
            } finally {
                delete zip;   // fs도 함께 닫혀요
            }
        }
        if (File::Exists(path)) File::Delete(path);
        File::Move(tmp, path);
    }
};

// ──────────────────────────── 화면 ────────────────────────────
public ref class MainForm : public Form {
    literal int C_NO = 0;
    literal int C_BANK = 1;
    literal int C_ACC = 2;
    literal int C_AMT = 3;
    literal int C_PLATE = 4;
    literal int C_OUT = 5;
    literal int C_IN = 6;
    literal int C_STATE = 7;

    RichTextBox^ input;
    DataGridView^ grid;
    ToolStripStatusLabel^ summary;
    bool busy;
    bool pending;
    Button^ undoDelete;
    SortedDictionary<int, DataGridViewRow^>^ deletedRows = gcnew SortedDictionary<int, DataGridViewRow^>();
    int groupSeq;
    int errorCount, reviewCount;

public:
    MainForm() : busy(false), pending(false), groupSeq(0), errorCount(0), reviewCount(0) {
        Text = L"하나은행 이체파일 생성기";
        Font = gcnew System::Drawing::Font(L"맑은 고딕", 9.75f);
        AutoScaleMode = System::Windows::Forms::AutoScaleMode::Dpi;
        ClientSize = System::Drawing::Size(1100, 700);
        MinimumSize = System::Drawing::Size(820, 520);
        StartPosition = FormStartPosition::CenterScreen;
        try { this->Icon = System::Drawing::Icon::ExtractAssociatedIcon(Application::ExecutablePath); } catch (Exception^) {}
        BuildGrid();
        BuildLayout();
        UpdateSummary();
    }

private:
    // ── 화면 구성 ──
    Button^ MakeButton(String^ text, EventHandler^ onClick) {
        Button^ b = gcnew Button();
        b->Text = text;
        b->AutoSize = true;
        b->Padding = System::Windows::Forms::Padding(6, 2, 6, 2);
        b->Margin = System::Windows::Forms::Padding(0, 0, 6, 6);
        b->Click += onClick;
        return b;
    }

    void BuildLayout() {
        // 1) 입력 칸
        Panel^ top = gcnew Panel();
        top->Dock = DockStyle::Top;
        top->Height = 170;
        top->Padding = System::Windows::Forms::Padding(10, 8, 10, 4);

        input = gcnew RichTextBox();
        input->ScrollBars = RichTextBoxScrollBars::Vertical;
        input->DetectUrls = false;
        input->MaxLength = 32767;
        input->AcceptsTab = true;
        input->Dock = DockStyle::Fill;
        input->Font = gcnew System::Drawing::Font(L"맑은 고딕", 9.75f);

        FlowLayoutPanel^ side = gcnew FlowLayoutPanel();
        side->Dock = DockStyle::Right;
        side->FlowDirection = FlowDirection::TopDown;
        side->Width = 150;
        side->Padding = System::Windows::Forms::Padding(8, 0, 0, 0);
        Button^ add = MakeButton(L"표에 추가  ↓", gcnew EventHandler(this, &MainForm::OnParse));
        add->Font = gcnew System::Drawing::Font(Font, FontStyle::Bold);
        side->Controls->Add(add);
        side->Controls->Add(MakeButton(L"입력 지우기", gcnew EventHandler(this, &MainForm::OnClearInput)));

        Label^ hint = gcnew Label();
        hint->Dock = DockStyle::Top;
        hint->Height = 24;
        hint->Text = L"① Slack·메모 원문이나 엑셀에서 복사한 행(은행·계좌·금액·메모)을 붙여넣고 [표에 추가]를 눌러요.";

        top->Controls->Add(input);
        top->Controls->Add(side);
        top->Controls->Add(hint);

        // 2) 표 도구
        FlowLayoutPanel^ bar = gcnew FlowLayoutPanel();
        bar->Dock = DockStyle::Top;
        bar->AutoSize = true;
        bar->Padding = System::Windows::Forms::Padding(10, 6, 10, 0);
        Label^ step = gcnew Label();
        step->Text = L"② 표에서 확인·수정";
        step->AutoSize = true;
        step->Margin = System::Windows::Forms::Padding(0, 6, 12, 0);
        bar->Controls->Add(step);
        bar->Controls->Add(MakeButton(L"+ 행 추가", gcnew EventHandler(this, &MainForm::OnAddRow)));
        bar->Controls->Add(MakeButton(L"선택 삭제", gcnew EventHandler(this, &MainForm::OnDeleteRows)));
        bar->Controls->Add(MakeButton(L"전체 지우기", gcnew EventHandler(this, &MainForm::OnClearAll)));
        undoDelete = MakeButton(L"삭제 되돌리기", gcnew EventHandler(this, &MainForm::OnUndoDelete));
        undoDelete->Enabled = false;
        bar->Controls->Add(undoDelete);
        Button^ save = MakeButton(L"③ 엑셀 저장 (.xlsx)", gcnew EventHandler(this, &MainForm::OnSave));
        save->Font = gcnew System::Drawing::Font(Font, FontStyle::Bold);
        save->Margin = System::Windows::Forms::Padding(24, 0, 0, 6);
        bar->Controls->Add(save);

        // 3) 아래 요약
        StatusStrip^ status = gcnew StatusStrip();
        summary = gcnew ToolStripStatusLabel();
        summary->Spring = true;
        summary->TextAlign = ContentAlignment::MiddleLeft;
        status->Items->Add(summary);

        // Dock은 나중에 넣은 컨트롤부터 자리를 잡아요.
        Controls->Add(grid);
        Controls->Add(bar);
        Controls->Add(top);
        Controls->Add(status);
    }

    DataGridViewTextBoxColumn^ TextCol(String^ header, int weight) {
        DataGridViewTextBoxColumn^ c = gcnew DataGridViewTextBoxColumn();
        c->HeaderText = header;
        c->FillWeight = (float)weight;
        c->SortMode = DataGridViewColumnSortMode::NotSortable;
        return c;
    }

    void BuildGrid() {
        grid = gcnew DataGridView();
        grid->Dock = DockStyle::Fill;
        grid->AllowUserToAddRows = false;
        grid->AllowUserToResizeRows = false;
        grid->RowHeadersVisible = false;
        grid->AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode::Fill;
        grid->BackgroundColor = SystemColors::Window;
        grid->EditMode = DataGridViewEditMode::EditOnKeystrokeOrF2;
        grid->ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode::AutoSize;

        DataGridViewTextBoxColumn^ no = TextCol(L"No.", 5);
        no->ReadOnly = true;
        no->DefaultCellStyle->Alignment = DataGridViewContentAlignment::MiddleCenter;

        DataGridViewComboBoxColumn^ bank = gcnew DataGridViewComboBoxColumn();
        bank->HeaderText = L"입금은행";
        bank->FillWeight = 12;
        bank->FlatStyle = FlatStyle::Flat;
        bank->DisplayStyle = DataGridViewComboBoxDisplayStyle::DropDownButton;
        bank->MaxDropDownItems = 20;
        for each (String^ n in Rules::BankNames) bank->Items->Add(n);

        DataGridViewTextBoxColumn^ amt = TextCol(L"입금액(원)", 14);
        amt->DefaultCellStyle->Alignment = DataGridViewContentAlignment::MiddleRight;

        DataGridViewTextBoxColumn^ state = TextCol(L"상태", 26);
        state->ReadOnly = true;

        grid->Columns->Add(no);
        grid->Columns->Add(bank);
        grid->Columns->Add(TextCol(L"입금계좌번호", 18));
        grid->Columns->Add(amt);
        grid->Columns->Add(TextCol(L"차량번호", 11));
        grid->Columns->Add(TextCol(L"출금통장표시", 13));
        grid->Columns->Add(TextCol(L"입금통장표시", 13));
        grid->Columns->Add(state);

        grid->CellDoubleClick += gcnew DataGridViewCellEventHandler(this, &MainForm::OnCellDoubleClick);
        grid->CellValueChanged += gcnew DataGridViewCellEventHandler(this, &MainForm::OnCellChanged);
        grid->CurrentCellDirtyStateChanged += gcnew EventHandler(this, &MainForm::OnDirty);
        grid->DataError += gcnew DataGridViewDataErrorEventHandler(this, &MainForm::OnDataError);
        grid->KeyDown += gcnew KeyEventHandler(this, &MainForm::OnGridKeyDown);
    }

    // ── 셀 도우미 ──
    static String^ Cell(DataGridViewRow^ r, int c) {
        Object^ v = r->Cells[c]->Value;
        return v == nullptr ? L"" : v->ToString()->Trim();
    }
    static void SetCell(DataGridViewRow^ r, int c, String^ v) {
        if (!String::Equals(Cell(r, c), v)) r->Cells[c]->Value = v;
    }
    static String^ Group(DataGridViewRow^ r) { return dynamic_cast<String^>(r->Tag); }

    void AddItem(Item^ it) {
        String^ out = it->OutMemo != nullptr ? it->OutMemo : it->Plate;
        String^ in = it->InMemo != nullptr ? it->InMemo : it->Plate;
        Object^ bank = Rules::IsBankName(it->Bank) ? safe_cast<Object^>(it->Bank) : nullptr;
        grid->Rows->Add(gcnew array<Object^>{ String::Empty, bank, it->Account, it->Amount, it->Plate, out, in, String::Empty });
    }

    // ── 정리 · 분할 · 검사 ──
    void ScheduleRefresh() {
        if (busy || pending) return;
        pending = true;
        BeginInvoke(gcnew MethodInvoker(this, &MainForm::RefreshAll));
    }

    void RefreshAll() {
        pending = false;
        if (busy) return;
        if (grid->IsCurrentCellInEditMode) return;   // 편집 중에는 끝난 뒤 다시 불려요
        busy = true;
        try {
            Normalize();
            SplitLarge();
            Validate();
        } finally {
            busy = false;
        }
        UpdateSummary();
    }

    void Normalize() {
        for each (DataGridViewRow^ r in grid->Rows) {
            String^ acc = Cell(r, C_ACC);
            String^ digits = Regex::Replace(acc, L"[\\s-]", L"");
            if (digits->Length && Regex::IsMatch(digits, L"^\\d+$")) SetCell(r, C_ACC, digits);

            Int64 a = Rules::ParseAmount(Cell(r, C_AMT));
            if (a > 0) SetCell(r, C_AMT, a.ToString(L"N0"));

            String^ plate = Regex::Replace(Cell(r, C_PLATE), L"\\s", L"");
            SetCell(r, C_PLATE, plate);
            // 차량번호를 넣었는데 통장표시가 비어 있으면 차량번호로 채워요.
            if (plate->Length) {
                if (!Cell(r, C_OUT)->Length) SetCell(r, C_OUT, plate);
                if (!Cell(r, C_IN)->Length) SetCell(r, C_IN, plate);
            }
            SetCell(r, C_OUT, Rules::CleanMemo(Cell(r, C_OUT)));
            SetCell(r, C_IN, Rules::CleanMemo(Cell(r, C_IN)));
        }
    }

    // 1억 초과 → 1억씩 + 나머지. 100건을 넘게 되면 나누지 않고 오류로 남겨요.
    void SplitLarge() {
        for (int i = 0; i < grid->Rows->Count; ++i) {
            DataGridViewRow^ r = grid->Rows[i];
            Int64 a = Rules::ParseAmount(Cell(r, C_AMT));
            if (a <= Rules::LIMIT) continue;
            Int64 full = a / Rules::LIMIT, rest = a % Rules::LIMIT;
            Int64 parts = full + (rest ? 1 : 0);
            if (grid->Rows->Count - 1 + parts > Rules::MAX_ROWS) continue;

            String^ g = Group(r);
            if (g == nullptr) { g = String::Format(L"g{0}", ++groupSeq); r->Tag = g; }
            Int64 limit = Rules::LIMIT;
            SetCell(r, C_AMT, limit.ToString(L"N0"));
            for (Int64 k = 1; k < parts; ++k) {
                Int64 v = (k < full) ? limit : rest;
                int at = i + (int)k;
                grid->Rows->Insert(at, gcnew array<Object^>{
                    String::Empty, r->Cells[C_BANK]->Value, Cell(r, C_ACC), v.ToString(L"N0"),
                    Cell(r, C_PLATE), Cell(r, C_OUT), Cell(r, C_IN), String::Empty });
                grid->Rows[at]->Tag = g;
            }
            i += (int)parts - 1;
        }
    }

    void Validate() {
        errorCount = reviewCount = 0;
        int n = grid->Rows->Count;
        for (int i = 0; i < n; ++i) {
            DataGridViewRow^ r = grid->Rows[i];
            int no = i + 1;
            SetCell(r, C_NO, no.ToString());
            List<String^>^ errors = gcnew List<String^>();
            List<String^>^ reviews = gcnew List<String^>();

            String^ bank = Cell(r, C_BANK);
            String^ acc = Cell(r, C_ACC);
            String^ amtText = Cell(r, C_AMT);
            Int64 a = Rules::ParseAmount(amtText);

            if (!Rules::IsBankName(bank)) errors->Add(L"은행 선택");
            if (!Regex::IsMatch(acc, L"^\\d{8,16}$")) errors->Add(L"계좌번호 확인(숫자 8~16자리)");
            if (!amtText->Length) errors->Add(L"금액 없음");
            else if (a <= 0) errors->Add(L"금액 형식");
            else if (a > Rules::LIMIT) errors->Add(L"1억 초과 · 나누면 100건 초과");

            String^ plate = Cell(r, C_PLATE);
            if (!plate->Length && !Cell(r, C_IN)->Length) reviews->Add(L"차량번호·메모 없음");
            else if (plate->Length && !Rules::PlateFull->IsMatch(plate)) reviews->Add(L"차량번호 형식");
            if (Regex::IsMatch(acc, L"^01[016789]\\d{7,8}$")) reviews->Add(L"휴대폰 번호 모양 계좌");

            String^ g = Group(r);
            bool sameAcc = false, sameAll = false;
            for (int j = 0; j < n && acc->Length; ++j) {
                if (j == i) continue;
                DataGridViewRow^ o = grid->Rows[j];
                if (g != nullptr && String::Equals(g, Group(o))) continue;
                if (String::Equals(Cell(o, C_BANK), bank) && String::Equals(Cell(o, C_ACC), acc)) {
                    sameAcc = true;
                    if (Rules::ParseAmount(Cell(o, C_AMT)) == a) sameAll = true;
                }
            }
            if (sameAll) reviews->Add(L"같은 계좌·같은 금액 중복 · 두 번 송금 주의");
            else if (sameAcc) reviews->Add(L"같은 계좌 중복");
            if (g != nullptr) reviews->Add(L"1억 이상 · 분할 송금");
            else if (a == Rules::LIMIT) reviews->Add(L"1억 이상");

            Color back;
            String^ state;
            if (errors->Count) {
                ++errorCount; back = Color::FromArgb(255, 228, 228);
                state = L"✕ " + String::Join(L" · ", errors);
            } else if (reviews->Count) {
                ++reviewCount; back = Color::FromArgb(255, 246, 214);
                state = L"⚠ " + String::Join(L" · ", reviews);
            } else {
                back = SystemColors::Window;
                state = L"✓ 정상";
            }
            SetCell(r, C_STATE, state);
            r->DefaultCellStyle->BackColor = back;
        }
    }

    Int64 Total() {
        Int64 t = 0;
        for each (DataGridViewRow^ r in grid->Rows) {
            Int64 a = Rules::ParseAmount(Cell(r, C_AMT));
            if (a > 0) t += a;
        }
        return t;
    }

    void UpdateSummary() {
        int n = grid->Rows->Count;
        summary->Text = n == 0
            ? L"붙여넣은 내역이 없어요."
            : String::Format(L"총 {0}건 · 총 이체금액 {1}원 · 오류 {2}건 · 검토 {3}건 · 정상 {4}건   (최대 {5}건)",
                             n, Total().ToString(L"N0"), errorCount, reviewCount, n - errorCount - reviewCount, Rules::MAX_ROWS);
    }

    // 파일명: 3대까지 차량별 금액, 4대 이상은 "첫번호외N대_총금액"
    String^ BuildFileName() {
        Dictionary<String^, Int64>^ sums = gcnew Dictionary<String^, Int64>();
        List<String^>^ order = gcnew List<String^>();
        Int64 none = 0, total = 0;
        for each (DataGridViewRow^ r in grid->Rows) {
            String^ p = Cell(r, C_PLATE);
            Int64 a = Rules::ParseAmount(Cell(r, C_AMT));
            if (p->Length && !sums->ContainsKey(p)) { sums[p] = 0; order->Add(p); }
            if (a <= 0) continue;
            total += a;
            if (p->Length) sums[p] = sums[p] + a; else none += a;
        }
        StringBuilder^ tag = gcnew StringBuilder();
        if (order->Count >= 1 && order->Count <= 3) {
            for each (String^ p in order) tag->Append(L"_" + p + L"_" + Rules::AmountText(sums[p]));
            if (none) tag->Append(L"_번호없음_" + Rules::AmountText(none));
        } else if (order->Count > 3) {
            tag->AppendFormat(L"_{0}외{1}대_총{2}", order[0], order->Count - 1, Rules::AmountText(total));
        } else if (total) {
            tag->Append(L"_총" + Rules::AmountText(total));
        }
        String^ name = L"하나은행_다계좌이체_" + DateTime::Now.ToString(L"yyyyMMdd_HHmm") + tag->ToString() + L".xlsx";
        return Regex::Replace(name, L"[\\\\/:*?\"<>|\\s]", L"");
    }

    // ── 이벤트 ──
    void OnParse(Object^, EventArgs^) {
        AddParsedInput(input->Text);
    }

    void AddParsedInput(String^ text) {
        List<Item^>^ items = TextParser::Parse(text);
        if (!items->Count) {
            MessageBox::Show(this, L"은행·계좌번호·금액을 찾지 못했어요.\r\n원문을 확인하거나 [+ 행 추가]로 직접 넣어 주세요.",
                             Text, MessageBoxButtons::OK, MessageBoxIcon::Information);
            return;
        }
        int added = 0;
        busy = true;
        try {
            for each (Item^ it in items) {
                if (grid->Rows->Count >= Rules::MAX_ROWS) break;
                AddItem(it); ++added;
            }
        } finally { busy = false; }
        RefreshAll();
        if (added < items->Count)
            MessageBox::Show(this, String::Format(L"한 파일에는 최대 {0}건까지 넣을 수 있어서 {1}건만 추가했어요.", Rules::MAX_ROWS, added),
                             Text, MessageBoxButtons::OK, MessageBoxIcon::Warning);
        else
            input->Clear();
    }

    void OnClearInput(Object^, EventArgs^) { input->Clear(); input->Focus(); }

    void OnAddRow(Object^, EventArgs^) {
        if (grid->Rows->Count >= Rules::MAX_ROWS) {
            MessageBox::Show(this, L"최대 100건까지 넣을 수 있어요.", Text);
            return;
        }
        busy = true;
        try { AddItem(gcnew Item()); } finally { busy = false; }
        RefreshAll();
        int last = grid->Rows->Count - 1;
        grid->CurrentCell = grid->Rows[last]->Cells[C_BANK];
        grid->Focus();
    }

    void OnDeleteRows(Object^, EventArgs^) {
        SortedSet<int>^ idx = gcnew SortedSet<int>();
        for each (DataGridViewCell^ c in grid->SelectedCells) idx->Add(c->RowIndex);
        for each (DataGridViewRow^ r in grid->SelectedRows) idx->Add(r->Index);
        if (!idx->Count) return;
        grid->EndEdit();
        busy = true;
        try {
            deletedRows->Clear();
            for each (int index in idx) deletedRows->Add(index, grid->Rows[index]);
            undoDelete->Enabled = true;
            List<int>^ list = gcnew List<int>(idx);
            for (int i = list->Count - 1; i >= 0; --i)
                if (list[i] >= 0 && list[i] < grid->Rows->Count) grid->Rows->RemoveAt(list[i]);
        } finally { busy = false; }
        RefreshAll();
    }

    void OnUndoDelete(Object^, EventArgs^) {
        grid->EndEdit();
        if (grid->Rows->Count + deletedRows->Count > Rules::MAX_ROWS) {
            MessageBox::Show(this, L"삭제한 행을 복원하면 100건을 초과해요.", Text);
            return;
        }
        busy = true;
        try {
            for each (KeyValuePair<int, DataGridViewRow^> entry in deletedRows)
                grid->Rows->Insert(Math::Min(entry.Key, grid->Rows->Count), entry.Value);
            deletedRows->Clear();
            undoDelete->Enabled = false;
        } finally { busy = false; }
        RefreshAll();
    }

    void OnClearAll(Object^, EventArgs^) {
        if (!grid->Rows->Count) return;
        if (MessageBox::Show(this, L"표의 모든 줄을 지울까요?", Text, MessageBoxButtons::YesNo, MessageBoxIcon::Question)
            != System::Windows::Forms::DialogResult::Yes) return;
        grid->EndEdit();
        deletedRows->Clear();
        for each (DataGridViewRow^ row in grid->Rows) deletedRows->Add(row->Index, row);
        undoDelete->Enabled = true;
        grid->Rows->Clear();
        RefreshAll();
    }

    void OnSave(Object^, EventArgs^) {
        grid->EndEdit();
        RefreshAll();
        if (!grid->Rows->Count) {
            MessageBox::Show(this, L"저장할 내역이 없어요.", Text);
            return;
        }
        if (errorCount) {
            MessageBox::Show(this, String::Format(L"오류가 {0}건 있어요. 빨간 줄을 고친 뒤 저장해 주세요.", errorCount),
                             Text, MessageBoxButtons::OK, MessageBoxIcon::Warning);
            return;
        }
        String^ ask = String::Format(L"총 {0}건 · {1}원을 저장할까요?", grid->Rows->Count, Total().ToString(L"N0"));
        if (reviewCount)
            ask = String::Format(L"검토 필요 {0}건(노란 줄)을 원문과 대조해 확인했나요?\r\n\r\n", reviewCount) + ask;
        if (MessageBox::Show(this, ask, Text, MessageBoxButtons::YesNo,
                             reviewCount ? MessageBoxIcon::Warning : MessageBoxIcon::Question)
            != System::Windows::Forms::DialogResult::Yes) return;

        SaveFileDialog^ dlg = gcnew SaveFileDialog();
        dlg->Filter = L"Excel 통합 문서 (*.xlsx)|*.xlsx";
        dlg->FileName = BuildFileName();
        dlg->OverwritePrompt = true;
        if (dlg->ShowDialog(this) != System::Windows::Forms::DialogResult::OK) return;

        List<array<String^>^>^ rows = gcnew List<array<String^>^>();
        rows->Add(gcnew array<String^>{ L"입금은행", L"입금계좌번호", L"입금액(원)", L"출금통장표시", L"입금통장표시", L"CMS코드" });
        for each (DataGridViewRow^ r in grid->Rows)
            rows->Add(gcnew array<String^>{
                Cell(r, C_BANK), Cell(r, C_ACC), Rules::ParseAmount(Cell(r, C_AMT)).ToString(),
                Cell(r, C_OUT), Cell(r, C_IN), L"" });
        try {
            Xlsx::Write(dlg->FileName, rows);
        } catch (Exception^ ex) {
            MessageBox::Show(this, L"저장하지 못했어요.\r\n" + ex->Message, Text, MessageBoxButtons::OK, MessageBoxIcon::Error);
            return;
        }
        if (MessageBox::Show(this, L"저장했어요.\r\n" + dlg->FileName + L"\r\n\r\n파일이 있는 폴더를 열까요?", Text,
                             MessageBoxButtons::YesNo, MessageBoxIcon::Information) == System::Windows::Forms::DialogResult::Yes)
            System::Diagnostics::Process::Start(L"explorer.exe", L"/select,\"" + dlg->FileName + L"\"");
    }

    void OnCellChanged(Object^, DataGridViewCellEventArgs^ e) {
        if (busy || e->RowIndex < 0) return;
        ScheduleRefresh();
    }

    void OnDirty(Object^, EventArgs^) {
        // 은행 드롭다운은 고르자마자 반영해요.
        if (grid->IsCurrentCellDirty && grid->CurrentCell != nullptr && grid->CurrentCell->ColumnIndex == C_BANK)
            grid->CommitEdit(DataGridViewDataErrorContexts::Commit);
    }

    void OnDataError(Object^, DataGridViewDataErrorEventArgs^ e) { e->ThrowException = false; }

    void OnCellDoubleClick(Object^, DataGridViewCellEventArgs^ e) {
        if (e->RowIndex < 0 || e->ColumnIndex < 0) return;
        Object^ value = grid->Rows[e->RowIndex]->Cells[e->ColumnIndex]->Value;
        String^ text = value == nullptr ? String::Empty : value->ToString();
        if (String::IsNullOrEmpty(text)) return;

        UpdateSummary();
        try {
            Clipboard::SetText(text);
            summary->Text += L"  ·  셀 값을 복사했어요.";
        } catch (System::Runtime::InteropServices::ExternalException^) {
            summary->Text += L"  ·  복사하지 못했어요. 다시 시도해 주세요.";
        }
    }

    void OnGridKeyDown(Object^, KeyEventArgs^ e) {
        if (grid->IsCurrentCellInEditMode) return;
        if (e->Control && e->KeyCode == Keys::V) {          // 표에 바로 붙여넣기
            e->SuppressKeyPress = true;
            DataFormats::Format^ richText = DataFormats::GetFormat(DataFormats::Rtf);
            bool hasRichText = input->CanPaste(richText);
            bool hasPlainText = Clipboard::ContainsText();
            if (!hasRichText && !hasPlainText) return;

            // Use the clipboard's tab-separated text for Excel rows when available.
            String^ plainText = hasPlainText ? Clipboard::GetText() : nullptr;
            if (hasRichText) {
                input->SelectAll();
                input->Paste(richText);
            } else {
                input->Text = plainText;
            }
            AddParsedInput(String::IsNullOrEmpty(plainText) ? input->Text : plainText);
        } else if (e->KeyCode == Keys::Delete) {
            DataGridViewCell^ c = grid->CurrentCell;
            if (c != nullptr && !c->ReadOnly && c->ColumnIndex != C_BANK) {
                for each (DataGridViewCell^ s in grid->SelectedCells)
                    if (!s->ReadOnly && s->ColumnIndex != C_BANK) s->Value = L"";
                e->Handled = true;
            }
        }
    }
};

} // namespace HanaTransfer

[STAThread]
int main(array<System::String^>^ args) {
    Application::EnableVisualStyles();
    Application::SetCompatibleTextRenderingDefault(false);
    Application::Run(gcnew HanaTransfer::MainForm());
    return 0;
}
