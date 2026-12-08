// 이 PC에만 남기는 기록 (%LOCALAPPDATA%\HanaTransfer)
//  - work.dat   : 하던 작업 자동 보관. Windows 사용자 계정으로 암호화(DPAPI)해서 다른 사람·다른 PC에서는 못 읽어요.
//  - history.txt: 저장한 이체의 날짜와 지문(은행·계좌·금액 SHA-256 일부)만 남겨요. 계좌번호 자체는 남지 않아요.
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace HanaTransfer
{
    sealed class WorkRow
    {
        public string Bank = "", Account = "", Amount = "", Plate = "", OutMemo = "", InMemo = "", Group;
    }

    static class Store
    {
        public const int HistoryDays = 7;
        static readonly byte[] Entropy = Encoding.UTF8.GetBytes("HanaTransfer.work.v1");

        public static string Folder =
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "HanaTransfer");
        static string WorkPath => Path.Combine(Folder, "work.dat");
        static string HistoryPath => Path.Combine(Folder, "history.txt");

        // ── 작업 보관 ──
        public static string Serialize(IEnumerable<WorkRow> rows) =>
            string.Join("\n", rows.Select(r => string.Join("\t",
                new[] { r.Bank, r.Account, r.Amount, r.Plate, r.OutMemo, r.InMemo, r.Group ?? "" }.Select(v => (v ?? "").Replace("\t", " ").Replace("\n", " ")))));

        public static List<WorkRow> Deserialize(string text)
        {
            var list = new List<WorkRow>();
            foreach (string line in (text ?? "").Split('\n'))
            {
                if (line.Length == 0) continue;
                string[] c = line.Split('\t');
                if (c.Length < 7) continue;
                list.Add(new WorkRow { Bank = c[0], Account = c[1], Amount = c[2], Plate = c[3], OutMemo = c[4], InMemo = c[5], Group = c[6].Length > 0 ? c[6] : null });
            }
            return list;
        }

        public static byte[] Protect(string text) =>
            ProtectedData.Protect(Encoding.UTF8.GetBytes(text), Entropy, DataProtectionScope.CurrentUser);

        public static string Unprotect(byte[] data) =>
            Encoding.UTF8.GetString(ProtectedData.Unprotect(data, Entropy, DataProtectionScope.CurrentUser));

        public static void SaveWork(List<WorkRow> rows)
        {
            try
            {
                if (rows.Count == 0) { ClearWork(); return; }
                Directory.CreateDirectory(Folder);
                string tmp = WorkPath + ".tmp";
                File.WriteAllBytes(tmp, Protect(Serialize(rows)));
                if (File.Exists(WorkPath)) File.Delete(WorkPath);
                File.Move(tmp, WorkPath);
            }
            catch (Exception) { /* 보관은 보조 기능이라 실패해도 작업은 계속해요 */ }
        }

        public static List<WorkRow> LoadWork()
        {
            try { return File.Exists(WorkPath) ? Deserialize(Unprotect(File.ReadAllBytes(WorkPath))) : new List<WorkRow>(); }
            catch (Exception) { return new List<WorkRow>(); }
        }

        public static void ClearWork()
        {
            try { if (File.Exists(WorkPath)) File.Delete(WorkPath); } catch (Exception) { }
        }

        // ── 저장한 이체 기록 ──
        public static string Fingerprint(string bank, string account, long amount)
        {
            using (var sha = SHA256.Create())
            {
                byte[] h = sha.ComputeHash(Encoding.UTF8.GetBytes($"{Rules.CodeOf(bank)}|{account}|{amount}"));
                return BitConverter.ToString(h, 0, 12).Replace("-", "").ToLowerInvariant();
            }
        }

        // 지문 → 가장 최근 저장 날짜
        public static Dictionary<string, DateTime> ParseHistory(string text, DateTime today)
        {
            var map = new Dictionary<string, DateTime>();
            foreach (string line in (text ?? "").Split('\n'))
            {
                string[] c = line.Trim().Split('\t');
                if (c.Length != 2 || !DateTime.TryParseExact(c[0], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime day)) continue;
                if ((today.Date - day).TotalDays >= HistoryDays) continue;
                if (!map.TryGetValue(c[1], out DateTime old) || day > old) map[c[1]] = day;
            }
            return map;
        }

        public static string FormatHistory(Dictionary<string, DateTime> map) =>
            string.Join("\n", map.OrderBy(kv => kv.Value).Select(kv => kv.Value.ToString("yyyy-MM-dd") + "\t" + kv.Key));

        public static Dictionary<string, DateTime> LoadHistory()
        {
            try { return ParseHistory(File.Exists(HistoryPath) ? File.ReadAllText(HistoryPath) : "", DateTime.Today); }
            catch (Exception) { return new Dictionary<string, DateTime>(); }
        }

        public static void AddHistory(Dictionary<string, DateTime> map, IEnumerable<string> fingerprints)
        {
            foreach (string f in fingerprints) map[f] = DateTime.Today;
            try
            {
                Directory.CreateDirectory(Folder);
                File.WriteAllText(HistoryPath, FormatHistory(map), new UTF8Encoding(false));
            }
            catch (Exception) { }
        }
    }
}
