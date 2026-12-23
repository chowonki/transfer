// WorkTool (C# WinForms, .NET Framework 4.8)
// 탁송체크와 하나은행 이체파일을 한 창에서 쓰는 통합 프로그램이에요.
using System;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace WorkTool
{
    static class Program
    {
        public const string Title = "WorkTool";

        [STAThread]
        static int Main(string[] args)
        {
            // WorkTool --selftest <tests/fixtures 폴더> <결과 폴더>
            if (args.Length >= 3 && args[0] == "--selftest") return RunSelfTests(args[1], args[2]);
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.ThreadException += (s, e) =>
                MessageBox.Show("예상하지 못한 오류가 났어요.\r\n" + e.Exception.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            Application.Run(new ShellForm());
            return 0;
        }

        // 두 도구의 자체 시험을 차례로 돌리고, 실패 건수의 합을 종료 코드로 돌려줘요.
        static int RunSelfTests(string fixtures, string outDir)
        {
            string deliveryOut = Path.Combine(outDir, "delivery"), transferOut = Path.Combine(outDir, "transfer");
            int failed = DeliveryCheck.SelfTest.Run(fixtures, deliveryOut) + HanaTransfer.SelfTest.Run(transferOut);
            var utf8 = new UTF8Encoding(false);
            File.WriteAllText(Path.Combine(outDir, "selftest.log"),
                "== 탁송체크 ==\r\n" + File.ReadAllText(Path.Combine(deliveryOut, "selftest.log"), utf8) +
                "\r\n== 하나은행 이체파일 ==\r\n" + File.ReadAllText(Path.Combine(transferOut, "selftest.log"), utf8) +
                $"\r\n전체 실패 {failed}건\r\n", utf8);
            return failed;
        }
    }
}
