// 하나은행 이체파일 생성기 (C# WinForms, .NET Framework 4.8)
using System;
using System.Threading;
using System.Windows.Forms;

namespace HanaTransfer
{
    static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            if (args.Length >= 2 && args[0] == "--selftest") return SelfTest.Run(args[1]);
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.ThreadException += (s, e) =>
                MessageBox.Show("예상하지 못한 오류가 났어요.\r\n" + e.Exception.Message, "하나은행 이체파일 생성기", MessageBoxButtons.OK, MessageBoxIcon.Error);
            Application.Run(new MainForm());
            return 0;
        }
    }
}
