// 통합 창: 탭 두 개에 탁송체크와 하나은행 이체파일 화면을 담아요.
using System;
using System.Drawing;
using System.Windows.Forms;
using DeliveryCheck;
using HanaTransfer;

namespace WorkTool
{
    sealed class ShellForm : Form
    {
        readonly TabControl tabs;
        readonly TabPage deliveryTab, transferTab;
        readonly DeliveryPanel delivery;
        readonly TransferPanel transfer;

        public ShellForm()
        {
            Text = Program.Title;
            Font = new Font("맑은 고딕", 9.75f);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(1280, 830);
            MinimumSize = new Size(980, 660);
            StartPosition = FormStartPosition.CenterScreen;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch (Exception) { }

            delivery = new DeliveryPanel();
            transfer = new TransferPanel();
            deliveryTab = new TabPage("  탁송체크  ") { UseVisualStyleBackColor = true };
            transferTab = new TabPage("  하나은행 이체파일  ") { UseVisualStyleBackColor = true };
            deliveryTab.Controls.Add(delivery);
            transferTab.Controls.Add(transfer);
            tabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(14, 6) };
            tabs.TabPages.Add(deliveryTab);
            tabs.TabPages.Add(transferTab);
            Controls.Add(tabs);

            // 이미 고른 탭 머리를 다시 눌러도 포커스가 탭 머리에 남지 않게 해요.
            tabs.MouseUp += (s, e) => { if (e.Button == MouseButtons.Left && tabs.Focused) FocusPage(); };
            Shown += OnShown;
            FormClosing += OnFormClosing;
        }

        // 고른 탭 안으로 포커스를 넘겨요 (이체 탭은 표 → Ctrl+V로 바로 붙여넣기).
        void FocusPage() => tabs.SelectedTab?.SelectNextControl(null, true, true, true, false);

        void OnShown(object sender, EventArgs e)
        {
            FocusPage();
            // 저장하지 않고 닫은 이체 작업이 있으면 그 탭을 보여 주고 이어서 할지 물어봐요.
            if (Store.LoadWork().Count == 0) return;
            tabs.SelectedTab = transferTab;
            transfer.OfferRestore();
        }

        void OnFormClosing(object sender, FormClosingEventArgs e)
        {
            // 남은 작업이 있는 탭을 보여 주면서 물어봐요. 한 곳이라도 [아니요]면 닫지 않아요.
            if (delivery.HasUnsavedWork)
            {
                tabs.SelectedTab = deliveryTab;
                if (!delivery.ConfirmClose()) { e.Cancel = true; return; }
            }
            if (transfer.HasUnsavedWork)
            {
                tabs.SelectedTab = transferTab;
                if (!transfer.ConfirmClose()) { e.Cancel = true; return; }
            }
        }
    }
}
