using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("CaiDat_ChuanHoaVB_TLuan")]
[assembly: AssemblyDescription("Bo cai dat Add-in The thuc van ban (Word & Excel) - UBND xa Ia Ly")]
[assembly: AssemblyCompany("Phong Kinh te - UBND xa Ia Ly")]
[assembly: AssemblyProduct("Add-in The thuc van ban - T'Luan 0903533468")]
[assembly: AssemblyVersion("2.6.1.0")]
[assembly: AssemblyFileVersion("2.6.1.0")]

namespace ChuanHoaVBInstaller
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new InstallerForm());
        }
    }

    public class InstallerForm : Form
    {
        private CheckBox chkWord;
        private CheckBox chkExcel;
        private Button btnInstall;
        private Button btnUninstall;
        private Button btnClose;
        private Label lblStatus;
        private ProgressBar progressBar;

        private const string WORD_FILE = "TheThucVanBan.dotm";
        private const string WORD_OLD_FILE = "TheThucVanBanDang.dotm";
        private const string WORD_CONFLICT_FILE = "ChuanHoa_VanBanDang.dotm";
        private const string EXCEL_FILE = "TheThucVanBan_Excel.xlam";
        private const string REG_KEY = @"Software\VB and VBA Program Settings\TheThucVanBan";

        public InstallerForm()
        {
            Text = "Cài đặt Add-in Thể thức Văn bản (v2.6.1)";
            Size = new Size(520, 360);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(248, 250, 252);
            Font = new Font("Segoe UI", 9.5f);

            // Header panel
            Panel pnlHeader = new Panel
            {
                Dock = DockStyle.Top,
                Height = 82,
                BackColor = Color.FromArgb(25, 92, 168)
            };

            Label lblTitle = new Label
            {
                Text = "ADD-IN THỂ THỨC VĂN BẢN (WORD & EXCEL)",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 12.5f, FontStyle.Bold),
                Location = new Point(20, 14),
                AutoSize = true
            };

            Label lblSub = new Label
            {
                Text = "Chuẩn NĐ 30/2020/NĐ-CP & HD 05-HD/VPTW  •  Phiên bản 2.6.1\nT'Luan 0903533468 — Phòng Kinh tế, UBND xã Ia Ly, tỉnh Gia Lai",
                ForeColor = Color.FromArgb(224, 238, 255),
                Font = new Font("Segoe UI", 8.8f),
                Location = new Point(21, 40),
                AutoSize = true
            };

            pnlHeader.Controls.Add(lblTitle);
            pnlHeader.Controls.Add(lblSub);
            Controls.Add(pnlHeader);

            // Options GroupBox
            GroupBox grpOptions = new GroupBox
            {
                Text = "Thành phần cài đặt",
                Location = new Point(20, 96),
                Size = new Size(464, 96),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59)
            };

            chkWord = new CheckBox
            {
                Text = "Add-in Microsoft Word (Tab THỂ THỨC VĂN BẢN)",
                Checked = true,
                Location = new Point(16, 28),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };

            chkExcel = new CheckBox
            {
                Text = "Add-in Microsoft Excel (Tab CHUẨN HÓA IN)",
                Checked = true,
                Location = new Point(16, 58),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };

            grpOptions.Controls.Add(chkWord);
            grpOptions.Controls.Add(chkExcel);
            Controls.Add(grpOptions);

            // Status & Progress
            lblStatus = new Label
            {
                Text = "Lưu ý: Vui lòng lưu và đóng hết Word, Excel trước khi bấm Cài đặt.",
                Location = new Point(20, 204),
                Size = new Size(464, 34),
                ForeColor = Color.FromArgb(71, 85, 105),
                Font = new Font("Segoe UI", 9f)
            };
            Controls.Add(lblStatus);

            progressBar = new ProgressBar
            {
                Location = new Point(20, 242),
                Size = new Size(464, 14),
                Style = ProgressBarStyle.Continuous,
                Minimum = 0,
                Maximum = 100,
                Value = 0
            };
            Controls.Add(progressBar);

            // Buttons
            btnUninstall = new Button
            {
                Text = "Gỡ cài đặt",
                Location = new Point(20, 272),
                Size = new Size(110, 34),
                BackColor = Color.White,
                ForeColor = Color.FromArgb(185, 28, 28),
                FlatStyle = FlatStyle.Flat
            };
            btnUninstall.FlatAppearance.BorderColor = Color.FromArgb(220, 220, 220);
            btnUninstall.Click += BtnUninstall_Click;

            btnInstall = new Button
            {
                Text = "Cài đặt ngay",
                Location = new Point(254, 272),
                Size = new Size(130, 34),
                BackColor = Color.FromArgb(25, 92, 168),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat
            };
            btnInstall.FlatAppearance.BorderSize = 0;
            btnInstall.Click += BtnInstall_Click;

            btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(394, 272),
                Size = new Size(90, 34),
                BackColor = Color.White,
                ForeColor = Color.FromArgb(51, 65, 85),
                FlatStyle = FlatStyle.Flat
            };
            btnClose.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnClose.Click += (s, e) => Close();

            Controls.Add(btnUninstall);
            Controls.Add(btnInstall);
            Controls.Add(btnClose);
            AcceptButton = btnInstall;
            CancelButton = btnClose;
        }

        private bool IsProcessRunning(string name)
        {
            return Process.GetProcessesByName(name).Length > 0;
        }

        private bool EnsureOfficeClosed(bool needWord, bool needExcel)
        {
            while ((needWord && IsProcessRunning("WINWORD")) || (needExcel && IsProcessRunning("EXCEL")))
            {
                string running = "";
                if (needWord && IsProcessRunning("WINWORD")) running += "Microsoft Word";
                if (needExcel && IsProcessRunning("EXCEL"))
                {
                    if (running.Length > 0) running += " và ";
                    running += "Microsoft Excel";
                }

                DialogResult res = MessageBox.Show(
                    running + " đang mở.\n\nVui lòng lưu văn bản, đóng hết " + running + " rồi bấm [Thử lại] để tiếp tục.",
                    "Đang chờ đóng " + running,
                    MessageBoxButtons.RetryCancel,
                    MessageBoxIcon.Warning);

                if (res == DialogResult.Cancel)
                    return false;
            }
            return true;
        }

        private void ExtractResource(string resourceName, string targetPath)
        {
            string dir = Path.GetDirectoryName(targetPath);
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);

            string tempPath = targetPath + ".moi";
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
            {
                if (stream == null)
                    throw new Exception("Không tìm thấy tài nguyên nhúng: " + resourceName);

                using (FileStream fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write))
                {
                    stream.CopyTo(fs);
                }
            }

            if (File.Exists(targetPath))
                File.Delete(targetPath);
            File.Move(tempPath, targetPath);
        }

        private void BtnInstall_Click(object sender, EventArgs e)
        {
            if (!chkWord.Checked && !chkExcel.Checked)
            {
                MessageBox.Show("Vui lòng chọn ít nhất một Add-in (Word hoặc Excel) để cài đặt.",
                    "Chưa chọn thành phần", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (!EnsureOfficeClosed(chkWord.Checked, chkExcel.Checked))
            {
                lblStatus.Text = "Đã hủy cài đặt do Word/Excel vẫn đang mở.";
                return;
            }

            try
            {
                btnInstall.Enabled = false;
                btnUninstall.Enabled = false;
                progressBar.Value = 20;

                string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
                string wordStart = Path.Combine(appData, @"Microsoft\Word\STARTUP");
                string excelStart = Path.Combine(appData, @"Microsoft\Excel\XLSTART");

                string doneMsg = "Cài đặt hoàn tất!\n\n";

                if (chkWord.Checked)
                {
                    lblStatus.Text = "Đang cài đặt Add-in Word...";
                    Application.DoEvents();
                    ExtractResource(WORD_FILE, Path.Combine(wordStart, WORD_FILE));

                    string oldFile = Path.Combine(wordStart, WORD_OLD_FILE);
                    if (File.Exists(oldFile))
                    {
                        try { File.Delete(oldFile); } catch { }
                    }

                    doneMsg += "• Word: Đã cài tab THỂ THỨC VĂN BẢN.\n";
                    if (File.Exists(Path.Combine(wordStart, WORD_CONFLICT_FILE)))
                    {
                        doneMsg += "  (Lưu ý: Máy còn Add-in cũ ChuanHoa_VanBanDang.dotm có thể gây trùng tab)\n";
                    }
                    progressBar.Value = 60;
                }

                if (chkExcel.Checked)
                {
                    lblStatus.Text = "Đang cài đặt Add-in Excel...";
                    Application.DoEvents();
                    ExtractResource(EXCEL_FILE, Path.Combine(excelStart, EXCEL_FILE));
                    doneMsg += "• Excel: Đã cài tab CHUẨN HÓA IN.\n";
                }

                progressBar.Value = 100;
                lblStatus.ForeColor = Color.FromArgb(21, 128, 61);
                lblStatus.Text = "Cài đặt thành công! Hãy mở lại Word / Excel để sử dụng.";

                doneMsg += "\nHãy mở lại Microsoft Word / Excel để bắt đầu sử dụng.\nLiên hệ góp ý Zalo: T'Luan 0903533468.";
                MessageBox.Show(doneMsg, "Cài đặt thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                progressBar.Value = 0;
                lblStatus.ForeColor = Color.FromArgb(185, 28, 28);
                lblStatus.Text = "Lỗi cài đặt: " + ex.Message;
                MessageBox.Show(
                    "Cài đặt chưa hoàn tất:\n" + ex.Message +
                    "\n\nHãy đảm bảo đã đóng hết Word/Excel (hoặc khởi động lại máy rồi chạy lại bộ cài).",
                    "Lỗi cài đặt", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnInstall.Enabled = true;
                btnUninstall.Enabled = true;
            }
        }

        private void BtnUninstall_Click(object sender, EventArgs e)
        {
            DialogResult confirm = MessageBox.Show(
                "Bạn có chắc muốn gỡ cài đặt Add-in Thể thức Văn bản khỏi Word và Excel?",
                "Xác nhận gỡ cài đặt",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            if (!EnsureOfficeClosed(true, true))
            {
                lblStatus.Text = "Đã hủy gỡ cài đặt do Word/Excel vẫn đang mở.";
                return;
            }

            try
            {
                string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
                string[] targets = new string[]
                {
                    Path.Combine(appData, @"Microsoft\Word\STARTUP\" + WORD_FILE),
                    Path.Combine(appData, @"Microsoft\Word\STARTUP\" + WORD_OLD_FILE),
                    Path.Combine(appData, @"Microsoft\Excel\XLSTART\" + EXCEL_FILE)
                };

                foreach (string f in targets)
                {
                    if (File.Exists(f)) File.Delete(f);
                }

                DialogResult delReg = MessageBox.Show(
                    "Đã gỡ Add-in khỏi Word và Excel.\n\nBạn có muốn xóa luôn cấu hình đơn vị đã lưu trong máy không?\n(Chọn [No] để giữ lại cho lần cài sau)",
                    "Gỡ cài đặt thành công",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);

                if (delReg == DialogResult.Yes)
                {
                    try { Registry.CurrentUser.DeleteSubKeyTree(REG_KEY, false); } catch { }
                }

                progressBar.Value = 0;
                lblStatus.ForeColor = Color.FromArgb(21, 128, 61);
                lblStatus.Text = "Đã gỡ cài đặt Add-in thành công.";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không thể gỡ cài đặt:\n" + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
