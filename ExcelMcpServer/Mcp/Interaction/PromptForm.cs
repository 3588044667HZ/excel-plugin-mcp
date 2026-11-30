using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace ExcelMcpServer.Mcp.Interaction
{
    internal sealed class PromptResult
    {
        public string PromptId { get; set; }
        public int SelectedIndex { get; set; } = -1;
        public string FreeText { get; set; }
        public bool AllowSession { get; set; }
        public bool TimedOut { get; set; }
        public bool Cancelled { get; set; }

        public string Answer(IList<string> options, bool allowFreeText)
        {
            if (allowFreeText && !string.IsNullOrWhiteSpace(FreeText))
            {
                return FreeText.Trim();
            }

            if (SelectedIndex >= 0 && options != null && SelectedIndex < options.Count)
            {
                return options[SelectedIndex];
            }

            return FreeText == null ? null : FreeText.Trim();
        }
    }

    /// <summary>
    /// Modal WinForms prompt used for ask_user and destructive-operation approval.
    /// Runs on the Excel UI thread and blocks the caller (HTTP request thread)
    /// until the user answers, cancels, or the timeout fires.
    /// </summary>
    internal sealed class PromptForm : Form
    {
        private readonly IList<string> _options;
        private readonly bool _allowFreeText;
        private readonly bool _allowSession;
        private readonly Timer _timeoutTimer;
        private readonly TextBox _freeTextBox;
        private readonly CheckBox _sessionCheckBox;
        private readonly List<RadioButton> _radios = new List<RadioButton>();

        public PromptForm(
            string title,
            string question,
            string details,
            IList<string> options,
            bool allowFreeText,
            bool allowSession,
            int timeoutSeconds,
            int defaultIndex,
            bool enterConfirms,
            string okText,
            string cancelText)
        {
            _options = options ?? new List<string>();
            _allowFreeText = allowFreeText;
            _allowSession = allowSession;
            Result = new PromptResult { PromptId = Guid.NewGuid().ToString("N").Substring(0, 12) };

            Text = title;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = false;
            MaximizeBox = false;
            ShowInTaskbar = true;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.Dpi;
            BackColor = Color.White;
            Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);

            const int width = 640;
            const int margin = 22;
            var y = 18;

            var questionLabel = new Label
            {
                Text = question,
                AutoSize = true,
                MaximumSize = new Size(width - margin * 2, 0),
                Location = new Point(margin, y),
                Font = new Font(Font, FontStyle.Bold),
                ForeColor = Color.FromArgb(32, 32, 32),
            };
            Controls.Add(questionLabel);
            y += questionLabel.PreferredHeight + 12;

            if (_options.Count > 0)
            {
                var optionsPanel = new FlowLayoutPanel
                {
                    Location = new Point(margin - 3, y),
                    Size = new Size(width - margin * 2 + 6, _options.Count * 27 + 4),
                    FlowDirection = FlowDirection.TopDown,
                    WrapContents = false,
                    AutoScroll = _options.Count > 8,
                };

                for (var i = 0; i < _options.Count; i++)
                {
                    var radio = new RadioButton
                    {
                        Text = _options[i],
                        AutoSize = true,
                        Tag = i,
                        Checked = i == defaultIndex,
                        Margin = new Padding(0, 2, 0, 2),
                    };
                    _radios.Add(radio);
                    optionsPanel.Controls.Add(radio);
                }

                Controls.Add(optionsPanel);
                y += optionsPanel.Height + 8;
            }

            if (_allowFreeText)
            {
                var freeLabel = new Label
                {
                    Text = "补充说明 / 自由回答：",
                    AutoSize = true,
                    Location = new Point(margin, y),
                    ForeColor = Color.FromArgb(80, 80, 80),
                };
                Controls.Add(freeLabel);
                y += freeLabel.PreferredHeight + 4;

                _freeTextBox = new TextBox
                {
                    Location = new Point(margin, y),
                    Size = new Size(width - margin * 2, 58),
                    Multiline = true,
                    ScrollBars = ScrollBars.Vertical,
                };
                Controls.Add(_freeTextBox);
                y += _freeTextBox.Height + 10;
            }

            if (_allowSession)
            {
                _sessionCheckBox = new CheckBox
                {
                    Text = "本次会话都允许此工具（重启 Excel 后失效）",
                    AutoSize = true,
                    Location = new Point(margin, y),
                    ForeColor = Color.FromArgb(80, 80, 80),
                };
                Controls.Add(_sessionCheckBox);
                y += 28;
            }

            if (!string.IsNullOrWhiteSpace(details))
            {
                var detailsBox = new RichTextBox
                {
                    Text = details,
                    ReadOnly = true,
                    Location = new Point(margin, y),
                    Size = new Size(width - margin * 2, 150),
                    ScrollBars = RichTextBoxScrollBars.Vertical,
                    BorderStyle = BorderStyle.FixedSingle,
                    BackColor = Color.FromArgb(248, 248, 248),
                    Font = new Font("Consolas", 8.5F, FontStyle.Regular, GraphicsUnit.Point),
                    DetectUrls = false,
                };
                Controls.Add(detailsBox);
                y += detailsBox.Height + 12;
            }

            var buttonHeight = 34;
            y += 6;
            var okButton = new Button
            {
                Text = okText ?? "确定",
                Size = new Size(104, buttonHeight),
                Location = new Point(width - margin - 104, y),
                DialogResult = DialogResult.OK,
            };
            var cancelButton = new Button
            {
                Text = cancelText ?? "取消",
                Size = new Size(104, buttonHeight),
                Location = new Point(width - margin - 104 - 116, y),
                DialogResult = DialogResult.Cancel,
            };
            okButton.Click += (_, __) => CaptureResult();
            CancelButton = cancelButton;

            Controls.Add(okButton);
            Controls.Add(cancelButton);

            if (enterConfirms)
            {
                AcceptButton = okButton;
            }

            var clientHeight = y + buttonHeight + 22;
            ClientSize = new Size(width, Math.Max(280, Math.Min(760, clientHeight)));

            _timeoutTimer = new Timer { Interval = Math.Max(5, timeoutSeconds) * 1000 };
            _timeoutTimer.Tick += (_, __) =>
            {
                Result.TimedOut = true;
                Result.Cancelled = true;
                DialogResult = DialogResult.Cancel;
                Close();
            };
            _timeoutTimer.Start();
        }

        public PromptResult Result { get; }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!Result.TimedOut && DialogResult == DialogResult.OK)
            {
                CaptureResult();
            }
            else if (!Result.TimedOut && DialogResult != DialogResult.OK)
            {
                Result.Cancelled = true;
            }

            _timeoutTimer?.Stop();
            base.OnFormClosing(e);
        }

        private void CaptureResult()
        {
            var checkedRadio = _radios.FirstOrDefault(r => r.Checked);
            if (checkedRadio != null)
            {
                Result.SelectedIndex = (int)checkedRadio.Tag;
            }

            if (_freeTextBox != null)
            {
                Result.FreeText = _freeTextBox.Text;
            }

            if (_sessionCheckBox != null)
            {
                Result.AllowSession = _sessionCheckBox.Checked;
            }

            Result.Cancelled = false;
        }

        private sealed class WindowOwner : IWin32Window
        {
            public WindowOwner(IntPtr handle)
            {
                Handle = handle;
            }

            public IntPtr Handle { get; }
        }
    }
}
