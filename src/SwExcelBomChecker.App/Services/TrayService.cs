using System;
using System.Drawing;
using System.IO;
using System.Windows;
using System.Windows.Forms;
using Application = System.Windows.Application;

namespace SwExcelBomChecker.Services
{
    public sealed class TrayService : IDisposable
    {
        private readonly NotifyIcon _notifyIcon;
        private readonly ToolStripMenuItem _autoHideMenuItem;
        private readonly ToolStripMenuItem _lastReportMenuItem;

        public event Action OpenSettingsRequested;
        public event Action ShowDockRequested;
        public event Action OpenLastReportRequested;
        public event Action<bool> AutoHideToggled;
        public event Action ExitRequested;

        public TrayService(bool initialAutoHide)
        {
            var menu = new ContextMenuStrip();

            var settingsItem = new ToolStripMenuItem("Настройки SwExcelBomChecker...");
            settingsItem.Font = new Font(settingsItem.Font, System.Drawing.FontStyle.Bold);
            settingsItem.Click += (_, __) => OpenSettingsRequested?.Invoke();

            var showDockItem = new ToolStripMenuItem("Показать панель сверки");
            showDockItem.Click += (_, __) => ShowDockRequested?.Invoke();

            _lastReportMenuItem = new ToolStripMenuItem("Открыть последний отчёт") { Enabled = false };
            _lastReportMenuItem.Click += (_, __) => OpenLastReportRequested?.Invoke();

            _autoHideMenuItem = new ToolStripMenuItem("Скрывать пилюлю за край экрана")
            {
                CheckOnClick = true,
                Checked = initialAutoHide
            };
            _autoHideMenuItem.CheckedChanged += (_, __) => AutoHideToggled?.Invoke(_autoHideMenuItem.Checked);

            var exitItem = new ToolStripMenuItem("Выход");
            exitItem.Click += (_, __) => ExitRequested?.Invoke();

            menu.Items.Add(settingsItem);
            menu.Items.Add(showDockItem);
            menu.Items.Add(_lastReportMenuItem);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(_autoHideMenuItem);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(exitItem);

            _notifyIcon = new NotifyIcon
            {
                Icon = LoadAppIcon(),
                Text = "SwExcelBomChecker — Сверка SolidWorks ↔ Excel",
                ContextMenuStrip = menu,
                Visible = true
            };

            _notifyIcon.MouseClick += (s, e) =>
            {
                if (e.Button == MouseButtons.Left)
                {
                    OpenSettingsRequested?.Invoke();
                }
            };
        }

        public void SetAutoHideChecked(bool autoHide)
        {
            if (_autoHideMenuItem.Checked != autoHide)
            {
                _autoHideMenuItem.Checked = autoHide;
            }
        }

        public void SetHasLastReport(bool hasReport)
        {
            _lastReportMenuItem.Enabled = hasReport;
        }

        public void UpdateTooltip(bool swRunning, int excelCount)
        {
            string sw = swRunning ? "SW: активен" : "SW: не запущен";
            string text = $"SwExcelBomChecker ({sw}, Excel: {excelCount})";
            _notifyIcon.Text = text.Length > 63 ? text.Substring(0, 63) : text;
        }

        public void Dispose()
        {
            _notifyIcon.Visible = false;
            _notifyIcon.Dispose();
        }

        private static Icon LoadAppIcon()
        {
            try
            {
                var info = Application.GetResourceStream(new Uri("pack://application:,,,/Resources/Icons/app_icon.ico"));
                if (info?.Stream != null)
                {
                    using (Stream stream = info.Stream)
                    {
                        return new Icon(stream);
                    }
                }
            }
            catch
            {
            }

            return SystemIcons.Application;
        }
    }
}
