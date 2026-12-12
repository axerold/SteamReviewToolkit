using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Threading;
using System.Windows.Forms;

namespace SteamReviewToolkit.AddIn
{
    internal sealed class ReleaseDialog : Form
    {
        private const string SteamProfile = "https://steamcommunity.com/id/axerold2000/";
        private readonly Label status = new Label { AutoSize = true, MaximumSize = new Size(360, 0) };
        private readonly LinkLabel releases = new LinkLabel { AutoSize = true };
        private readonly FlowLayoutPanel content = new FlowLayoutPanel
        {
            AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false,
            Dock = DockStyle.Fill, Padding = new Padding(16)
        };
        private string releaseUrl = GitHubReleases.Repository + "/releases";
        private CancellationTokenSource check;
        private bool closed;

        internal ReleaseDialog(bool checkUpdates)
        {
            Text = checkUpdates ? "Проверка обновлений" : "О надстройке";
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            AutoScaleMode = AutoScaleMode.Font;
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ShowInTaskbar = false;
            MinimizeBox = false;
            MaximizeBox = false;
            Controls.Add(content);
            AddLabel("Steam Review Toolkit");
            AddLabel("Установленная версия — " + (GitHubReleases.Installed?.Label ?? "локальная сборка"));

            if (checkUpdates)
            {
                status.Text = "Проверяем релизы на GitHub…";
                content.Controls.Add(status);
                releases.Text = "Релизы на GitHub";
                releases.LinkClicked += (_, __) => OpenLink(releaseUrl);
                content.Controls.Add(releases);
                Shown += (_, __) => CheckForUpdates();
            }
            else
            {
                AddLabel("Автор — Axerold");
                AddLink("Репозиторий на GitHub", GitHubReleases.Repository);
                AddLink("Профиль автора в Steam", SteamProfile);
            }

            var close = new Button { Text = "Закрыть", AutoSize = true, Margin = new Padding(3, 12, 3, 3) };
            close.Click += (_, __) => Close();
            content.Controls.Add(close);
            CancelButton = close;
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            closed = true;
            check?.Cancel();
            base.OnFormClosed(e);
        }

        private async void CheckForUpdates()
        {
            using (var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(12)))
            {
                check = cancellation;
                try
                {
                    var installed = GitHubReleases.Installed;
                    var latest = await GitHubReleases.FindLatestAsync(installed?.IsTest == true, cancellation.Token);
                    if (closed)
                        return;
                    if (latest == null)
                        status.Text = "Для этого канала пока нет релизов с установщиком.";
                    else if (installed == null || latest.IsNewerThan(installed))
                    {
                        status.Text = installed == null ? $"Последний доступный релиз — {latest.Label}." :
                            $"Доступна версия {latest.Label}. Перед установкой сохраните документы и закройте Word.";
                        releaseUrl = latest.Page;
                        releases.Text = "Открыть страницу этого релиза";
                    }
                    else
                        status.Text = "Обновлений нет.";
                }
                catch (OperationCanceledException)
                {
                    if (!closed)
                        status.Text = "GitHub не ответил вовремя. Повторите проверку позже.";
                }
                catch (Exception error) when (error is HttpRequestException || error is SerializationException ||
                                              error is System.Xml.XmlException)
                {
                    if (!closed)
                        status.Text = "Не удалось проверить обновления. Проверьте интернет или откройте релизы в браузере.";
                }
                finally
                {
                    check = null;
                }
            }
        }

        private void AddLabel(string text) => content.Controls.Add(new Label { Text = text, AutoSize = true });

        private void AddLink(string label, string url)
        {
            var link = new LinkLabel { Text = label, AutoSize = true };
            link.LinkClicked += (_, __) => OpenLink(url);
            content.Controls.Add(link);
        }

        private void OpenLink(string url)
        {
            try
            {
                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true })?.Dispose();
            }
            catch (Win32Exception)
            {
                MessageBox.Show(this, "Не удалось открыть браузер.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
