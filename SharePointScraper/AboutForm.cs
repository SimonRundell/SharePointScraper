using System.Diagnostics;

namespace SharePointScraper;

/// <summary>
/// Modal "About" dialog: Exeter College logo, author/department credit, and the Creative Commons
/// licence this app is released under. Licence text here is a plain-English precis, not the full
/// legal text, matching LICENSE - the canonical text lives only at the linked URL.
/// </summary>
public class AboutForm : Form
{
    public AboutForm()
    {
        Text = "About SharePoint Scraper";
        Width = 520;
        Height = 480;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;

        var iconPath = Path.Combine(AppContext.BaseDirectory, "SharePointScraper.ico");
        if (File.Exists(iconPath)) Icon = new Icon(iconPath);

        // FlowLayoutPanel (TopDown), not TableLayoutPanel: a single-column TableLayoutPanel here was
        // sizing its one column to a shared width derived from all children, which clipped the widest
        // one (the licence link) regardless of that control's own Width/AutoSize settings. FlowLayoutPanel
        // stacks children at their own natural size with no shared-column sizing to fight.
        var layout = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            Padding = new Padding(16),
            AutoSize = true
        };

        // Loading is wrapped so a failure is visible in the dialog itself (a red diagnostic label)
        // instead of just a silent gap - a blank space alone doesn't tell us whether the file was
        // missing, failed to decode, or loaded fine but something about layout hid it.
        var logoPath = Path.Combine(AppContext.BaseDirectory, "exeter-college-black-text.png");
        if (!File.Exists(logoPath))
        {
            layout.Controls.Add(new Label
            {
                Text = $"(logo not found: {logoPath})",
                ForeColor = Color.Firebrick,
                AutoSize = true,
                Margin = new Padding(3, 3, 3, 12)
            });
        }
        else
        {
            try
            {
                var logo = new PictureBox
                {
                    Image = Image.FromFile(logoPath),
                    SizeMode = PictureBoxSizeMode.Zoom,
                    Width = 220,
                    Height = 90,
                    BorderStyle = BorderStyle.FixedSingle,
                    Margin = new Padding(3, 3, 3, 12)
                };
                layout.Controls.Add(logo);
            }
            catch (Exception ex)
            {
                layout.Controls.Add(new Label
                {
                    Text = $"(logo failed to load: {ex.Message})",
                    ForeColor = Color.Firebrick,
                    AutoSize = true,
                    Margin = new Padding(3, 3, 3, 12)
                });
            }
        }

        var lblTitle = new Label
        {
            Text = "SharePoint Scraper",
            Font = new Font(Font.FontFamily, 13, FontStyle.Bold),
            AutoSize = true,
            Margin = new Padding(3, 3, 3, 3)
        };
        layout.Controls.Add(lblTitle);

        var lblCredit = new Label
        {
            Text = "Developed by Simon Rundell\nDepartment of Cybersecurity and Digital Technologies\nExeter College",
            AutoSize = true,
            Margin = new Padding(3, 6, 3, 12)
        };
        layout.Controls.Add(lblCredit);

        var lblLicenceHeading = new Label
        {
            Text = "Licence",
            Font = new Font(Font.FontFamily, 9, FontStyle.Bold),
            AutoSize = true,
            Margin = new Padding(3, 3, 3, 3)
        };
        layout.Controls.Add(lblLicenceHeading);

        var lblLicence = new Label
        {
            Text = "This work is licensed under Creative Commons Attribution-NonCommercial-ShareAlike " +
                   "4.0 International (CC BY-NC-SA 4.0). You are free to share and adapt it, provided " +
                   "you give appropriate credit, do not use it commercially, and distribute any " +
                   "derivative work under this same licence.",
            AutoSize = true,
            MaximumSize = new Size(420, 0),
            Margin = new Padding(3, 3, 3, 6)
        };
        layout.Controls.Add(lblLicence);

        var linkLicence = new LinkLabel
        {
            Text = "https://creativecommons.org/licenses/by-nc-sa/4.0/",
            AutoSize = true,
            Margin = new Padding(3, 3, 3, 12)
        };
        linkLicence.LinkClicked += (_, _) =>
            Process.Start(new ProcessStartInfo(linkLicence.Text) { UseShellExecute = true });
        layout.Controls.Add(linkLicence);

        var btnClose = new Button { Text = "Close", DialogResult = DialogResult.OK, AutoSize = true };

        var buttonPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Padding = new Padding(8)
        };
        buttonPanel.Controls.Add(btnClose);

        Controls.Add(layout);
        Controls.Add(buttonPanel);
        AcceptButton = btnClose;
        CancelButton = btnClose;
    }
}
