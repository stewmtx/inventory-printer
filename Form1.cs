#nullable disable
using System;
using System.Drawing;
using System.Windows.Forms;
using bpac;  // Requires COM reference to Brother b-PAC Type Library

namespace inventory_printer   // <-- MUST match the namespace used in Program.cs
{
    public class Form1 : Form
    {
        private const string LABEL_PATH = @"C:\labels\inventory label.lbx";
        private const string OBJECT_NAME = "barcode1";   // Name of object in the LBX template

        private Button _buttonPrint;
        private Button _buttonExit;
        private TextBox _logBox;

        public Form1()
        {
            ConfigureForm();
            BuildUiControls();
        }

        private void ConfigureForm()
        {
            this.Text = "Inventory Label Printer";
            this.StartPosition = FormStartPosition.CenterScreen;
            this.ClientSize = new Size(420, 230);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
        }

        private void BuildUiControls()
        {
            // Print button
            _buttonPrint = new Button();
            _buttonPrint.Text = "Print Inventory Labels";
            _buttonPrint.Size = new Size(280, 40);
            _buttonPrint.Location = new Point(70, 30);
            _buttonPrint.BackColor = Color.FromArgb(0xE5, 0xF1, 0xFB);
            _buttonPrint.Click += ButtonPrint_Click;
            this.Controls.Add(_buttonPrint);

            // Exit button
            _buttonExit = new Button();
            _buttonExit.Text = "Exit";
            _buttonExit.Size = new Size(80, 30);
            _buttonExit.Location = new Point((this.ClientSize.Width - _buttonExit.Width) / 2, 90);
            _buttonExit.Click += ButtonExit_Click;
            this.Controls.Add(_buttonExit);

            // Log box
            _logBox = new TextBox();
            _logBox.Multiline = true;
            _logBox.ReadOnly = true;
            _logBox.ScrollBars = ScrollBars.Vertical;
            _logBox.Location = new Point(10, 130);
            _logBox.Size = new Size(this.ClientSize.Width - 20, 90);
            _logBox.Font = new Font("Consolas", 8.5f);
            this.Controls.Add(_logBox);
        }

        private void ButtonExit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void ButtonPrint_Click(object sender, EventArgs e)
        {
            _buttonPrint.Enabled = false;
            _buttonPrint.BackColor = Color.Lime;

            try
            {
                RunPrintWorkflow();
            }
            finally
            {
                _buttonPrint.BackColor = Color.FromArgb(0xE5, 0xF1, 0xFB);
                _buttonPrint.Enabled = true;
            }
        }

        // =========================
        //  Main print workflow
        // =========================
        // =========================
        //  Main print workflow
        // =========================
        private void RunPrintWorkflow()
        {
            Log("_RePrintBarcode() started");

            // 1) Get Mitek Part Number
            if (!SimpleInputBox.Show("Inventory Label",
                                     "Scan Mitek Part Number barcode, then click OK.",
                                     "",
                                     out string mitekPart))
            {
                Log("User cancelled at Mitek Part Number prompt.");
                return;
            }

            mitekPart = mitekPart.Trim();
            if (string.IsNullOrWhiteSpace(mitekPart))
            {
                MessageBox.Show(this,
                                "Mitek Part Number cannot be blank.",
                                "Inventory Label",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error);
                Log("Blank Mitek Part Number entered.");
                return;
            }

            // 2) Get Reel Quantity
            if (!SimpleInputBox.Show("Inventory Label",
                                     "How many reels are in the shipment?",
                                     "1",
                                     out string reelQtyText))
            {
                Log("User cancelled at Reel Quantity prompt.");
                return;
            }

            reelQtyText = reelQtyText.Trim();
            if (!int.TryParse(reelQtyText, out int reelQty))
            {
                MessageBox.Show(this,
                                "Reel quantity must be a whole number (1, 2, 3, ...).",
                                "Inventory Label",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error);
                Log("Invalid Reel Quantity (non-integer): " + reelQtyText);
                return;
            }

            if (reelQty < 1)
            {
                MessageBox.Show(this,
                                "Reel quantity must be at least 1.",
                                "Inventory Label",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error);
                Log("Invalid Reel Quantity (<1): " + reelQty);
                return;
            }

            Log($"Mitek Part Number: {mitekPart} | Reel Qty: {reelQty}");

            // 3) b-PAC printing
            try
            {
                // Create b-PAC Document via COM ProgID
                Type t = Type.GetTypeFromProgID("bpac.Document");
                if (t == null)
                {
                    MessageBox.Show(this,
                                    "Brother b-PAC runtime is not installed for this platform.\n" +
                                    "Please install b-PAC and try again.",
                                    "Inventory Label Printer",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Error);
                    Log("ERROR: Type.GetTypeFromProgID(\"bpac.Document\") returned null.");
                    return;
                }

                bpac.Document doc = (bpac.Document)Activator.CreateInstance(t);

                Log("Opening label template: " + LABEL_PATH);
                bool opened = doc.Open(LABEL_PATH);
                if (!opened)
                {
                    int err = doc.ErrorCode;
                    MessageBox.Show(this,
                                    "Failed to open label template:\n" + LABEL_PATH +
                                    "\nErrorCode: " + err,
                                    "Inventory Label Printer",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Error);
                    Log($"ERROR: doc.Open() failed. ErrorCode={err}");
                    return;
                }

                // ---- Printer selection / diagnostics ----
                object printersObj = doc.Printer.GetInstalledPrinters();
                if (printersObj is Array printers && printers.Length > 0)
                {
                    Log("Printers visible to b-PAC:");
                    for (int i = 0; i < printers.Length; i++)
                    {
                        Log($"  [{i}] {printers.GetValue(i)}");
                    }

                    // For now pick the first one.
                    string printerName = printers.GetValue(0)?.ToString() ?? "";
                    Log("Setting printer to: " + printerName);

                    bool setRet = doc.SetPrinter(printerName, true);
                    Log("SetPrinter returned: " + setRet);
                }
                else
                {
                    Log("No printers returned by doc.Printer.GetInstalledPrinters()");
                }

                // ---- Apply label data ----
                bpac.Object obj = doc.GetObject(OBJECT_NAME);
                if (obj == null)
                {
                    MessageBox.Show(this,
                                    $"Label object \"{OBJECT_NAME}\" was not found in the template.",
                                    "Inventory Label Printer",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Error);
                    Log($"ERROR: GetObject(\"{OBJECT_NAME}\") returned null.");
                    doc.Close();
                    return;
                }

                obj.Text = mitekPart;
                Log($"Applied Mitek Part Number to object \"{OBJECT_NAME}\": {mitekPart}");

                // high-resolution start
                bool startRet = doc.StartPrint("Inventory Label", PrintOptionConstants.bpoHighResolution);
                Log("StartPrint returned: " + startRet);

                for (int i = 1; i <= reelQty; i++)
                {
                    bool printRet = doc.PrintOut(1, PrintOptionConstants.bpoHighResolution);
                    Log($"PrintOut (label {i} of {reelQty}) returned: " + printRet);
                }

                doc.EndPrint();
                Log("EndPrint called.");

                int finalErr = doc.ErrorCode;
                Log("b-PAC ErrorCode after printing: " + finalErr);

                doc.Close();
                Log("_RePrintBarcode() finished.");
            }
            catch (Exception ex)
            {
                MessageBox.Show(this,
                                "An error occurred while printing:\n" + ex.Message,
                                "Inventory Label Printer",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error);
                Log("EXCEPTION: " + ex);
            }



        }

        private void Log(string message)
        {
            string line = $"{DateTime.Now:HH:mm:ss}  {message}";
            Console.WriteLine(line);

            if (_logBox != null && !_logBox.IsDisposed)
            {
                _logBox.AppendText(line + Environment.NewLine);
            }
        }
    }

    // =========================
    //  Simple InputBox helper
    // =========================
    internal static class SimpleInputBox
    {
        /// <summary>
        /// Shows a simple modal input dialog.
        /// Returns true if OK was pressed; false if cancelled.
        /// </summary>
        public static bool Show(string title, string prompt, string defaultValue, out string result)
        {
            using (Form form = new Form())
            using (Label label = new Label())
            using (TextBox textBox = new TextBox())
            using (Button buttonOk = new Button())
            using (Button buttonCancel = new Button())
            {
                form.Text = title;
                form.StartPosition = FormStartPosition.CenterParent;
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MinimizeBox = false;
                form.MaximizeBox = false;
                form.ClientSize = new Size(420, 150);
                form.ShowIcon = false;
                form.ShowInTaskbar = false;

                label.Text = prompt;
                label.AutoSize = false;
                label.Location = new Point(10, 10);
                label.Size = new Size(form.ClientSize.Width - 20, 50);

                textBox.Text = defaultValue ?? "";
                textBox.Location = new Point(10, 70);
                textBox.Size = new Size(form.ClientSize.Width - 20, 23);
                textBox.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;

                buttonOk.Text = "OK";
                buttonOk.DialogResult = DialogResult.OK;
                buttonOk.Location = new Point(form.ClientSize.Width - 180, 110);
                buttonOk.Size = new Size(80, 25);

                buttonCancel.Text = "Cancel";
                buttonCancel.DialogResult = DialogResult.Cancel;
                buttonCancel.Location = new Point(form.ClientSize.Width - 90, 110);
                buttonCancel.Size = new Size(80, 25);

                form.AcceptButton = buttonOk;
                form.CancelButton = buttonCancel;

                form.Controls.AddRange(new Control[] { label, textBox, buttonOk, buttonCancel });

                var dialogResult = form.ShowDialog();
                if (dialogResult == DialogResult.OK)
                {
                    result = textBox.Text;
                    return true;
                }

                result = defaultValue ?? "";
                return false;
            }
        }
    }
}
