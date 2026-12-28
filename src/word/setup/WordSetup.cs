using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("index — вкладка Word")]
[assembly: AssemblyProduct("index")]

namespace IndexWord
{
    internal static class WordSetup
    {
        const string Title = "index — вкладка Word";
        const string ProgId = "Index.WordAddin";
        const string ClassId = "{F1BF13B0-A688-45D6-87C1-706FBEF4D22A}";
        const string Prog = @"Software\Classes\" + ProgId;
        const string Clsid = @"Software\Classes\CLSID\" + ClassId;
        const string Server = Clsid + @"\InprocServer32";
        const string Addin = @"Software\Microsoft\Office\Word\Addins\" + ProgId;
        const string ClassName = "IndexWord.Addin";
        static readonly string Folder = AppDomain.CurrentDomain.BaseDirectory;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        static extern bool GetBinaryType(string path, out uint type);

        static void CheckWord(bool remove)
        {
            int session = Process.GetCurrentProcess().SessionId;
            foreach (var word in Process.GetProcessesByName("WINWORD"))
            {
                using (word)
                    if (word.SessionId == session)
                        throw new InvalidOperationException("Сохраните документы, закройте Word и повторите попытку.");
            }
            if (remove) return;

            // Some Office installations do not publish App Paths. Only reject a known 32-bit Word.
            const string appPath = @"\Software\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE";
            var path = (Registry.GetValue("HKEY_CURRENT_USER" + appPath, "", null) ??
                        Registry.GetValue("HKEY_LOCAL_MACHINE" + appPath, "", null)) as string;
            uint type;
            if (path != null && GetBinaryType(path.Trim('"'), out type) && type == 0)
                throw new InvalidOperationException("Обнаружен 32-разрядный Word. Для этой вкладки нужен Word x64.");
        }

        internal static void Register(RegistryKey root, string library, string assembly)
        {
            using (var key = root.CreateSubKey(Prog)) key.SetValue("", "index Word add-in");
            using (var key = root.CreateSubKey(Prog + @"\CLSID")) key.SetValue("", ClassId);
            using (var key = root.CreateSubKey(Clsid)) key.SetValue("", "index Word add-in");
            using (var key = root.CreateSubKey(Clsid + @"\ProgID")) key.SetValue("", ProgId);
            using (var key = root.CreateSubKey(Server))
            {
                key.SetValue("", "mscoree.dll");
                key.SetValue("ThreadingModel", "Both");
                key.SetValue("Class", ClassName);
                key.SetValue("Assembly", assembly);
                key.SetValue("RuntimeVersion", "v4.0.30319");
                key.SetValue("CodeBase", new Uri(library).AbsoluteUri);
            }
            using (var key = root.CreateSubKey(Addin))
            {
                key.SetValue("FriendlyName", "index");
                key.SetValue("Description", "index — формулы, нумерация и ссылки");
                key.SetValue("LoadBehavior", 3);
            }
        }

        internal static void Remove(RegistryKey root, string library)
        {
            using (var key = root.OpenSubKey(Server))
            {
                if (key == null) throw new InvalidOperationException("Вкладка index не зарегистрирована.");
                if (!String.Equals(key.GetValue("CodeBase") as string, new Uri(library).AbsoluteUri,
                                   StringComparison.OrdinalIgnoreCase) || key.GetValue("Class") as string != ClassName)
                    throw new InvalidOperationException("Вкладка зарегистрирована из другой папки. Запустите утилиту оттуда.");
            }
            root.DeleteSubKeyTree(Addin, false);
            root.DeleteSubKeyTree(Prog, false);
            root.DeleteSubKeyTree(Clsid, false);
        }

        static void Apply(bool remove)
        {
            CheckWord(remove);
            string library = Path.Combine(Folder, "Index.Word.dll");
            if (remove)
            {
                Remove(Registry.CurrentUser, library);
                return;
            }
            string editor = Path.Combine(Folder, "index.exe");
            if (!File.Exists(editor) || !File.Exists(library))
                throw new FileNotFoundException("Распакуйте index.exe, Index.Word.dll и Index.WordSetup.exe в одну папку.");
            var assembly = AssemblyName.GetAssemblyName(library);
            if (assembly.Name != "Index.Word" || assembly.ProcessorArchitecture != ProcessorArchitecture.Amd64)
                throw new InvalidOperationException("Нужна библиотека Index.Word.dll из сборки x64.");
            using (var process = Process.Start(new ProcessStartInfo(editor, "-RegServer") { UseShellExecute = false }))
            {
                process.WaitForExit();
                if (process.ExitCode != 0)
                    throw new InvalidOperationException("Не удалось зарегистрировать редактор. Код Windows " + process.ExitCode);
            }
            Register(Registry.CurrentUser, library, assembly.FullName);
        }

        static Form CreateDialog()
        {
            var dialog = new Form {
                Text = Title, StartPosition = FormStartPosition.CenterScreen, Font = SystemFonts.MessageBoxFont,
                FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false,
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(14)
            };
            var panel = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, Location = new Point(14, 14) };
            panel.Controls.Add(new Label {
                AutoSize = true, UseMnemonic = false, MaximumSize = new Size(460, 0), Margin = new Padding(3, 3, 3, 14),
                Text = "Вкладка index для Word x64 будет доступна только вам.\nЗакройте Word перед изменением настроек.\n\n" +
                       "Папка редактора и надстройки\n" + Folder
            });
            var buttons = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
            var install = new Button { Text = "Подключить", AutoSize = true, DialogResult = DialogResult.OK };
            var remove = new Button { Text = "Отключить", AutoSize = true, DialogResult = DialogResult.No };
            var cancel = new Button { Text = "Отмена", AutoSize = true, DialogResult = DialogResult.Cancel };
            buttons.Controls.AddRange(new Control[] { install, remove, cancel });
            panel.Controls.Add(buttons);
            dialog.Controls.Add(panel);
            dialog.AcceptButton = install;
            dialog.CancelButton = cancel;
            return dialog;
        }

        [STAThread]
        static int Main(string[] args)
        {
            bool interactive = args.Length == 0;
            try
            {
                if (interactive || (args.Length == 1 && args[0] == "-Install"))
                {
                    string editor = Path.Combine(Folder, "index.exe");
                    if (File.Exists(editor))
                    {
                        using (var process = Process.Start(new ProcessStartInfo(editor, "-preferences") { UseShellExecute = false }))
                        {
                            process.WaitForExit();
                            if (process.ExitCode != 0 && interactive)
                                MessageBox.Show("Не удалось создать профили в папке Preferences рядом с index.exe. " +
                                    "Встроенные настройки по-прежнему доступны.", Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }
                }
                bool remove;
                if (interactive)
                {
                    Application.EnableVisualStyles();
                    using (var dialog = CreateDialog())
                    {
                        var choice = dialog.ShowDialog();
                        if (choice != DialogResult.OK && choice != DialogResult.No) return 0;
                        remove = choice == DialogResult.No;
                    }
                }
                else
                {
                    if (args.Length != 1 || (args[0] != "-Install" && args[0] != "-Remove")) return 87;
                    remove = args[0] == "-Remove";
                }
                Apply(remove);
                if (interactive)
                    MessageBox.Show(remove ? "Вкладка отключена. Регистрация редактора сохранена." :
                        "Вкладка зарегистрирована. Откройте Word и выберите «index».", Title,
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                return 0;
            }
            catch (Exception ex)
            {
                if (interactive) MessageBox.Show(ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                {
                    using (var error = new StreamWriter(Console.OpenStandardError(), new System.Text.UTF8Encoding(false)))
                        error.WriteLine(ex.Message);
                }
                return 1;
            }
        }
    }
}
