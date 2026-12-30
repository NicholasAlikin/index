if (-not ('IndexSmoke' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class IndexSmoke {
    delegate bool Visit(IntPtr hwnd, IntPtr data);
    [DllImport("user32")] static extern bool EnumWindows(Visit visit, IntPtr data);
    [DllImport("user32")] static extern bool EnumChildWindows(IntPtr parent, Visit visit, IntPtr data);
    [DllImport("user32")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
    [DllImport("user32")] static extern int GetDlgCtrlID(IntPtr hwnd);
    [DllImport("user32")] public static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32")] public static extern bool IsWindow(IntPtr hwnd);
    [DllImport("user32")] public static extern bool IsWindowEnabled(IntPtr hwnd);
    [DllImport("user32")] static extern IntPtr GetAncestor(IntPtr hwnd, int flags);
    [DllImport("user32")] public static extern IntPtr GetDlgItem(IntPtr hwnd, int id);
    [DllImport("user32")] public static extern IntPtr GetLastActivePopup(IntPtr hwnd);
    public static void SetText(IntPtr hwnd, string value) {
        var buffer = Marshal.StringToHGlobalUni(value);
        try { Send(hwnd, 0x000C, 0, buffer); }
        finally { Marshal.FreeHGlobal(buffer); }
    }
    public static IntPtr Pane(IntPtr edit, int id) { return GetDlgItem(GetAncestor(edit, 1), id); }
    public static void DoubleClick(IntPtr pane) {
        PostMessage(pane, 0x0203, (IntPtr)1, (IntPtr)0x40004);
        PostMessage(pane, 0x0202, IntPtr.Zero, (IntPtr)0x40004);
    }
    public static void Button(IntPtr dialog, int id) {
        Send(GetDlgItem(dialog, id), 0x00F5, 0, IntPtr.Zero);
    }
    public static void PostButton(IntPtr dialog, int id) {
        if (!PostMessage(GetDlgItem(dialog, id), 0x00F5, IntPtr.Zero, IntPtr.Zero))
            throw new Exception("Could not post BM_CLICK.");
    }
    public static void PostCommand(IntPtr edit, int id) {
        if (!PostMessage(Root(edit), 0x0111, (IntPtr)id, IntPtr.Zero))
            throw new Exception("Could not post WM_COMMAND.");
    }
    public static bool Checked(IntPtr dialog, int id) {
        IntPtr result;
        if (SendMessageTimeout(GetDlgItem(dialog, id), 0x00F0, IntPtr.Zero, IntPtr.Zero, 2, 3000, out result) == IntPtr.Zero)
            throw new Exception("Could not read button state.");
        return result == (IntPtr)1;
    }
    public static void Check(IntPtr dialog, int id, bool state) {
        Send(GetDlgItem(dialog, id), 0x00F1, state ? 1 : 0, IntPtr.Zero);
    }
    [DllImport("user32")] public static extern bool PrintWindow(IntPtr hwnd, IntPtr target, uint flags);
    [DllImport("user32")] public static extern bool GetWindowRect(IntPtr hwnd, [Out] int[] rect);
    [DllImport("user32")] static extern bool GetClientRect(IntPtr hwnd, [Out] int[] rect);
    [DllImport("user32")] public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
    [StructLayout(LayoutKind.Sequential)] struct GuiThreadInfo {
        public int size, flags;
        public IntPtr active, focus, capture, menu, move, caret;
        public int left, top, right, bottom;
    }
    [DllImport("user32")] static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);
    public static int[] Caret(IntPtr edit) {
        var info = new GuiThreadInfo { size = Marshal.SizeOf<GuiThreadInfo>() };
        int owner;
        if (!GetGUIThreadInfo(GetWindowThreadProcessId(edit, out owner), ref info) || info.caret != edit)
            throw new Exception("Formula control has no caret.");
        return new int[] { info.left, info.top, info.right, info.bottom };
    }
    public static void CheckCaretVisible(IntPtr edit) {
        int[] area = new int[4];
        var saved = SetThreadDpiAwarenessContext((IntPtr)(-4));
        try {
            int[] p = Caret(edit);
            if (!GetClientRect(edit, area) || p[0] < 0 || p[1] < 0 || p[2] > area[2] || p[3] > area[3])
                throw new Exception("Caret outside control: " + string.Join(",", p) +
                                    " in " + string.Join(",", area));
        } finally { SetThreadDpiAwarenessContext(saved); }
    }
    public static void Click(IntPtr edit, int x, int y) {
        IntPtr point = (IntPtr)((y << 16) | (x & 0xFFFF));
        var saved = SetThreadDpiAwarenessContext((IntPtr)(-4));
        try {
            Send(edit, 0x0201, 1, point);
            Send(edit, 0x0202, 0, point);
        } finally { SetThreadDpiAwarenessContext(saved); }
    }
    public static void Mouse(IntPtr edit, uint message, int x, int y) {
        var saved = SetThreadDpiAwarenessContext((IntPtr)(-4));
        try {
            Send(edit, message, message == 0x202 ? 0 : 1, (IntPtr)((y<<16) | (x & 0xFFFF)));
        } finally { SetThreadDpiAwarenessContext(saved); }
    }
    public static void DoubleClickText(IntPtr edit, int x, int y) {
        Click(edit, x, y);
        IntPtr point = (IntPtr)((y << 16) | (x & 0xFFFF));
        Send(edit, 0x0203, 1, point);
        Send(edit, 0x0202, 0, point);
    }
    public static void Extend(IntPtr edit, int[] caret) {
        var saved = SetThreadDpiAwarenessContext((IntPtr)(-4));
        try {
            var point = (IntPtr)((((caret[1]+caret[3])/2)<<16) | (caret[0] & 0xFFFF));
            Send(edit, 0x0201, 5, point); // Shift+click at the other end
            Send(edit, 0x0202, 4, point);
        } finally { SetThreadDpiAwarenessContext(saved); }
    }
    [DllImport("user32")] static extern IntPtr GetWindow(IntPtr hwnd, int command);
    [DllImport("user32")] public static extern uint GetDpiForWindow(IntPtr hwnd);
    [DllImport("user32")] public static extern uint GetCaretBlinkTime();
    public static IntPtr OpenPalette(IntPtr edit, int group) {
        Button(GetAncestor(edit, 1), 1100 + group);
        IntPtr popup = IntPtr.Zero;
        EnumWindows((w, p) => {
            if (IsWindowVisible(w) && GetWindow(w, 4) == Root(edit)) {
                popup = w;
                return false;
            }
            return true;
        }, IntPtr.Zero);
        if (popup == IntPtr.Zero) throw new Exception("Missing palette " + group);
        return popup;
    }
    public static int CellSize(IntPtr popup, int group) {
        // A tall menu may be scaled down to fit the monitor's work area.
        int[] columns = {4,3,5,4,6,2,2,5,4,4,4,2,3,3,3,4,3,5,3,2};
        int[] bounds = new int[4];
        var old = SetThreadDpiAwarenessContext((IntPtr)(-4));
        try {
            if (!GetWindowRect(popup, bounds)) throw new Exception("Missing palette bounds");
        } finally { SetThreadDpiAwarenessContext(old); }
        return (bounds[2] - bounds[0] - 4) / columns[group];
    }
    public static void Hover(IntPtr popup, int group, int column, int row) {
        int cell = CellSize(popup, group);
        Send(popup, 0x0200, 0, (IntPtr)(((2 + cell*row + cell/2) << 16) | (2 + cell*column + cell/2)));
    }
    public static void Choose(IntPtr edit, int group, int column, int row) {
        IntPtr popup = OpenPalette(edit, group);
        int cell = CellSize(popup, group);
        Click(popup, 2 + cell*column + cell/2, 2 + cell*row + cell/2);
        if (IsWindowVisible(popup)) throw new Exception("Palette did not close");
    }
    public const string Templates = "frac{x+1}{√{a}}=∑{x_{i}}{i=1}{n}";
    public const string WithIntegral = Templates + "+∮{f(z) dz}{Γ}";
    public const string WithFences = "(frac{x+1}{a})=∑{x_{i}}{i=1}{n}";
    public static void TemplateSample(IntPtr edit, bool fences = false) {
        if (fences) Choose(edit,10,0,0);
        Choose(edit,11,0,0);
        Type(edit,"x+1");
        Key(edit,9);
        if (!fences) Choose(edit,11,0,3);
        Type(edit,"a");
        Key(edit,9);
        Key(edit,9);
        Type(edit,"=");
        Choose(edit,13,2,0);
        Type(edit,"x");
        Ctrl(edit,'L');
        Type(edit,"i");
        Key(edit,9);
        Key(edit,9);
        Type(edit,"i=1");
        Key(edit,9);
        Type(edit,"n");
        Key(edit,9);
        string actual = Read(edit);
        if (actual != (fences ? WithFences : Templates)) throw new Exception("Incorrect template fields: " + actual);
    }
    public static void ComparisonSample(IntPtr edit) {
        TemplateSample(edit);
        Type(edit,"+");
        Choose(edit,14,2,4);
        Type(edit,"f(z) dz");
        if (!Read(edit).EndsWith("∮{f(z) dz}{}")) throw new Exception("Incorrect contour integral.");
        Key(edit,9);
        Type(edit,"Γ");
        Key(edit,9);
        if (Read(edit) != WithIntegral) throw new Exception("Incorrect integral limits.");
    }
    public const string Groups = "⟨x|frac{a}{b}⟩=∏{√{√{x}}{3}}{k=1}{n}\n" +
        "∫{frac{x}{√{a}} dx}{0}{1}+∫{y}{t}\n" +
        "pre{i}{j}A limits{lim}{n}{0} □{^{AB}}→{a+b+c+d+e+f}{n→∞}";
    static void Field(IntPtr edit, string value = "") {
        Type(edit,value);
        Key(edit,9);
    }
    public static void GroupSample(IntPtr edit) {
        Choose(edit,10,2,7); // bra-ket with an asymmetric body
        Field(edit,"x");
        Choose(edit,11,0,0);
        Field(edit,"a"); Field(edit,"b"); Field(edit);
        Type(edit,"=");
        Choose(edit,17,2,0);
        Choose(edit,11,1,3);
        Choose(edit,11,0,3);
        Field(edit,"x"); Field(edit); Field(edit,"3");
        Field(edit); Field(edit,"k=1"); Field(edit,"n");
        Type(edit,"\r");
        Choose(edit,14,2,0);
        Choose(edit,11,0,0);
        Field(edit,"x");
        Choose(edit,11,0,3);
        Field(edit,"a"); Field(edit); Field(edit," dx"); Field(edit,"0"); Field(edit,"1");
        Type(edit,"+");
        Choose(edit,14,2,1);
        Field(edit,"y"); Field(edit,"t");
        Type(edit,"\r");
        Choose(edit,12,2,1);
        Field(edit,"i"); Field(edit,"j");
        Type(edit,"A ");
        Choose(edit,12,2,4);
        Field(edit,"lim"); Field(edit,"n"); Field(edit,"0");
        Type(edit," ");
        Choose(edit,19,0,2);
        Choose(edit,15,1,0);
        Field(edit,"AB"); Field(edit);
        Choose(edit,16,2,0);
        Field(edit,"a+b+c+d+e+f"); Field(edit,"n→∞");
    }
    public static IntPtr Root(IntPtr edit) { return GetAncestor(edit, 2); }
    [DllImport("user32", CharSet=CharSet.Unicode)] static extern bool PostMessage(IntPtr hwnd, uint msg, IntPtr w, IntPtr l);
    [DllImport("user32", CharSet=CharSet.Unicode)] static extern IntPtr SendMessageTimeout(
        IntPtr hwnd, uint msg, IntPtr w, IntPtr l, uint flags, uint ms, out IntPtr result);

    public static IntPtr Find(int pid) {
        IntPtr edit = IntPtr.Zero;
        int count = 0;
        EnumWindows((root, p) => {
            int owner;
            GetWindowThreadProcessId(root, out owner);
            if (owner == pid && IsWindowVisible(root)) {
                EnumChildWindows(root, (child, q) => {
                    if (GetDlgCtrlID(child) == 1001 && IsWindowVisible(child)) {
                        edit = child;
                        count++;
                    }
                    return true;
                }, IntPtr.Zero);
            }
            return true;
        }, IntPtr.Zero);
        if (count > 1) throw new Exception("More than one editor window. Stop the test.");
        return edit;
    }

    static void Send(IntPtr edit, uint msg, int w, IntPtr l) {
        IntPtr result;
        if (SendMessageTimeout(edit, msg, (IntPtr)w, l, 2, 3000, out result) == IntPtr.Zero)
            throw new Exception("Formula editor did not respond.");
    }
    public static string Read(IntPtr edit) {
        IntPtr buffer = Marshal.AllocHGlobal(4097 * 2);
        try {
            Send(edit, 0x000D, 4097, buffer); // WM_GETTEXT
            return Marshal.PtrToStringUni(buffer);
        } finally { Marshal.FreeHGlobal(buffer); }
    }
    public static void Command(IntPtr edit, int id) {
        Send(Root(edit), 0x0111, id, IntPtr.Zero);
    }
    public static void CloseFrame(IntPtr edit) {
        PostMessage(Root(edit), 0x0010, IntPtr.Zero, IntPtr.Zero);
    }
    public static void SystemClose(IntPtr edit) {
        // The system menu's Close command (Alt+F4), addressed to the test frame.
        PostMessage(Root(edit), 0x0112, (IntPtr)0xF060, IntPtr.Zero);
    }
    // Resolve the actual Ctrl binding from the built EXE. Never inject global keystrokes.
    [StructLayout(LayoutKind.Sequential)] struct Accel {
        public byte flags;
        public ushort key, command;
    }
    [DllImport("kernel32", CharSet=CharSet.Unicode)] static extern IntPtr LoadLibraryEx(string path, IntPtr file, uint flags);
    [DllImport("kernel32")] static extern bool FreeLibrary(IntPtr module);
    [DllImport("user32", CharSet=CharSet.Unicode)] static extern IntPtr LoadAccelerators(IntPtr module, IntPtr name);
    [DllImport("user32", CharSet=CharSet.Unicode)] static extern int CopyAcceleratorTable(IntPtr table, [Out] Accel[] keys, int count);
    public static void Ctrl(IntPtr edit, char key) { Shortcut(edit, key, 9); }
    public static void Shortcut(IntPtr edit, char key, int flags) {
        int pid;
        GetWindowThreadProcessId(edit, out pid);
        using (var app = System.Diagnostics.Process.GetProcessById(pid)) {
            var module = LoadLibraryEx(app.MainModule.FileName, IntPtr.Zero, 2);
            if (module == IntPtr.Zero) throw new Exception("Cannot read resources.");
            try {
                var table = LoadAccelerators(module, (IntPtr)128);
                var keys = new Accel[CopyAcceleratorTable(table, null, 0)];
                CopyAcceleratorTable(table, keys, keys.Length);
                foreach (var binding in keys) {
                    if ((binding.flags & 0x1D) == flags && binding.key == key) {
                        Command(edit, binding.command);
                        return;
                    }
                }
                throw new Exception("Unbound Ctrl+" + key);
            } finally { FreeLibrary(module); }
        }
    }
    public static void Type(IntPtr edit, string text) {
        foreach (char c in text) Send(edit, 0x0102, c, (IntPtr)1);
    }
    public static void Key(IntPtr edit, int key) {
        Send(edit, 0x0100, key, (IntPtr)1);
    }
    public static void PostKey(IntPtr edit, int key) {
        if (!PostMessage(edit, 0x0100, (IntPtr)key, (IntPtr)1))
            throw new Exception("Could not post keyboard message.");
    }
    public static void Replace(IntPtr edit, string text) {
        Command(edit, 0xE12A); // ID_EDIT_SELECT_ALL
        if (text.Length == 0) Key(edit, 0x2E);
        else Type(edit, text);
    }
    public static void Finish(IntPtr edit, bool apply) {
        // Word commits on WM_CLOSE. The File menu can explicitly discard a draft.
        if (apply) CloseFrame(edit);
        else PostCommand(edit, 32772);
    }
}
'@
}

$session = (Get-Process -Id $PID).SessionId
$editorExe = (Resolve-Path -LiteralPath "$PSScriptRoot\..\bin\index.exe").Path
$script:server = $null
$className = 'Equation.index.1'
$classId = '{68D31A42-66AC-4090-8B07-BED7B74924C3}'

function Assert-IndexRegistration {
    $classes = 'HKCU:\Software\Classes'
    $cls = "$classes\CLSID\$classId"
    $command = '"' + $editorExe + '"'
    $expected = @{
        "$classes\index.Equation.1\CLSID" = $classId
        "$classes\$className\CLSID" = $classId
        "$classes\$className" = 'index — формула'
        "$cls" = 'index — формула'
        "$cls\ProgID" = $className
        "$cls\LocalServer32" = $command
        "$cls\DefaultIcon" = "$command,0"
        "$cls\AuxUserType\3" = 'index'
    }
    foreach ($path in $expected.Keys) {
        if ((Get-Item -LiteralPath $path).GetValue('') -ne $expected[$path]) {
            throw "Unexpected registration at $path."
        }
    }
    if (!(Test-Path -LiteralPath "$cls\Insertable")) { throw 'Class is not insertable.' }
}

function Get-TestEditor {
    $processes = @(Get-Process -Name index -ErrorAction SilentlyContinue | Where-Object {
        $_.SessionId -eq $session -and $_.Path -eq $editorExe
    })
    if ($processes.Count -gt 1) { throw 'Multiple processes for this index build.' }
    if (!$processes.Count) { return [IntPtr]::Zero }
    if (!$script:server) { $script:server = $processes[0] }
    if ($script:server.HasExited -or $processes[0].Id -ne $script:server.Id) { throw 'Server restarted.' }
    [IndexSmoke]::Find($script:server.Id)
}

function Open-Definition([IntPtr]$edit, [int]$id, $title) {
    [IndexSmoke]::DoubleClick([IndexSmoke]::Pane($edit, $id))
    Wait-IndexDialog $edit $title
}

function Wait-IndexDialog([IntPtr]$edit, $title) {
    $root = [IndexSmoke]::Root($edit)
    $timer = [Diagnostics.Stopwatch]::StartNew()
    do {
        Start-Sleep -Milliseconds 40
        $modal = [IndexSmoke]::GetLastActivePopup($root)
        if ($modal -and $modal -ne $root -and [IndexSmoke]::IsWindowVisible($modal)) {
            if ([IndexSmoke]::Read($modal) -ceq $title) { return $modal }
        }
    } while ($timer.ElapsedMilliseconds -lt 5000)
    throw "Did not find dialog '$title'."
}

function Close-TestStandalone([IntPtr]$edit, [switch]$Decline, [switch]$SystemClose) {
    if ($SystemClose) { [IndexSmoke]::SystemClose($edit) }
    else { [IndexSmoke]::CloseFrame($edit) }
    $question = Wait-IndexDialog $edit 'index'
    if ([IndexSmoke]::GetDlgItem($question,6) -eq [IntPtr]::Zero -or [IndexSmoke]::GetDlgItem($question,7) -eq [IntPtr]::Zero) {
        throw 'Expected a Yes/No close confirmation.'
    }
    if ($Decline) { [IndexSmoke]::Button($question,7) }
    else { [IndexSmoke]::Button($question,6) }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while ([IndexSmoke]::IsWindowVisible($question) -or
           (!$Decline -and [IndexSmoke]::IsWindowVisible($edit))) {
        if ($timer.ElapsedMilliseconds -gt 3000) { throw 'Close confirmation did not finish.' }
        Start-Sleep -Milliseconds 20
    }
    if ($Decline -and ![IndexSmoke]::IsWindowVisible($edit)) { throw 'No closed the editor.' }
}

function Set-TestZoom([IntPtr]$edit, [int]$zoom) {
    $dialog = Open-Definition $edit 1007 'Масштаб'
    try {
        $id = [array]::IndexOf([int[]](800,400,200,100),$zoom)
        if ($id -ge 0) { [IndexSmoke]::Button($dialog,2710+$id) }
        else {
            [IndexSmoke]::Button($dialog,2714)
            $inputBox = [IndexSmoke]::GetDlgItem($dialog,2715)
            if (![IndexSmoke]::IsWindowEnabled($inputBox)) { throw 'Disabled custom zoom.' }
            [IndexSmoke]::SetText($inputBox,"$zoom%")
        }
        [IndexSmoke]::Button($dialog,1)
    } finally {
        if ([IndexSmoke]::IsWindowVisible($dialog)) { [IndexSmoke]::Button($dialog,2) }
    }
    $label = [IndexSmoke]::Read([IndexSmoke]::Pane($edit,1007))
    if ($label.Trim() -ne "Масштаб: $zoom%") { throw "Incorrect zoom '$label'." }
}

function Set-TestSize([IntPtr]$edit, [string]$points) {
    $modal = Open-Definition $edit 1005 'Настройка размеров'
    try {
        [IndexSmoke]::Button($modal, 2002)
        [IndexSmoke]::Check($modal, 2004, $false)
        [IndexSmoke]::SetText([IndexSmoke]::GetDlgItem($modal,2500),$points)
        [IndexSmoke]::Button($modal, 1)
    } finally {
        if ([IndexSmoke]::IsWindowVisible($modal)) { [IndexSmoke]::Button($modal, 2) }
    }
    $label = [IndexSmoke]::Read([IndexSmoke]::Pane($edit,1005))
    if (!$label.Contains($points.Replace(',','.') + ' пт')) { throw "Unexpected size '$label'." }
}

function Save-EditorCapture([IntPtr] $edit, [string] $file) {
    Save-WindowCapture ([IndexSmoke]::Root($edit)) $file
}

function Save-WindowCapture([IntPtr] $frame, [string] $file, [IntPtr] $popup = [IntPtr]::Zero) {
    Add-Type -AssemblyName System.Drawing
    $rect = [int[]]::new(4)
    $savedDpi = [IndexSmoke]::SetThreadDpiAwarenessContext([IntPtr](-4))
    try {
        if (![IndexSmoke]::GetWindowRect($frame, $rect)) { throw 'No frame.' }
        $menuRect = [int[]]::new(4)
        if ($popup -ne [IntPtr]::Zero -and ![IndexSmoke]::GetWindowRect($popup, $menuRect)) { throw 'No popup.' }
    } finally { [void][IndexSmoke]::SetThreadDpiAwarenessContext($savedDpi) }
    $bmp = [Drawing.Bitmap]::new(($rect[2]-$rect[0]), ($rect[3]-$rect[1]))
    try {
        $graphics = [Drawing.Graphics]::FromImage($bmp)
        $hdc = $graphics.GetHdc()
        try {
            if (![IndexSmoke]::PrintWindow($frame, $hdc, 2)) { throw 'PrintWindow failed.' }
        } finally { $graphics.ReleaseHdc($hdc); $graphics.Dispose() }
        # PrintWindow resets the viewport. Capture the owned window in its own
        # DC, at its actual position, without sampling other desktop windows.
        if ($popup -ne [IntPtr]::Zero) {
            $menu = [Drawing.Bitmap]::new(($menuRect[2]-$menuRect[0]), ($menuRect[3]-$menuRect[1]))
            try {
                $target = [Drawing.Graphics]::FromImage($menu)
                $dc = $target.GetHdc()
                try {
                    if (![IndexSmoke]::PrintWindow($popup, $dc, 2)) { throw 'Popup capture failed.' }
                } finally { $target.ReleaseHdc($dc); $target.Dispose() }
                $graphics = [Drawing.Graphics]::FromImage($bmp)
                try { $graphics.DrawImageUnscaled($menu, ($menuRect[0]-$rect[0]), ($menuRect[1]-$rect[1])) }
                finally { $graphics.Dispose() }
            } finally { $menu.Dispose() }
        }
        $bmp.Save((Join-Path $PSScriptRoot "..\build\$file"), [Drawing.Imaging.ImageFormat]::Png)
    } finally { $bmp.Dispose() }
}
