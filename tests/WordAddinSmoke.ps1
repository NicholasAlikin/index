# Run in a fresh pwsh -STA after build.ps1 and registration of the Release editor.
param([switch]$ReplaceClipboard, [switch]$Ribbon, [switch]$Picker)
if ($Picker) { $Ribbon = $true }
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'EditorDriver.ps1')
Assert-IndexRegistration
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }
$build = (Resolve-Path "$PSScriptRoot\..\build").Path
$path = Join-Path $build "WordAddinSmoke-$([guid]::NewGuid()).docx"
$complex = Join-Path $build "WordHeadings-$([guid]::NewGuid()).docx"
[void][Reflection.Assembly]::LoadFrom((Join-Path $build 'WordSmoke.dll'))

Add-Type -AssemblyName System.Windows.Forms
[IndexWord.Smoke]::PickerWindow()
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class WordTestClipboard {
    [DllImport("user32", SetLastError=true)] public static extern int CountClipboardFormats();
    [DllImport("user32")] public static extern uint GetClipboardSequenceNumber();
    [DllImport("user32")] static extern IntPtr GetClipboardOwner();
    [DllImport("user32")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
    public static int Owner() {
        int pid;
        GetWindowThreadProcessId(GetClipboardOwner(), out pid);
        return pid;
    }
}
'@

function Copy-FirstParagraph {
    $source = $doc.Paragraphs.First.Range
    $target = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    # Never fetch clipboard data to decide whether to run Copy/Paste.
    $before = [WordTestClipboard]::GetClipboardSequenceNumber()
    $empty = [WordTestClipboard]::CountClipboardFormats() -eq 0 -and
             [Runtime.InteropServices.Marshal]::GetLastWin32Error() -eq 0
    if (!$wordId -or !$before -or (!$empty -and !$ReplaceClipboard) -or
        $before -ne [WordTestClipboard]::GetClipboardSequenceNumber()) {
        Write-Host 'Using Range.FormattedText without touching the clipboard.'
        $target.FormattedText = $source.FormattedText
        return
    }

    $source.Copy()
    $sequence = [WordTestClipboard]::GetClipboardSequenceNumber()
    try {
        if ($sequence -eq $before -or [WordTestClipboard]::Owner() -ne $wordId) {
            throw 'Test Word does not own the clipboard.'
        }
        $target.Paste()
        $sequence = [WordTestClipboard]::GetClipboardSequenceNumber()
        Write-Host 'Copied and pasted the entire first paragraph via Word.'
    } finally {
        if ([WordTestClipboard]::Owner() -eq $wordId -and
            [WordTestClipboard]::GetClipboardSequenceNumber() -eq $sequence) {
            [Windows.Forms.Clipboard]::Clear()
        }
    }
}

function Find-RibbonItem($parent, [string]$name) {
    $item = $parent.FindFirst([Windows.Automation.TreeScope]::Descendants,
        [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::NameProperty, $name))
    if (!$item -or $item.Current.ProcessId -ne $wordId) { throw "Missing $name in test Word." }
    return $item
}

function Open-IndexTab {
    $frame = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$doc.ActiveWindow.Hwnd)
    if ($frame.Current.ProcessId -ne $wordId) { throw 'Wrong Word window.' }
    $condition = [Windows.Automation.AndCondition]::new(
        [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::NameProperty, 'index'),
        [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::ControlTypeProperty,
            [Windows.Automation.ControlType]::TabItem))
    $tabs = $frame.FindAll([Windows.Automation.TreeScope]::Descendants, $condition)
    if ($tabs.Count -ne 1) { throw "Expected one index tab, found $($tabs.Count)." }
    $tab = $tabs[0]
    $tab.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
    Start-Sleep -Milliseconds 250
    return $frame
}

function Test-ShortcutSwitch {
    $frame = Open-IndexTab
    $group = Find-RibbonItem $frame 'Сочетания клавиш'
    $left = Find-RibbonItem $group 'index'
    $right = Find-RibbonItem $group 'MathType'
    $mathType = @($word.AddIns | Where-Object { $_.Installed -and $_.Name -like 'MathType Commands*' })
    if (!$mathType.Count) {
        $switch = Find-RibbonItem $group 'Сочетания клавиш — index'
        if ($left.Current.IsEnabled -or $right.Current.IsEnabled -or $switch.Current.IsEnabled) { throw 'Expected index only.' }
        Write-Host 'PASS: Q shortcuts belong to index without the MathType template.'
        return
    }
    $switch = Find-RibbonItem $group 'Сочетания клавиш — MathType'
    if (!$switch.Current.IsEnabled -or $left.Current.BoundingRectangle.Right -gt $switch.Current.BoundingRectangle.Left -or
        $switch.Current.BoundingRectangle.Right -gt $right.Current.BoundingRectangle.Left) { throw 'Unexpected switch layout.' }
    $keys = 1617,1105,1361 # Ctrl+Alt+Q, Alt+Q, Alt+Shift+Q
    $before = foreach ($key in $keys) { $word.FindKey($key).Command }
    foreach ($action in 'index','index','MathType','switch','switch') {
        $button = if ($action -eq 'switch') { $switch } else { Find-RibbonItem $group $action }
        $state = if ($action -ne 'switch') { $action } elseif ($state -eq 'index') { 'MathType' } else { 'index' }
        $button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
        Start-Sleep -Milliseconds 350
        $switch = Find-RibbonItem $group "Сочетания клавиш — $state"
        $saved = @($doc.Variables | Where-Object { $_.Name -eq 'IndexEquationShortcuts' -and $_.Value -eq 'index' })
        if ([bool]$saved.Count -ne ($state -eq 'index')) {
            throw "Wrong shortcut preference after switching to $state."
        }
        if ($action -eq 'switch') { Save-WindowCapture ([IntPtr]$doc.ActiveWindow.Hwnd) "word-switch-$state.png" }
        $after = foreach ($key in $keys) { $word.FindKey($key).Command }
        if (($before -join '|') -ne ($after -join '|')) { throw 'Template bindings changed.' }
    }
    Write-Host 'PASS: document shortcut preference, switching back and unchanged Word bindings.'
}

function Invoke-RibbonEquation([string]$mode) {
    $names = @{right='Номер справа'; left='Номер слева'; inline='В строку'; display='Отдельной строкой'}
    $frame = Open-IndexTab
    $group = Find-RibbonItem $frame 'Вставка формул'
    $button = Find-RibbonItem $group $names[$mode]
    $button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
}

function Invoke-NumberButton([string]$name) {
    $item = Find-RibbonItem (Find-RibbonItem (Open-IndexTab) 'Номера формул') $name
    $item.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
    Start-Sleep -Milliseconds 400
}

function Get-TestPrompt([string]$name) {
    for ($i=0; $i -lt 40; ++$i) {
        $popup = [NumberMouse]::Prompt($wordId,$name)
        if ($popup -ne [IntPtr]::Zero) { Start-Sleep -Milliseconds 250; return $popup }
        Start-Sleep -Milliseconds 100
    }
    throw "Missing $name in test Word $wordId."
}

function Set-TestTag([string]$tag, [string]$button) {
    $form = Get-TestPrompt 'Тег формулы — index'
    $inputBox = [NumberMouse]::Control($form,'EDIT','')
    if ([NumberMouse]::Focus() -ne $inputBox) {
        throw "Expected tag focus $inputBox, got $([NumberMouse]::Focus())."
    }
    [IndexSmoke]::SetText($inputBox,$tag)
    Start-Sleep -Milliseconds 200
    if ($button -ne 'Esc') { Save-WindowCapture $form 'word-tag.png' }
    [IndexSmoke]::PostKey($inputBox,@{ F9=120; Enter=13; Esc=27 }[$button])
    for ($i=0; $i -lt 40 -and [IndexSmoke]::IsWindow($form); ++$i) { Start-Sleep -Milliseconds 100 }
    if ([IndexSmoke]::IsWindow($form)) { throw "Tag popup did not close on $button for $tag." }
}

function Set-TestCellTag([IntPtr]$form, [string]$tag, [int]$key) {
    Write-Host "Editing tag cell $tag"
    $list = [NumberMouse]::Control($form,'SysListView32','')
    [NumberMouse]::EditFirstTag($form)
    for ($i=0; $i -lt 30; ++$i) {
        Start-Sleep -Milliseconds 50
        try { $cell = [NumberMouse]::Control($list,'EDIT',''); break } catch {}
    }
    if (!$cell -or [NumberMouse]::Focus() -ne $cell) { throw 'Expected an active tag cell.' }
    [IndexSmoke]::SetText($cell,$tag)
    [IndexSmoke]::PostKey($cell,$key)
    for ($i=0; $i -lt 40 -and [IndexSmoke]::IsWindow($cell); ++$i) { Start-Sleep -Milliseconds 50 }
    if ([IndexSmoke]::IsWindow($cell)) { throw 'Tag cell still active.' }
}

function Test-Picker {
    Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class NumberMouse {
    [DllImport("user32")] static extern bool GetGUIThreadInfo(uint thread, ref Info info);
    [StructLayout(LayoutKind.Sequential)]
    struct Info {
        internal int size, flags;
        internal IntPtr active, focus, capture, menu, move, caret;
        internal int left, top, right, bottom;
    }
    public static IntPtr Focus() {
        var info = new Info { size = Marshal.SizeOf(typeof(Info)) };
        if (!GetGUIThreadInfo(0, ref info)) throw new Exception("No foreground thread");
        return info.focus;
    }
    [DllImport("user32")] static extern bool PostMessage(IntPtr w,int msg,int a,int b);
    [DllImport("user32")] static extern bool ScreenToClient(IntPtr w,ref Point p);
    [DllImport("user32")] static extern uint GetWindowThreadProcessId(IntPtr w,out int pid);
    [DllImport("user32")] static extern bool EnumChildWindows(IntPtr w,Visit callback,IntPtr data);
    [DllImport("user32")] static extern int GetClassName(IntPtr w,StringBuilder name,int n);
    [DllImport("user32")] static extern bool EnumWindows(Visit callback,IntPtr data);
    [DllImport("user32")] static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32",CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr hwnd,StringBuilder text,int n);
    [DllImport("user32",CharSet=CharSet.Unicode)] static extern IntPtr SendMessageTimeout(IntPtr w,int msg,int n,StringBuilder text,int flags,int ms,out IntPtr result);
    public static IntPtr Prompt(int pid,string title) {
        IntPtr found=IntPtr.Zero;
        EnumWindows((w,d) => {
            int owner;
            GetWindowThreadProcessId(w,out owner);
            if (owner!=pid || !IsWindowVisible(w)) return true;
            var name=new StringBuilder(256);
            GetWindowText(w,name,256);
            if (name.ToString()==title) found=w;
            return found==IntPtr.Zero;
        },IntPtr.Zero);
        return found;
    }
    public static IntPtr Control(IntPtr form,string kind,string caption) {
        if (form==IntPtr.Zero) throw new Exception("Test window missing");
        IntPtr found=IntPtr.Zero;
        EnumChildWindows(form,(w,d) => {
            var name=new StringBuilder(256);
            GetClassName(w,name,256);
            if (name.ToString().IndexOf("."+kind+".",StringComparison.OrdinalIgnoreCase)<0 || !IsWindowVisible(w)) return true;
            IntPtr result;
            if (caption.Length>0) {
                SendMessageTimeout(w,13,256,name,2,1000,out result);
                if (name.ToString()!=caption) return true;
            }
            found=w;
            return false;
        },IntPtr.Zero);
        if (found==IntPtr.Zero) throw new Exception("No " + kind + " " + caption);
        return found;
    }
    [DllImport("user32")] static extern IntPtr SendMessage(IntPtr w,int msg,int a,int b);
    [DllImport("user32")] static extern bool GetWindowRect(IntPtr w,[Out] int[] rect);
    public static void EditFirstTag(IntPtr form) {
        IntPtr list = Control(form,"SysListView32","");
        var header = SendMessage(list,0x101f,0,0);
        var rect = new int[4];
        if (!GetWindowRect(header,rect) || SendMessage(header,0x1200,0,0).ToInt32()!=3)
            throw new Exception("Expected three picker columns");
        int pos = 35 + ((rect[3]-rect[1]+7)<<16);
        foreach (int msg in new[]{513,514,515,514}) PostMessage(list,msg,msg==514?0:1,pos);
    }
    public static void Push(IntPtr form,string caption) { PostMessage(Control(form,"BUTTON",caption),245,0,0); }
    delegate bool Visit(IntPtr w,IntPtr data);
    struct Point { public int x,y; }
    public static IntPtr Pane(IntPtr frame,int pid) {
        IntPtr pane=IntPtr.Zero;
        EnumChildWindows(frame, (w,d) => {
            var name=new StringBuilder(128);
            GetClassName(w,name,128);
            if(name.ToString()=="_WwG") pane=w;
            return pane==IntPtr.Zero;
        },IntPtr.Zero);
        int owner;
        GetWindowThreadProcessId(pane,out owner);
        if (pane==IntPtr.Zero || owner!=pid) throw new Exception("Test pane missing");
        return pane;
    }
    public static void Click(IntPtr frame,int pid,int x,int y,bool right,bool twice=true) {
        IntPtr pane=Pane(frame,pid);
        Point p=new Point { x=x,y=y };
        if (!ScreenToClient(pane,ref p)) throw new Exception("Test pane missing");
        int pos=p.x+(p.y<<16);
        Console.WriteLine("Test Word pane " + pane + " at " + p.x + "," + p.y);
        if(right) {
            PostMessage(pane,516,2,pos);
            PostMessage(pane,517,0,pos);
        } else {
            PostMessage(pane,513,1,pos);
            PostMessage(pane,514,0,pos);
            if(twice) {
                PostMessage(pane,515,1,pos);
                PostMessage(pane,514,0,pos);
            }
        }
    }
}
'@
    $win = $doc.ActiveWindow
    $frame = [IntPtr]$win.Hwnd
    $word.Selection.TypeText("См. здесь.")
    $word.Selection.TypeParagraph()
    Invoke-Equation right 'x=1'
    $word.Selection.TypeParagraph()
    Invoke-NumberButton 'Вставить ссылку…'
    $pickerForm = Get-TestPrompt 'Ссылка на формулу — index'
    if ([Microsoft.Win32.Registry]::GetValue('HKEY_CURRENT_USER\Software\index\Word','ReferenceListHidden',0) -eq 1) {
        [NumberMouse]::Push($pickerForm,'Показать список')
        Start-Sleep -Milliseconds 350
    }
    Set-TestCellTag $pickerForm 'eq:первый' 13
    if (!@($doc.Variables | Where-Object Value -eq 'eq:первый').Count) { throw 'Enter did not save tag.' }
    Set-TestCellTag $pickerForm 'Сила, опора 1' 9
    if (!@($doc.Variables | Where-Object Value -eq 'Сила, опора 1').Count -or
        @($doc.Variables | Where-Object Name -eq 'IndexEquationTags').Count) { throw 'Tag edit changed mode or failed.' }
    [NumberMouse]::Push($pickerForm,'Отмена')
    Start-Sleep -Milliseconds 300
    Invoke-NumberButton 'Теги'
    if (!@($doc.Variables | Where-Object Name -eq 'IndexEquationTags').Count) { throw 'Tag switch failed.' }
    Write-Host "Tags enabled. Frame $frame"
    Invoke-NumberButton 'Вставить номер'
    Set-TestTag 'eq:баланс' 'Enter'
    $doc.Range(4,4).Select()
    Invoke-NumberButton 'Вставить ссылку…'
    $form = Get-TestPrompt 'Ссылка на формулу — index'
    [IndexSmoke]::SetText([NumberMouse]::Control($form,'EDIT',''),'БАЛАНС')
    Start-Sleep -Milliseconds 400
    Save-WindowCapture $form 'word-reference.png'
    [NumberMouse]::Push($form,'Вставить')
    Start-Sleep -Milliseconds 450
    if ($doc.Fields.Item(1).Result.Text -ne '(2)' -or $doc.Fields.Item(1).Type -ne 3) { throw 'Failed tag search.' }
    Write-Host 'PASS: picker inserted REF via tag.'
    $doc.Range(0,0).Select()
    Invoke-NumberButton 'Вставить ссылку…'
    $form = Get-TestPrompt 'Ссылка на формулу — index'
    [NumberMouse]::Push($form,'Скрыть список')
    Start-Sleep -Milliseconds 350
    $oldDpi = [IndexSmoke]::SetThreadDpiAwarenessContext([IntPtr](-4))
    try {
        $number = @($doc.InlineShapes.Item(1).Range.Paragraphs.First.Range.Fields | Where-Object Type -eq 35)[0].Result
        $x = $y = $w = $h = 0
        $win.GetPoint([ref]$x,[ref]$y,[ref]$w,[ref]$h,$number)
        [NumberMouse]::Click($frame,$wordId,$x+$w/2,$y+$h/2,$false)
        Start-Sleep -Milliseconds 700
        if ($doc.Fields.Item(1).Result.Text -ne '(1)' -or $doc.Fields.Item(1).Type -ne 3) {
            throw "Failed document double click. Selection $($word.Selection.Start). Target $($number.Start)."
        }
        Write-Host 'PASS: double click inserted REF at original point.'
        $win.GetPoint([ref]$x,[ref]$y,[ref]$w,[ref]$h,$number)
        [NumberMouse]::Click($frame,$wordId,$x+$w/2,$y+$h/2,$true)
        $popup = Get-TestPrompt 'Тег формулы — index'
        $inputBox = [NumberMouse]::Control($popup,'EDIT','')
        foreach ($bad in 'тег{1}',('x'*49),'EQ:БАЛАНС') {
            [IndexSmoke]::SetText($inputBox,$bad)
            [IndexSmoke]::PostKey($inputBox,13)
            Start-Sleep -Milliseconds 250
            if (![IndexSmoke]::IsWindow($popup) -or [NumberMouse]::Focus() -ne $inputBox) {
                throw "Popup accepted invalid tag '$bad'."
            }
        }
        Set-TestTag 'eq:кинетика' 'Enter'
        if (!@($doc.Variables | Where-Object Value -eq 'eq:кинетика').Count) { throw 'Missing tag after right click.' }
        [NumberMouse]::Click($frame,$wordId,$x+$w/2,$y+$h/2,$true)
        Set-TestTag 'eq:отмена' 'Esc'
        if (!@($doc.Variables | Where-Object Value -eq 'eq:кинетика').Count) { throw 'Esc changed the tag.' }
        Write-Host 'PASS: set tag from number.'
    } finally { [void][IndexSmoke]::SetThreadDpiAwarenessContext($oldDpi) }
    $end = $doc.Content.End - 1
    $doc.Range($end,$end).Select()
    $word.Selection.TypeParagraph()
    Invoke-Equation left 'y=2' -Tag 'eq:длина'
    $word.Selection.TypeParagraph()
    Invoke-Equation right 'z=3' -Tag 'eq:ширина'
    [IndexWord.Smoke]::VerifyTags($word)
    Invoke-Equation reopen 'z=3' $doc.InlineShapes.Item(3)
    $end = $doc.Content.End - 1
    $doc.Range($end,$end).Select()
    $word.Selection.TypeParagraph()
    Invoke-Equation right 't=4' -Dismiss
    if (@($doc.Variables | Where-Object Name -like 'IndexTag_*').Count -ne 4) {
        throw 'Dismissing the popup created a tag.'
    }
}

function Invoke-Equation([string]$mode, [string]$text, $existing = $null, [string]$Tag = '', [switch]$Dismiss) {
    $current = Get-TestEditor
    Write-Host "Testing $mode '$text', PID $wordId, Ribbon=$Ribbon"
    if (($word.Visible -and !$Ribbon) -or $word.Documents.Count -ne 1 -or $current -ne [IntPtr]::Zero) {
        throw "Unexpected state. Visible=$($word.Visible), documents=$($word.Documents.Count), editor=$current."
    }
    if ($existing) { $existing.OLEFormat.DoVerb(0) }
    elseif ($Ribbon) { Invoke-RibbonEquation $mode }
    else { [IndexWord.Smoke]::Run($word, $mode) }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while (($edit = Get-TestEditor) -eq [IntPtr]::Zero) {
        if ($timer.ElapsedMilliseconds -gt 10000) { throw "Editor did not open for $mode." }
        Start-Sleep -Milliseconds 20
    }
    $commit = $false
    $frame = [IndexSmoke]::Root($edit)
    if ($Ribbon) {
        while ($word.UndoRecord.IsRecordingCustomRecord) {
            if ($timer.ElapsedMilliseconds -gt 10000) { throw 'Ribbon command did not finish.' }
            Start-Sleep -Milliseconds 25
        }
    }
    try {
        if ($Picker) {
            if ($Tag -or $Dismiss) {
                $popup = Get-TestPrompt 'Тег формулы — index'
                if ([NumberMouse]::Focus() -ne $edit) {
                    throw "Expected editor focus $edit, got $([NumberMouse]::Focus())."
                }
                $oldDpi = [IndexSmoke]::SetThreadDpiAwarenessContext([IntPtr](-4))
                try {
                    $last = $doc.InlineShapes.Item($doc.InlineShapes.Count)
                    $number = @($last.Range.Paragraphs.First.Range.Fields | Where-Object Type -eq 35)[0].Result
                    $x = $y = $w = $h = 0
                    $doc.ActiveWindow.GetPoint([ref]$x,[ref]$y,[ref]$w,[ref]$h,$number)
                    $rect = [int[]]::new(4)
                    if (![IndexSmoke]::GetWindowRect($popup,$rect) -or $rect[0] -gt $x+$w -or $rect[2] -lt $x -or
                        [Math]::Min([Math]::Abs($rect[1]-$y-$h),[Math]::Abs($rect[3]-$y)) -gt $h) {
                        throw "Tag popup $rect away from number at $x $y $w $h."
                    }
                } finally { [void][IndexSmoke]::SetThreadDpiAwarenessContext($oldDpi) }
            } elseif ([NumberMouse]::Prompt($wordId,'Тег формулы — index') -ne [IntPtr]::Zero) {
                throw "Unexpected popup for $mode."
            }
        }
        if (!$existing) {
            if ([IndexSmoke]::Read($edit) -cne '') { throw 'Expected a new blank formula.' }
            [IndexSmoke]::Type($edit, $text)
        }
        if ([IndexSmoke]::Read($edit) -cne $text) { throw "Expected '$text' in $mode." }
        $commit = !$existing
        if ($Tag -or $Dismiss) {
            [IndexSmoke]::PostCommand($edit,32771)
            Start-Sleep -Milliseconds 550
            if ([NumberMouse]::Focus() -ne $edit -or ![IndexSmoke]::IsWindowVisible($popup)) {
                throw 'Ctrl+S changed popup or focus.'
            }
        }
        if ($Dismiss) {
            $wordFrame = [IndexSmoke]::Root([IntPtr]$doc.ActiveWindow.Hwnd)
            # Activate the verified test frame without sending global keys or clicks.
            $pane = [NumberMouse]::Pane($wordFrame,$wordId)
            [Windows.Automation.AutomationElement]::FromHandle($pane).SetFocus()
            for ($i=0; $i -lt 30; ++$i) {
                Start-Sleep -Milliseconds 100
                $actual = [IndexSmoke]::Root([NumberMouse]::Focus())
                if ($actual -eq $wordFrame) { break }
            }
            if ($actual -ne $wordFrame) {
                throw "Expected focus in Word frame $wordFrame. Got $actual, editor $frame, popup $popup."
            }
            Write-Host 'PASS: switching to Word keeps document focus.'
            $oldDpi = [IndexSmoke]::SetThreadDpiAwarenessContext([IntPtr](-4))
            try { [NumberMouse]::Click($wordFrame,$wordId,$x+$w/2,$y+$h/2,$false,$false) }
            finally { [void][IndexSmoke]::SetThreadDpiAwarenessContext($oldDpi) }
            Start-Sleep -Milliseconds 350
            if ([IndexSmoke]::IsWindow($popup)) { throw 'Click in Word did not dismiss popup.' }
            Write-Host 'PASS: click in Word dismisses popup.'
        }
    } finally {
        [IndexSmoke]::Finish($edit, $commit)
        $timer.Restart()
        while ([IndexSmoke]::IsWindow($frame)) {
            if ($timer.ElapsedMilliseconds -gt 10000) { throw 'Editor did not close.' }
            Start-Sleep -Milliseconds 20
        }
    }
    if ($Tag) { Set-TestTag $Tag 'F9' }
    if ($Picker -and !$Tag) {
        Start-Sleep -Milliseconds 250
        if ([NumberMouse]::Prompt($wordId,'Тег формулы — index') -ne [IntPtr]::Zero) {
            throw "Unexpected popup after closing $mode."
        }
    }
}

function Assert-Objects([int]$count) {
    if ($doc.InlineShapes.Count -ne $count) { throw "Expected $count objects." }
    for ($i = 1; $i -le $count; ++$i) {
        $shape = $doc.InlineShapes.Item($i)
        if ($shape.Type -ne 1 -or $shape.OLEFormat.ProgID -ne $className -or
            $shape.Width -le 0 -or $shape.Height -le 0) { throw "Invalid embedded formula $i." }
    }
}

function Assert-Text($range, [string]$expected) {
    $range.TextRetrievalMode.IncludeFieldCodes = $false
    $range.TextRetrievalMode.IncludeHiddenText = $false
    if ($range.Text -cne $expected) { throw "Expected '$expected', got '$($range.Text)'." }
}

function Assert-Numbers([int]$count) {
    Assert-Objects $count
    Assert-Text $doc.Paragraphs.Item(2).Range "Текст между формулами.`r"
    for ($i = 1; $i -le $count; ++$i) {
        $line = $doc.InlineShapes.Item($i).Range.Paragraphs.First.Range
        Assert-Text $line "`t$ole`t($i)`r"
        $line.TextRetrievalMode.IncludeFieldCodes = $true
        if ($line.Text -notmatch '\bSEQ\s+"?IndexEquation\b') { throw "Missing SEQ in formula $i." }
    }
    Write-Host "Verified $count editable equations numbered 1 through $count."
}

function Update-Document {
    # Word's Ctrl+A, F9 in the main story. Deliberately skip the add-in's refresh command.
    $word.Selection.WholeStory()
    $result = $word.Selection.Fields.Update()
    if ($result) { throw "Word failed to update field $result." }
}

$ole = [char]1
$previous = @((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)
Write-Host "Existing WINWORD processes: $previous"
$word = $doc = $null
$owned = $false
try {
    $word = New-Object -ComObject Word.Application
    if ($word.Visible -or $word.Documents.Count) { throw 'Expected a separate hidden Word instance.' }
    $owned = $true
    $new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $previous })
    $wordId = if ($new.Count -eq 1) { $new[0].Id }
    if (!$wordId) { throw 'Could not identify the new Word process.' }
    $doc = $word.Documents.Add()
    if ($Ribbon) {
        Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
        if (!$word.COMAddIns.Item('Index.WordAddin').Connect) { throw 'Index.WordAddin not connected.' }
        $word.Visible = $true
        Start-Sleep -Milliseconds 800
        if ($Picker) {
            $settings = 'HKEY_CURRENT_USER\Software\index\Word'
            $hidden = [Microsoft.Win32.Registry]::GetValue($settings,'ReferenceListHidden',$null)
            try { Test-Picker }
            finally {
                if ($null -ne $hidden) { [Microsoft.Win32.Registry]::SetValue($settings,'ReferenceListHidden',$hidden) }
                else { Remove-ItemProperty -LiteralPath 'HKCU:\Software\index\Word' -Name ReferenceListHidden -ErrorAction SilentlyContinue }
            }
            return
        }
        Test-ShortcutSwitch
    }
    Invoke-Equation right 'a=b'
    $word.Selection.TypeParagraph()
    if ($word.Selection.Style.NameLocal -ne $doc.Styles.Item(-1).NameLocal) {
        throw 'Enter after the display did not restore the Normal style.'
    }
    $word.Selection.TypeText('Текст между формулами.')
    $word.Selection.TypeParagraph()
    Invoke-Equation right 'c=d'
    $word.Selection.TypeParagraph()
    Assert-Numbers 2
    Copy-FirstParagraph
    Update-Document
    Assert-Numbers 3
    if ($Ribbon) {
        $word.Selection.Collapse(0)
        Start-Sleep -Milliseconds 600
        Save-WindowCapture ([IntPtr]$doc.ActiveWindow.Hwnd) 'word-addin.png'
    }
    $second = $doc.InlineShapes.Item(2).Range.Paragraphs.First.Range
    [void]$second.Delete()
    Update-Document
    Assert-Numbers 2
    if ($Ribbon) { $word.Visible = $false }
    $doc.SaveAs2($path, 16, $false, '', $false)
    $doc.Close(0)
    $doc = $null
    $doc = $word.Documents.Open($path, $false, $false, $false)
    Assert-Numbers 2
    foreach ($i in 1, 2) { Invoke-Equation reopen 'a=b' $doc.InlineShapes.Item($i) }
    [IndexWord.Smoke]::DeleteEquation($word)
    $doc.Close(0)
    $doc = $null
    Write-Host "PASS numbered paragraph copy, delete, field updates and reopen. $path"

    $doc = $word.Documents.Add()
    if ($Ribbon) { $word.Visible = $true; Start-Sleep -Milliseconds 800 }
    Invoke-Equation left 'x=1'
    $word.Selection.TypeParagraph()
    $word.Selection.TypeText('aabb')
    [void]$word.Selection.MoveLeft(1, 2)
    Invoke-Equation display 'x=2'
    $word.Selection.TypeParagraph()
    $word.Selection.TypeText('до')
    Invoke-Equation inline 'x=3'
    $word.Selection.TypeText('после')
    Assert-Text $doc.Paragraphs.Item(1).Range "(1)`t$ole`r"
    Assert-Text $doc.Paragraphs.Item(2).Range "aa`r"
    Assert-Text $doc.Paragraphs.Item(3).Range "`t$ole`r"
    Assert-Text $doc.Paragraphs.Item(4).Range "до${ole}после`r"
    Assert-Text $doc.Paragraphs.Item(5).Range "bb`r"
    $word.Selection.TypeParagraph()
    $table = $doc.Tables.Add($word.Selection.Range, 1, 1)
    $doc.Range($table.Range.Start, $table.Range.Start).Select()
    Invoke-Equation right 'x=4'
    $word.Selection.TypeText('!')
    Assert-Objects 4
    Assert-Text $table.Cell(1, 1).Range "`t$ole`t(2)!`r`a"
    if ($Ribbon) { $word.Visible = $false }
    $doc.Close(0)
    $doc = $null
    Write-Host 'PASS left, display, inline, paragraph split and cell.'

    $doc = $word.Documents.Add()
    [IndexWord.Smoke]::Numbers($word)
    $doc.SaveAs2($complex, 16, $false, '', $false)
    $doc.Close(0)
    $doc = $null
    $doc = $word.Documents.Open($complex, $false, $false, $false)
    [IndexWord.Smoke]::Reopen($word)
    Write-Host 'PASS number formats and counters.'
} finally {
    try {
        if ($Ribbon -and $owned -and $doc -and $word.Documents.Count -eq 1) { $word.Visible = $false }
        if ($doc) { $doc.Close(0) }
    }
    finally {
        if ($owned -and !$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
    }
}

