// Compiled in place of App.cpp only in the private copy made by Performance.ps1.
// Use the real MFC view, input, WM_PAINT and WMF handlers without registration,
// a message broker, clipboard access, user documents or a Word instance.
#include "ole/FormulaDoc.h"
#include "ui/Editor.h"
#include "res/resource.h"
#include <psapi.h>
#include <algorithm>
#include <chrono>
#include <fstream>
#include <iomanip>
#include <stdexcept>

namespace {
using Clock = std::chrono::steady_clock;
using Text = std::wstring;

void check(bool valid, const char* message)
{
    if (!valid) throw std::runtime_error(message);
}

double ms(Clock::time_point start)
{
    return std::chrono::duration<double, std::milli>(Clock::now() - start).count();
}

double sinceLaunch()
{
    FILETIME start, end, kernel, user, now;
    check(GetProcessTimes(GetCurrentProcess(), &start, &end, &kernel, &user), "GetProcessTimes");
    GetSystemTimePreciseAsFileTime(&now);
    auto ticks = [](FILETIME t) { return (UINT64(t.dwHighDateTime) << 32) + t.dwLowDateTime; };
    return double(ticks(now) - ticks(start)) / 10000;
}

// Reconstruct fixtures in the native model. No TeX parsing or GUI automation.
Text field(wchar_t kind, const Text& a, const Text& b = {}, const Text& c = {})
{
    Text result(1, kind);
    result += a;
    if (!b.empty() || !c.empty()) result += Formula::separator + b;
    if (!c.empty()) result += Formula::separator + c;
    return result + Formula::close;
}

Text workload()
{
    // Match object 7 in ANALYSIS.md by counts, without reading a personal DOCX.
    Text result;
    for (int i = 0; i < 11; ++i) {
        if (i) result += i % 2 ? L"+" : L"\n";
        Text body;
        for (int j = 0; j < (i < 5 ? 6 : 5); ++j)
            body += L"u" + field(Formula::sub, std::to_wstring(j));
        if (i < 7) body = field(Tpl::op + 6, body + L" dx", L"Ω");
        result += field(Tpl::op + 6, body + L" dy", L"Γ");
    }
    return result;
}

FormulaData model(const Text& sample, Style style = Style::Math)
{
    check(Formula::Valid(sample, true), "Invalid fixture");
    FormulaData data;
    data.text = sample;
    data.marks.resize(sample.size());
    for (auto& mark : data.marks) mark.style = style;
    return data;
}

struct Samples {
    std::ofstream summary{"summary.txt"}, raw{"timings.csv"}, resources{"resources.csv"};
    Samples()
    {
        summary << std::fixed << std::setprecision(4);
        raw << "fixture,metric,iteration,ms\n" << std::fixed << std::setprecision(6);
        resources << "cycle,privateBytes,handles,gdi,user\n";
    }
    void report(const char* fixture, const char* metric, std::vector<double> times)
    {
        int i = 0;
        for (double t : times) raw << fixture << ',' << metric << ',' << ++i << ',' << t << '\n';
        std::sort(times.begin(), times.end());
        const auto n = times.size();
        summary << fixture << ' ' << metric << " n=" << n
                << " median=" << (times[(n-1)/2] + times[n/2]) / 2
                << " p95=" << times[(95*n+99)/100-1] << std::endl;
    }
    void record(int cycle)
    {
        PROCESS_MEMORY_COUNTERS_EX memory{};
        DWORD handles;
        const HANDLE p = GetCurrentProcess();
        check(GetProcessMemoryInfo(p, reinterpret_cast<PROCESS_MEMORY_COUNTERS*>(&memory), sizeof memory) &&
              GetProcessHandleCount(p, &handles), "Resource counters");
        resources << cycle << ',' << memory.PrivateUsage << ',' << handles << ','
                  << GetGuiResources(p, GR_GDIOBJECTS) << ',' << GetGuiResources(p, GR_USEROBJECTS) << std::endl;
    }
};

class Bench : public CWinApp {
    CMultiDocTemplate* documents{};
    FormulaDoc* doc{};
    CFrameWnd* frame{};
    CWnd* edit{};
    int result = 1;

    void open(const FormulaData& sample)
    {
        doc = static_cast<FormulaDoc*>(documents->OpenDocumentFile(nullptr, FALSE, FALSE));
        check(doc != nullptr, "OpenDocumentFile");
        doc->Draft().LoadData(sample);
        auto pos = doc->GetFirstViewPosition();
        auto view = static_cast<EditorView*>(doc->GetNextView(pos));
        frame = view->GetParentFrame();
        edit = view->GetDlgItem(1001);
        frame->ModifyStyleEx(0, WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE);
        frame->SetWindowPos(nullptr, -30000, -30000, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
        view->SyncFromDocument();
        frame->ShowWindow(SW_SHOWNA);
        if (!frame->IsWindowVisible()) frame->ShowWindow(SW_SHOWNA);
        check(frame->IsWindowVisible() && edit, "No view");
        frame->RedrawWindow(nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW | RDW_ALLCHILDREN);
        GdiFlush();
    }

    void close()
    {
        const auto handle = frame->GetSafeHwnd();
        doc->OnCloseDocument();
        check(!::IsWindow(handle) && !documents->GetFirstDocPosition(), "Cancel");
        // MFC normally releases temporary handle maps in the message loop.
        MSG msg;
        while (PeekMessage(&msg, nullptr, 0, 0, PM_REMOVE)) {
            check(msg.message != WM_QUIT, "Unexpected WM_QUIT");
            DispatchMessage(&msg);
        }
        OnIdle(0);
        OnIdle(1);
    }

    double type()
    {
        const auto start = Clock::now();
        edit->SendMessage(WM_CHAR, 'x', 1);
        check(edit->GetUpdateRect(nullptr, FALSE), "Missing invalidation on input");
        frame->RedrawWindow(nullptr, nullptr, RDW_UPDATENOW | RDW_ALLCHILDREN);
        GdiFlush();
        const auto elapsed = ms(start);
        check(!edit->GetUpdateRect(nullptr, FALSE) && doc->Draft().Text().ends_with(L"x"), "Frame incomplete");
        return elapsed;
    }

    double metafile()
    {
        // Load the changed value before measuring so the layout cache cannot
        // conceal the work required by the first request after a real edit.
        Text bytes = doc->Draft().Data().Contents();
        CMemFile file(reinterpret_cast<BYTE*>(bytes.data()), UINT(bytes.size() * sizeof(wchar_t)));
        CArchive input(&file, CArchive::load);
        doc->Serialize(input);
        input.Close();
        const auto start = Clock::now();
        CMetaFileDC dc;
        CSize size;
        check(dc.Create() && doc->GetEmbeddedItem()->OnDraw(&dc, size), "WMF");
        auto wmf = dc.Close();
        const auto elapsed = ms(start);
        check(wmf && GetMetaFileBitsEx(wmf, 0, nullptr) > 100 && size.cx > 0 && size.cy > 0, "Empty WMF");
        DeleteMetaFile(wmf);
        return elapsed;
    }

    void launch()
    {
        open(model(L""));
        type();
        const auto elapsed = sinceLaunch();
        CRect bounds;
        frame->GetWindowRect(bounds);
        std::ofstream launches("launch.csv", std::ios::app);
        launches << std::fixed << std::setprecision(4) << elapsed << ',' << GetDpiForWindow(edit->m_hWnd)
                 << ',' << bounds.Width() << ',' << bounds.Height() << std::endl;
        close();
    }

    void run(Samples& output)
    {
        using namespace Tpl;
        Text xi = L"x" + field(Formula::sub, L"i");
        Text sum = field(op + 2, xi, L"i=1", L"n");
        Text sample = field(fraction, L"x+1", field(root, L"a")) + L"=" + sum
                    + L"+" + field(op + 28, L"f(z) dz", L"Γ");
        Text numerator = L"x" + field(Formula::sup, L"2");
        Text body = field(fraction, numerator, field(root, L"1−" + numerator)) + L" dx";
        Text cubert = field(radical, field(root, L"x"), L"3");
        Text nested = L"a";
        for (int i = 0; i < 4; ++i) nested = field(fraction, L"x+1", nested);
        Text deep = L"i";
        for (int i = 0; i < 6; ++i) deep = L"x" + field(Formula::sub, deep);
        struct Fixture { const char* name; Text text; Style style = Style::Math; };
        const Fixture cases[]{
            {"simple", L"a=b"}, {"plain", L"a=b", Style::Text},
            {"function", L"f(z) sin(α) A" + field(Formula::sub,L"мин") + field(Formula::sup,L"k+1")},
            {"collision", L"a" + field(Formula::sub,L"1") + L"f"},
            {"root", field(root,L"a")},
            {"fences", field(fence,field(fraction,L"x+1",L"a")) + L"=" + sum},
            {"comparison", sample},
            {"side", field(op + 9,body,L"0",L"1") + cubert},
            {"center", field(op + 7,body,L"0",L"1") + cubert},
            {"braces", field(fence+2,nested) + field(arrow+2,L"a+b+c+d+e+f+g+h+i+j",L"n→∞")},
            {"deep", deep + L"\n" + Text{fraction, Formula::separator, Formula::close} + L"\n"},
            {"long", Text(1023,L'W')},
            {"six_lines", workload()}
        };
        const auto measure = [&](const char* name, const FormulaData& data) {
            open(data);
            std::vector<double> input, wmf;
            for (int i = 0; i < 100; ++i) {
                input.push_back(type());
                check(doc->Draft().Text() == data.text + L"x", "Wrong input");
                frame->SendMessage(WM_COMMAND, ID_EDIT_UNDO);
                check(doc->Draft().Data() == data, "Undo");
                edit->UpdateWindow();
                if (i % 2 == 0) check(doc->Draft().Insert(L"y"), "WMF input");
                wmf.push_back(metafile());
                doc->Draft().LoadData(data);
            }
            close();
            output.report(name, "input", input);
            output.report(name, "wmf", wmf);
        };
        for (const auto& [name, text, style] : cases) measure(name, model(text, style));
        for (int n = 3; n <= 6; ++n) {
            const auto name = "14-" + std::to_string(n);
            std::ifstream input(name + ".indx", std::ios::binary | std::ios::ate);
            if (!input) continue;  // Optional Word proof fixtures.
            const std::streamoff bytes = input.tellg();
            check(bytes > 0 && bytes % 2 == 0 && bytes <= 2 * FormulaData::maxContents, "INDX length");
            Text words(static_cast<size_t>(bytes / 2), L'\0');
            input.seekg(0);
            input.read(reinterpret_cast<char*>(words.data()), bytes);
            auto data = FormulaData::ReadContents(words);
            check(input.good() && data && data->profile.Full() == 14, "INDX sample");
            measure(name.c_str(), *data);
        }
        const auto comparison = model(sample);
        std::vector<double> creation, cancellation;
        creation.reserve(1000);
        cancellation.reserve(1000);
        for (int i = -50; i < 1000; ++i) {
            if (i >= 0 && i % 100 == 0) output.record(i);
            auto started = Clock::now();
            open(comparison);
            if (i >= 0) creation.push_back(ms(started));
            type();
            started = Clock::now();
            close();
            if (i >= 0) cancellation.push_back(ms(started));
        }
        output.record(1000);
        output.report("comparison", "open", creation);
        output.report("comparison", "cancel", cancellation);
    }

    BOOL InitInstance() override
    {
        if (!CWinApp::InitInstance() || !AfxOleInit()) return FALSE;
        CWnd owner;
        if (!owner.CreateEx(0, AfxRegisterWndClass(0), L"", WS_POPUP, 0, 0, 0, 0, nullptr, nullptr))
            return FALSE;
        m_pMainWnd = &owner;
        documents = new CMultiDocTemplate(IDR_FORMULA, RUNTIME_CLASS(FormulaDoc),
            RUNTIME_CLASS(EditorFrame), RUNTIME_CLASS(EditorView));
        AddDocTemplate(documents);
        documents->SetServerInfo(IDR_FORMULA);
        try {
            launch();
            if (CString(m_lpCmdLine) != L"-launch") {
                Samples output;
                run(output);
            }
            result = 0;
        } catch (const std::exception& e) {
            std::ofstream("error.txt") << e.what() << std::endl;
        } catch (CException* e) {
            std::ofstream("error.txt") << e->GetRuntimeClass()->m_lpszClassName << std::endl;
            e->Delete();
        }
        if (result) ExitProcess(result);
        m_pMainWnd = nullptr;
        owner.DestroyWindow();
        return FALSE;
    }

    int ExitInstance() override
    {
        CWinApp::ExitInstance();
        return result;
    }
} app;
}
