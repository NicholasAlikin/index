#include "StyleDialog.h"
#include "res/resource.h"
#include <afxdlgs.h>
#include <afxcmn.h>
#include <algorithm>
#include <cmath>
#include <filesystem>
#include <set>

namespace {
constexpr auto settingsKey = L"Software\\index";
constexpr auto fenceValue = L"FenceAlignment";

class FenceDialog final : public CDialog {
public:
    FenceDialog(FormulaEdit& parent, Formula& formula)
        : CDialog(IDD_FENCE_ALIGN, &parent), formula_(formula) {}

private:
    Formula& formula_;
    const FenceAlign initial_ = NewFenceAlignment();
    CToolTipCtrl tips_;

    BOOL PreTranslateMessage(MSG* msg) override
    {
        if (tips_.GetSafeHwnd()) tips_.RelayEvent(msg);
        return CDialog::PreTranslateMessage(msg);
    }

    BOOL OnInitDialog() override
    {
        CDialog::OnInitDialog();
        static constexpr const wchar_t* hints[] = {
            L"Скобки симметричны относительно оси формулы. Содержимое остаётся на месте.",
            L"Скобки подстраиваются под верхний и нижний края содержимого. Содержимое остаётся на месте.",
            L"Скобки вместе с содержимым центрируются по высоте относительно оси формулы."
        };
        if (tips_.Create(this, TTS_ALWAYSTIP | TTS_NOPREFIX)) {
            tips_.SetMaxTipWidth(MulDiv(280, GetDpiForWindow(m_hWnd), 96));
            for (int i = 0; i < 3; ++i) {
                for (int base : {IDC_FENCE_SAMPLE, IDC_FENCE_SELECTED, IDC_FENCE_NEW})
                    tips_.AddTool(GetDlgItem(base+i), hints[i]);
            }
            tips_.Activate(TRUE);
        }
        const auto targets = formula_.SelectedFences();
        if (targets.empty()) {
            for (int id = IDC_FENCE_LABEL; id < IDC_FENCE_NEW; ++id)
                GetDlgItem(id)->EnableWindow(FALSE);
        } else {
            const auto& marks = formula_.Data().marks;
            const auto mode = marks[targets.front()].fenceAlign;
            if (std::all_of(targets.begin(), targets.end(), [&](int i) { return marks[i].fenceAlign == mode; }))
                CheckRadioButton(IDC_FENCE_SELECTED, IDC_FENCE_SELECTED+2, IDC_FENCE_SELECTED+int(mode));
        }
        CheckRadioButton(IDC_FENCE_NEW, IDC_FENCE_NEW+2, IDC_FENCE_NEW+int(initial_));
        return TRUE;
    }

    void OnOK() override
    {
        const DWORD next = GetCheckedRadioButton(IDC_FENCE_NEW, IDC_FENCE_NEW+2) - IDC_FENCE_NEW;
        if (next != DWORD(initial_) &&
            RegSetKeyValue(HKEY_CURRENT_USER, settingsKey, fenceValue, REG_DWORD, &next, sizeof(next)) != ERROR_SUCCESS) {
            AfxMessageBox(L"Не удалось сохранить выравнивание новых скобок.", MB_ICONWARNING);
            return;
        }
        const int checked = GetCheckedRadioButton(IDC_FENCE_SELECTED, IDC_FENCE_SELECTED+2);
        if (checked) formula_.AlignFences(FenceAlign(checked - IDC_FENCE_SELECTED));
        CDialog::OnOK();
    }

    afx_msg void OnDrawItem(int id, LPDRAWITEMSTRUCT item)
    {
        if (id < IDC_FENCE_SAMPLE || id > IDC_FENCE_SAMPLE+2) return CDialog::OnDrawItem(id, item);
        auto* target = CDC::FromHandle(item->hDC);
        const CRect r(item->rcItem);
        // Draw cubic curves at high resolution, then filter down to the dialog DPI.
        CDC buffer;
        buffer.CreateCompatibleDC(target);
        CBitmap bitmap;
        bitmap.CreateCompatibleBitmap(target, 480, 600);
        const int saved = buffer.SaveDC();
        buffer.SelectObject(&bitmap);
        buffer.FillSolidRect(0, 0, 480, 600, ::GetSysColor(COLOR_3DFACE));
        buffer.SetViewportOrg(240, 300);
        const auto mode = FenceAlign(id - IDC_FENCE_SAMPLE);
        CPen pen(PS_SOLID, 9, ::GetSysColor(COLOR_BTNTEXT));
        buffer.SelectObject(&pen);
        buffer.MoveTo(-190, 0); buffer.LineTo(-125, 0);
        buffer.MoveTo(125, 0); buffer.LineTo(190, 0);
        const int bar = mode == FenceAlign::Center ? 50 : 0;
        const int top = bar - 180, bottom = mode == FenceAlign::Symmetric ? 180 : bar + 80;
        for (int s : {-1, 1}) {
            POINT curve[] = {{48*s, top}, {83*s, top+15}, {90*s, top+43}, {90*s, top+80},
                             {90*s, top+90}, {90*s, bottom-90}, {90*s, bottom-80},
                             {90*s, bottom-43}, {83*s, bottom-15}, {48*s, bottom}};
            buffer.PolyBezier(curve, 10);
        }
        buffer.MoveTo(-60, bar); buffer.LineTo(60, bar);
        const auto fill = ::GetSysColor(COLOR_GRAYTEXT);
        buffer.FillSolidRect(-44, bar-158, 88, 136, fill);
        buffer.FillSolidRect(-44, bar+22, 88, 36, fill);
        buffer.SetViewportOrg(0, 0);
        const int state = target->SaveDC();
        target->SetStretchBltMode(HALFTONE);
        target->SetBrushOrg(0, 0);
        target->StretchBlt(r.left, r.top, r.Width(), r.Height(), &buffer, 0, 0, 480, 600, SRCCOPY);
        target->RestoreDC(state);
        buffer.RestoreDC(saved);
    }
    DECLARE_MESSAGE_MAP()
};

BEGIN_MESSAGE_MAP(FenceDialog, CDialog)
    ON_WM_DRAWITEM()
END_MESSAGE_MAP()

constexpr const wchar_t* keyboardValues[] = {L"TextKeyboard", L"MathKeyboard"};

DWORD keyboard(int index)
{
    DWORD result = 0, bytes = sizeof(result);
    RegGetValue(HKEY_CURRENT_USER, settingsKey, keyboardValues[index], RRF_RT_REG_DWORD, nullptr, &result, &bytes);
    return result;
}

std::vector<HKL> keyboards()
{
    std::vector<HKL> layouts(GetKeyboardLayoutList(0, nullptr));
    layouts.resize(GetKeyboardLayoutList(static_cast<int>(layouts.size()), layouts.data()));
    return layouts;
}

int CALLBACK collectFonts(const LOGFONT* font, const TEXTMETRIC*, DWORD type, LPARAM param)
{
    if ((type & TRUETYPE_FONTTYPE) && font->lfFaceName[0] != L'@') {
        FontStyle face{font->lfFaceName};
        if (face.Valid()) reinterpret_cast<std::set<std::wstring>*>(param)->insert(face.name);
    }
    return 1;
}

std::set<std::wstring> installedFonts(CWnd* wnd)
{
    std::set<std::wstring> fonts;
    CClientDC dc(wnd);
    LOGFONT request{};
    request.lfCharSet = DEFAULT_CHARSET;
    ::EnumFontFamiliesEx(dc, &request, collectFonts, reinterpret_cast<LPARAM>(&fonts), 0);
    return fonts;
}

class FontDialog : public CDialog {
public:
    using CDialog::CDialog;
protected:
    CComboBox* combo(int id) { return static_cast<CComboBox*>(GetDlgItem(id)); }
    void fillFonts(int id, const std::set<std::wstring>& fonts)
    {
        auto* box = combo(id);
        box->InitStorage(static_cast<int>(fonts.size()), static_cast<UINT>(fonts.size() * 48));
        for (const auto& font : fonts) box->AddString(font.c_str());
    }
    void showFont(int i, const FontStyle& font)
    {
        auto* box = combo(IDC_STYLE_FONT + i);
        int n = box->FindStringExact(-1, font.name.c_str());
        if (n < 0) n = box->AddString(font.name.c_str());
        box->SetCurSel(n);
        CheckDlgButton(IDC_STYLE_BOLD + i, font.bold);
        CheckDlgButton(IDC_STYLE_ITALIC + i, font.italic);
    }
    FontStyle readFont(int i)
    {
        CString name;
        GetDlgItemText(IDC_STYLE_FONT + i, name);
        return {name.GetString(), !!IsDlgButtonChecked(IDC_STYLE_BOLD + i), !!IsDlgButtonChecked(IDC_STYLE_ITALIC + i)};
    }
};

class CustomDialog final : public FontDialog {
public:
    CustomDialog(FormulaEdit& edit, Formula& f, bool size)
        : FontDialog(size ? IDD_OTHER_SIZE : IDD_OTHER_STYLE, &edit), formula_(f), size_(size) {}
private:
    Formula& formula_;
    bool size_;
    BOOL OnInitDialog() override
    {
        FontDialog::OnInitDialog();
        const auto m = formula_.Current();
        const auto& profile = formula_.Data().profile;
        if (size_) {
            const auto points = m.size == SizeKind::Mixed ? profile.Full() : profile.Points(m, formula_.Depth());
            SetDlgItemText(IDC_SIZE_VALUE, Decimal(points).c_str());
        } else {
            fillFonts(IDC_STYLE_FONT, installedFonts(this));
            const auto style = m.style == Style::Math || m.style == Style::Mixed ? Style::Variable : m.style;
            showFont(0, style == Style::Other ? m.custom : profile.Font(style));
        }
        return TRUE;
    }
    void OnOK() override
    {
        if (size_) {
            CString s;
            GetDlgItemText(IDC_SIZE_VALUE, s);
            auto value = ParseDecimal(s.GetString());
            if (!value || *value < 1 || *value > 144) {
                MessageBox(L"Введите размер от 1 до 144 пт.", L"Размер", MB_ICONWARNING);
                return;
            }
            formula_.SetSize(SizeKind::Other, static_cast<int>(std::lround(*value * 100)));
        } else formula_.SetStyle(Style::Other, readFont(0));
        FontDialog::OnOK();
    }
};

class ProfileDialog final : public FontDialog {
public:
    ProfileDialog(FormulaEdit& edit, Formula& f, bool sizes)
        : FontDialog(sizes ? IDD_SIZES : IDD_STYLES, &edit), edit_(edit), formula_(f),
          sizes_(sizes), profile_(f.Data().profile) {}

private:
    FormulaEdit& edit_;
    Formula& formula_;
    bool sizes_, simple_ = false, filling_ = false;
    Profile profile_;

    BOOL OnInitDialog() override
    {
        FontDialog::OnInitDialog();
        CheckDlgButton(IDC_NEW_EQUATIONS, profile_ == Profile::ForNew());
        if (sizes_) {
            for (int i = 0; i < Profile::sizeCount; ++i) {
                auto* units = combo(IDC_SIZE_UNIT + i);
                for (int j = 0; j <= static_cast<int>(Unit::Inch); ++j) {
                    if (!i && j == static_cast<int>(Unit::Percent)) continue;
                    const int n = units->AddString(UnitName(static_cast<Unit>(j)));
                    units->SetItemData(n, j);
                }
            }
        } else {
            const auto fonts = installedFonts(this);
            for (int i = 0; i < Profile::fontCount; ++i) fillFonts(IDC_STYLE_FONT + i, fonts);
            fillFonts(IDC_SIMPLE_FONT, fonts);
            combo(IDC_SIMPLE_GREEK)->AddString(L"Symbol + MT Extra");
            combo(IDC_SIMPLE_GREEK)->AddString(L"Euclid Symbol + Euclid Extra");
            for (int i = 0; i < 2; ++i) {
                auto* box = combo(IDC_TEXT_KEYBOARD + i);
                box->AddString(L"Любой");
                box->SetCurSel(0);
                const auto saved = keyboard(i);
                for (const auto layout : keyboards()) {
                    wchar_t name[128]{};
                    const auto id = HandleToULong(layout);
                    GetLocaleInfoW(MAKELCID(LOWORD(id), SORT_DEFAULT), LOCALE_SLOCALIZEDDISPLAYNAME, name, 128);
                    CString label;
                    label.Format(L"%s  (%08X)", name, id);
                    const int n = box->AddString(label);
                    box->SetItemData(n, id);
                    if (id == saved) box->SetCurSel(n);
                }
            }
            CheckRadioButton(IDC_SIMPLE, IDC_ADVANCED, IDC_ADVANCED);
        }
        fill();
        return TRUE;
    }

    void fill()
    {
        filling_ = true;
        if (sizes_) {
            for (int i = 0; i < Profile::sizeCount; ++i) {
                const auto& size = profile_.sizes[i];
                SetDlgItemText(IDC_SIZE_VALUE + i, Decimal(size.value).c_str());
                auto* box = combo(IDC_SIZE_UNIT + i);
                box->SetCurSel(box->FindStringExact(-1, UnitName(size.unit)));
            }
            GetDlgItem(IDC_PREVIEW)->Invalidate();
        } else {
            for (int i = 0; i < Profile::fontCount; ++i) {
                showFont(i, profile_.fonts[i]);
                for (const int base : {IDC_STYLE_LABEL, IDC_STYLE_FONT, IDC_STYLE_BOLD, IDC_STYLE_ITALIC})
                    GetDlgItem(base + i)->ShowWindow(simple_ ? SW_HIDE : SW_SHOW);
            }
            for (int id = IDC_STYLE_TITLE; id <= IDC_ITALIC_TITLE; ++id)
                GetDlgItem(id)->ShowWindow(simple_ ? SW_HIDE : SW_SHOW);
            for (int id = IDC_SIMPLE_FONT; id <= IDC_GREEK_LABEL; ++id)
                GetDlgItem(id)->ShowWindow(simple_ ? SW_SHOW : SW_HIDE);
            if (simple_) {
                const auto& f = profile_.fonts;
                const auto& base = f[0].name;
                const bool standard = f[0] == FontStyle{base} && f[1] == f[0] && f[7] == f[0] &&
                    f[2] == FontStyle{base, false, f[2].italic} && f[6] == FontStyle{base, true};
                auto* box = combo(IDC_SIMPLE_FONT);
                box->SetCurSel(standard ? box->FindStringExact(-1, base.c_str()) : -1);
                const bool symbol = f[3] == FontStyle{f[4].name, false, f[3].italic} && f[4] == f[5] &&
                                    !f[4].bold && !f[4].italic;
                int greek = -1;
                if (symbol && f[4].name == L"Symbol" && f[8] == FontStyle{L"MT Extra"}) greek = 0;
                if (symbol && f[4].name == L"Euclid Symbol" && f[8] == FontStyle{L"Euclid Extra"}) greek = 1;
                combo(IDC_SIMPLE_GREEK)->SetCurSel(greek);
                CheckDlgButton(IDC_SIMPLE_VARIABLES, f[2].italic);
                CheckDlgButton(IDC_SIMPLE_LOWER, f[3].italic);
            }
        }
        SetDlgItemText(IDC_SIZE_INFO, (profile_.Font(Style::Text).name + L"   " + Decimal(profile_.Full()) + L" пт").c_str());
        filling_ = false;
    }

    bool readSizes(Profile& p)
    {
        for (int i = 0; i < Profile::sizeCount; ++i) {
            CString value;
            GetDlgItemText(IDC_SIZE_VALUE + i, value);
            auto* units = combo(IDC_SIZE_UNIT + i);
            auto n = ParseDecimal(value.GetString());
            if (!n || units->GetCurSel() < 0) return false;
            p.sizes[i] = {*n, static_cast<Unit>(units->GetItemData(units->GetCurSel()))};
        }
        return p.ValidSizes();
    }

    bool read()
    {
        if (sizes_) {
            auto next = profile_;
            if (!readSizes(next)) {
                MessageBox(L"Укажите размеры от 1 до 144 пт и шаг от 0,01 до 144 пт.\nПроценты считаются от обычного размера.",
                           L"Настройка размеров", MB_ICONWARNING);
                return false;
            }
            profile_ = std::move(next);
        } else if (simple_) {
            auto& f = profile_.fonts;
            if (combo(IDC_SIMPLE_FONT)->GetCurSel() >= 0) {
                CString name;
                GetDlgItemText(IDC_SIMPLE_FONT, name);
                for (const int i : {0, 1, 2, 6, 7}) f[i] = {name.GetString(), i == 6};
            }
            const int greek = combo(IDC_SIMPLE_GREEK)->GetCurSel();
            if (greek >= 0) {
                f[3] = f[4] = f[5] = {greek ? L"Euclid Symbol" : L"Symbol"};
                f[8] = {greek ? L"Euclid Extra" : L"MT Extra"};
            }
            f[2].italic = !!IsDlgButtonChecked(IDC_SIMPLE_VARIABLES);
            f[3].italic = !!IsDlgButtonChecked(IDC_SIMPLE_LOWER);
        } else {
            for (int i = 0; i < Profile::fontCount; ++i) profile_.fonts[i] = readFont(i);
        }
        return true;
    }

    void switchMode(bool simple)
    {
        if (simple == simple_ || !read()) return;
        simple_ = simple;
        CRect delta(0, 0, 0, 58);
        MapDialogRect(delta);
        const int offset = simple_ ? -delta.Height() : delta.Height();
        for (int id : {IDC_KEYBOARD_LABEL, IDC_TEXT_LABEL, IDC_MATH_LABEL, IDC_TEXT_KEYBOARD,
                       IDC_MATH_KEYBOARD, IDC_LOAD_EQP, IDC_SAVE_EQP, IDC_SIZE_INFO}) {
            CRect r;
            auto* item = GetDlgItem(id);
            item->GetWindowRect(r);
            ScreenToClient(r);
            item->SetWindowPos(nullptr, r.left, r.top + offset, 0, 0, SWP_NOSIZE | SWP_NOZORDER);
        }
        CRect window;
        GetWindowRect(window);
        window.bottom += offset;
        MoveWindow(window);
        fill();
    }

    bool apply()
    {
        if (!read()) return false;
        if (IsDlgButtonChecked(IDC_NEW_EQUATIONS)) {
            const auto path = Profile::DefaultPath();
            std::error_code error;
            std::filesystem::create_directories(std::filesystem::path(path).parent_path(), error);
            if (error || !profile_.Write(path)) {
                MessageBox(L"Не удалось сохранить профиль для новых формул.\n" + CString(path.c_str()),
                           L"index", MB_ICONWARNING);
                return false;
            }
        }
        if (!sizes_) {
            for (int i = 0; i < 2; ++i) {
                auto* box = combo(IDC_TEXT_KEYBOARD + i);
                const int n = box->GetCurSel();
                const DWORD id = n > 0 ? static_cast<DWORD>(box->GetItemData(n)) : 0;
                if (id != keyboard(i))
                    RegSetKeyValue(HKEY_CURRENT_USER, settingsKey, keyboardValues[i], REG_DWORD, &id, sizeof(id));
            }
        }
        formula_.SetProfile(profile_);
        edit_.Refresh();
        edit_.UpdateWindow();
        fill();
        return true;
    }

    void file(bool load)
    {
        if (!load && !read()) return;
        CFileDialog dialog(load, L"eqp", load ? nullptr : L"index.eqp",
            OFN_NOCHANGEDIR | OFN_PATHMUSTEXIST | (load ? OFN_FILEMUSTEXIST : OFN_OVERWRITEPROMPT),
            L"Профили MathType (*.eqp)|*.eqp|Все файлы (*.*)|*.*||", this);
        const auto initial = Profile::PreferencesPath();
        std::error_code error;
        if (std::filesystem::is_directory(initial, error)) dialog.m_ofn.lpstrInitialDir = initial.c_str();
        if (dialog.DoModal() != IDOK) return;
        const std::wstring path(dialog.GetPathName().GetString());
        if (load) {
            auto result = Profile::Read(path);
            if (!result) {
                MessageBox(L"Не удалось прочитать профиль MathType. Проверьте разделы [Styles] и [Sizes].",
                           L"Загрузка .eqp", MB_ICONWARNING);
                return;
            }
            profile_ = std::move(*result);
            fill();
        } else if (!profile_.Write(path)) {
            MessageBox(L"Не удалось записать профиль. Проверьте путь и права на запись.", L"Сохранение .eqp", MB_ICONWARNING);
        }
    }

    void OnOK() override { if (apply()) FontDialog::OnOK(); }
    BOOL OnCommand(WPARAM w, LPARAM l) override
    {
        const int id = LOWORD(w);
        if (sizes_ && !filling_ && ((HIWORD(w) == EN_CHANGE && id >= IDC_SIZE_VALUE && id < IDC_SIZE_VALUE + 8) ||
            (HIWORD(w) == CBN_SELCHANGE && id >= IDC_SIZE_UNIT && id < IDC_SIZE_UNIT + 8))) {
            GetDlgItem(IDC_PREVIEW)->Invalidate();
        }
        if (HIWORD(w) == BN_CLICKED) {
            switch (id) {
            case IDC_SIMPLE: case IDC_ADVANCED: switchMode(id == IDC_SIMPLE); return TRUE;
            case IDC_APPLY_STYLES: apply(); return TRUE;
            case IDC_FACTORY:
                if (sizes_) profile_.sizes = Profile::Factory().sizes;
                else profile_.fonts = Profile::Factory().fonts;
                fill();
                return TRUE;
            case IDC_LOAD_EQP: case IDC_SAVE_EQP: file(id == IDC_LOAD_EQP); return TRUE;
            case IDC_STYLE_HELP:
                MessageBox(sizes_ ?
                    L"Обычный размер задаёт основу. Размеры в процентах считаются от неё.\n"
                    L"«Индекс» действует на первом уровне, «Малый индекс» — глубже.\n"
                    L"Шаг используется командами увеличения и уменьшения размера.\n\n"
                    L"Файл .eqp содержит и стили, и размеры. «Применить» обновит формулу." :
                    L"«Математика» выбирает стиль по введённым символам. Простой режим меняет группы шрифтов.\n"
                    L"В расширенном режиме задайте шрифт, полужирное начертание и курсив для каждой строки.\n\n"
                    L"Файл .eqp содержит и стили, и размеры. «Применить» обновит формулу. "
                    L"Снимите флажок «Применять для новых», чтобы сохранить прежние настройки новых формул.",
                    L"index", MB_ICONINFORMATION);
                return TRUE;
            }
        }
        return FontDialog::OnCommand(w, l);
    }

    afx_msg void OnDrawItem(int id, LPDRAWITEMSTRUCT item)
    {
        if (id != IDC_PREVIEW) return FontDialog::OnDrawItem(id, item);
        auto* dc = CDC::FromHandle(item->hDC);
        CRect r(item->rcItem);
        dc->FillSolidRect(r, ::GetSysColor(COLOR_WINDOW));
        auto p = profile_;
        if (filling_ || !readSizes(p)) return;
        SetDlgItemText(IDC_SIZE_INFO, (p.Font(Style::Text).name + L"   " + Decimal(p.Full()) + L" пт").c_str());
        FormulaData samples[] = {
            {L"(1+B)\002" L"2\003", {}, p},
            {L"∑\001p=1\003\002n\003 X\001k\001i\003\003", {}, p},
            {L"a ∈ ℝ", {}, p}
        };
        for (auto& sample : samples) sample.marks.resize(sample.text.size());
        samples[1].marks[0].size = SizeKind::Symbol;
        samples[1].marks[samples[1].text.find(L'X')].style = Style::Vector;
        samples[2].marks[0].size = SizeKind::User1;
        samples[2].marks[2].size = SizeKind::SubSymbol;
        samples[2].marks[4].size = SizeKind::User2;
        FormulaLayout lines[3];
        double width = 0, height = 0;
        for (int i = 0; i < 3; ++i) {
            try {
                lines[i] = Render::Layout(samples[i]);
            } catch (const std::exception&) {
                return;
            }
            width = (std::max)(width, lines[i].Size().Width());
            height += lines[i].Size().Height();
        }
        const double scale = (std::min)({GetDpiForWindow(m_hWnd) * 1.5 / 72,
                                         (r.Width() - 10.) / width, (r.Height() - 20.) / height});
        const double gap = (r.Height() - height * scale) / 4;
        double y = r.top + gap;
        for (const auto& line : lines) {
            const double x = r.left + (r.Width() - line.Size().Width() * scale) / 2;
            Render::DrawScreen(item->hDC, r, line, {scale, {x, y}});
            y += line.Size().Height() * scale + gap;
        }
    }
    DECLARE_MESSAGE_MAP()
};

BEGIN_MESSAGE_MAP(ProfileDialog, FontDialog)
    ON_WM_DRAWITEM()
END_MESSAGE_MAP()
}

FenceAlign NewFenceAlignment()
{
    DWORD mode = 0, bytes = sizeof(mode);
    if (RegGetValue(HKEY_CURRENT_USER, settingsKey, fenceValue, RRF_RT_REG_DWORD,
                    nullptr, &mode, &bytes) != ERROR_SUCCESS || mode > 2) return FenceAlign::Symmetric;
    return FenceAlign(mode);
}

void DefineFenceAlignment(FormulaEdit& edit, Formula& formula)
{
    FenceDialog(edit, formula).DoModal();
}

void DefineProfile(FormulaEdit& edit, Formula& formula, bool sizes)
{
    ProfileDialog(edit, formula, sizes).DoModal();
}

void OtherStyle(FormulaEdit& edit, Formula& formula, bool size)
{
    CustomDialog(edit, formula, size).DoModal();
}

void SelectKeyboard(bool text)
{
    const auto id = keyboard(text ? 0 : 1);
    if (!id) return;
    for (auto layout : keyboards())
        if (HandleToULong(layout) == id) ActivateKeyboardLayout(layout, 0);
}
