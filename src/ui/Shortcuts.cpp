#include "Shortcuts.h"
#include "PaletteData.h"
#include "res/resource.h"
#include <windows.h>
#include <utility>

namespace Keys {
namespace {
using namespace Tpl;
constexpr int K = ctrl | 'K', symbols = K | shift, T = ctrl | 'T', integral = ctrl | shift | 'I';
constexpr int mark = ctrl | '6', wide = mark | shift;
constexpr int M = ctrl | 'M';
constexpr int comma = VK_OEM_COMMA, dot = VK_OEM_PERIOD, equal = VK_OEM_PLUS, minus = VK_OEM_MINUS,
              slashKey = VK_OEM_2, backslash = VK_OEM_5, grave = VK_OEM_3, quote = VK_OEM_7,
              bracket = VK_OEM_4, closeBracket = VK_OEM_6;

constexpr Binding bindings[] = {
    {0, ctrl|shift|'A', 0, ID_FENCE_CYCLE},
    {0, ctrl|shift|'L', 0, ID_ALIGN_LEFT}, {0, ctrl|shift|'J', 0, ID_ALIGN_CENTER},
    {0, ctrl|shift|'R', 0, ID_ALIGN_RIGHT},
    {Palette::matrixFirst+2, M, '2'}, {Palette::matrixFirst+5, M, '3'}, {Palette::matrixFirst+8, M, '4'},
    {Palette::matrixNew, M, 'N', ID_MATRIX_NEW}, {0, M, 'C', ID_MATRIX_CHANGE},
    {0, M, 'A', ID_MATRIX_ABOVE}, {0, M, 'B', ID_MATRIX_BELOW},
    {0, M, 'L', ID_MATRIX_LEFT}, {0, M, 'R', ID_MATRIX_RIGHT},
    {0, M, 'D', ID_MATRIX_DELETE_ROW}, {0, M, shift|'D', ID_MATRIX_DELETE_COLUMN},
    {Formula::sup, ctrl|'H'}, {Formula::sub, ctrl|'L'}, {Palette::pairScript, ctrl|'J'},
    {above, T, shift|'L'}, {below, T, alt|'L'}, {both, T, 'L'},
    {centeredLimits, T, shift|'O'}, {centeredLimits+1, T, alt|'O'}, {centeredLimits+2, T, 'O'},
    {fraction, ctrl|'F'}, {smallFraction, T, shift|'F'}, {slash, ctrl|slashKey},
    {smallSlash, T, shift|slashKey}, {inlineSlash, T, alt|slashKey},
    {root, ctrl|'R'}, {radical, T, 'N'}, {division, T, 'D'}, {quotient, T, shift|'D'},
    {fence, ctrl|'9'}, {fence+1, ctrl|bracket}, {fence+2, ctrl|shift|bracket},
    {fence+10, T, shift|bracket}, {fence+4, T, shift|backslash},
    {op, T, shift|'S'}, {op+1, T, alt|'S'}, {op+2, T, 'S'},
    {op+5, integral, shift|'1'}, {op+7, integral, 'S'}, {op+9, ctrl|'I'},
    {op+11, integral, alt|'S'}, {op+13, integral, alt|'1'},

    {L'∂', K, 'D'}, {L'∇', K, 'N'},
    {L'±', symbols, equal}, {L'∓', symbols, shift|equal}, {L'×', K, 'T'},
    {L'∗', symbols, shift|'8'}, {L'÷', symbols, slashKey}, {L'⋅', symbols, dot},
    {L'⟨', symbols, shift|comma}, {L'⟩', symbols, shift|dot},
    {L'⟦', symbols, bracket}, {L'⟧', symbols, closeBracket},
    {L'⩽', K, comma}, {L'⩾', K, dot}, {L'∼', K, alt|shift|grave}, {L'≈', K, shift|grave},
    {L'≠', K, shift|equal}, {L'≡', K, equal},
    {L'∴', symbols, 'T'}, {L'∵', symbols, 'B'}, {L'∃', symbols, 'E'},
    {L'∀', symbols, 'A'}, {L'¬', symbols, 'N'}, {L'∧', symbols, '7'}, {L'∨', symbols, backslash},
    {L'\u200b', shift|VK_SPACE}, {L'\u200a', ctrl|alt|VK_SPACE}, {L'\u2009', ctrl|VK_SPACE},
    {L'\u2004', ctrl|shift|VK_SPACE}, {L'\u2003', K, '4'},
    {L'↔', K, alt|VK_LEFT}, {L'→', K, VK_RIGHT}, {L'←', K, VK_LEFT},
    {L'↕', K, alt|VK_UP}, {L'↑', K, VK_UP}, {L'↓', K, VK_DOWN},
    {L'⇔', K, alt|shift|VK_LEFT}, {L'⇒', K, shift|VK_RIGHT}, {L'⇐', K, shift|VK_LEFT},
    {L'⇕', K, alt|shift|VK_UP}, {L'⇑', K, shift|VK_UP}, {L'⇓', K, shift|VK_DOWN}, {L'↦', K, VK_TAB},

    {accent+11, ctrl|alt|quote}, {accent+12, ctrl|shift|quote},
    {accent+13, mark, alt|quote}, {extraAccent+1, mark, grave}, {negation, mark, 'N'},
    {strike, mark, alt|minus}, {strike+1, mark, 'X'}, {strike+2, mark, slashKey}, {strike+3, mark, backslash},
    {accent+8, ctrl|alt|dot}, {accent+8, mark, '1'}, {accent+9, mark, '2'}, {accent+10, mark, '3'}, {extraAccent+11, mark, '4'},
    {under+5, mark, shift|'1'}, {under+6, mark, shift|'2'}, {under+7, mark, shift|'3'},
    {under+12, mark, shift|'4'}, {accent, ctrl|minus}, {accent+7, ctrl|grave},
    {accent+4, mark, '9'}, {accent+18, mark, '0'}, {accent+6, mark, '6'},
    {under, mark, shift|minus}, {under+14, mark, shift|'9'}, {under+15, mark, shift|'0'},
    {accent+1, ctrl|alt|minus}, {accent+2, mark, VK_LEFT}, {accent+3, mark, VK_UP},
    {accent+20, mark, alt|VK_RIGHT}, {accent+19, mark, alt|VK_LEFT},
    {under+1, mark, shift|VK_RIGHT}, {under+2, mark, shift|VK_LEFT}, {under+3, mark, shift|VK_UP},
    {under+8, mark, alt|shift|VK_RIGHT}, {under+9, mark, alt|shift|VK_LEFT},

    {wideAccent, wide, shift|grave}, {wideAccent+1, wide, '6'}, {wideAccent+2, wide, '9'},
    {accent, wide, minus}, {accent+21, wide, 'D'}, {under, wide, shift|minus}, {under+10, wide, shift|'D'},
    {accent+1, wide, VK_RIGHT}, {accent+2, wide, VK_LEFT}, {accent+20, wide, alt|VK_RIGHT},
    {accent+3, wide, VK_UP}, {under+1, wide, shift|VK_RIGHT}, {under+2, wide, shift|VK_LEFT},
    {under+8, wide, alt|shift|VK_RIGHT}, {under+3, wide, shift|VK_UP},
    {strike, wide, alt|minus}, {strike+1, wide, 'X'}, {strike+2, wide, slashKey}, {strike+3, wide, backslash}
};

// Scan codes on the main keyboard, with US punctuation for the shortcut
// notation. Extended keys (arrows, keypad divide etc.) retain their VK.
struct Keycap { unsigned scan, vk; wchar_t plain, shifted; };
constexpr Keycap punctuation[] = {
    {0x0c, minus, '-', '_'}, {0x0d, equal, '=', '+'}, {0x1a, bracket, '[', '{'},
    {0x1b, closeBracket, ']', '}'}, {0x27, VK_OEM_1, ';', ':'}, {0x28, quote, '\'', '"'},
    {0x29, grave, 96, '~'}, {0x2b, backslash, '\\', '|'}, {0x33, comma, ',', '<'},
    {0x34, dot, '.', '>'}, {0x35, slashKey, '/', '?'}
};
}

std::span<const Binding> Bindings() { return bindings; }

int PhysicalKey(unsigned vk, unsigned scan, int modifiers)
{
    if (scan >= 0x02 && scan <= 0x0b) vk = "1234567890"[scan - 0x02];
    if (scan >= 0x10 && scan <= 0x19) vk = "QWERTYUIOP"[scan - 0x10];
    if (scan >= 0x1e && scan <= 0x26) vk = "ASDFGHJKL"[scan - 0x1e];
    if (scan >= 0x2c && scan <= 0x32) vk = "ZXCVBNM"[scan - 0x2c];
    for (auto k : punctuation) if (k.scan == scan) vk = k.vk;
    return modifiers | int(vk);
}

std::wstring Label(int key)
{
    std::wstring name;
    if (key & ctrl) name += L"Ctrl+";
    if (key & alt) name += L"Alt+";
    if (key == comma) return L"запятая";
    if (key == dot) return L"точка";
    const auto vk = unsigned(key & 255);
    for (auto k : punctuation)
        if (k.vk == vk) return name + (key & shift ? k.shifted : k.plain);
    if ((key & shift) && vk >= '0' && vk <= '9') return name + L")!@#$%^&*("[vk - '0'];
    if (key & shift) name += L"Shift+";
    switch (vk) {
    case VK_SPACE: return name + L"Пробел";
    case VK_TAB: return name + L"Tab";
    case VK_LEFT: return name + L"←";
    case VK_RIGHT: return name + L"→";
    case VK_UP: return name + L"↑";
    case VK_DOWN: return name + L"↓";
    default: return name + wchar_t(vk);
    }
}

std::wstring Shortcut(wchar_t code, bool widePalette)
{
    // Greek input itself passes through WM_CHAR and the active layout.
    if (code >= 0x370 && code <= 0x3ff) {
        for (int letter = 'A'; letter <= 'Z'; ++letter) {
            if (GreekLetter(wchar_t(letter + 32)) == code) return L"Ctrl+G, " + Label(letter);
            if (GreekLetter(wchar_t(letter)) == code) return L"Ctrl+G, " + Label(shift | letter);
        }
    }
    const Binding* found = nullptr;
    for (const auto& b : bindings) {
        if (b.code != code) continue;
        found = &b;
        if ((b.first == wide) == widePalette) break;
    }
    if (!found) return {};
    return found->second ? Label(found->first) + L", " + Label(found->second) : Label(found->first);
}

bool Sequence::Press(int key, wchar_t& code, unsigned& command)
{
    code = 0;
    command = 0;
    const auto prefix = std::exchange(first_, 0);
    if (prefix) {
        if (key == VK_ESCAPE) return true;
        for (auto b : bindings) {
            if (b.first == prefix && b.second == key) {
                code = b.code;
                command = b.command;
                return true;
            }
        }
        // Unrecognised second keys still work as normal input/commands.
    }
    for (auto b : bindings) {
        if (key != b.first) continue;
        if (b.second) first_ = key;
        else { code = b.code; command = b.command; }
        return true;
    }
    return false;
}
}
