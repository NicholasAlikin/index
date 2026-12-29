#pragma once
#include <string_view>

namespace MathOperators {
inline constexpr std::wstring_view relations = L"=<>≤≥⩽⩾≠≈≡≅∼∝≪≫≺≻⊲⊳≃≊≜≙≐≲≳≮≯≰≱≢≉≇⊈⊉∋∌⊊⊋↦↕↑↓⇕⇑⇓↗↘↖↙⇄⇌⇋⇀↽⇁↼⟷⟵⟶⟺⟹⟸∈∉⊂⊃⊆⊇⊄⊥∥→←↔⇒⇐⇔"
                                        L"⋮⋰⋱∤∣⤢⤡↪↩↣↢↠↞↝↭⇆⊢⊣⊨⊩⊅⥂⥄\uf084\uf085";
inline constexpr std::wstring_view binary = L"+-−±∓×÷*∗⋅·∙•∧∨∩∪⊕⊗⊖⊘⊙⊎⊓⊔∘∖∔∸⊞⊟⊠⊡⊻⊼⊽†△○‡";
inline constexpr std::wstring_view large = L"⋃⋂∑∏∐∫";

inline bool Spaced(wchar_t c)
{
    return c == L',' || c == L';' || relations.find(c) != relations.npos ||
           binary.find(c) != binary.npos || large.find(c) != large.npos;
}
}
