#pragma once
#include <span>
#include <string>

namespace Keys {
inline constexpr int ctrl = 0x100, shift = 0x200, alt = 0x400;
struct Binding {
    wchar_t code;
    int first, second = 0;
    unsigned command = 0;
};
std::span<const Binding> Bindings();
int PhysicalKey(unsigned vk, unsigned scan, int modifiers);
std::wstring Label(int key);
std::wstring Shortcut(wchar_t code, bool wide);

class Sequence {
public:
    bool Press(int key, wchar_t& code, unsigned& command);
    int Pending() const { return first_; }
    void Reset() { first_ = 0; }
private:
    int first_ = 0;
};
}
