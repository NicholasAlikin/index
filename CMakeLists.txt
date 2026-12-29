cmake_minimum_required(VERSION 3.24)
project(index LANGUAGES CXX RC)

if(NOT MSVC OR NOT CMAKE_SIZEOF_VOID_P EQUAL 8)
  message(FATAL_ERROR "Use Visual Studio 2022 x64 with the MFC component installed.")
endif()

set(CMAKE_MFC_FLAG 1)
set(FORMULA_CORE src/core/Formula.cpp src/core/Matrix.cpp src/core/Styles.cpp src/core/Latex.cpp src/core/LatexParse.cpp
  src/core/MtefRead.cpp src/core/MtefWrite.cpp src/res/Profiles.rc)
set(FORMULA_PALETTES src/ui/PaletteData.cpp src/ui/PaletteNames.cpp src/ui/Shortcuts.cpp)
set(FORMULA_GRAPHICS
  src/layout/FormulaLayout.cpp src/layout/TemplateLayout.cpp src/layout/MatrixLayout.cpp src/layout/Stretch.cpp
  src/render/Fonts.cpp src/render/MathTable.cpp src/render/Screen.cpp src/render/Outlines.cpp)
function(add_editor target main)
  add_executable(${target} WIN32 ${main} ${FORMULA_CORE} ${FORMULA_PALETTES} ${FORMULA_GRAPHICS}
    src/ui/Editor.cpp src/ui/Palette.cpp src/ui/FormulaEdit.cpp src/ui/StyleDialog.cpp src/ui/LatexDialog.cpp
    src/ui/MatrixDialog.cpp
    src/ole/Registration.cpp src/ole/FormulaDoc.cpp src/ole/FormulaItem.cpp src/ole/Clipboard.cpp src/ole/Exchange.cpp
    src/res/index.rc src/res/index.manifest)
  target_include_directories(${target} PRIVATE src src/res)
  set_target_properties(${target} PROPERTIES MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>")
  target_compile_features(${target} PRIVATE cxx_std_20)
  target_compile_definitions(${target} PRIVATE UNICODE _UNICODE WINVER=0x0A00 _WIN32_WINNT=0x0A00)
  target_compile_options(${target} PRIVATE "$<$<COMPILE_LANGUAGE:CXX>:/utf-8;/W4;/permissive-;/MP>")
  target_link_libraries(${target} PRIVATE ole32 oleaut32 shell32 advapi32 comctl32 dwrite d2d1)
endfunction()

add_editor(index src/App.cpp)
set_target_properties(index PROPERTIES RUNTIME_OUTPUT_DIRECTORY_RELEASE "${CMAKE_CURRENT_SOURCE_DIR}/bin")

enable_testing()
add_editor(ShortcutSmoke tests/ShortcutSmoke.cpp)
add_test(NAME Shortcuts COMMAND ShortcutSmoke)
add_executable(FormulaTests tests/FormulaTests.cpp tests/LayoutTests.cpp tests/TemplateTests.cpp tests/LatexTests.cpp
  tests/MtefTests.cpp tests/latex/PaletteProof.cpp ${FORMULA_CORE} ${FORMULA_GRAPHICS})
target_link_libraries(FormulaTests PRIVATE dwrite d2d1)
target_compile_definitions(FormulaTests PRIVATE UNICODE _UNICODE INDEX_RENDER_TEST)
target_include_directories(FormulaTests PRIVATE src src/res)
target_compile_features(FormulaTests PRIVATE cxx_std_20)
target_compile_options(FormulaTests PRIVATE "$<$<COMPILE_LANGUAGE:CXX>:/utf-8;/W4;/permissive-;/MP>")
add_test(NAME Formula COMMAND FormulaTests)

add_executable(OleTransfer tests/OleTransfer.cpp)
target_compile_features(OleTransfer PRIVATE cxx_std_20)
target_compile_options(OleTransfer PRIVATE /utf-8 /W4 /permissive-)
target_link_libraries(OleTransfer PRIVATE ole32)
