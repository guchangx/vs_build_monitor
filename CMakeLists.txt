cmake_minimum_required(VERSION 3.20)

project(vs_build_monitor LANGUAGES CXX)

add_executable(vs_build_monitor
    src/main.cpp
)

target_compile_features(vs_build_monitor PRIVATE cxx_std_20)
target_compile_definitions(vs_build_monitor PRIVATE UNICODE _UNICODE NOMINMAX)
target_link_libraries(vs_build_monitor PRIVATE ole32 oleaut32 user32 advapi32)

if (MSVC)
    target_compile_options(vs_build_monitor PRIVATE /W4 /permissive- /utf-8)
endif()
