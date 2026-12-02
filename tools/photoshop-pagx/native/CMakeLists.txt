set(PHOTOSHOP_UXP_SDK "" CACHE PATH "Extracted Adobe UXP Hybrid Plugin SDK")
if (NOT EXISTS "${PHOTOSHOP_UXP_SDK}/src/utilities/UxpAddon.h")
    message(FATAL_ERROR "Set PHOTOSHOP_UXP_SDK to the extracted Adobe UXP Hybrid Plugin SDK")
endif ()
if (NOT MACOS AND NOT WIN32)
    message(FATAL_ERROR "The Photoshop UXP addon requires macOS or Windows")
endif ()

add_library(photoshop-pagx-core STATIC SubsetExport.cpp)
target_include_directories(photoshop-pagx-core PRIVATE "${PROJECT_SOURCE_DIR}/src"
                           "${TGFX_DIR}/include")
target_link_libraries(photoshop-pagx-core PUBLIC pag)

add_library(photoshop-pagx-addon SHARED Addon.cpp)
target_include_directories(photoshop-pagx-addon SYSTEM PRIVATE "${PHOTOSHOP_UXP_SDK}/src/utilities")
target_link_libraries(photoshop-pagx-addon PRIVATE photoshop-pagx-core)
set_target_properties(photoshop-pagx-addon PROPERTIES PREFIX "" OUTPUT_NAME "pagx-export"
                      SUFFIX ".uxpaddon")

# Runs exactly the conversion used by the native addon without requiring a Photoshop instance.
add_executable(photoshop-pagx-check EXCLUDE_FROM_ALL Check.cpp ../test/native_core.cpp)
target_include_directories(photoshop-pagx-check PRIVATE "${PROJECT_SOURCE_DIR}/src"
                           "${TGFX_DIR}/include")
target_link_libraries(photoshop-pagx-check PRIVATE photoshop-pagx-core)
