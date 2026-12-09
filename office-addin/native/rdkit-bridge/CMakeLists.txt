cmake_minimum_required(VERSION 3.22)

# Enforce static MSVC CRT (/MT) matching the statically built RDKit libraries
# so smiles2img_rdkit.dll has zero CRT DLL dependency conflicts with Indigo's msvcp140.dll.
cmake_policy(SET CMP0091 NEW)
set(CMAKE_MSVC_RUNTIME_LIBRARY "MultiThreaded" CACHE STRING "Static MSVC runtime" FORCE)

project(smiles2img_rdkit LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 20)
set(CMAKE_CXX_STANDARD_REQUIRED ON)

set(RDKIT_SOURCE_DIR "" CACHE PATH "Path to official RDKit source tree (Release_2026_09_3)")
set(RDKIT_BUILD_DIR  "" CACHE PATH "Path to compiled static RDKit build tree for this architecture")
set(BOOST_INCLUDE_DIR "" CACHE PATH "Path to Boost header root")

if(NOT EXISTS "${RDKIT_SOURCE_DIR}/Code/GraphMol/GraphMol.h")
    message(FATAL_ERROR "RDKIT_SOURCE_DIR is invalid: '${RDKIT_SOURCE_DIR}'")
endif()
if(NOT EXISTS "${RDKIT_BUILD_DIR}/lib")
    message(FATAL_ERROR "RDKIT_BUILD_DIR/lib does not exist: '${RDKIT_BUILD_DIR}/lib'")
endif()
if(NOT EXISTS "${BOOST_INCLUDE_DIR}/boost/config.hpp")
    message(FATAL_ERROR "BOOST_INCLUDE_DIR is invalid: '${BOOST_INCLUDE_DIR}'")
endif()

file(GLOB RDKIT_STATIC_LIBS CONFIGURE_DEPENDS "${RDKIT_BUILD_DIR}/lib/*.lib")
if(NOT RDKIT_STATIC_LIBS)
    message(FATAL_ERROR "No static RDKit .lib archives found in '${RDKIT_BUILD_DIR}/lib'")
endif()

add_library(smiles2img_rdkit SHARED
    smiles2img_rdkit.h
    smiles2img_rdkit.cpp
)

set_target_properties(smiles2img_rdkit PROPERTIES
    OUTPUT_NAME "smiles2img_rdkit"
    PREFIX ""
    CXX_STANDARD 20
    CXX_STANDARD_REQUIRED ON
)

target_compile_definitions(smiles2img_rdkit PRIVATE
    BOOST_ALL_NO_LIB
    BOOST_NO_CXX98_FUNCTION_BASE
    BOOST_SYSTEM_NO_DEPRECATED
    _HAS_AUTO_PTR_ETC=0
    _CRT_SECURE_NO_WARNINGS
    RDK_BUILD_THREADSAFE_SSS
    RDK_BUILD_INCHI_SUPPORT
    RDL_WIN_STATIC
)

if(CMAKE_SIZEOF_VOID_P EQUAL 4)
    target_compile_definitions(smiles2img_rdkit PRIVATE RDK_32BIT_BUILD)
else()
    target_compile_definitions(smiles2img_rdkit PRIVATE RDK_64BIT_BUILD)
endif()

target_include_directories(smiles2img_rdkit PRIVATE
    "${CMAKE_CURRENT_SOURCE_DIR}"
    "${RDKIT_SOURCE_DIR}/Code"
    "${RDKIT_BUILD_DIR}/Code"
    "${RDKIT_SOURCE_DIR}/External/INCHI-API"
    "${RDKIT_SOURCE_DIR}/External/RingFamilies/RingDecomposerLib/src/RingDecomposerLib"
)
target_include_directories(smiles2img_rdkit SYSTEM PRIVATE
    "${BOOST_INCLUDE_DIR}"
)

if(MSVC)
    target_compile_options(smiles2img_rdkit PRIVATE /W4 /EHsc /O2)
    if(CMAKE_CXX_COMPILER_ID MATCHES "Clang")
        target_compile_options(smiles2img_rdkit PRIVATE -Wno-unused-command-line-argument -Wno-deprecated-declarations)
    endif()
    target_link_options(smiles2img_rdkit PRIVATE /OPT:REF /OPT:ICF /INCREMENTAL:NO)
endif()

target_link_libraries(smiles2img_rdkit PRIVATE ${RDKIT_STATIC_LIBS})
