# The tests of vb6proj and WFC Editor, for WFC's build, which adds this folder:
# they need its target `wfc` and its runner for programs that print. wfc-ui is
# beside this repository, in WFC's tools folder.

# vb6proj, the project-file tool written in VB6 (ADR-0014): each
# vb6proj/cases/<name>.args runs through wfc; show-project also runs
# as a built program (Command$ of a built program). A <name>.steps case
# edits a copy of the fixtures; a <name>.ui case drives the forms program
# (vb6projw.vbp) with a UI script.
file(
  GLOB vb6proj_cases
  CONFIGURE_DEPENDS
  "${CMAKE_CURRENT_SOURCE_DIR}/vb6proj/cases/*.args"
  "${CMAKE_CURRENT_SOURCE_DIR}/vb6proj/cases/*.steps"
  "${CMAKE_CURRENT_SOURCE_DIR}/vb6proj/cases/*.ui"
)
foreach(vb6proj_case IN LISTS vb6proj_cases)
  get_filename_component(vb6proj_name "${vb6proj_case}" NAME_WE)
  get_filename_component(vb6proj_dir "${vb6proj_case}" DIRECTORY)
  set(
    vb6proj_options
    "-DWFC=$<TARGET_FILE:wfc>"
    "-DTOOL=${CMAKE_CURRENT_SOURCE_DIR}/../vb6proj.vbp"
    "-DCASE=${vb6proj_case}"
    "-DEXPECTED=${vb6proj_dir}/${vb6proj_name}.expected"
    "-DFIXTURES=${CMAKE_CURRENT_SOURCE_DIR}/vb6proj/fixtures"
    "-DSCRATCH=${CMAKE_BINARY_DIR}/vb6proj-work/${vb6proj_name}"
  )
  add_test(
    NAME TC-ADR0014-vb6proj-${vb6proj_name}
    COMMAND
      "${CMAKE_COMMAND}" ${vb6proj_options} -P
      "${CMAKE_CURRENT_SOURCE_DIR}/vb6proj/run_vb6proj_case.cmake"
  )
  set_tests_properties(
    TC-ADR0014-vb6proj-${vb6proj_name}
    PROPERTIES LABELS "integration;adr-0014;vb6proj"
  )
  if(vb6proj_name STREQUAL "show-project")
    add_test(
      NAME TC-ADR0014-vb6proj-built
      COMMAND
        "${CMAKE_COMMAND}" ${vb6proj_options}
        "-DWORK=${CMAKE_BINARY_DIR}/vb6proj-built" -P
        "${CMAKE_CURRENT_SOURCE_DIR}/vb6proj/run_vb6proj_case.cmake"
    )
    set_tests_properties(
      TC-ADR0014-vb6proj-built
      PROPERTIES LABELS "integration;adr-0014;vb6proj"
    )
  endif()
endforeach()
if(WIN32)
  # WFC Editor's Run, Build, Debug and End (wfceditor.vbp):
  # each editor/cases/<name>.ui presses them with a UI script on a
  # copy of editor/fixtures in a folder whose path has spaces. The
  # programs show real windows, so the cases hold the desktop.
  file(
    GLOB editor_cases
    CONFIGURE_DEPENDS
    "${CMAKE_CURRENT_SOURCE_DIR}/editor/cases/*.ui"
  )
  foreach(editor_case IN LISTS editor_cases)
    get_filename_component(editor_name "${editor_case}" NAME_WE)
    get_filename_component(editor_dir "${editor_case}" DIRECTORY)
    add_test(
      NAME TC-EDITOR-${editor_name}
      COMMAND
        "${CMAKE_COMMAND}" -E env "WFC_PROGRAM=$<TARGET_FILE:wfc>"
        "WFC_EDITOR_WORK=${CMAKE_BINARY_DIR}/editor work/${editor_name}/My Apps"
        "${CMAKE_COMMAND}" "-DWFC=$<TARGET_FILE:wfc>"
        "-DEDITOR=${CMAKE_CURRENT_SOURCE_DIR}/../wfceditor.vbp"
        "-DCASE=${editor_case}"
        "-DEXPECTED=${editor_dir}/${editor_name}.expected"
        "-DFIXTURES=${CMAKE_CURRENT_SOURCE_DIR}/editor/fixtures"
        "-DSCRATCH=${CMAKE_BINARY_DIR}/editor work/${editor_name}" -P
        "${CMAKE_CURRENT_SOURCE_DIR}/../../wfc-ui/tests/run_ui_case.cmake"
    )
    set_tests_properties(
      TC-EDITOR-${editor_name}
      PROPERTIES
        LABELS "integration;editor;gui"
        RESOURCE_LOCK desktop
        TIMEOUT 300
    )
  endforeach()
  # The headless run that also checks the packages (Build-WpmPackage.ps1).
  set(vb6proj_tests "${CMAKE_CURRENT_SOURCE_DIR}/vb6proj")
  set(vb6proj_tools "${CMAKE_CURRENT_SOURCE_DIR}/..")
  add_test(
    NAME TC-EDITOR-smoke
    COMMAND
      "${CMAKE_COMMAND}" "-DWFC=$<TARGET_FILE:wfc>"
      "-DTOOL=${vb6proj_tools}/vb6proj.vbp"
      "-DFORM_PROJECT=${vb6proj_tools}/wfceditor.vbp"
      "-DFIXTURES=${vb6proj_tests}/fixtures"
      "-DCASE=${vb6proj_tests}/release/editor-smoke.ui"
      "-DEXPECTED=${vb6proj_tests}/release/editor-smoke.expected"
      "-DSCRATCH=${CMAKE_BINARY_DIR}/editor-smoke" -P
      "${vb6proj_tests}/run_vb6proj_case.cmake"
  )
  set_tests_properties(TC-EDITOR-smoke PROPERTIES LABELS "integration;editor")
  # Parts of the editor without its window: editor/units/<name>.vbp
  # prints what <name>.expected holds.
  set(editor_units "${CMAKE_CURRENT_SOURCE_DIR}/editor/units")
  add_test(
    NAME TC-EDITOR-breakpoints-unit
    COMMAND
      "${CMAKE_COMMAND}" "-DWFC=$<TARGET_FILE:wfc>"
      "-DINPUT=${editor_units}/Breakpoints.vbp"
      "-DEXPECTED=${editor_units}/Breakpoints.expected" -P
      "${WFC_SOURCE_DIR}/tests/corpus/run_corpus_case.cmake"
  )
  set_tests_properties(
    TC-EDITOR-breakpoints-unit
    PROPERTIES LABELS "integration;editor"
  )
endif()
