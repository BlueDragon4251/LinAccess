cmake_minimum_required(VERSION 3.21)
project(LinAccess VERSION 0.7.0 LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 20)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
add_library(linaccess_runtime STATIC src/native_object_types.cpp src/vba_runtime.cpp src/vba_class.cpp src/vba_conditional.cpp src/vba_debugger.cpp src/vba_debug_output.cpp src/vba_expression.cpp src/vba_random.cpp src/vba_currency.cpp src/vba_decimal.cpp src/vba_round.cpp src/vba_calendar.cpp src/vba_array.cpp src/vba_analyzer.cpp src/csv.cpp)
target_include_directories(linaccess_runtime PUBLIC src)
find_package(Boost 1.74 CONFIG REQUIRED)
target_link_libraries(linaccess_runtime PRIVATE Boost::headers)

option(LINACCESS_BUILD_GUI "Build the native Qt desktop application" ON)
if(LINACCESS_BUILD_GUI)
    set(CMAKE_AUTOMOC ON)
    find_package(Qt6 6.4 REQUIRED COMPONENTS Widgets Sql PrintSupport)
    find_package(ZLIB 1.2.9 REQUIRED)
    enable_language(C)
    find_package(PkgConfig REQUIRED)
    pkg_check_modules(MDB REQUIRED IMPORTED_TARGET libmdb>=1.0)
    add_executable(linaccess_mdb_metadata src/mdb_metadata_main.cpp src/mdb_attachment_reader.cpp)
    set_target_properties(linaccess_mdb_metadata PROPERTIES OUTPUT_NAME linaccess-mdb-metadata)
    target_link_libraries(linaccess_mdb_metadata PRIVATE Qt6::Core PkgConfig::MDB)
    add_subdirectory(third_party/sqlite)
    add_library(linaccess_data STATIC
        src/native_project_file.cpp src/access_catalog.cpp src/access_index_metadata.cpp src/access_floating_metadata.cpp src/access_table_model.cpp src/access_autonumber.cpp src/access_table_import.cpp src/access_ole_package.cpp src/access_attachment.cpp src/access_query.cpp src/access_value_list.cpp src/access_format.cpp
        src/execution_capabilities.cpp src/native_macro.cpp src/native_macro_runner.cpp src/dao_database.cpp src/dao_attachment_recordset.cpp src/sqlite_execution.cpp src/jet_sql_functions.cpp src/vba_source_codec.cpp
        src/vba_qt_value.cpp src/vba_module_context.cpp src/access_form_import.cpp src/native_form_control_model.cpp)
    target_link_libraries(linaccess_data PUBLIC linaccess_runtime Qt6::Core Qt6::Sql linaccess_sqlite PRIVATE ZLIB::ZLIB)
    target_include_directories(linaccess_data PUBLIC src)
    add_dependencies(linaccess_data linaccess_mdb_metadata)
    # The app and integration tests execute the same native form implementation.
    # Compile these large translation units once, without adding a runtime DSO.
    add_library(linaccess_forms STATIC
        src/access_form_preview.cpp src/access_form_record_commands.cpp src/access_record_clipboard.cpp src/native_send_keys.cpp src/access_form_objects.cpp src/access_layout_print.cpp
        src/native_form_controls.cpp src/native_class_catalog.cpp src/native_standard_module_host.cpp src/native_module_debugger.cpp src/native_debug_output.cpp src/native_capability_report.cpp src/native_macro_message_box.cpp src/native_input_box.cpp src/native_field_designer.cpp src/native_index_designer.cpp src/native_relation_designer.cpp src/native_report_group_designer.cpp src/access_form_preview.hpp)
    target_link_libraries(linaccess_forms PUBLIC linaccess_data Qt6::Widgets Qt6::PrintSupport)
    target_include_directories(linaccess_forms PUBLIC src)
    # Share the identical desktop translation units and Qt metaobjects between
    # the app and its window integration test; no additional runtime DSO.
    add_library(linaccess_desktop STATIC
        src/native_designer_history.cpp src/native_query_builder.cpp src/native_query_sources.cpp src/native_query_action.cpp
        src/mainwindow.cpp
        src/mainwindow.hpp
        src/access_inspector.cpp
        src/access_inspector.hpp

        src/access_catalog.hpp

        src/access_table_import.hpp

        src/access_form_import.hpp


        src/bridge_importer.cpp
        src/bridge_importer.hpp

        src/vba_analyzer.hpp

        src/vba_runtime.hpp

        src/vba_expression.hpp

        src/vba_source_codec.hpp

        src/csv.hpp
    )
    target_link_libraries(linaccess_desktop PUBLIC linaccess_forms linaccess_runtime linaccess_data Qt6::Widgets Qt6::Sql Qt6::PrintSupport)
    target_include_directories(linaccess_desktop PUBLIC src)
    add_executable(linaccess src/main.cpp)
    target_link_libraries(linaccess PRIVATE linaccess_desktop linaccess_runtime linaccess_data Qt6::Widgets Qt6::Sql Qt6::PrintSupport)
    set_target_properties(linaccess PROPERTIES INSTALL_RPATH "$ORIGIN/../lib/linaccess")
    # Cloud workspaces can use umask 0077. Installed system directories must
    # remain traversable by ordinary desktop users in the generated package.
    set(CMAKE_INSTALL_DEFAULT_DIRECTORY_PERMISSIONS
        OWNER_READ OWNER_WRITE OWNER_EXECUTE GROUP_READ GROUP_EXECUTE WORLD_READ WORLD_EXECUTE)
    set(CPACK_INSTALL_DEFAULT_DIRECTORY_PERMISSIONS ${CMAKE_INSTALL_DEFAULT_DIRECTORY_PERMISSIONS})
    foreach(directory IN ITEMS "." "bin" "lib" "lib/linaccess" "share" "share/applications" "share/mime" "share/mime/packages" "share/doc" "share/doc/linaccess" "share/doc/linaccess/licenses" "share/doc/linaccess/licenses/visualbasic-random")
        install(DIRECTORY DESTINATION "${directory}" DIRECTORY_PERMISSIONS
            OWNER_READ OWNER_WRITE OWNER_EXECUTE GROUP_READ GROUP_EXECUTE WORLD_READ WORLD_EXECUTE)
    endforeach()
    install(TARGETS linaccess RUNTIME DESTINATION bin)
    install(TARGETS linaccess_mdb_metadata RUNTIME DESTINATION lib/linaccess)
    install(FILES packaging/linaccess.desktop DESTINATION share/applications)
    install(FILES packaging/linaccess.xml DESTINATION share/mime/packages)
    install(FILES third_party/visualbasic-random/LICENSE DESTINATION share/doc/linaccess/licenses/visualbasic-random)

    set(CPACK_PACKAGE_NAME "linaccess")
    set(CPACK_PACKAGE_VENDOR "LinAccess Community")
    set(CPACK_PACKAGE_CONTACT "LinAccess Community")
    set(CPACK_PACKAGE_DESCRIPTION_SUMMARY "Native Linux database designer (early prototype)")
    set(CPACK_DEBIAN_PACKAGE_SHLIBDEPS ON)
    # These are direct GUI/plugin requirements even when shlibdeps cannot see
    # a dynamically loaded Qt plugin or the SDK is installed separately.
    set(CPACK_DEBIAN_PACKAGE_DEPENDS "libqt6widgets6 (>= ${Qt6Core_VERSION}), libqt6printsupport6 (>= ${Qt6Core_VERSION}), libqt6sql6 (>= ${Qt6Core_VERSION}), libqt6sql6-sqlite (>= ${Qt6Core_VERSION}), qt6-qpa-plugins, zlib1g, mdbtools (>= 1.0), shared-mime-info")
    set(CPACK_GENERATOR "DEB")
    include(CPack)
endif()

include(CTest)
if(BUILD_TESTING)
    add_executable(linaccess_core_tests tests/core_tests.cpp tests/vba_fixed_string_tests.cpp tests/vba_debugger_tests.cpp tests/vba_condition_tests.cpp tests/vba_debug_output_tests.cpp tests/vba_property_tests.cpp tests/vba_static_tests.cpp tests/vba_class_tests.cpp)
    target_include_directories(linaccess_core_tests PRIVATE src)
    target_compile_options(linaccess_core_tests PRIVATE "$<$<AND:$<CONFIG:Release>,$<CXX_COMPILER_ID:GNU,Clang>>:-O1>")
    target_link_libraries(linaccess_core_tests PRIVATE linaccess_runtime)
    add_test(NAME core_tests COMMAND linaccess_core_tests)
    if(LINACCESS_BUILD_GUI)
        find_package(Qt6 6.4 REQUIRED COMPONENTS Test)
        add_executable(linaccess_mainwindow_tests tests/mainwindow_document_tests.cpp tests/stored_form_authoring_tests.cpp tests/query_designer_tests.cpp tests/native_debug_output_tests.cpp tests/native_property_tests.cpp tests/native_static_tests.cpp tests/native_class_tests.cpp tests/native_project_gui_extensions.cpp)
        target_include_directories(linaccess_mainwindow_tests PRIVATE src)
        # Large assertion harnesses need short rebuilds; production libraries retain Release optimization.
        target_compile_options(linaccess_mainwindow_tests PRIVATE "$<$<AND:$<CONFIG:Release>,$<CXX_COMPILER_ID:GNU,Clang>>:-O1>")
        target_link_libraries(linaccess_mainwindow_tests PRIVATE linaccess_desktop linaccess_runtime linaccess_data Qt6::Widgets Qt6::Sql Qt6::PrintSupport Qt6::Test)
        add_test(NAME mainwindow_documents COMMAND linaccess_mainwindow_tests)
        # Cap a blocked GUI thread independently of the progress watchdog. Busy hosts can exceed 120 seconds.
        set_tests_properties(mainwindow_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen" TIMEOUT 180)
        add_executable(linaccess_integer_arithmetic_tests tests/integer_arithmetic_tests.cpp)
        target_link_libraries(linaccess_integer_arithmetic_tests PRIVATE linaccess_forms)
        add_test(NAME integer_arithmetic_documents COMMAND linaccess_integer_arithmetic_tests)
        set_tests_properties(integer_arithmetic_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_copy_previous_tests tests/copy_previous_tests.cpp)
        target_link_libraries(linaccess_copy_previous_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME copy_previous_field COMMAND linaccess_copy_previous_tests)
        set_tests_properties(copy_previous_field PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_delete_key_tests tests/delete_key_tests.cpp)
        target_link_libraries(linaccess_delete_key_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME delete_record_key COMMAND linaccess_delete_key_tests)
        set_tests_properties(delete_record_key PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_long_text_tests tests/long_text_tests.cpp)
        target_link_libraries(linaccess_long_text_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME long_text_documents COMMAND linaccess_long_text_tests)
        set_tests_properties(long_text_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_current_record_tests tests/current_record_tests.cpp)
        target_link_libraries(linaccess_current_record_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME form_current_record COMMAND linaccess_current_record_tests)
        set_tests_properties(form_current_record PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_currency_insert_tests tests/currency_insert_tests.cpp)
        target_link_libraries(linaccess_currency_insert_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME currency_sql_inserts COMMAND linaccess_currency_insert_tests)
        set_tests_properties(currency_sql_inserts PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_currency_update_tests tests/currency_update_tests.cpp)
        target_link_libraries(linaccess_currency_update_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME currency_sql_updates COMMAND linaccess_currency_update_tests)
        set_tests_properties(currency_sql_updates PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_currency_arithmetic_tests tests/currency_arithmetic_sql_tests.cpp)
        target_link_libraries(linaccess_currency_arithmetic_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME currency_sql_arithmetic COMMAND linaccess_currency_arithmetic_tests)
        set_tests_properties(currency_sql_arithmetic PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_currency_sum_tests tests/currency_sum_tests.cpp)
        target_link_libraries(linaccess_currency_sum_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME currency_sql_sum COMMAND linaccess_currency_sum_tests)
        set_tests_properties(currency_sql_sum PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_currency_query_tests tests/currency_query_tests.cpp)
        target_link_libraries(linaccess_currency_query_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME currency_sql_objects COMMAND linaccess_currency_query_tests objects)
        add_test(NAME currency_query_results COMMAND linaccess_currency_query_tests results)
        add_test(NAME currency_schema_queries COMMAND linaccess_currency_query_tests schema)
        set_tests_properties(currency_sql_objects currency_query_results currency_schema_queries PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_currency_sql_tests tests/currency_sql_tests.cpp)
        target_link_libraries(linaccess_currency_sql_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME currency_sql_documents COMMAND linaccess_currency_sql_tests)
        set_tests_properties(currency_sql_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_currency_parameter_tests tests/currency_parameter_tests.cpp)
        target_link_libraries(linaccess_currency_parameter_tests PRIVATE linaccess_data Qt6::Core Qt6::Sql)
        add_test(NAME currency_query_parameters COMMAND linaccess_currency_parameter_tests)
        add_executable(linaccess_currency_field_tests tests/currency_field_tests.cpp)
        target_link_libraries(linaccess_currency_field_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME currency_field_documents COMMAND linaccess_currency_field_tests)
        set_tests_properties(currency_field_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_isobject_tests tests/isobject_tests.cpp)
        target_link_libraries(linaccess_isobject_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME isobject_documents COMMAND linaccess_isobject_tests)
        set_tests_properties(isobject_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_string_result_tests tests/string_result_type_tests.cpp)
        target_link_libraries(linaccess_string_result_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME string_result_types_documents COMMAND linaccess_string_result_tests)
        set_tests_properties(string_result_types_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_replace_tests tests/replace_function_tests.cpp)
        target_link_libraries(linaccess_replace_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME replace_function_documents COMMAND linaccess_replace_tests)
        set_tests_properties(replace_function_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_navigation_key_tests tests/record_navigation_key_tests.cpp)
        target_link_libraries(linaccess_navigation_key_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME record_navigation_keys COMMAND linaccess_navigation_key_tests)
        set_tests_properties(record_navigation_keys PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_visibility_tests tests/form_visibility_tests.cpp)
        target_link_libraries(linaccess_visibility_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME form_visibility_documents COMMAND linaccess_visibility_tests)
        set_tests_properties(form_visibility_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_round_tests tests/rounding_tests.cpp)
        target_link_libraries(linaccess_round_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME round_documents COMMAND linaccess_round_tests)
        set_tests_properties(round_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_integer_field_tests tests/integer_field_tests.cpp)
        target_link_libraries(linaccess_integer_field_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME integer_field_documents COMMAND linaccess_integer_field_tests)
        set_tests_properties(integer_field_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_character_tests tests/character_function_tests.cpp)
        target_link_libraries(linaccess_character_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME character_function_documents COMMAND linaccess_character_tests)
        set_tests_properties(character_function_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_default_type_tests tests/default_type_tests.cpp)
        target_link_libraries(linaccess_default_type_tests PRIVATE linaccess_forms)
        add_test(NAME default_type_documents COMMAND linaccess_default_type_tests)
        set_tests_properties(default_type_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_byte_value_tests tests/byte_value_tests.cpp)
        target_link_libraries(linaccess_byte_value_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME byte_value_documents COMMAND linaccess_byte_value_tests)
        set_tests_properties(byte_value_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_find_tests tests/find_dialog_tests.cpp)
        target_link_libraries(linaccess_find_tests PRIVATE linaccess_forms Qt6::Test)
        add_test(NAME find_form_documents COMMAND linaccess_find_tests)
        set_tests_properties(find_form_documents PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_test(NAME sqlite_backend_identity COMMAND linaccess --check-sql-backend)
        add_executable(linaccess_dao_tests tests/dao_tests.cpp
             )
        target_include_directories(linaccess_dao_tests PRIVATE src)
        # Large assertion harnesses need short rebuilds; production libraries retain Release optimization.
        target_compile_options(linaccess_dao_tests PRIVATE "$<$<AND:$<CONFIG:Release>,$<CXX_COMPILER_ID:GNU,Clang>>:-O1>")
        target_link_libraries(linaccess_dao_tests PRIVATE linaccess_runtime linaccess_data Qt6::Core Qt6::Sql)
        target_sources(linaccess_dao_tests PRIVATE tests/dao_cursor_tests.cpp)
        add_test(NAME dao_execution COMMAND linaccess_dao_tests)
        add_executable(linaccess_exact_query_inventory_tests tests/exact_query_inventory_tests.cpp)
        target_link_libraries(linaccess_exact_query_inventory_tests PRIVATE linaccess_runtime linaccess_data Qt6::Core Qt6::Sql)
        add_executable(linaccess_query_model_tests tests/query_model_tests.cpp)
        target_link_libraries(linaccess_query_model_tests PRIVATE linaccess_data)
        add_test(NAME access_query_model COMMAND linaccess_query_model_tests)
        add_executable(linaccess_format_tests tests/access_format_tests.cpp)
        target_link_libraries(linaccess_format_tests PRIVATE linaccess_data)
        add_test(NAME access_date_formats COMMAND linaccess_format_tests)
        add_executable(linaccess_concat_tests tests/concat_tests.cpp)
        target_link_libraries(linaccess_concat_tests PRIVATE linaccess_data)
        add_test(NAME jet_concatenation COMMAND linaccess_concat_tests)
        add_executable(linaccess_sql_object_tests tests/sql_object_tests.cpp)
        target_link_libraries(linaccess_sql_object_tests PRIVATE linaccess_data)
        add_test(NAME sql_object_values COMMAND linaccess_sql_object_tests)
        add_executable(linaccess_projection_tests tests/projection_tests.cpp)
        target_link_libraries(linaccess_projection_tests PRIVATE linaccess_data)
        add_test(NAME jet_projection_names COMMAND linaccess_projection_tests)
        set_tests_properties(access_date_formats PROPERTIES ENVIRONMENT "TZ=Europe/Berlin")
        add_executable(linaccess_table_import_tests tests/access_table_import_tests.cpp
              )
        target_include_directories(linaccess_table_import_tests PRIVATE src)
        target_link_libraries(linaccess_table_import_tests PRIVATE linaccess_runtime linaccess_data Qt6::Core Qt6::Sql)
        add_test(NAME table_import_contracts COMMAND linaccess_table_import_tests)
        add_executable(linaccess_ole_package_tests tests/ole_package_tests.cpp)
        target_link_libraries(linaccess_ole_package_tests PRIVATE linaccess_data Qt6::Widgets Qt6::Test)
        add_test(NAME access_ole_package COMMAND linaccess_ole_package_tests)
        set_tests_properties(access_ole_package PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        add_executable(linaccess_joined_update_tests tests/joined_update_tests.cpp)
        target_link_libraries(linaccess_joined_update_tests PRIVATE linaccess_data Qt6::Core Qt6::Sql)
        add_test(NAME joined_update_contracts COMMAND linaccess_joined_update_tests)
        add_executable(linaccess_mdb_tests
            tests/mdb_tests.cpp

            src/access_catalog.hpp

            src/access_table_import.hpp

            src/csv.hpp)
        target_include_directories(linaccess_mdb_tests PRIVATE src)
        target_link_libraries(linaccess_mdb_tests PRIVATE linaccess_runtime linaccess_data Qt6::Core Qt6::Sql)
        set(LINACCESS_REAL_MDB_FILE "" CACHE FILEPATH "Optional real MDB regression test path (not distributed)")
        if(LINACCESS_REAL_MDB_FILE AND EXISTS "${LINACCESS_REAL_MDB_FILE}")
            add_test(NAME mdb_real_fixture COMMAND linaccess_mdb_tests "${LINACCESS_REAL_MDB_FILE}")
            add_executable(linaccess_mdb_inspector_gui_tests
                tests/mdb_inspector_gui_tests.cpp
                src/access_inspector.cpp src/access_inspector.hpp
                 src/access_catalog.hpp
                 src/access_table_import.hpp
                 src/csv.hpp)
            target_include_directories(linaccess_mdb_inspector_gui_tests PRIVATE src)
            target_link_libraries(linaccess_mdb_inspector_gui_tests PRIVATE linaccess_forms linaccess_runtime linaccess_data Qt6::Widgets Qt6::Sql)
            add_test(NAME mdb_inspector_gui_tests
                COMMAND linaccess_mdb_inspector_gui_tests "${LINACCESS_REAL_MDB_FILE}")
            set_tests_properties(mdb_inspector_gui_tests PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        endif()
        add_executable(linaccess_bridge_gui_tests
            tests/bridge_gui_tests.cpp
            src/bridge_importer.cpp
            src/bridge_importer.hpp

            src/vba_source_codec.hpp

            src/vba_runtime.hpp

            src/vba_expression.hpp

            src/vba_analyzer.hpp
        )
        target_include_directories(linaccess_bridge_gui_tests PRIVATE src)
        target_link_libraries(linaccess_bridge_gui_tests PRIVATE linaccess_runtime linaccess_data Qt6::Widgets Qt6::Sql)
        target_compile_definitions(linaccess_bridge_gui_tests PRIVATE
            LINACCESS_FIXTURE_DIRECTORY="${CMAKE_CURRENT_SOURCE_DIR}/examples/bridge_sample")
        add_test(NAME bridge_gui_tests COMMAND linaccess_bridge_gui_tests)
        set_tests_properties(bridge_gui_tests PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        set(LINACCESS_REAL_BRIDGE_DIR "" CACHE PATH "Optional trusted real Access Bridge export directory")
        if(LINACCESS_REAL_BRIDGE_DIR AND EXISTS "${LINACCESS_REAL_BRIDGE_DIR}/manifest.json")
            add_executable(linaccess_real_bridge_tests
                tests/real_bridge_tests.cpp
                src/bridge_importer.cpp  src/bridge_importer.hpp
                 src/vba_source_codec.hpp
                 src/vba_analyzer.hpp
                 src/vba_runtime.hpp
                 src/vba_expression.hpp)
            target_sources(linaccess_real_bridge_tests PRIVATE
                 src/access_form_import.hpp)
            target_include_directories(linaccess_real_bridge_tests PRIVATE src)
            target_link_libraries(linaccess_real_bridge_tests PRIVATE linaccess_forms linaccess_runtime linaccess_data Qt6::Widgets Qt6::Sql)
            add_test(NAME real_access_bridge
                COMMAND linaccess_real_bridge_tests "${LINACCESS_REAL_BRIDGE_DIR}" 26 4 1 19 2 0)
            set_tests_properties(real_access_bridge PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
            if(LINACCESS_REAL_MDB_FILE AND EXISTS "${LINACCESS_REAL_MDB_FILE}")
                set_property(TEST real_access_bridge APPEND PROPERTY ENVIRONMENT
                    "LINACCESS_RECIPE_MDB=${LINACCESS_REAL_MDB_FILE}")
            endif()
        endif()
        set(LINACCESS_COMPLEX_BRIDGE_DIR "" CACHE PATH "Optional trusted complex real Access Bridge export directory")
        if(LINACCESS_COMPLEX_BRIDGE_DIR AND EXISTS "${LINACCESS_COMPLEX_BRIDGE_DIR}/manifest.json")
            if(NOT TARGET linaccess_real_bridge_tests)
                add_executable(linaccess_real_bridge_tests
                    tests/real_bridge_tests.cpp
                    src/bridge_importer.cpp  src/bridge_importer.hpp
                     src/vba_source_codec.hpp
                     src/vba_analyzer.hpp
                     src/vba_runtime.hpp
                     src/vba_expression.hpp
                     src/access_form_import.hpp)
                target_include_directories(linaccess_real_bridge_tests PRIVATE src)
                target_link_libraries(linaccess_real_bridge_tests PRIVATE linaccess_forms linaccess_runtime linaccess_data Qt6::Widgets Qt6::Sql)
            endif()
            add_executable(linaccess_vba_corpus_audit tests/vba_corpus_audit.cpp
                   )
            target_include_directories(linaccess_vba_corpus_audit PRIVATE src)
            target_link_libraries(linaccess_vba_corpus_audit PRIVATE linaccess_runtime linaccess_data Qt6::Core)
            add_test(NAME kassa_vba_inventory COMMAND linaccess_vba_corpus_audit
                "${LINACCESS_COMPLEX_BRIDGE_DIR}" "${CMAKE_CURRENT_BINARY_DIR}/private-vba-inventory.json")
            add_test(NAME complex_access_bridge
                COMMAND linaccess_real_bridge_tests "${LINACCESS_COMPLEX_BRIDGE_DIR}" 192 47 9 100 32 4)
            set_tests_properties(complex_access_bridge PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
            add_executable(linaccess_access_layout_tests
                tests/access_form_layout_tests.cpp tests/message_box_tests.cpp tests/close_command_tests.cpp tests/document_lifetime_tests.cpp tests/dynamic_combo_tests.cpp tests/keyboard_commands_tests.cpp tests/active_document_commands_tests.cpp tests/send_keys_tests.cpp tests/calculated_cache_tests.cpp tests/module_state_tests.cpp tests/calendar_tests.cpp tests/filter_tests.cpp tests/form_event_tests.cpp tests/subform_tests.cpp tests/form_object_tests.cpp tests/original_control_tests.cpp tests/report_event_tests.cpp tests/report_corpus_tests.cpp
                 src/access_form_import.hpp


                 src/vba_source_codec.hpp
                 src/vba_runtime.hpp
                 src/vba_expression.hpp
                 src/vba_analyzer.hpp)
            target_include_directories(linaccess_access_layout_tests PRIVATE src)
            target_sources(linaccess_access_layout_tests PRIVATE tests/event_prefix_tests.cpp)
            target_sources(linaccess_access_layout_tests PRIVATE tests/original_ascii_key_tests.cpp)
            target_sources(linaccess_access_layout_tests PRIVATE tests/input_box_tests.cpp)
            target_sources(linaccess_access_layout_tests PRIVATE tests/recordset_navigation_tests.cpp)
            target_sources(linaccess_access_layout_tests PRIVATE tests/row_source_types_tests.cpp)
            target_sources(linaccess_access_layout_tests PRIVATE tests/record_delete_tests.cpp)
            target_sources(linaccess_access_layout_tests PRIVATE tests/record_clipboard_tests.cpp)
            target_sources(linaccess_access_layout_tests PRIVATE tests/eval_tests.cpp tests/original_table_defaults_tests.cpp)
            target_link_libraries(linaccess_access_layout_tests PRIVATE linaccess_desktop linaccess_forms linaccess_runtime linaccess_data Qt6::Widgets Qt6::Sql Qt6::Test Qt6::PrintSupport PkgConfig::MDB)
            add_test(NAME access_2003_layouts
                COMMAND linaccess_access_layout_tests "${LINACCESS_COMPLEX_BRIDGE_DIR}")
            set_tests_properties(access_2003_layouts PROPERTIES ENVIRONMENT "QT_QPA_PLATFORM=offscreen")
        endif()
        set(LINACCESS_COMPLEX_MDB_FILE "" CACHE FILEPATH "Optional complex real Access MDB table fixture")
        if(LINACCESS_COMPLEX_MDB_FILE AND EXISTS "${LINACCESS_COMPLEX_MDB_FILE}")
            add_executable(linaccess_mdb_locale_tests tests/mdb_locale_tests.cpp)
            target_link_libraries(linaccess_mdb_locale_tests PRIVATE linaccess_data Qt6::Core Qt6::Sql)
            add_test(NAME mdb_utf8_process_locale COMMAND linaccess_mdb_locale_tests "${LINACCESS_COMPLEX_MDB_FILE}")
            set_tests_properties(mdb_utf8_process_locale PROPERTIES ENVIRONMENT "LC_ALL=C;LANG=C")
            if(LINACCESS_COMPLEX_BRIDGE_DIR AND EXISTS "${LINACCESS_COMPLEX_BRIDGE_DIR}/manifest.json")
                set_property(TEST complex_access_bridge APPEND PROPERTY ENVIRONMENT
                    "LINACCESS_MACRO_MDB=${LINACCESS_COMPLEX_MDB_FILE}")
                add_executable(linaccess_query_corpus_tests tests/query_corpus_tests.cpp

                     )
                target_link_libraries(linaccess_query_corpus_tests PRIVATE linaccess_runtime linaccess_data Qt6::Core Qt6::Sql)
                add_test(NAME kassa_query_inventory COMMAND linaccess_query_corpus_tests
                    "${LINACCESS_COMPLEX_BRIDGE_DIR}" "${LINACCESS_COMPLEX_MDB_FILE}"
                    "${CMAKE_CURRENT_BINARY_DIR}/private-query-inventory.json")
            endif()
            if(TARGET linaccess_access_layout_tests)
                add_test(NAME real_kassa_dao_event COMMAND linaccess_access_layout_tests
                    "${LINACCESS_COMPLEX_BRIDGE_DIR}" "${LINACCESS_COMPLEX_MDB_FILE}")
                # The full original report and DAO corpus exceeds the general CI limit.
                # Allow enough time for the complete fixture run on slower hosts.
                set_tests_properties(real_kassa_dao_event PROPERTIES
                    ENVIRONMENT "QT_QPA_PLATFORM=offscreen"
                    TIMEOUT 480)
            endif()
            add_executable(linaccess_complex_mdb_table_tests
                tests/complex_mdb_table_tests.cpp
                 src/access_catalog.hpp
                 src/access_table_import.hpp
                 src/csv.hpp)
            target_include_directories(linaccess_complex_mdb_table_tests PRIVATE src)
            target_link_libraries(linaccess_complex_mdb_table_tests PRIVATE linaccess_runtime linaccess_data Qt6::Sql Qt6::Core)
            add_test(NAME complex_real_mdb_table_copy
                COMMAND linaccess_complex_mdb_table_tests "${LINACCESS_COMPLEX_MDB_FILE}")
            # Individual table copies followed by the full import can exceed
            # the shared CI timeout on slower runners.
            set_tests_properties(complex_real_mdb_table_copy PROPERTIES TIMEOUT 480)
        endif()
    endif()
endif()
