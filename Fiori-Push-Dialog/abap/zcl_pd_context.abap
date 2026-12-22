"! Knows which browser tab started the current OData request.
"! The UI sends a random tab id in the X-Tab-Id header on every request and
"! as ?tab= when it opens the WebSocket. Both sides turn it into the same AMC
"! channel extension, so a question reaches only the tab that is waiting for it.
CLASS zcl_pd_context DEFINITION
  PUBLIC
  FINAL
  CREATE PRIVATE.

  PUBLIC SECTION.
    CONSTANTS c_tab_header TYPE string VALUE 'x-tab-id' ##NO_TEXT.

    "! Called from the DPC_EXT constructor. The push is sent deep inside
    "! business code; this is how it can still read the request header.
    CLASS-METHODS set_data_provider
      IMPORTING
        io_data_provider TYPE REF TO /iwbep/if_mgw_conv_srv_runtime.

    "! Tab id of the current OData request; empty outside a request or if invalid
    CLASS-METHODS get_tab_id
      RETURNING
        VALUE(rv_tab_id) TYPE string.

    "! AMC channel extension of one tab of the current user (empty if the id is invalid)
    CLASS-METHODS get_tab_extension_id
      IMPORTING
        iv_tab_id              TYPE string
      RETURNING
        VALUE(rv_extension_id) TYPE amc_channel_extension_id.

    "! AMC channel extension of the current user (all tabs)
    CLASS-METHODS get_user_extension_id
      RETURNING
        VALUE(rv_extension_id) TYPE amc_channel_extension_id.

    CLASS-METHODS is_valid_tab_id
      IMPORTING
        iv_tab_id       TYPE string
      RETURNING
        VALUE(rv_valid) TYPE abap_bool.

  PRIVATE SECTION.
    CLASS-DATA go_data_provider TYPE REF TO /iwbep/if_mgw_conv_srv_runtime.

    CLASS-METHODS hash
      IMPORTING
        iv_data        TYPE string
      RETURNING
        VALUE(rv_hash) TYPE amc_channel_extension_id.
ENDCLASS.



CLASS zcl_pd_context IMPLEMENTATION.

  METHOD set_data_provider.
    go_data_provider = io_data_provider.
  ENDMETHOD.


  METHOD get_tab_id.
    CHECK go_data_provider IS BOUND.
    TRY.
        " The facade always returns the headers of the operation being processed,
        " also for the single parts of a $batch request
        DATA(lo_facade) = CAST /iwbep/if_mgw_dp_int_facade( go_data_provider->get_dp_facade( ) ).
        LOOP AT lo_facade->get_request_header( ) INTO DATA(ls_header).
          IF to_lower( ls_header-name ) = c_tab_header.
            rv_tab_id = condense( ls_header-value ).
            EXIT.
          ENDIF.
        ENDLOOP.
      CATCH cx_root ##CATCH_ALL.
        CLEAR rv_tab_id.
    ENDTRY.
    IF is_valid_tab_id( rv_tab_id ) = abap_false.
      CLEAR rv_tab_id.
    ENDIF.
  ENDMETHOD.


  METHOD get_tab_extension_id.
    IF is_valid_tab_id( iv_tab_id ) = abap_true.
      rv_extension_id = hash( |TAB{ sy-uname }{ sy-mandt }{ iv_tab_id }| ).
    ENDIF.
  ENDMETHOD.


  METHOD get_user_extension_id.
    rv_extension_id = hash( |USR{ sy-uname }{ sy-mandt }| ).
  ENDMETHOD.


  METHOD is_valid_tab_id.
    rv_valid = xsdbool( iv_tab_id IS NOT INITIAL AND
                        matches( val = iv_tab_id regex = `[0-9A-Za-z_\-]{1,64}` ) ).
  ENDMETHOD.


  METHOD hash.
    TRY.
        cl_abap_message_digest=>calculate_hash_for_char(
          EXPORTING
            if_algorithm  = 'SHA1'
            if_data       = iv_data
          IMPORTING
            ef_hashstring = DATA(lv_hash) ).
        rv_hash = lv_hash.
      CATCH cx_abap_message_digest.
        CLEAR rv_hash.
    ENDTRY.
  ENDMETHOD.

ENDCLASS.
