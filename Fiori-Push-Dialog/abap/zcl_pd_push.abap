"! Sends questions to the browser over ABAP Push Channels.
"! AMC application ZPD_AMC, channel /question (PCP). The channel extension is
"! the tab of the current request if known, otherwise all tabs of the user.
CLASS zcl_pd_push DEFINITION
  PUBLIC
  FINAL
  CREATE PRIVATE.

  PUBLIC SECTION.
    CONSTANTS c_amc_application TYPE amc_application_id VALUE 'ZPD_AMC' ##NO_TEXT.
    CONSTANTS c_channel_question TYPE amc_channel_id VALUE '/question' ##NO_TEXT.
    CONSTANTS c_channel_answer TYPE amc_channel_id VALUE '/answer' ##NO_TEXT.

    "! PCP message text sent to the browser to close an open dialog
    CONSTANTS c_close TYPE string VALUE `CLOSE` ##NO_TEXT.

    "! Sends a question. Returns true if it went to a single tab, which then
    "! has to confirm it with an ACK.
    CLASS-METHODS send_question
      IMPORTING
        iv_question_id       TYPE sysuuid_x16
        iv_type              TYPE char10
        iv_title             TYPE csequence OPTIONAL
        iv_message           TYPE csequence OPTIONAL
        iv_payload           TYPE string OPTIONAL
      RETURNING
        VALUE(rv_tab_routed) TYPE abap_bool
      RAISING
        zcx_pd_dialog.

    "! Closes the dialog of a question wherever it is still open
    CLASS-METHODS send_close
      IMPORTING
        iv_question_id TYPE sysuuid_x16.

  PRIVATE SECTION.
    CLASS-METHODS send
      IMPORTING
        io_message           TYPE REF TO if_ac_message_type_pcp
      RETURNING
        VALUE(rv_tab_routed) TYPE abap_bool
      RAISING
        cx_amc_error.
ENDCLASS.



CLASS zcl_pd_push IMPLEMENTATION.

  METHOD send_question.
    TRY.
        DATA(lo_message) = cl_ac_message_type_pcp=>create( ).
        lo_message->set_text( CONV #( iv_type ) ).
        lo_message->set_field( i_name = 'QuestionId' i_value = CONV #( iv_question_id ) ).
        lo_message->set_field( i_name = 'Title' i_value = CONV #( iv_title ) ).
        lo_message->set_field( i_name = 'Message' i_value = CONV #( iv_message ) ).
        lo_message->set_field( i_name = 'Payload' i_value = iv_payload ).
        rv_tab_routed = send( lo_message ).
      CATCH cx_amc_error cx_ac_message_type_pcp_error INTO DATA(lx_error).
        RAISE EXCEPTION TYPE zcx_pd_dialog
          EXPORTING
            textid   = zcx_pd_dialog=>send_failed
            previous = lx_error
            detail   = lx_error->get_text( ).
    ENDTRY.
  ENDMETHOD.


  METHOD send_close.
    TRY.
        DATA(lo_message) = cl_ac_message_type_pcp=>create( ).
        lo_message->set_text( c_close ).
        lo_message->set_field( i_name = 'QuestionId' i_value = CONV #( iv_question_id ) ).
        send( lo_message ).
      CATCH cx_amc_error cx_ac_message_type_pcp_error.
        " Best effort: an open dialog would only get "no longer waiting" when pressed
    ENDTRY.
  ENDMETHOD.


  METHOD send.
    DATA(lv_extension_id) = zcl_pd_context=>get_tab_extension_id( zcl_pd_context=>get_tab_id( ) ).
    rv_tab_routed = xsdbool( lv_extension_id IS NOT INITIAL ).
    IF rv_tab_routed = abap_false.
      " Not called from an OData request of a tab (e.g. a report): reach all tabs of the user
      lv_extension_id = zcl_pd_context=>get_user_extension_id( ).
    ENDIF.

    CAST if_amc_message_producer_pcp(
      cl_amc_channel_manager=>create_message_producer(
        i_application_id       = c_amc_application
        i_channel_id           = c_channel_question
        i_channel_extension_id = lv_extension_id ) )->send( i_message = io_message ).
  ENDMETHOD.

ENDCLASS.
