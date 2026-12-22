"! APC WebSocket handler (SAPC application ZPD_APC, protocol PCP).
"! Path: /sap/bc/apc/sap/zpd_apc?tab=<tab id>
"!
"! ON_START binds the connection to the question channel of the user and of
"! this tab. ON_MESSAGE receives ACK, ANSWER and CANCEL from the browser and
"! replies to the same connection with RESULT.
CLASS zcl_apc_wsp_ext_pd DEFINITION
  PUBLIC
  INHERITING FROM cl_apc_wsp_ext_stateless_pcp_b
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    METHODS if_apc_wsp_ext_pcp~on_start REDEFINITION.
    METHODS if_apc_wsp_ext_pcp~on_message REDEFINITION.
ENDCLASS.



CLASS zcl_apc_wsp_ext_pd IMPLEMENTATION.

  METHOD if_apc_wsp_ext_pcp~on_start.
    TRY.
        DATA(lo_binding) = i_context->get_binding_manager( ).

        " Questions sent outside a tab's request (e.g. from a report) reach all tabs of the user
        lo_binding->bind_amc_message_consumer(
          i_application_id       = zcl_pd_push=>c_amc_application
          i_channel_id           = zcl_pd_push=>c_channel_question
          i_channel_extension_id = zcl_pd_context=>get_user_extension_id( ) ).

        " Questions of this tab's own requests
        DATA(lv_tab_extension_id) = zcl_pd_context=>get_tab_extension_id(
                                      i_context->get_initial_request( )->get_form_field( 'tab' ) ).
        IF lv_tab_extension_id IS NOT INITIAL.
          lo_binding->bind_amc_message_consumer(
            i_application_id       = zcl_pd_push=>c_amc_application
            i_channel_id           = zcl_pd_push=>c_channel_question
            i_channel_extension_id = lv_tab_extension_id ).
        ENDIF.

      CATCH cx_apc_error INTO DATA(lx_apc_error).
        MESSAGE lx_apc_error->get_text( ) TYPE 'E'.
    ENDTRY.
  ENDMETHOD.


  METHOD if_apc_wsp_ext_pcp~on_message.
    TRY.
        DATA(lv_question_id) = i_message->get_field( 'QuestionId' ).

        CASE i_message->get_text( ).
          WHEN 'ACK'.
            zcl_pd_answer=>acknowledge( lv_question_id ).

          WHEN 'ANSWER' OR 'CANCEL'.
            DATA(ls_result) = zcl_pd_answer=>submit(
              iv_question_id = lv_question_id
              iv_status      = COND string( WHEN i_message->get_text( ) = 'CANCEL'
                                            THEN zcl_pd_dialog=>c_status-cancelled
                                            ELSE i_message->get_field( 'Status' ) )
              iv_answer      = i_message->get_field( 'Answer' )
              iv_password    = i_message->get_field( 'Password' ) ).

            DATA(lo_reply) = cl_ac_message_type_pcp=>create( ).
            lo_reply->set_text( `RESULT` ).
            lo_reply->set_field( i_name = 'QuestionId' i_value = lv_question_id ).
            lo_reply->set_field( i_name = 'Type' i_value = CONV #( ls_result-type ) ).
            lo_reply->set_field( i_name = 'Code' i_value = ls_result-code ).
            lo_reply->set_field( i_name = 'Message' i_value = ls_result-message ).
            i_message_manager->send( lo_reply ).
        ENDCASE.

      CATCH cx_ac_message_type_pcp_error cx_apc_error.
        " No RESULT: the UI falls back to the OData function import
    ENDTRY.
  ENDMETHOD.

ENDCLASS.
