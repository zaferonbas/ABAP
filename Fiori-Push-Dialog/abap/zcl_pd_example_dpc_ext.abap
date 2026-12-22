"! Example: what your own SEGW DPC_EXT class needs.
"! Only the two marked parts matter; the rest is a sample business method.
"!
"! SEGW: add a function import SubmitAnswer (HTTP method POST) with the
"! parameters QuestionId, Status, Answer, Password (all Edm.String, the last
"! two nullable) and a complex return type with Type, Code, Message.
CLASS zcl_pd_example_dpc_ext DEFINITION
  PUBLIC
  INHERITING FROM zcl_your_service_dpc
  CREATE PUBLIC.

  PUBLIC SECTION.
    METHODS constructor.
    METHODS /iwbep/if_mgw_appl_srv_runtime~execute_action REDEFINITION.

  PROTECTED SECTION.
    METHODS orderset_update_entity REDEFINITION.
ENDCLASS.



CLASS zcl_pd_example_dpc_ext IMPLEMENTATION.

  METHOD constructor.
    super->constructor( ).
    " (1) Lets zcl_pd_context read the X-Tab-Id header of the current request
    zcl_pd_context=>set_data_provider( me ).
  ENDMETHOD.


  METHOD /iwbep/if_mgw_appl_srv_runtime~execute_action.
    CASE iv_action_name.
      WHEN 'SubmitAnswer'.
        " (2) Fallback answer path, used when the WebSocket is not available
        DATA(ls_result) = zcl_pd_answer=>submit(
          iv_question_id = VALUE #( it_parameter[ name = 'QuestionId' ]-value OPTIONAL )
          iv_status      = VALUE #( it_parameter[ name = 'Status' ]-value OPTIONAL )
          iv_answer      = VALUE #( it_parameter[ name = 'Answer' ]-value OPTIONAL )
          iv_password    = VALUE #( it_parameter[ name = 'Password' ]-value OPTIONAL ) ).
        copy_data_to_ref( EXPORTING is_data = ls_result
                          CHANGING  cr_data = er_data ).

      WHEN OTHERS.
        super->/iwbep/if_mgw_appl_srv_runtime~execute_action(
          EXPORTING
            iv_action_name          = iv_action_name
            it_parameter            = it_parameter
            io_tech_request_context = io_tech_request_context
          IMPORTING
            er_data                 = er_data ).
    ENDCASE.
  ENDMETHOD.


  METHOD orderset_update_entity.
    " Sample: the business logic asks the user in the middle of the update
    io_data_provider->read_entry_data( IMPORTING es_data = er_entity ).

    TRY.
        IF er_entity-price < er_entity-cost.
          DATA(lv_option) = zcl_pd_dialog=>confirm(
            iv_title   = `Price check`
            iv_message = |Price { er_entity-price } is below cost { er_entity-cost }.|
            it_options = VALUE #( ( `Save anyway` ) ( `Cancel` ) ) ).
          IF lv_option <> 1.
            RETURN.
          ENDIF.
        ENDIF.

        zcl_pd_dialog=>ask_password(
          iv_title    = `Manager approval`
          iv_message  = `Enter the approval code sent to your manager.`
          iv_password = `4711` ). " in real life: generated and sent by mail or SMS

      CATCH zcx_pd_dialog INTO DATA(lx_dialog).
        RAISE EXCEPTION TYPE /iwbep/cx_mgw_busi_exception
          EXPORTING
            previous = lx_dialog
            message  = CONV #( lx_dialog->get_text( ) ).
    ENDTRY.

    " ... save the order
  ENDMETHOD.

ENDCLASS.
