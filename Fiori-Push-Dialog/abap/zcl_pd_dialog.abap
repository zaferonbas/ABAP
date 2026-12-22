"! Ask the Fiori user a question from inside ABAP, like a SAP GUI popup.
"!
"! The calling OData request stays open: the question is pushed to the browser
"! tab over APC, the request waits on an AMC channel, and the method returns
"! the answer as soon as the user has given it.
"!
"! Example (in any code that runs inside an OData request):
"!   IF zcl_pd_dialog=>confirm( iv_message = `Price is below cost. Continue?` ) <> 1.
"!     RETURN.
"!   ENDIF.
"!
"! Note: waiting makes an implicit database commit (like WAIT UP TO) and keeps
"! the work process and any locks until the user answers. Keep timeouts short.
CLASS zcl_pd_dialog DEFINITION
  PUBLIC
  FINAL
  CREATE PRIVATE.

  PUBLIC SECTION.
    TYPES:
      BEGIN OF ty_key_value,
        key   TYPE string,
        value TYPE string,
      END OF ty_key_value,
      ty_key_values TYPE STANDARD TABLE OF ty_key_value WITH EMPTY KEY.

    TYPES:
      BEGIN OF ty_field,
        key           TYPE string,
        label         TYPE string,
        "! One of c_field_type
        type          TYPE string,
        required      TYPE abap_bool,
        default_value TYPE string,
        max_length    TYPE i,
        "! Shown as a dropdown when filled
        values        TYPE ty_key_values,
      END OF ty_field,
      ty_fields TYPE STANDARD TABLE OF ty_field WITH EMPTY KEY.

    CONSTANTS:
      BEGIN OF c_type,
        confirm  TYPE char10 VALUE 'CONFIRM',
        values   TYPE char10 VALUE 'VALUES',
        select   TYPE char10 VALUE 'SELECT',
        password TYPE char10 VALUE 'PASSWORD',
      END OF c_type.

    CONSTANTS:
      BEGIN OF c_status,
        waiting     TYPE char1 VALUE ' ',
        answered    TYPE char1 VALUE 'A',
        cancelled   TYPE char1 VALUE 'C',
        timed_out   TYPE char1 VALUE 'T',
        no_receiver TYPE char1 VALUE 'N',
      END OF c_status.

    "! Values are returned in ABAP format: date YYYYMMDD, time HHMMSS, boolean X or space
    CONSTANTS:
      BEGIN OF c_field_type,
        text    TYPE string VALUE `Text`,
        number  TYPE string VALUE `Number`,
        boolean TYPE string VALUE `Boolean`,
        date    TYPE string VALUE `Date`,
        time    TYPE string VALUE `Time`,
      END OF c_field_type.

    "! Default timeout in seconds
    CONSTANTS c_timeout TYPE i VALUE 300.
    "! A tab must confirm the question within this time, otherwise nobody sees it
    CONSTANTS c_ack_seconds TYPE i VALUE 15.

    "! Asks a question with up to three options.
    "! @parameter it_options | Button texts; default Yes / No
    "! @parameter iv_message_type | I, W, E or S (dialog state)
    "! @parameter rv_option | 1, 2 or 3: the button pressed
    CLASS-METHODS confirm
      IMPORTING
        iv_title         TYPE csequence OPTIONAL
        iv_message       TYPE csequence
        iv_message_type  TYPE symsgty DEFAULT 'W'
        it_options       TYPE string_table OPTIONAL
        iv_emphasized    TYPE i DEFAULT 1
        iv_timeout       TYPE i DEFAULT c_timeout
      RETURNING
        VALUE(rv_option) TYPE i
      RAISING
        zcx_pd_dialog.

    "! Shows a small form and returns the entered values by field key
    CLASS-METHODS ask_values
      IMPORTING
        iv_title         TYPE csequence OPTIONAL
        iv_message       TYPE csequence OPTIONAL
        it_fields        TYPE ty_fields
        iv_timeout       TYPE i DEFAULT c_timeout
      RETURNING
        VALUE(rt_values) TYPE ty_key_values
      RAISING
        zcx_pd_dialog.

    "! Lets the user pick one (or several) of the given items; returns the keys
    CLASS-METHODS select
      IMPORTING
        iv_title       TYPE csequence OPTIONAL
        iv_message     TYPE csequence OPTIONAL
        it_items       TYPE ty_key_values
        iv_multiple    TYPE abap_bool DEFAULT abap_false
        iv_default_key TYPE string OPTIONAL
        iv_timeout     TYPE i DEFAULT c_timeout
      RETURNING
        VALUE(rt_keys) TYPE string_table
      RAISING
        zcx_pd_dialog.

    "! Asks for a password (e.g. a manager approval) and returns only when it
    "! matches. A wrong entry keeps the dialog open. Only a hash is stored.
    CLASS-METHODS ask_password
      IMPORTING
        iv_title    TYPE csequence OPTIONAL
        iv_message  TYPE csequence OPTIONAL
        iv_password TYPE csequence
        iv_timeout  TYPE i DEFAULT c_timeout
      RAISING
        zcx_pd_dialog.

    "! SHA-256 as stored in ZPD_QUESTION-PASSWORD_HASH
    CLASS-METHODS hash_password
      IMPORTING
        iv_password    TYPE csequence
      RETURNING
        VALUE(rv_hash) TYPE char64.

  PRIVATE SECTION.
    TYPES:
      BEGIN OF ty_answer,
        status TYPE char1,
        answer TYPE string,
      END OF ty_answer.

    CONSTANTS c_poll_seconds TYPE i VALUE 5.

    CLASS-METHODS ask
      IMPORTING
        iv_type          TYPE char10
        iv_title         TYPE csequence
        iv_message       TYPE csequence
        iv_payload       TYPE string OPTIONAL
        iv_password_hash TYPE char64 OPTIONAL
        iv_timeout       TYPE i
      RETURNING
        VALUE(rs_answer) TYPE ty_answer
      RAISING
        zcx_pd_dialog.

    CLASS-METHODS read
      IMPORTING
        iv_question_id   TYPE sysuuid_x16
      RETURNING
        VALUE(rs_answer) TYPE ty_answer.

    "! Ends a question that is still waiting
    CLASS-METHODS close
      IMPORTING
        iv_question_id TYPE sysuuid_x16
        iv_status      TYPE char1.

    CLASS-METHODS to_json
      IMPORTING
        ig_data        TYPE any
      RETURNING
        VALUE(rv_json) TYPE string.
ENDCLASS.



CLASS zcl_pd_dialog IMPLEMENTATION.

  METHOD confirm.
    TYPES:
      BEGIN OF ty_payload,
        message_type TYPE symsgty,
        options      TYPE string_table,
        emphasized   TYPE i,
      END OF ty_payload.

    DATA(lt_options) = it_options.
    IF lt_options IS INITIAL.
      lt_options = VALUE #( ( `Yes` ) ( `No` ) ).
    ENDIF.
    DELETE lt_options FROM 4.

    DATA(ls_answer) = ask( iv_type    = c_type-confirm
                           iv_title   = iv_title
                           iv_message = iv_message
                           iv_payload = to_json( VALUE ty_payload( message_type = iv_message_type
                                                                   options      = lt_options
                                                                   emphasized   = iv_emphasized ) )
                           iv_timeout = iv_timeout ).
    rv_option = ls_answer-status.
  ENDMETHOD.


  METHOD ask_values.
    DATA(ls_answer) = ask( iv_type    = c_type-values
                           iv_title   = iv_title
                           iv_message = iv_message
                           iv_payload = to_json( it_fields )
                           iv_timeout = iv_timeout ).
    /ui2/cl_json=>deserialize( EXPORTING json = ls_answer-answer
                               CHANGING  data = rt_values ).
  ENDMETHOD.


  METHOD select.
    TYPES:
      BEGIN OF ty_payload,
        multiple    TYPE abap_bool,
        default_key TYPE string,
        items       TYPE ty_key_values,
      END OF ty_payload.

    DATA(ls_answer) = ask( iv_type    = c_type-select
                           iv_title   = iv_title
                           iv_message = iv_message
                           iv_payload = to_json( VALUE ty_payload( multiple    = iv_multiple
                                                                   default_key = iv_default_key
                                                                   items       = it_items ) )
                           iv_timeout = iv_timeout ).
    /ui2/cl_json=>deserialize( EXPORTING json = ls_answer-answer
                               CHANGING  data = rt_keys ).
  ENDMETHOD.


  METHOD ask_password.
    ask( iv_type          = c_type-password
         iv_title         = iv_title
         iv_message       = iv_message
         iv_password_hash = hash_password( iv_password )
         iv_timeout       = iv_timeout ).
  ENDMETHOD.


  METHOD hash_password.
    TRY.
        cl_abap_message_digest=>calculate_hash_for_char(
          EXPORTING
            if_algorithm  = 'SHA256'
            if_data       = CONV string( iv_password )
          IMPORTING
            ef_hashstring = DATA(lv_hash) ).
        rv_hash = lv_hash.
      CATCH cx_abap_message_digest.
        CLEAR rv_hash.
    ENDTRY.
  ENDMETHOD.


  METHOD ask.
    DATA ls_question TYPE zpd_question.
    DATA lv_start TYPE timestampl.
    DATA lv_now TYPE timestampl.

    ls_question-question_id   = cl_system_uuid=>create_uuid_x16_static( ).
    ls_question-question_type = iv_type.
    ls_question-status        = c_status-waiting.
    ls_question-password_hash = iv_password_hash.
    ls_question-created_by    = sy-uname.
    GET TIME STAMP FIELD ls_question-created_at.
    INSERT zpd_question FROM @ls_question.
    " The answer is stored by another session (APC or OData), so the row has to be
    " visible now. DB_COMMIT does not start the update tasks of the caller's LUW.
    CALL FUNCTION 'DB_COMMIT'.

    " Subscribe before pushing, so an early ACK or answer cannot be missed
    DATA(lo_waiter) = zcl_pd_answer_waiter=>subscribe( ls_question-question_id ).
    TRY.
        DATA(lv_tab_routed) = zcl_pd_push=>send_question( iv_question_id = ls_question-question_id
                                                          iv_type        = iv_type
                                                          iv_title       = iv_title
                                                          iv_message     = iv_message
                                                          iv_payload     = iv_payload ).
        GET TIME STAMP FIELD lv_start.

        " The question went to one tab: if it does not confirm it, nobody can answer
        IF lv_tab_routed = abap_true AND lo_waiter->wait_for_ack( c_ack_seconds ) = abap_false.
          close( iv_question_id = ls_question-question_id
                 iv_status      = c_status-no_receiver ).
        ENDIF.

        rs_answer = read( ls_question-question_id ).
        WHILE rs_answer-status = c_status-waiting.
          GET TIME STAMP FIELD lv_now.
          DATA(lv_left) = iv_timeout - CONV i( cl_abap_tstmp=>subtract( tstmp1 = lv_now
                                                                        tstmp2 = lv_start ) ).
          IF lv_left > 0.
            " Wakes up on the answer signal; the table is re-read every few seconds anyway
            lo_waiter->wait_for_answer( nmin( val1 = c_poll_seconds val2 = lv_left ) ).
          ELSE.
            close( iv_question_id = ls_question-question_id
                   iv_status      = c_status-timed_out ).
          ENDIF.
          rs_answer = read( ls_question-question_id ).
        ENDWHILE.
      CLEANUP.
        " Sending failed: nobody will answer this question
        lo_waiter->stop( ).
        close( iv_question_id = ls_question-question_id
               iv_status      = c_status-no_receiver ).
    ENDTRY.
    lo_waiter->stop( ).

    " Close the dialog wherever it may still be open (other tabs, a late screen)
    zcl_pd_push=>send_close( ls_question-question_id ).

    CASE rs_answer-status.
      WHEN c_status-cancelled.
        RAISE EXCEPTION TYPE zcx_pd_dialog EXPORTING textid = zcx_pd_dialog=>cancelled.
      WHEN c_status-timed_out.
        RAISE EXCEPTION TYPE zcx_pd_dialog EXPORTING textid  = zcx_pd_dialog=>timed_out
                                                     timeout = iv_timeout.
      WHEN c_status-no_receiver.
        RAISE EXCEPTION TYPE zcx_pd_dialog EXPORTING textid = zcx_pd_dialog=>no_receiver.
    ENDCASE.
  ENDMETHOD.


  METHOD read.
    SELECT SINGLE status, answer
      FROM zpd_question
      WHERE question_id = @iv_question_id
      INTO @rs_answer.
  ENDMETHOD.


  METHOD close.
    DATA lv_now TYPE timestampl.
    GET TIME STAMP FIELD lv_now.
    " Only if still waiting: an answer that arrived in the last moment wins
    UPDATE zpd_question
      SET status      = @iv_status,
          answered_at = @lv_now
      WHERE question_id = @iv_question_id
        AND status      = @c_status-waiting.
    IF sy-dbcnt > 0.
      CALL FUNCTION 'DB_COMMIT'.
    ENDIF.
  ENDMETHOD.


  METHOD to_json.
    rv_json = /ui2/cl_json=>serialize( data        = ig_data
                                       pretty_name = /ui2/cl_json=>pretty_mode-camel_case ).
  ENDMETHOD.

ENDCLASS.
