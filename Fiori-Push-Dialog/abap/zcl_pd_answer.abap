"! Stores the user's answer to a question and wakes up the waiting request.
"! Called by the APC handler (answer over the WebSocket) and by the OData
"! fallback (function import SubmitAnswer). Runs in the user's own session.
CLASS zcl_pd_answer DEFINITION
  PUBLIC
  FINAL
  CREATE PRIVATE.

  PUBLIC SECTION.
    TYPES:
      BEGIN OF ty_result,
        "! S or E
        type    TYPE symsgty,
        "! e.g. ZPD/003, for the UI to decide what to do
        code    TYPE string,
        message TYPE string,
      END OF ty_result.

    "! @parameter iv_question_id | 32 hex characters
    "! @parameter iv_status | A, C, or 1-3 for CONFIRM
    "! @parameter iv_answer | JSON for VALUES and SELECT
    "! @parameter iv_password | Only for PASSWORD; never stored
    CLASS-METHODS submit
      IMPORTING
        iv_question_id   TYPE csequence
        iv_status        TYPE csequence
        iv_answer        TYPE string OPTIONAL
        iv_password      TYPE csequence OPTIONAL
      RETURNING
        VALUE(rs_result) TYPE ty_result.

    "! Called when a tab shows the question
    CLASS-METHODS acknowledge
      IMPORTING
        iv_question_id TYPE csequence.

    "! Converts the id sent by the UI; initial if it is not 32 hex characters
    CLASS-METHODS to_question_id
      IMPORTING
        iv_question_id        TYPE csequence
      RETURNING
        VALUE(rv_question_id) TYPE sysuuid_x16.

  PRIVATE SECTION.
    CLASS-METHODS error
      IMPORTING
        iv_number        TYPE symsgno
      RETURNING
        VALUE(rs_result) TYPE ty_result.
ENDCLASS.



CLASS zcl_pd_answer IMPLEMENTATION.

  METHOD submit.
    DATA lv_now TYPE timestampl.

    DATA(lv_question_id) = to_question_id( iv_question_id ).
    IF lv_question_id IS INITIAL.
      rs_result = error( '001' ).
      RETURN.
    ENDIF.

    " Only the user who was asked can answer
    SELECT SINGLE question_type, status, password_hash
      FROM zpd_question
      WHERE question_id = @lv_question_id
        AND created_by  = @sy-uname
      INTO @DATA(ls_question).
    IF sy-subrc <> 0.
      rs_result = error( '001' ).
      RETURN.
    ENDIF.
    IF ls_question-status <> zcl_pd_dialog=>c_status-waiting.
      rs_result = error( '002' ).
      RETURN.
    ENDIF.

    DATA(lv_status) = CONV char1( iv_status ).
    IF strlen( iv_status ) <> 1
       OR NOT ( lv_status = zcl_pd_dialog=>c_status-cancelled
             OR ( ls_question-question_type = zcl_pd_dialog=>c_type-confirm AND lv_status CA '123' )
             OR ( ls_question-question_type <> zcl_pd_dialog=>c_type-confirm
                  AND lv_status = zcl_pd_dialog=>c_status-answered ) ).
      rs_result = error( '008' ).
      RETURN.
    ENDIF.

    IF ls_question-question_type = zcl_pd_dialog=>c_type-password
       AND lv_status = zcl_pd_dialog=>c_status-answered
       AND zcl_pd_dialog=>hash_password( iv_password ) <> ls_question-password_hash.
      " The dialog stays open, the user can try again
      rs_result = error( '003' ).
      RETURN.
    ENDIF.

    GET TIME STAMP FIELD lv_now.
    " Only while still waiting: a second or late answer is rejected
    UPDATE zpd_question
      SET status      = @lv_status,
          answer      = @iv_answer,
          answered_at = @lv_now
      WHERE question_id = @lv_question_id
        AND status      = @zcl_pd_dialog=>c_status-waiting.
    IF sy-dbcnt = 0.
      rs_result = error( '002' ).
      RETURN.
    ENDIF.
    COMMIT WORK.

    zcl_pd_answer_waiter=>signal( iv_question_id = lv_question_id
                                  iv_signal      = zcl_pd_answer_waiter=>c_signal-answer ).
    rs_result-type = 'S'.
  ENDMETHOD.


  METHOD acknowledge.
    DATA(lv_question_id) = to_question_id( iv_question_id ).
    IF lv_question_id IS NOT INITIAL.
      zcl_pd_answer_waiter=>signal( iv_question_id = lv_question_id
                                    iv_signal      = zcl_pd_answer_waiter=>c_signal-ack ).
    ENDIF.
  ENDMETHOD.


  METHOD to_question_id.
    DATA(lv_hex) = to_upper( condense( CONV string( iv_question_id ) ) ).
    IF matches( val = lv_hex regex = `[0-9A-F]{32}` ).
      rv_question_id = lv_hex.
    ENDIF.
  ENDMETHOD.


  METHOD error.
    rs_result-type = 'E'.
    rs_result-code = |ZPD/{ iv_number }|.
    MESSAGE ID 'ZPD' TYPE 'E' NUMBER iv_number INTO rs_result-message.
  ENDMETHOD.

ENDCLASS.
