"! Lets the waiting request sleep until the browser reacts.
"! AMC channel /answer (TEXT), extension = question id. The APC handler (or the
"! OData fallback) sends ACK when a tab shows the question and ANSWER when the
"! answer is stored. WAIT FOR MESSAGING CHANNELS wakes the request immediately.
"! If subscribing fails, the waiter falls back to plain WAIT UP TO.
CLASS zcl_pd_answer_waiter DEFINITION
  PUBLIC
  FINAL
  CREATE PRIVATE.

  PUBLIC SECTION.
    INTERFACES if_amc_message_receiver_text.

    CONSTANTS:
      BEGIN OF c_signal,
        ack    TYPE string VALUE `ACK`,
        answer TYPE string VALUE `ANSWER`,
      END OF c_signal.

    "! Subscribe BEFORE the question is pushed, so an early ACK is not lost
    CLASS-METHODS subscribe
      IMPORTING
        iv_question_id   TYPE sysuuid_x16
      RETURNING
        VALUE(ro_waiter) TYPE REF TO zcl_pd_answer_waiter.

    "! Wakes up the request that waits for this question
    CLASS-METHODS signal
      IMPORTING
        iv_question_id TYPE sysuuid_x16
        iv_signal      TYPE string.

    "! True once a tab confirmed the question (or if this cannot be known)
    METHODS wait_for_ack
      IMPORTING
        iv_seconds    TYPE i
      RETURNING
        VALUE(rv_ack) TYPE abap_bool.

    "! Returns when an answer signal arrives or the seconds are over
    METHODS wait_for_answer
      IMPORTING
        iv_seconds TYPE i.

    METHODS stop.

  PRIVATE SECTION.
    DATA mo_consumer TYPE REF TO if_amc_message_consumer.
    DATA mv_ack TYPE abap_bool.
    DATA mv_answer TYPE abap_bool.
ENDCLASS.



CLASS zcl_pd_answer_waiter IMPLEMENTATION.

  METHOD subscribe.
    ro_waiter = NEW #( ).
    TRY.
        ro_waiter->mo_consumer = cl_amc_channel_manager=>create_message_consumer(
                                   i_application_id       = zcl_pd_push=>c_amc_application
                                   i_channel_id           = zcl_pd_push=>c_channel_answer
                                   i_channel_extension_id = CONV #( iv_question_id ) ).
        ro_waiter->mo_consumer->start_message_delivery( i_receiver = ro_waiter ).
      CATCH cx_amc_error.
        CLEAR ro_waiter->mo_consumer.
    ENDTRY.
  ENDMETHOD.


  METHOD signal.
    TRY.
        CAST if_amc_message_producer_text(
          cl_amc_channel_manager=>create_message_producer(
            i_application_id       = zcl_pd_push=>c_amc_application
            i_channel_id           = zcl_pd_push=>c_channel_answer
            i_channel_extension_id = CONV #( iv_question_id ) ) )->send( i_message = iv_signal ).
      CATCH cx_amc_error.
        " The waiting request also re-reads the table every few seconds
    ENDTRY.
  ENDMETHOD.


  METHOD if_amc_message_receiver_text~receive.
    CASE i_message.
      WHEN c_signal-ack.
        mv_ack = abap_true.
      WHEN c_signal-answer.
        mv_ack = abap_true.
        mv_answer = abap_true.
    ENDCASE.
  ENDMETHOD.


  METHOD wait_for_ack.
    IF mo_consumer IS NOT BOUND.
      rv_ack = abap_true.
      RETURN.
    ENDIF.
    IF mv_ack = abap_false.
      WAIT FOR MESSAGING CHANNELS UNTIL mv_ack = abap_true UP TO iv_seconds SECONDS.
    ENDIF.
    rv_ack = mv_ack.
  ENDMETHOD.


  METHOD wait_for_answer.
    IF mo_consumer IS NOT BOUND.
      WAIT UP TO iv_seconds SECONDS.
      RETURN.
    ENDIF.
    mv_answer = abap_false.
    WAIT FOR MESSAGING CHANNELS UNTIL mv_answer = abap_true UP TO iv_seconds SECONDS.
  ENDMETHOD.


  METHOD stop.
    IF mo_consumer IS BOUND.
      TRY.
          mo_consumer->stop_message_delivery( i_receiver = me ).
        CATCH cx_amc_error.
      ENDTRY.
      CLEAR mo_consumer.
    ENDIF.
  ENDMETHOD.

ENDCLASS.
