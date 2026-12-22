*&---------------------------------------------------------------------*
*& Report ZPD_CLEANUP
*& Deletes answered and expired questions older than the retention days.
*& Schedule it as a daily job.
*&---------------------------------------------------------------------*
REPORT zpd_cleanup.

PARAMETERS: p_days TYPE i DEFAULT 30 OBLIGATORY,
            p_pack TYPE i DEFAULT 10000 OBLIGATORY,
            p_test AS CHECKBOX DEFAULT abap_true.

START-OF-SELECTION.
  AUTHORITY-CHECK OBJECT 'S_TABU_NAM'
    ID 'ACTVT' FIELD '02'
    ID 'TABLE' FIELD 'ZPD_QUESTION'.
  IF sy-subrc <> 0.
    MESSAGE 'No authorization to change ZPD_QUESTION' TYPE 'S' DISPLAY LIKE 'E' ##NO_TEXT.
    RETURN.
  ENDIF.

  DATA lv_limit TYPE timestampl.
  GET TIME STAMP FIELD lv_limit.
  lv_limit = cl_abap_tstmp=>subtractsecs( tstmp = lv_limit
                                          secs  = p_days * 86400 ).

  SELECT COUNT(*)
    FROM zpd_question
    WHERE created_at < @lv_limit
    INTO @DATA(lv_count).
  WRITE / |Questions older than { p_days } days: { lv_count }| ##NO_TEXT.

  IF p_test = abap_true.
    WRITE / 'Test mode: nothing deleted.' ##NO_TEXT.
    RETURN.
  ENDIF.

  DATA lt_keys TYPE STANDARD TABLE OF zpd_question WITH EMPTY KEY.
  DATA lv_deleted TYPE i.
  DO.
    SELECT question_id
      FROM zpd_question
      WHERE created_at < @lv_limit
      INTO CORRESPONDING FIELDS OF TABLE @lt_keys
      UP TO @p_pack ROWS.
    IF lt_keys IS INITIAL.
      EXIT.
    ENDIF.
    DELETE zpd_question FROM TABLE @lt_keys.
    lv_deleted = lv_deleted + sy-dbcnt.
    COMMIT WORK.
    CLEAR lt_keys.
  ENDDO.
  WRITE / |Deleted: { lv_deleted }| ##NO_TEXT.
