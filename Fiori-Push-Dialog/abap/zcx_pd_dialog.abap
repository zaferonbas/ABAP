"! Raised by zcl_pd_dialog when a question gets no usable answer.
"! Texts live in message class ZPD (see README).
CLASS zcx_pd_dialog DEFINITION
  PUBLIC
  INHERITING FROM cx_static_check
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    INTERFACES if_t100_message.
    INTERFACES if_t100_dyn_msg.

    CONSTANTS:
      BEGIN OF cancelled,
        msgid TYPE symsgid VALUE 'ZPD',
        msgno TYPE symsgno VALUE '005',
        attr1 TYPE scx_attrname VALUE '',
        attr2 TYPE scx_attrname VALUE '',
        attr3 TYPE scx_attrname VALUE '',
        attr4 TYPE scx_attrname VALUE '',
      END OF cancelled,
      BEGIN OF timed_out,
        msgid TYPE symsgid VALUE 'ZPD',
        msgno TYPE symsgno VALUE '006',
        attr1 TYPE scx_attrname VALUE 'TIMEOUT',
        attr2 TYPE scx_attrname VALUE '',
        attr3 TYPE scx_attrname VALUE '',
        attr4 TYPE scx_attrname VALUE '',
      END OF timed_out,
      BEGIN OF no_receiver,
        msgid TYPE symsgid VALUE 'ZPD',
        msgno TYPE symsgno VALUE '004',
        attr1 TYPE scx_attrname VALUE '',
        attr2 TYPE scx_attrname VALUE '',
        attr3 TYPE scx_attrname VALUE '',
        attr4 TYPE scx_attrname VALUE '',
      END OF no_receiver,
      BEGIN OF send_failed,
        msgid TYPE symsgid VALUE 'ZPD',
        msgno TYPE symsgno VALUE '007',
        attr1 TYPE scx_attrname VALUE 'DETAIL',
        attr2 TYPE scx_attrname VALUE '',
        attr3 TYPE scx_attrname VALUE '',
        attr4 TYPE scx_attrname VALUE '',
      END OF send_failed.

    DATA timeout TYPE i READ-ONLY.
    DATA detail TYPE string READ-ONLY.

    METHODS constructor
      IMPORTING
        textid   LIKE if_t100_message=>t100key OPTIONAL
        previous LIKE previous OPTIONAL
        timeout  TYPE i OPTIONAL
        detail   TYPE string OPTIONAL.
ENDCLASS.



CLASS zcx_pd_dialog IMPLEMENTATION.

  METHOD constructor ##ADT_SUPPRESS_GENERATION.
    super->constructor( previous = previous ).
    me->timeout = timeout.
    me->detail = detail.
    CLEAR me->textid.
    IF textid IS INITIAL.
      if_t100_message~t100key = if_t100_message=>default_textid.
    ELSE.
      if_t100_message~t100key = textid.
    ENDIF.
  ENDMETHOD.

ENDCLASS.
