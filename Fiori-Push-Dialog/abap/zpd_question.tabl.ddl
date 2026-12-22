@EndUserText.label : 'Push dialog: questions waiting for an answer'
@AbapCatalog.enhancement.category : #NOT_EXTENSIBLE
@AbapCatalog.tableCategory : #TRANSPARENT
@AbapCatalog.deliveryClass : #L
@AbapCatalog.dataMaintenance : #RESTRICTED
define table zpd_question {
  key client      : mandt not null;
  key question_id : sysuuid_x16 not null;
  // CONFIRM, VALUES, SELECT, PASSWORD (zcl_pd_dialog=>c_type)
  question_type   : char10;
  // ' ' waiting, A answered, C cancelled, 1-3 option, T timed out, N no receiver
  status          : char1;
  // Answer of the user (JSON for VALUES and SELECT); never the password
  answer          : abap.string(0);
  // SHA-256 of the expected password (PASSWORD only)
  password_hash   : char64;
  created_by      : syuname;
  created_at      : timestampl;
  answered_at     : timestampl;
}
