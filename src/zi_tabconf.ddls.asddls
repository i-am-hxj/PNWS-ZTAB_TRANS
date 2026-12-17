@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: '自建表上传下载配置'
define root view entity ZI_TABCONF
  as select from ztab_trans_conf
{

  key tabname  as TabName,
      allow_up as AllowUp,
      allow_dl as AllowDl,
      allow_mod as AllowMod,
      descr    as Descr
}
