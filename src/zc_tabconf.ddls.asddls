@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: '自建表上传下载配置-消费'
@Metadata.ignorePropagatedAnnotations: true
@Metadata.allowExtensions: true
define root view entity ZC_TABCONF
  as projection on ZI_TABCONF
{
  key TabName,
      AllowUp,
      AllowDl,
      AllowMod,
      Descr
}
