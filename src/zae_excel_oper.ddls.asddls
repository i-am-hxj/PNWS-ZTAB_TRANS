@EndUserText.label: 'Excel上传下载 action 参数/结果'
define abstract entity ZAE_EXCEL_OPER
{
  TabName   : abap.string;
  Filter    : abap.string;
  MaxRows   : abap.int4;
  ExcelData : abap.rawstring;
  FileName  : abap.string;
  Message   : abap.string;
  Diag      : abap.string;
  JsonData  : abap.string;
}
