CLASS zcl_tab_trans_srv DEFINITION
  PUBLIC
  CREATE PUBLIC .

  PUBLIC SECTION.
    INTERFACES if_http_service_extension .

    " 白名单登记校验（唯一口径）：upload 与 ZBP_I_TABCONF 的 val_tabname 共用，
    " 避免两处各写一份导致"改一处漏一处"。返回空串=通过，非空=错误原因（不含行号）。
    " 入参 iv_allowup / iv_allowmod：该行是否勾选了允许上传 / 允许修改。
    " CDS 只读对象两个都不允许勾；允许修改依赖允许上传（不许上传就谈不上覆盖）。
    CLASS-METHODS check_reg_tabname
      IMPORTING iv_tabname        TYPE string
                iv_allowup        TYPE abap_bool DEFAULT abap_false
                iv_allowmod       TYPE abap_bool DEFAULT abap_false
      RETURNING VALUE(rv_message) TYPE string.

    " RAP action 入口（方案 C）：ZBP_I_TABCONF 的 UPLOAD_EXCEL/DOWNLOAD_EXCEL 调用。
    " iv_rap_mode = X：upload 内不执行 COMMIT/ROLLBACK，事务交框架 save sequence。
    " allow_mod 等开关仍由方法内部查白名单表，调用方不传。
    METHODS upload
      IMPORTING iv_tabname        TYPE string
                iv_binary         TYPE xstring
                iv_rap_mode       TYPE abap_bool DEFAULT abap_false
      EXPORTING ev_diag           TYPE string
      RETURNING VALUE(rv_message) TYPE string.

    METHODS download
      IMPORTING iv_tabname TYPE string
                iv_filter  TYPE string OPTIONAL
                iv_maxrows TYPE i OPTIONAL
      EXPORTING ev_binary  TYPE xstring
                ev_message TYPE string.

    " Excel→JSON 解析（RAP PARSE_EXCEL action 入口，CBO 上传用）：纯解析无写库。
    " 输出 {"heads":[表头...],"rows":[{"COL0001":值,...},...]}，键用列序号防同名丢列
    METHODS parse_excel
      IMPORTING iv_binary         TYPE xstring
      EXPORTING ev_json           TYPE string
                ev_message        TYPE string.

  PROTECTED SECTION.
  PRIVATE SECTION.
    TYPES:
      BEGIN OF ts_field_meta,
        name    TYPE string,
        tkind   TYPE c LENGTH 1,
        len     TYPE i,
        is_bool TYPE abap_bool,
      END OF ts_field_meta,
      tt_field_meta TYPE STANDARD TABLE OF ts_field_meta WITH DEFAULT KEY,
      BEGIN OF ts_rowkey,
        rowno TYPE i,
        key   TYPE string,
      END OF ts_rowkey,
      tt_rowkey TYPE STANDARD TABLE OF ts_rowkey WITH DEFAULT KEY.

    " 单字段类型文本（Excel 第 2 行）：优先 XCO built-in type（DDIC 口径，
    " 精确出 QUAN(13,3)/CURR(13,2)），链路拿不到退 RTTS 映射
    METHODS get_field_type_text
      IMPORTING io_ftype       TYPE REF TO if_xco_dbt_field_type
                iv_tkind       TYPE c
                iv_length      TYPE i
                iv_decimals    TYPE i
      RETURNING VALUE(rv_text) TYPE string.

    " CDS 字段版：if_xco_cds_field_type 与 dbt 版接口同构，逻辑相同
    METHODS get_cds_field_type_text
      IMPORTING io_ftype       TYPE REF TO if_xco_cds_field_type
                iv_tkind       TYPE c
                iv_length      TYPE i
                iv_decimals    TYPE i
      RETURNING VALUE(rv_text) TYPE string.
ENDCLASS.



CLASS zcl_tab_trans_srv IMPLEMENTATION.


  METHOD if_http_service_extension~handle_request.

    DATA(lv_tabname) = to_upper( request->get_form_field( i_name = 'tabname' ) ).
    DATA(lv_method) = request->get_method( ).


    IF lv_method = 'POST' AND request->get_form_field( i_name = 'mode' ) = 'parse'.

      " ===== 通用解析：Excel 二进制 → JSON（CBO 上传专用，不写库） =====
      DATA(lv_json) = VALUE string( ).
      DATA(lv_parse_msg) = VALUE string( ).

      me->parse_excel( EXPORTING iv_binary  = request->get_binary( )
                       IMPORTING ev_json    = lv_json
                                 ev_message = lv_parse_msg ).

      IF lv_parse_msg IS INITIAL.
        response->set_text( lv_json ).
        response->set_header_field( i_name = 'Content-Type'
                                    i_value = 'application/json' ).
        response->set_header_field( i_name = 'Cache-Control'
                                    i_value = 'no-cache, no-store' ).
        response->set_status( i_code = 200 i_reason = 'OK' ).
      ELSE.
        response->set_text( |ERROR: { lv_parse_msg }| ).
        response->set_status( i_code = 400 i_reason = 'Bad Request' ).
      ENDIF.

    ELSEIF lv_method = 'GET'.

      " ===== 下载：白名单校验 → 动态 SELECT → XCO 写 xlsx → 二进制响应 =====
      DATA(lv_binary) = VALUE xstring( ).
      DATA(lv_msg) = VALUE string( ).

      me->download( EXPORTING iv_tabname = lv_tabname
                              iv_filter  = request->get_form_field( i_name = 'filter' )
                              iv_maxrows = CONV i( request->get_form_field( i_name = 'maxrows' ) )
                    IMPORTING ev_binary  = lv_binary
                              ev_message = lv_msg ).

      IF lv_msg IS INITIAL.

        " 防浏览器缓存：同 URL 下载内容变了可能拿到旧副本
        response->set_header_field( i_name  = 'Cache-Control'
                                    i_value = 'no-cache, no-store' ).

        response->set_binary( i_data = lv_binary ).
        response->set_header_field( i_name  = 'Content-Type'
                                    i_value = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ).
        response->set_header_field( i_name  = 'Content-Disposition'
                                    i_value = |attachment; filename="{ lv_tabname }.xlsx"| ).
        response->set_status( i_code = 200 i_reason = 'OK' ).

      ELSE.

        response->set_text( |ERROR: { lv_msg }| ).
        response->set_status( i_code = 400 i_reason = 'Bad Request' ).
      ENDIF.

    ELSEIF lv_method = 'POST'.

      " ===== 上传：body 二进制直接给 XCO（无 base64） =====
      DATA lv_up_diag TYPE string.
      DATA(lv_upload_binary) = request->get_binary( ).
      DATA(lv_result) = me->upload( EXPORTING iv_tabname = lv_tabname
                                              iv_binary  = lv_upload_binary
                                    IMPORTING ev_diag    = lv_up_diag ).

      " 诊断响应头：成功失败都带，F12 Network 里看（响应体协议不变）
      response->set_header_field( i_name = 'X-Upload-Diag' i_value = lv_up_diag ).

      IF lv_result = 'OK'.

        response->set_text( 'OK' ).
        response->set_status( i_code = 200 i_reason = 'OK' ).

      ELSE.

        response->set_text( lv_result ).
        response->set_status( i_code = 400 i_reason = 'Validation Failed' ).
      ENDIF.

    ELSE.

      response->set_text( 'ERROR: Method not supported' ).
      response->set_status( i_code = 405 i_reason = 'Method Not Allowed' ).
    ENDIF.

  ENDMETHOD.


  METHOD check_reg_tabname.
    " 登记范围唯一口径：CBO（YY1_）放行 / Z/Y 透明表 / 任意 CDS view entity（禁勾允许上传）。
    " 调用方：本类 upload（Excel 上传配置表）、ZBP_I_TABCONF val_tabname（配置 App 保存）。
    " 口径变更只改这里，两处自动一致。
    DATA(lv_tabname) = to_upper( condense( iv_tabname ) ).

    IF lv_tabname IS INITIAL.
      RETURN.
    ENDIF.

    " 开关依赖：允许修改是"上传时放开只能新增的限制"，前提是允许上传。
    " 上传=否而修改=是 走不到覆盖那一步，是无意义组合，直接拦下。
    " 放在对象类型判断之前：对 CBO / 自建表 / CDS 一律适用。
    IF iv_allowmod = abap_true AND iv_allowup <> abap_true.
      rv_message = |勾选允许修改必须同时勾选允许上传（未开启上传时覆盖不会生效）|.
      RETURN.
    ENDIF.

    " CBO（YY1_ 前缀）：框架管理的只读持久化对象，非透明表非 CDS。
    " 允许登记且允许上传（走前端 OData 分支，不经过本服务的 ICF 写库链路）
    IF lv_tabname CP 'YY1_*'.
      RETURN.
    ENDIF.

    DATA(lo_dbtab) = xco_cp_abap_dictionary=>database_table( CONV #( lv_tabname ) ).

    IF lo_dbtab->exists( ) = abap_true.
      " 透明表：只允许客户自建表（Z/Y），SAP 标准表不允许登记
      IF lv_tabname NP 'Z*' AND lv_tabname NP 'Y*'.
        rv_message = '标准表不允许登记，只允许自建表（Z/Y）和 CDS'.
      ENDIF.
      RETURN.
    ENDIF.

    " 不是透明表：必须是 CDS view entity（不限命名空间）
    IF xco_cp_cds=>view_entity( CONV #( lv_tabname ) )->exists( ) <> abap_true.
      rv_message = |对象 { lv_tabname } 不是自建表（Z/Y）也不是 CDS view entity|.
      RETURN.
    ENDIF.

    " CDS 是只读对象：允许上传 / 允许修改都不允许勾（分开报，指明是哪个开关）
    IF iv_allowup = abap_true.
      rv_message = |CDS { lv_tabname } 是只读对象，不允许勾选允许上传|.
    ELSEIF iv_allowmod = abap_true.
      rv_message = |CDS { lv_tabname } 是只读对象，不允许勾选允许修改|.
    ENDIF.
  ENDMETHOD.


  METHOD upload.

    DATA lt_errors TYPE string_table.

    " 运行时诊断计数：读到的数据行数 / 是否已 COMMIT（拼进 ev_diag 响应头）
    DATA lv_read_rows TYPE i.
    DATA lv_committed TYPE abap_bool.


    " ===== 1. 白名单校验（顺带取"允许修改"开关） =====
    " allow_mod = X：放开"只能新增"限制，已存在行整行覆盖（见 4a-2 / 6a / 6b / 第 7 步）
    SELECT SINGLE allow_mod
      FROM ztab_trans_conf
      WHERE upper( tabname ) = @iv_tabname AND allow_up = @abap_true
      INTO @DATA(lv_allow_mod).

    DATA(lv_allowed) = COND abap_bool( WHEN sy-subrc = 0 THEN abap_true
                                      ELSE abap_false ).

    IF lv_allowed <> abap_true.
      APPEND |表 { iv_tabname } 未登记或未开启上传| TO lt_errors.

    ELSE.


      " ===== 2. 表存在性 + 字段/主键清单（XCO 字典 API） =====
      DATA(lo_tab) = xco_cp_abap_dictionary=>database_table( CONV #( iv_tabname ) ).

      IF lo_tab->exists( ) <> abap_true.
        APPEND |表 { iv_tabname } 在 DDIC 中不存在| TO lt_errors.

      ELSE.
        DATA(lt_field_names) = VALUE string_table( ).
        DATA(lt_key_fields) = VALUE string_table( ).

        LOOP AT lo_tab->content( )->get_raw_fields( ) INTO DATA(ls_field).
          " MANDT/CLIENT 由系统处理，不进 Excel
          IF ls_field-field_name = 'MANDT' OR ls_field-field_name = 'CLIENT'.
            CONTINUE.
          ENDIF.

          APPEND ls_field-field_name TO lt_field_names.
          IF ls_field-key_indicator = abap_true.
            APPEND ls_field-field_name TO lt_key_fields.
          ENDIF.
        ENDLOOP.


        " ===== 3. RTTS 动态内表（真实目标表结构） =====
        DATA(lo_struct) = CAST cl_abap_structdescr(
                            cl_abap_typedescr=>describe_by_name( iv_tabname ) ).
        DATA(lo_tabdescr) = cl_abap_tabledescr=>create( p_line_type = lo_struct ).
        DATA lr_data TYPE REF TO data.
        CREATE DATA lr_data TYPE HANDLE lo_tabdescr.
        ASSIGN lr_data->* TO FIELD-SYMBOL(<lt_rows>).

        " 字段元数据：类型 + 长度 + 布尔标志
        DATA lt_meta TYPE tt_field_meta.

        LOOP AT lo_struct->get_components( ) INTO DATA(ls_comp).

          " 布尔识别：数据元素 ABAP_BOOLEAN——CHAR1 与布尔在 RTTS 都是 C(1)，必须看数据元素
          DATA lv_is_bool TYPE abap_bool.
          lv_is_bool = abap_false.

          TRY.
              DATA(lo_ftype) = lo_tab->field( iv_name = CONV #( ls_comp-name )
                            )->content( )->get_type( ).

              IF lo_ftype->is_data_element( ) = abap_true
                 AND lo_ftype->get_data_element( )->name = 'ABAP_BOOLEAN'.
                lv_is_bool = abap_true.
              ENDIF.

            CATCH cx_root.
              lv_is_bool = abap_false.
          ENDTRY.

          APPEND VALUE #( name    = ls_comp-name
                          tkind   = ls_comp-type->type_kind
                          len     = ls_comp-type->length
                          is_bool = lv_is_bool ) TO lt_meta.

        ENDLOOP.


        " 行内主键查重用（带行号，报错时定位到行）
        DATA lt_rowkeys TYPE tt_rowkey.


        " ===== 4. XCO 解析 Excel（二进制直接传入） =====
        TRY.
            DATA(lo_read) = xco_cp_xlsx=>document->for_file_content(
                                iv_binary )->read_access( ).
            DATA(lo_worksheet) = lo_read->get_workbook( )->worksheet->at_position( 1 ).


            " 4a. 读表头行（第 1 行，最多取 500 列）
            DATA(lo_pattern_hdr) = xco_cp_xlsx_selection=>pattern_builder->simple_from_to(
                  )->from_column( xco_cp_xlsx=>coordinate->for_numeric_value( 1 )
                  )->to_column( xco_cp_xlsx=>coordinate->for_numeric_value( 500 )
                  )->from_row( xco_cp_xlsx=>coordinate->for_numeric_value( 1 )
                  )->to_row( xco_cp_xlsx=>coordinate->for_numeric_value( 1 )
                  )->get_pattern( ).

            " 动态字符串结构：列位置 → 单元格文本
            DATA(lt_dyn_comp) = VALUE cl_abap_structdescr=>component_table(
                  FOR i = 1 WHILE i <= 500
                  " 数字列名必须 ALIGN = RIGHT（左补零）：
                  " ALIGN = LEFT 时 PAD 是右补零，i=1/10/100 都会变成 COL1000 导致组件重名
                  ( name = |COL{ i WIDTH = 4 ALIGN = RIGHT PAD = '0' }|
                    type = cl_abap_elemdescr=>get_string( ) ) ).
            DATA(lo_str_dyn) = cl_abap_structdescr=>create( lt_dyn_comp ).
            DATA(lo_tab_dyn) = cl_abap_tabledescr=>create( p_line_type = lo_str_dyn ).
            DATA lr_hdr TYPE REF TO data.
            CREATE DATA lr_hdr TYPE HANDLE lo_tab_dyn.

            lo_worksheet->select( lo_pattern_hdr )->row_stream( )->operation->write_to(
                lr_hdr )->set_value_transformation(
                    xco_cp_xlsx_read_access=>value_transformation->string_value )->execute( ).

            ASSIGN lr_hdr->* TO FIELD-SYMBOL(<lt_hdr>).
            DATA lv_hdr_found TYPE abap_bool.

            LOOP AT <lt_hdr> ASSIGNING FIELD-SYMBOL(<ls_hdr>).
              lv_hdr_found = abap_true.
              EXIT.
            ENDLOOP.


            IF lv_hdr_found = abap_false.
              APPEND 'Excel 文件为空，缺少表头行' TO lt_errors.

            ELSE.
              " 表头 → 列位置映射
              DATA lt_colmap TYPE STANDARD TABLE OF string WITH DEFAULT KEY.
              DATA lt_hdr_check TYPE STANDARD TABLE OF string WITH DEFAULT KEY.
              DATA lv_col_count TYPE i.

              DO 500 TIMES.
                DATA(lv_i) = sy-index.
                ASSIGN COMPONENT lv_i OF STRUCTURE <ls_hdr> TO FIELD-SYMBOL(<lv_hdr_cell>).
                IF sy-subrc <> 0.
                  EXIT.
                ENDIF.

                DATA(lv_hdr_upper) = to_upper( condense( <lv_hdr_cell> ) ).
                IF lv_hdr_upper IS INITIAL.
                  EXIT.
                ENDIF.

                lv_col_count = lv_i.

                IF NOT line_exists( lt_field_names[ table_line = lv_hdr_upper ] ).
                  APPEND |表头列 { lv_hdr_upper } 不是表 { iv_tabname } 的字段| TO lt_errors.
                ENDIF.

                IF line_exists( lt_hdr_check[ table_line = lv_hdr_upper ] ).
                  APPEND |表头列 { lv_hdr_upper } 重复| TO lt_errors.
                ENDIF.

                APPEND lv_hdr_upper TO lt_hdr_check.
                APPEND lv_hdr_upper TO lt_colmap.
              ENDDO.


              IF lv_col_count = 0.
                APPEND 'Excel 文件为空，缺少表头行' TO lt_errors.
              ENDIF.


              " 4a-2. 允许修改时必须提供全字段：MODIFY 是整行 upsert，
              "       Excel 缺列会把该字段在库里的原值置初值（静默丢数据），故缺列报错。
              "       未勾允许修改时只新增，缺列填初值是预期行为，不做此校验。
              IF lv_allow_mod = abap_true.
                LOOP AT lt_field_names INTO DATA(lv_req_field).
                  IF NOT line_exists( lt_colmap[ table_line = lv_req_field ] ).
                    APPEND |已开启允许修改，Excel 必须包含全部字段，缺少列 { lv_req_field }（缺列会清空库中原值）| TO lt_errors.
                  ENDIF.
                ENDLOOP.
              ENDIF.


              " 4b. 读数据区（第 4 行起——下载模板第 1 行技术名、第 2 行字段类型、
              "     第 3 行字段描述，上传跳过类型/描述两行，不校验第 2 行内容，
              "     只按第 1 行技术名映射列、按表结构校验数据）
              IF lv_col_count > 0.
                DATA(lo_pattern_data) = xco_cp_xlsx_selection=>pattern_builder->simple_from_to(
                      )->from_column( xco_cp_xlsx=>coordinate->for_numeric_value( 1 )
                      )->to_column( xco_cp_xlsx=>coordinate->for_numeric_value( lv_col_count )
                      )->from_row( xco_cp_xlsx=>coordinate->for_numeric_value( 4 )
                      )->get_pattern( ).
                DATA lr_dta TYPE REF TO data.
                CREATE DATA lr_dta TYPE HANDLE lo_tab_dyn.
                lo_worksheet->select( lo_pattern_data )->row_stream( )->operation->write_to(
                    lr_dta )->set_value_transformation(
                        xco_cp_xlsx_read_access=>value_transformation->string_value )->execute( ).
                ASSIGN lr_dta->* TO FIELD-SYMBOL(<lt_dta>).


                " ===== 5. 逐行逐格类型校验，构建目标内表 =====
                DATA lv_rowno TYPE i.

                LOOP AT <lt_dta> ASSIGNING FIELD-SYMBOL(<ls_dta>).
                  " 全空行跳过
                  DATA(lv_has_value) = abap_false.
                  LOOP AT lt_colmap ASSIGNING FIELD-SYMBOL(<lv_cmap_chk>).
                    ASSIGN COMPONENT sy-tabix OF STRUCTURE <ls_dta> TO FIELD-SYMBOL(<lv_any>).
                    IF <lv_any> IS NOT INITIAL.
                      lv_has_value = abap_true.
                      EXIT.
                    ENDIF.
                  ENDLOOP.


                  IF lv_has_value = abap_false.
                    CONTINUE.
                  ENDIF.

                  " 报错行号对齐 Excel 物理行：数据区从第 4 行读起，
                  " 内表第 sy-tabix 行对应 Excel 第 sy-tabix + 3 行（表头 + 类型行 + 描述行）
                  lv_rowno = sy-tabix + 3.
                  lv_read_rows = lv_read_rows + 1.
                  INSERT INITIAL LINE INTO TABLE <lt_rows> ASSIGNING FIELD-SYMBOL(<ls_row>).

                  LOOP AT lt_colmap ASSIGNING FIELD-SYMBOL(<lv_cmap>).
                    DATA(lv_idx) = sy-tabix.
                    ASSIGN COMPONENT lv_idx OF STRUCTURE <ls_dta> TO FIELD-SYMBOL(<lv_cell>).
                    IF <lv_cell> IS INITIAL.
                      CONTINUE.
                    ENDIF.

                    ASSIGN COMPONENT <lv_cmap> OF STRUCTURE <ls_row> TO FIELD-SYMBOL(<lv_target>).
                    IF sy-subrc <> 0.
                      APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 不在表 { iv_tabname } 中| TO lt_errors.
                      CONTINUE.
                    ENDIF.

                    " 按 DDIC 类型校验并赋值
                    READ TABLE lt_meta INTO DATA(ls_meta) WITH KEY name = <lv_cmap>.

                    CASE ls_meta-tkind.
                      WHEN 'C' OR 'g'.
                        " 布尔字段校验提前于超长检查：非法值（如 123/AB）统一报
                        " "值类型不匹配"，避免先命中"超长"让用户看不出真实问题
                        IF ls_meta-is_bool = abap_true.
                          IF <lv_cell> IS NOT INITIAL AND <lv_cell> <> 'X'.
                            APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 值 '{ <lv_cell> }' 类型不匹配，请检查（布尔字段只允许 X 或空）| TO lt_errors.
                            CONTINUE.
                          ENDIF.

                        ELSEIF ls_meta-tkind = 'C' AND strlen( <lv_cell> ) > ls_meta-len.
                          APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 值 '{ <lv_cell> }' 超长（{ strlen( <lv_cell> ) } > { ls_meta-len }）| TO lt_errors.
                          CONTINUE.
                        ENDIF.

                        <lv_target> = <lv_cell>.

                      WHEN 'N'.
                        IF strlen( <lv_cell> ) > ls_meta-len
                           OR <lv_cell> CN '0123456789'.
                          APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 值 '{ <lv_cell> }' 只允许 { ls_meta-len } 位数字| TO lt_errors.
                          CONTINUE.
                        ENDIF.

                        <lv_target> = <lv_cell>.

                      WHEN 'D'.
                        IF strlen( <lv_cell> ) <> 8 OR <lv_cell> CN '0123456789'.
                          APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 值 '{ <lv_cell> }' 日期格式必须为 YYYYMMDD| TO lt_errors.
                          CONTINUE.
                        ENDIF.

                        <lv_target> = <lv_cell>.

                      WHEN 'T'.
                        IF strlen( <lv_cell> ) <> 6 OR <lv_cell> CN '0123456789'.
                          APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 值 '{ <lv_cell> }' 时间格式必须为 HHMMSS| TO lt_errors.
                          CONTINUE.
                        ENDIF.

                        <lv_target> = <lv_cell>.

                      WHEN 'I' OR 'b' OR 's' OR 'P' OR 'F' OR 'a' OR 'e' OR '8'.
                        TRY.
                            <lv_target> = <lv_cell>.

                          CATCH cx_root INTO DATA(lx_conv).
                            APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 数值格式错误（{ <lv_cell> }）| TO lt_errors.
                        ENDTRY.

                      WHEN 'X'.
                        " 定长 RAW（含 sysuuid_x16 主键）：下载导出为十六进制文本，
                        " 上传须按同样口径读回，否则"下载→改→回传"整条链断裂。
                        " len 是字节数（RAW(16) → 16），十六进制字符数 = len * 2。
                        " RAWSTRING（y）不在此放行：长二进制在 Excel 里易截断。
                        DATA(lv_hex_len) = ls_meta-len * 2.
                        DATA(lv_hex) = to_upper( condense( val = <lv_cell> del = ` ` ) ).

                        IF strlen( lv_hex ) <> lv_hex_len.
                          APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 值 '{ <lv_cell> }' 长度不符，RAW({ ls_meta-len }) 需要 { lv_hex_len } 位十六进制字符| TO lt_errors.
                          CONTINUE.
                        ENDIF.

                        IF lv_hex CN '0123456789ABCDEF'.
                          APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 值 '{ <lv_cell> }' 不是合法十六进制（只允许 0-9 A-F）| TO lt_errors.
                          CONTINUE.
                        ENDIF.

                        TRY.
                            <lv_target> = lv_hex.

                          CATCH cx_root INTO DATA(lx_hex).
                            APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 十六进制转换失败（{ <lv_cell> }）| TO lt_errors.
                        ENDTRY.

                      WHEN OTHERS.
                        APPEND |行 { lv_rowno }：字段 { <lv_cmap> } 类型（{ ls_meta-tkind }）不支持 Excel 上传| TO lt_errors.
                    ENDCASE.
                  ENDLOOP.


                  " ===== 6a. 主键非空 + 行内查重 =====
                  " lv_rowkey 每行必须清空：不清空会把前面所有行的键累加进来，
                  " 导致库内冲突报错叠加、文件内主键查重完全失效
                  DATA lv_rowkey TYPE string.
                  CLEAR lv_rowkey.

                  LOOP AT lt_key_fields INTO DATA(lv_keyfield).
                    ASSIGN COMPONENT lv_keyfield OF STRUCTURE <ls_row> TO FIELD-SYMBOL(<lv_kv>).
                    IF <lv_kv> IS INITIAL.
                      APPEND |行 { lv_rowno }：主键字段 { lv_keyfield } 不能为空| TO lt_errors.
                    ENDIF.

                    lv_rowkey = |{ lv_rowkey }{ <lv_kv> }_|.
                  ENDLOOP.


                  " 文件内主键重复：只新增时报错；已开启允许修改按"后行覆盖前行"放行
                  IF lv_allow_mod <> abap_true
                     AND line_exists( lt_rowkeys[ key = lv_rowkey ] ).
                    APPEND |行 { lv_rowno }：与文件内其他行主键重复| TO lt_errors.
                  ENDIF.

                  APPEND VALUE #( rowno = lv_rowno key = lv_rowkey ) TO lt_rowkeys.


                  " 配置表登记校验：上传目标是白名单配置表时，TABNAME 值必须通过登记校验。
                  " 口径统一在 check_reg_tabname（配置 App val_tabname 调同一方法）
                  IF iv_tabname = 'ZTAB_TRANS_CONF'.
                    ASSIGN COMPONENT 'TABNAME' OF STRUCTURE <ls_row> TO FIELD-SYMBOL(<lv_reg_tab>).

                    IF sy-subrc = 0 AND <lv_reg_tab> IS NOT INITIAL.
                      DATA(lv_reg_allowup) = abap_false.
                      ASSIGN COMPONENT 'ALLOW_UP' OF STRUCTURE <ls_row> TO FIELD-SYMBOL(<lv_reg_allowup_val>).
                      IF sy-subrc = 0 AND <lv_reg_allowup_val> IS NOT INITIAL.
                        lv_reg_allowup = abap_true.
                      ENDIF.

                      " 允许修改同样要读出来传入，否则 Excel 维护白名单能绕过
                      " 配置 App 的开关校验（两边口径必须一致）
                      DATA(lv_reg_allowmod) = abap_false.
                      ASSIGN COMPONENT 'ALLOW_MOD' OF STRUCTURE <ls_row> TO FIELD-SYMBOL(<lv_reg_allowmod_val>).
                      IF sy-subrc = 0 AND <lv_reg_allowmod_val> IS NOT INITIAL.
                        lv_reg_allowmod = abap_true.
                      ENDIF.

                      DATA(lv_reg_msg) = check_reg_tabname(
                                           iv_tabname  = CONV #( <lv_reg_tab> )
                                           iv_allowup  = lv_reg_allowup
                                           iv_allowmod = lv_reg_allowmod ).
                      IF lv_reg_msg IS NOT INITIAL.
                        APPEND |行 { lv_rowno }：{ lv_reg_msg }| TO lt_errors.
                      ENDIF.
                    ENDIF.
                  ENDIF.

                ENDLOOP.


                " ===== 6b. 与库内现有记录冲突检查（只新增时才查），逐行报错 =====
                " 白名单勾了"允许修改"→ 跳过本检查，已存在行改走 MODIFY 覆盖
                IF lv_allow_mod <> abap_true
                   AND lt_key_fields IS NOT INITIAL AND lt_errors IS INITIAL.
                  DATA lr_exist TYPE REF TO data.
                  CREATE DATA lr_exist TYPE STANDARD TABLE OF (iv_tabname).
                  ASSIGN lr_exist->* TO FIELD-SYMBOL(<lt_exist>).
                  SELECT * FROM (iv_tabname) INTO TABLE @<lt_exist> OPTIONS PRIVILEGED ACCESS.

                  DATA lt_exist_keys TYPE STANDARD TABLE OF string WITH DEFAULT KEY.
                  LOOP AT <lt_exist> ASSIGNING FIELD-SYMBOL(<ls_exist>).
                    DATA lv_existkey TYPE string.
                    CLEAR lv_existkey.
                    LOOP AT lt_key_fields INTO DATA(lv_keyfield2).
                      ASSIGN COMPONENT lv_keyfield2 OF STRUCTURE <ls_exist> TO FIELD-SYMBOL(<lv_ekv>).
                      lv_existkey = |{ lv_existkey }{ <lv_ekv> }_|.
                    ENDLOOP.

                    APPEND lv_existkey TO lt_exist_keys.
                  ENDLOOP.


                  " 逐行报错（每条只有一个主键值）；显示时去掉主键拼接末尾的分隔下划线
                  DATA lv_rk_disp TYPE string.

                  LOOP AT lt_rowkeys INTO DATA(ls_rk).
                    IF line_exists( lt_exist_keys[ table_line = ls_rk-key ] ).
                      lv_rk_disp = ls_rk-key.

                      IF lv_rk_disp CP '*_'.
                        lv_rk_disp = substring( val = lv_rk_disp
                                                len = strlen( lv_rk_disp ) - 1 ).
                      ENDIF.

                      APPEND |行 { ls_rk-rowno }：主键 { lv_rk_disp } 已存在于表中，只允许新增不允许覆盖| TO lt_errors.
                    ENDIF.
                  ENDLOOP.
                ENDIF.


                " 读到 0 行时 dbcnt=expect=0 也满足"行数相符"，会假成功，显式拦截
                IF lv_read_rows = 0.
                  APPEND |Excel 数据区一行都没读到（表头应为三行：字段名/类型/描述）| TO lt_errors.
                ENDIF.

                " ===== 7. 全量通过才写入；任一行失败全部拒绝 =====
                IF lt_errors IS INITIAL.
                  " 写入结果计量：lv_dbcnt 实际影响行数 / lv_expect 期望行数
                  DATA lv_dbcnt  TYPE i.
                  DATA lv_subrc  TYPE sy-subrc.
                  DATA lv_expect TYPE i.
                  DATA lv_aftercnt TYPE i.
                  CLEAR: lv_dbcnt, lv_subrc, lv_expect.

                  " 客户端字段由当前会话填充
                  LOOP AT <lt_rows> ASSIGNING FIELD-SYMBOL(<ls_cli>).
                    ASSIGN COMPONENT 'MANDT' OF STRUCTURE <ls_cli> TO FIELD-SYMBOL(<lv_cli>).
                    IF sy-subrc = 0.
                      <lv_cli> = sy-mandt.
                    ENDIF.
                  ENDLOOP.

                  " ICF 上下文动态写入合法（非 RAP 行为实现）
                  IF lv_allow_mod = abap_true.
                    " 允许修改：整行 upsert。文件内同主键多行按"后行覆盖前行"，
                    " 先去重保留最后一行——MODIFY FROM TABLE 内表带重复主键有风险
                    DATA lr_write TYPE REF TO data.
                    CREATE DATA lr_write TYPE STANDARD TABLE OF (iv_tabname).
                    ASSIGN lr_write->* TO FIELD-SYMBOL(<lt_write>).
                    " <lt_rows> 是全泛型 field-symbol（CREATE DATA + ASSIGN），
                    " lines( ) / READ INDEX / MODIFY INDEX 都非法，只能 LOOP AT 遍历。
                    " 去重保留最后一行：先正序把每个键的最后一行记进哈希表，
                    " 再正序遍历一次，只输出"自己就是该键最后一行"的行（保持原顺序）。
                    TYPES: BEGIN OF ts_last_row,
                             key TYPE string,
                             idx TYPE i,
                           END OF ts_last_row.
                    DATA lt_last TYPE HASHED TABLE OF ts_last_row WITH UNIQUE KEY key.
                    DATA lv_wkey TYPE string.

                    LOOP AT <lt_rows> ASSIGNING FIELD-SYMBOL(<ls_wrow2>).
                      " 内层主键循环会改写 sy-tabix，外层行号必须先保存
                      DATA(lv_rowidx1) = sy-tabix.
                      CLEAR lv_wkey.

                      LOOP AT lt_key_fields INTO DATA(lv_kf_dedup).
                        ASSIGN COMPONENT lv_kf_dedup OF STRUCTURE <ls_wrow2> TO FIELD-SYMBOL(<lv_wkv>).
                        lv_wkey = |{ lv_wkey }{ <lv_wkv> }_|.
                      ENDLOOP.

                      " 同键后来的行直接覆盖登记，最终留下的是最后一行的行号。
                      " MODIFY 改已存在行（subrc=4 才 INSERT），防文件内同键重复时 INSERT dump
                      MODIFY TABLE lt_last FROM VALUE #( key = lv_wkey idx = lv_rowidx1 ).

                      IF sy-subrc <> 0.
                        INSERT VALUE #( key = lv_wkey idx = lv_rowidx1 ) INTO TABLE lt_last.
                      ENDIF.
                    ENDLOOP.

                    LOOP AT <lt_rows> ASSIGNING <ls_wrow2>.
                      DATA(lv_rowidx2) = sy-tabix.
                      CLEAR lv_wkey.

                      LOOP AT lt_key_fields INTO DATA(lv_kf_keep).
                        ASSIGN COMPONENT lv_kf_keep OF STRUCTURE <ls_wrow2> TO FIELD-SYMBOL(<lv_kkv>).
                        lv_wkey = |{ lv_wkey }{ <lv_kkv> }_|.
                      ENDLOOP.

                      READ TABLE lt_last INTO DATA(ls_last) WITH TABLE KEY key = lv_wkey.

                      " READ 哈希表后 sy-tabix 归 0，必须用保存的外层行号比较
                      IF sy-subrc = 0 AND ls_last-idx = lv_rowidx2.
                        " <lt_write> 同样是泛型 field-symbol，APPEND TO 非法，用 INSERT INTO TABLE
                        INSERT <ls_wrow2> INTO TABLE <lt_write>.
                      ENDIF.
                    ENDLOOP.

                    MODIFY (iv_tabname) FROM TABLE @<lt_write>.
                    " sy-dbcnt 必须紧跟写语句取：中间插入任何语句都可能改写它
                    lv_dbcnt = sy-dbcnt.
                    lv_subrc = sy-subrc.

                    " <lt_write> 是全泛型 field-symbol，lines( ) 非法，只能 LOOP 计数
                    LOOP AT <lt_write> ASSIGNING FIELD-SYMBOL(<ls_cnt_w>).
                      lv_expect = lv_expect + 1.
                    ENDLOOP.

                  ELSE.
                    INSERT (iv_tabname) FROM TABLE @<lt_rows>.
                    lv_dbcnt = sy-dbcnt.
                    lv_subrc = sy-subrc.

                    LOOP AT <lt_rows> ASSIGNING FIELD-SYMBOL(<ls_cnt_i>).
                      lv_expect = lv_expect + 1.
                    ENDLOOP.
                  ENDIF.

                  " 严格判定：sy-subrc = 0 不代表真写入了行（MODIFY 影响 0 行也返回 0），
                  " 必须比对实际影响行数 sy-dbcnt，否则会出现"显示成功但库里没数据"。
                  IF lv_expect = 0 AND lv_read_rows > 0.
                    " 文件有行但去重后 0 行：此前 0=0 会骗过校验假成功，显式拦截
                    APPEND |写入 0 行：读到 { lv_read_rows } 行但去重后 0 行，未提交| TO lt_errors.

                  ELSEIF lv_subrc <> 0.
                    " RAP 上下文禁止显式回滚：failed 交框架丢弃整个 RAP 事务
                    IF iv_rap_mode = abap_false.
                      ROLLBACK WORK.
                      APPEND |写入失败（校验后有并发主键冲突），已回滚| TO lt_errors.
                    ELSE.
                      APPEND |写入失败（校验后有并发主键冲突）| TO lt_errors.
                    ENDIF.

                  ELSEIF lv_dbcnt <> lv_expect.
                    IF iv_rap_mode = abap_false.
                      ROLLBACK WORK.
                      APPEND |写入行数不符：应写 { lv_expect } 行，实际 { lv_dbcnt } 行，已回滚| TO lt_errors.
                    ELSE.
                      APPEND |写入行数不符：应写 { lv_expect } 行，实际 { lv_dbcnt } 行| TO lt_errors.
                    ENDIF.

                  ELSE.
                    " 非 RAP 上下文（ICF handler）：事务由本方法负责，
                    " 显式提交必须放在 SAP LUW 末尾（此前不得有隐式提交操作）。
                    " RAP 上下文禁止显式 COMMIT，交框架 save sequence。
                    IF iv_rap_mode = abap_false.
                      COMMIT WORK.
                    ENDIF.
                    " commit 标记语义：事务已有归属（ICF=显式提交 / RAP=框架提交）
                    lv_committed = abap_true.
                  ENDIF.

                  " 提交/回滚后的库中真实总行数（写进诊断头 aftercnt）
                  SELECT COUNT(*) FROM (iv_tabname) INTO @lv_aftercnt.
                ENDIF.
              ENDIF.
            ENDIF.

          CATCH cx_root INTO DATA(lx_xco).
            APPEND |Excel 解析失败：{ lx_xco->get_text( ) }| TO lt_errors.
        ENDTRY.
      ENDIF.
    ENDIF.


    " ===== 运行时诊断：调用方写进 X-Upload-Diag 响应头（不动 rv_message 协议） =====
    " read=读到数据行数 mod=允许修改 keys=主键字段数 expect=进入写入内表的行数
    " dbcnt=数据库实际影响行数 subrc=写语句返回码 commit=是否执行了 COMMIT
    ev_diag = |read={ lv_read_rows }| &&
              |;mod={ lv_allow_mod }| &&
              |;keys={ lines( lt_key_fields ) }| &&
              |;expect={ lv_expect }| &&
              |;dbcnt={ lv_dbcnt }| &&
              |;subrc={ lv_subrc }| &&
              |;commit={ lv_committed }| &&
              |;aftercnt={ lv_aftercnt }|.

    " ===== 结果回传 =====
    IF lt_errors IS INITIAL.
      rv_message = 'OK'.

    ELSE.
      rv_message = concat_lines_of( table = lt_errors sep = |\n| ).
    ENDIF.
  ENDMETHOD.


  METHOD download.

    DATA lt_errors TYPE string_table.

    TYPES:
      BEGIN OF ts_out_field,
        name      TYPE string,
        descr     TYPE string,
        type_text TYPE string,
      END OF ts_out_field,
      tt_out_field TYPE STANDARD TABLE OF ts_out_field WITH DEFAULT KEY.


    " ===== 1. 白名单校验（下载开关） =====
    SELECT SINGLE @abap_true
      FROM ztab_trans_conf
      WHERE upper( tabname ) = @iv_tabname AND allow_dl = @abap_true
      INTO @DATA(lv_allowed).

    IF lv_allowed <> abap_true.
      APPEND |表 { iv_tabname } 未登记或未开启下载| TO lt_errors.

    ELSE.
      TRY.

          " ===== 2. RTTS 动态内表 + 动态取数（PRIVILEGED ACCESS 绕过 DCL） =====
          DATA(lo_struct) = CAST cl_abap_structdescr(
                              cl_abap_typedescr=>describe_by_name( iv_tabname ) ).
          DATA(lo_tabdescr) = cl_abap_tabledescr=>create( p_line_type = lo_struct ).
          DATA lr_data TYPE REF TO data.
          CREATE DATA lr_data TYPE HANDLE lo_tabdescr.
          ASSIGN lr_data->* TO FIELD-SYMBOL(<lt_rows>).

          " ===== 2b. 取数：条件为空默认前 10 行；有条件做动态 WHERE =====
          " 字段存在性预校验（友好提示）+ TRY 捕获动态 SQL 语法/语义错误（防 dump）
          " 最大条目数：前端必输（默认 10），后端兜底非法值
          DATA lv_maxrows TYPE i.
          lv_maxrows = COND #( WHEN iv_maxrows > 0 THEN iv_maxrows ELSE 10 ).

          IF iv_filter IS INITIAL.
            SELECT * FROM (iv_tabname)
                   INTO TABLE @<lt_rows> UP TO @lv_maxrows ROWS
                   OPTIONS PRIVILEGED ACCESS.

          ELSE.
            " 提取条件中引号外的标识符：按单引号拆段，奇数段在字面量外
            DATA lt_sql_parts TYPE string_table.
            SPLIT iv_filter AT '''' INTO TABLE lt_sql_parts.
            DATA(lv_outside) = ``.

            LOOP AT lt_sql_parts INTO DATA(lv_sql_part).
              IF sy-tabix MOD 2 = 1.
                lv_outside = |{ lv_outside } { lv_sql_part }|.
              ENDIF.
            ENDLOOP.

            " Open SQL 关键字不算字段
            DATA lt_keywords TYPE string_table.
            SPLIT `AND,OR,NOT,IS,NULL,LIKE,IN,BETWEEN,EQ,NE,GT,LT,GE,LE,CP,NP`
                  AT ',' INTO TABLE lt_keywords.

            DATA lv_tok TYPE string.
            DATA lv_field_ok TYPE abap_bool.

            FIND ALL OCCURRENCES OF REGEX '[A-Za-z_][A-Za-z0-9_]*'
                 IN lv_outside RESULTS DATA(lt_m).

            LOOP AT lt_m INTO DATA(ls_m).
              lv_tok = to_upper( substring( val = lv_outside
                                            off = ls_m-offset
                                            len = ls_m-length ) ).

              IF line_exists( lt_keywords[ table_line = lv_tok ] ).
                CONTINUE.
              ENDIF.

              lv_field_ok = abap_false.
              LOOP AT lo_struct->get_components( ) TRANSPORTING NO FIELDS
                   WHERE name = lv_tok.
                lv_field_ok = abap_true.
              ENDLOOP.

              IF lv_field_ok = abap_false.
                APPEND |查询条件中的字段 { lv_tok } 不是表 { iv_tabname } 的字段| TO lt_errors.
                EXIT.
              ENDIF.
            ENDLOOP.

            " 字段校验通过才取数；动态 WHERE 的语法/语义错误捕获转友好报错
            IF lt_errors IS INITIAL.
              TRY.
                  SELECT * FROM (iv_tabname)
                        WHERE (iv_filter)
                         INTO TABLE @<lt_rows> UP TO @lv_maxrows ROWS
                        OPTIONS PRIVILEGED ACCESS.
                CATCH cx_sy_dynamic_osql_error INTO DATA(lx_sql).
                  APPEND |查询条件语法错误，请检查（{ lx_sql->get_text( ) }）| TO lt_errors.
              ENDTRY.
            ENDIF.
          ENDIF.


          " ===== 3. 导出字段清单（技术名 + DDIC 字段短描述，跳过 MANDT/CLIENT） =====
          DATA lt_out_fields TYPE tt_out_field.
          DATA(lo_tab) = xco_cp_abap_dictionary=>database_table( CONV #( iv_tabname ) ).

          " 对象类型判定：database_table 不存在即为 CDS view entity（上传被白名单挡住，下载两者都支持）
          DATA(lo_dbtab) = xco_cp_abap_dictionary=>database_table( CONV #( iv_tabname ) ).
          DATA(lv_is_cds) = abap_false.

          IF lo_dbtab->exists( ) <> abap_true.
            lv_is_cds = abap_true.
          ENDIF.

          DATA(lo_cds_entity) = xco_cp_cds=>view_entity( CONV #( iv_tabname ) ).

          LOOP AT lo_struct->get_components( ) INTO DATA(ls_comp).

            IF ls_comp-name = 'MANDT' OR ls_comp-name = 'CLIENT'.
              CONTINUE.
            ENDIF.

            IF lv_is_cds = abap_false.
              " ---- 表字段：XCO 表字段内容（描述 = 字段 label/数据元素描述） ----
              DATA(lo_fcontent) = lo_tab->field( iv_name = CONV #( ls_comp-name ) )->content( ).

              APPEND VALUE #(
                name      = ls_comp-name
                descr     = lo_fcontent->get_short_description( )
                type_text = me->get_field_type_text(
                              io_ftype    = lo_fcontent->get_type( )
                              iv_tkind    = ls_comp-type->type_kind
                              iv_length   = ls_comp-type->length
                              iv_decimals = ls_comp-type->decimals ) ) TO lt_out_fields.

            ELSE.
              " ---- CDS 字段：描述/类型走 CDS 字段类型的同构接口 ----
              DATA(lo_cds_field) = lo_cds_entity->field( iv_name = CONV #( ls_comp-name ) ).
              DATA(lo_cfcontent) = lo_cds_field->content( ).
              DATA(lo_cftype) = lo_cfcontent->get_type( ).

              " CDS 字段描述：优先字段级 @EndUserText.label（aggregated 聚合源，
              " 含 metadata extension；官方 Query API：pick 注解名 + write_to 结构）
              TYPES: BEGIN OF ts_endusertext_anno,
                       label TYPE string,
                     END OF ts_endusertext_anno.
              DATA ls_eut_anno TYPE ts_endusertext_anno.
              DATA lv_descr TYPE string.

              TRY.
                  CLEAR ls_eut_anno.
                  xco_cp_cds=>annotations->aggregated->of( lo_cds_field
                      )->pick( 'EndUserText' )->get_value( )->write_to( REF #( ls_eut_anno ) ).
                  lv_descr = ls_eut_anno-label.
                CATCH cx_root.
                  CLEAR lv_descr.
              ENDTRY.

              " 注解没有时退数据元素短描述
              IF lv_descr IS INITIAL.
                TRY.
                    IF lo_cftype->is_data_element( ) = abap_true.
                      lv_descr = lo_cftype->get_data_element( )->content( )->get_short_description( ).
                    ENDIF.
                  CATCH cx_root.
                    CLEAR lv_descr.
                ENDTRY.
              ENDIF.

              APPEND VALUE #(
                name      = ls_comp-name
                descr     = lv_descr
                type_text = me->get_cds_field_type_text(
                              io_ftype    = lo_cftype
                              iv_tkind    = ls_comp-type->type_kind
                              iv_length   = ls_comp-type->length
                              iv_decimals = ls_comp-type->decimals ) ) TO lt_out_fields.

            ENDIF.

          ENDLOOP.


          " ===== 4. XCO 生成 xlsx：第1行技术名 / 第2行字段类型 / 第3行描述 / 第4行起数据 =====
          " empty 文档自带唯一的 Sheet1（official: consists of one worksheet named Sheet1）
          " 必须往这个默认 sheet 写；add_new_sheet 会新增第二个 sheet 导致 Excel 打开看到空 Sheet1
          DATA(lo_wa_doc) = xco_cp_xlsx=>document->empty( )->write_access( ).
          DATA(lo_worksheet) = lo_wa_doc->get_workbook( )->worksheet->at_position( 1 ).
          lo_worksheet->set_name( iv_tabname ).

          " 前 3 行参照行样式：字体加粗 + 黄色背景（apply_styles 可叠加多个样式）
          DATA(lo_hdr_font) = xco_cp_xlsx=>style->font( )->set_bold( ).
          DATA(lo_hdr_fill) = xco_cp_xlsx=>style->fill( )->set_background_color(
                                xco_cp_xlsx=>color->standard->yellow ).

          DATA(lo_cursor) = lo_worksheet->cursor(
                io_column = xco_cp_xlsx=>coordinate->for_numeric_value( 1 )
                io_row    = xco_cp_xlsx=>coordinate->for_numeric_value( 1 ) ).


          " ===== 列宽自动优化：每列取技术名/描述/数据的最长显示宽度 + 余量（限 10~50） =====
          " Excel 列宽单位≈数字"0"的宽度：
          "   全角字符（中文等）算 2；半角按 1.2 估算（大写字母比数字宽，纯 strlen 会截断）；
          "   最后 +1 余量
          DATA lt_col_len TYPE STANDARD TABLE OF i WITH DEFAULT KEY.
          DATA lv_disp_len TYPE i.
          DATA lv_wide TYPE i.
          DATA lv_half TYPE i.
          DATA lv_col_field TYPE ts_out_field.


          " 显示宽度估算：wide=全角字符数，half=半角字符数
          " disp = ( half * 12 + wide * 20 ) / 10 + 1
          LOOP AT lt_out_fields INTO lv_col_field.

            lv_wide = count( val = lv_col_field-name regex = '[^\x00-\x7F]' ).
            lv_half = strlen( lv_col_field-name ) - lv_wide.
            lv_disp_len = ( lv_half * 12 + lv_wide * 20 ) / 10 + 1.
            APPEND lv_disp_len TO lt_col_len.

          ENDLOOP.

          " 再比较字段描述的显示宽度
          LOOP AT lt_out_fields INTO lv_col_field.

            lv_wide = count( val = lv_col_field-descr regex = '[^\x00-\x7F]' ).
            lv_half = strlen( lv_col_field-descr ) - lv_wide.
            lv_disp_len = ( lv_half * 12 + lv_wide * 20 ) / 10 + 1.

            READ TABLE lt_col_len ASSIGNING FIELD-SYMBOL(<lv_len>) INDEX sy-tabix.

            IF lv_disp_len > <lv_len>.
              <lv_len> = lv_disp_len.
            ENDIF.

          ENDLOOP.

          " 再比较字段类型文本的显示宽度（第 2 行，如 QUAN(13,3)）
          LOOP AT lt_out_fields INTO lv_col_field.

            lv_wide = count( val = lv_col_field-type_text regex = '[^\x00-\x7F]' ).
            lv_half = strlen( lv_col_field-type_text ) - lv_wide.
            lv_disp_len = ( lv_half * 12 + lv_wide * 20 ) / 10 + 1.

            READ TABLE lt_col_len ASSIGNING <lv_len> INDEX sy-tabix.

            IF lv_disp_len > <lv_len>.
              <lv_len> = lv_disp_len.
            ENDIF.

          ENDLOOP.

          " 最后比较所有数据行的值的显示宽度
          LOOP AT <lt_rows> ASSIGNING FIELD-SYMBOL(<ls_wrow>).

            LOOP AT lt_out_fields INTO lv_col_field.
              ASSIGN COMPONENT lv_col_field-name OF STRUCTURE <ls_wrow> TO FIELD-SYMBOL(<lv_wval>).

              DATA(lv_cell_text) = |{ <lv_wval> }|.
              lv_wide = count( val = lv_cell_text regex = '[^\x00-\x7F]' ).
              lv_half = strlen( lv_cell_text ) - lv_wide.
              lv_disp_len = ( lv_half * 12 + lv_wide * 20 ) / 10 + 1.

              READ TABLE lt_col_len ASSIGNING <lv_len> INDEX sy-tabix.

              IF lv_disp_len > <lv_len>.
                <lv_len> = lv_disp_len.
              ENDIF.

            ENDLOOP.

          ENDLOOP.


          " ---- 第 1 行：技术名称 ----
          LOOP AT lt_out_fields INTO DATA(lv_field).
            lo_cursor->get_cell( )->value->write_from( CONV string( lv_field-name ) ).

            lo_cursor->get_cell( )->apply_styles( VALUE #( ( lo_hdr_font ) ( lo_hdr_fill ) ) ).
            lo_cursor->move_right( ).
          ENDLOOP.

          " ---- 第 2 行：字段类型（QUAN(13,3) 等，模板参照行，上传时跳过） ----
          lo_cursor->set_column( xco_cp_xlsx=>coordinate->for_numeric_value( 1 ) ).
          lo_cursor->move_down( ).

          LOOP AT lt_out_fields INTO lv_field.
            lo_cursor->get_cell( )->value->write_from( CONV string( lv_field-type_text ) ).

            lo_cursor->get_cell( )->apply_styles( VALUE #( ( lo_hdr_font ) ( lo_hdr_fill ) ) ).
            lo_cursor->move_right( ).
          ENDLOOP.

          " ---- 第 3 行：字段描述 ----
          lo_cursor->set_column( xco_cp_xlsx=>coordinate->for_numeric_value( 1 ) ).
          lo_cursor->move_down( ).

          LOOP AT lt_out_fields INTO lv_field.
            lo_cursor->get_cell( )->value->write_from( CONV string( lv_field-descr ) ).

            " 描述行所有单元格都加样式（没取到描述的空单元格也要有背景颜色）
            lo_cursor->get_cell( )->apply_styles( VALUE #( ( lo_hdr_font ) ( lo_hdr_fill ) ) ).
            lo_cursor->move_right( ).
          ENDLOOP.

          " ---- 第 4 行起：数据 ----
          LOOP AT <lt_rows> ASSIGNING FIELD-SYMBOL(<ls_row>).

            lo_cursor->set_column( xco_cp_xlsx=>coordinate->for_numeric_value( 1 ) ).
            lo_cursor->move_down( ).

            LOOP AT lt_out_fields INTO lv_field.
              ASSIGN COMPONENT lv_field-name OF STRUCTURE <ls_row> TO FIELD-SYMBOL(<lv_val>).
              lo_cursor->get_cell( )->value->write_from( |{ <lv_val> }| ).
              lo_cursor->move_right( ).
            ENDLOOP.

          ENDLOOP.


          " ===== 应用列宽（最长 + 2，最小 10，最大 50） =====
          LOOP AT lt_col_len INTO DATA(lv_len_final).

            DATA(lv_width) = lv_len_final + 2.

            IF lv_width < 10.
              lv_width = 10.
            ELSEIF lv_width > 50.
              lv_width = 50.
            ENDIF.

            lo_worksheet->column(
                  io_column = xco_cp_xlsx=>coordinate->for_numeric_value( sy-tabix )
              )->set_width( iv_width = CONV f( lv_width ) ).

          ENDLOOP.

          ev_binary = lo_wa_doc->get_file_content( ).

        CATCH cx_root INTO DATA(lx_gen).
          APPEND |生成 Excel 失败：{ lx_gen->get_text( ) }| TO lt_errors.
      ENDTRY.
    ENDIF.


    IF lt_errors IS NOT INITIAL.
      ev_message = concat_lines_of( table = lt_errors sep = |\n| ).
    ENDIF.
  ENDMETHOD.


  METHOD get_cds_field_type_text.
    DATA lv_tname  TYPE string.
    DATA lv_len    TYPE i.
    DATA lv_dec    TYPE i.
    DATA lv_xco_ok TYPE abap_bool.

    " CDS 字段类型接口与表字段接口同构：built-in 直引或经数据元素 -> 域 -> built-in type
    TRY.
        DATA(lo_btype) = io_ftype->get_built_in_type( ).

        IF lo_btype IS NOT BOUND AND io_ftype->is_data_element( ) = abap_true.
          DATA(lo_dtype) = io_ftype->get_data_element( )->content( )->get_data_type( ).

          IF lo_dtype->is_domain( ) = abap_true.
            lo_btype = lo_dtype->get_domain( )->content( )->get_format( )->get_built_in_type( ).
          ELSEIF lo_dtype->is_built_in_type( ) = abap_true.
            lo_btype = lo_dtype->get_built_in_type( ).
          ENDIF.
        ENDIF.

        IF lo_btype IS BOUND AND lo_btype->type IS NOT INITIAL.
          lv_tname = to_upper( |{ lo_btype->type }| ).
          CONDENSE lv_tname.

          IF lv_tname = 'X'.
            lv_tname = 'RAW'.
          ENDIF.

          lv_len    = lo_btype->length.
          lv_dec    = lo_btype->decimals.
          lv_xco_ok = abap_true.
        ENDIF.

      CATCH cx_root.
        CLEAR lv_xco_ok.
    ENDTRY.

    IF lv_xco_ok <> abap_true.
      lv_len = iv_length.
      lv_dec = iv_decimals.

      CASE iv_tkind.
        WHEN 'C'. lv_tname = 'CHAR'.
        WHEN 'N'. lv_tname = 'NUMC'.
        WHEN 'D'. lv_tname = 'DATS'.
        WHEN 'T'. lv_tname = 'TIMS'.
        WHEN 'I'. lv_tname = 'INT4'.
        WHEN 'b'. lv_tname = 'INT1'.
        WHEN 's'. lv_tname = 'INT2'.
        WHEN '8'. lv_tname = 'INT8'.
        WHEN 'P'. lv_tname = 'DEC'. lv_len = 2 * iv_length - 1.
        WHEN 'F'. lv_tname = 'FLTP'.
        WHEN 'a'. lv_tname = 'DECFLOAT16'.
        WHEN 'e'. lv_tname = 'DECFLOAT34'.
        WHEN 'g'. lv_tname = 'STRING'.
        WHEN 'x'. lv_tname = 'RAW'.
        WHEN 'y'. lv_tname = 'RAWSTRING'.
        WHEN OTHERS. lv_tname = iv_tkind.
      ENDCASE.
    ENDIF.

    IF lv_tname = 'X'.
      lv_tname = 'RAW'.
    ENDIF.

    CASE lv_tname.
      WHEN 'CHAR' OR 'NUMC' OR 'DEC' OR 'QUAN' OR 'CURR' OR 'UNIT' OR 'CUKY'
        OR 'CLNT' OR 'RAW' OR 'LCHR'.
        IF lv_dec > 0.
          rv_text = |{ lv_tname }({ lv_len },{ lv_dec })|.
        ELSE.
          rv_text = |{ lv_tname }({ lv_len })|.
        ENDIF.
      WHEN OTHERS.
        rv_text = lv_tname.
    ENDCASE.
  ENDMETHOD.


  METHOD get_field_type_text.
    DATA lv_tname  TYPE string.
    DATA lv_len    TYPE i.
    DATA lv_dec    TYPE i.
    DATA lv_xco_ok TYPE abap_bool.

    " ---- 1) XCO：DDIC 口径的类型名/长度/小数位（能精确出 QUAN/CURR） ----
    " 字段直接 built-in 引用：get_built_in_type 直接给；
    " 字段引数据元素：数据元素 -> 数据类型（域或 built-in）-> built-in type
    TRY.
        DATA(lo_btype) = io_ftype->get_built_in_type( ).

        IF lo_btype IS NOT BOUND AND io_ftype->is_data_element( ) = abap_true.
          DATA(lo_dtype) = io_ftype->get_data_element( )->content( )->get_data_type( ).

          IF lo_dtype->is_domain( ) = abap_true.
            lo_btype = lo_dtype->get_domain( )->content( )->get_format( )->get_built_in_type( ).
          ELSEIF lo_dtype->is_built_in_type( ) = abap_true.
            lo_btype = lo_dtype->get_built_in_type( ).
          ENDIF.
        ENDIF.

        IF lo_btype IS BOUND AND lo_btype->type IS NOT INITIAL.
          " CONDENSE 防属性为固定长度 char 时的尾空格（'X   ' 转 string 后 != 'X'）
          lv_tname  = to_upper( |{ lo_btype->type }| ).
          CONDENSE lv_tname.

          " DDIC 类型代码 X = RAW（十六进制），翻译成友好名
          IF lv_tname = 'X'.
            lv_tname = 'RAW'.
          ENDIF.

          lv_len    = lo_btype->length.
          lv_dec    = lo_btype->decimals.
          lv_xco_ok = abap_true.
        ENDIF.

      CATCH cx_root.
        CLEAR lv_xco_ok.
    ENDTRY.

    " ---- 2) 兜底 RTTS：type_kind 映射；P 的 length 是字节数，位数 = 2*字节-1 ----
    IF lv_xco_ok <> abap_true.
      lv_len = iv_length.
      lv_dec = iv_decimals.

      CASE iv_tkind.
        WHEN 'C'. lv_tname = 'CHAR'.
        WHEN 'N'. lv_tname = 'NUMC'.
        WHEN 'D'. lv_tname = 'DATS'.
        WHEN 'T'. lv_tname = 'TIMS'.
        WHEN 'I'. lv_tname = 'INT4'.
        WHEN 'b'. lv_tname = 'INT1'.
        WHEN 's'. lv_tname = 'INT2'.
        WHEN '8'. lv_tname = 'INT8'.
        WHEN 'P'. lv_tname = 'DEC'. lv_len = 2 * iv_length - 1.
        WHEN 'F'. lv_tname = 'FLTP'.
        WHEN 'a'. lv_tname = 'DECFLOAT16'.
        WHEN 'e'. lv_tname = 'DECFLOAT34'.
        WHEN 'g'. lv_tname = 'STRING'.
        WHEN 'x'. lv_tname = 'RAW'.
        WHEN 'y'. lv_tname = 'RAWSTRING'.
        WHEN OTHERS. lv_tname = iv_tkind.
      ENDCASE.
    ENDIF.

    " ---- 3) 拼文本：变长类型带 (长度[,小数位])，定长/整数/日期时间/STRING 不带 ----
    " 最终兜底：无论哪条路径漏翻的 DDIC 代码 X 统一变 RAW
    IF lv_tname = 'X'.
      lv_tname = 'RAW'.
    ENDIF.

    CASE lv_tname.
      WHEN 'CHAR' OR 'NUMC' OR 'DEC' OR 'QUAN' OR 'CURR' OR 'UNIT' OR 'CUKY'
        OR 'CLNT' OR 'RAW' OR 'LCHR'.
        IF lv_dec > 0.
          rv_text = |{ lv_tname }({ lv_len },{ lv_dec })|.
        ELSE.
          rv_text = |{ lv_tname }({ lv_len })|.
        ENDIF.
      WHEN OTHERS.
        rv_text = lv_tname.
    ENDCASE.
  ENDMETHOD.


  METHOD parse_excel.
    " 通用 Excel→JSON：表头取第1行（原样字段名），数据取第2行起；
    " 键和值都经 /ui2/cl_json 转义，仅手工拼 JSON 结构符，特殊字符不会破坏报文。
    DATA lt_rows TYPE string_table.
    DATA lt_names TYPE STANDARD TABLE OF string WITH DEFAULT KEY.

    TRY.
        DATA(lo_read) = xco_cp_xlsx=>document->for_file_content(
                            iv_binary )->read_access( ).
        DATA(lo_worksheet) = lo_read->get_workbook( )->worksheet->at_position( 1 ).

        " 动态字符串结构：500列，数字列名 ALIGN=RIGHT 左补零避免组件重名
        DATA(lt_dyn_comp) = VALUE cl_abap_structdescr=>component_table(
              FOR i = 1 WHILE i <= 500
              ( name = |COL{ i WIDTH = 4 ALIGN = RIGHT PAD = '0' }|
                type = cl_abap_elemdescr=>get_string( ) ) ).
        DATA(lo_str_dyn) = cl_abap_structdescr=>create( lt_dyn_comp ).
        DATA(lo_tab_dyn) = cl_abap_tabledescr=>create( p_line_type = lo_str_dyn ).

        " 第1行表头：字段名原样保留（OData 下载的 xlsx 表头即属性名，前端可直接匹配）
        DATA(lo_pattern_hdr) = xco_cp_xlsx_selection=>pattern_builder->simple_from_to(
              )->from_column( xco_cp_xlsx=>coordinate->for_numeric_value( 1 )
              )->to_column( xco_cp_xlsx=>coordinate->for_numeric_value( 500 )
              )->from_row( xco_cp_xlsx=>coordinate->for_numeric_value( 1 )
              )->to_row( xco_cp_xlsx=>coordinate->for_numeric_value( 1 )
              )->get_pattern( ).
        DATA lr_hdr TYPE REF TO data.
        CREATE DATA lr_hdr TYPE HANDLE lo_tab_dyn.
        lo_worksheet->select( lo_pattern_hdr )->row_stream( )->operation->write_to(
            lr_hdr )->set_value_transformation(
                xco_cp_xlsx_read_access=>value_transformation->string_value )->execute( ).
        ASSIGN lr_hdr->* TO FIELD-SYMBOL(<lt_hdr>).

        DATA lv_col_count TYPE i.
        LOOP AT <lt_hdr> ASSIGNING FIELD-SYMBOL(<ls_hdr>).
          DO 500 TIMES.
            ASSIGN COMPONENT sy-index OF STRUCTURE <ls_hdr> TO FIELD-SYMBOL(<lv_hdr>).
            IF sy-subrc <> 0.
              EXIT.
            ENDIF.
            IF <lv_hdr> IS INITIAL.
              EXIT.
            ENDIF.
            APPEND <lv_hdr> TO lt_names.
            lv_col_count = sy-index.
          ENDDO.
          EXIT.
        ENDLOOP.

        IF lv_col_count = 0.
          ev_message = 'Excel 文件为空，缺少表头行'.
          RETURN.
        ENDIF.

        " 第2行起数据：CBO 走 OData $format=xlsx 下载，只有第1行 label 表头、
        " 第2行起就是数据（没有普通表的类型行/描述行），故必须从第2行读
        DATA(lo_pattern_data) = xco_cp_xlsx_selection=>pattern_builder->simple_from_to(
              )->from_column( xco_cp_xlsx=>coordinate->for_numeric_value( 1 )
              )->to_column( xco_cp_xlsx=>coordinate->for_numeric_value( lv_col_count )
              )->from_row( xco_cp_xlsx=>coordinate->for_numeric_value( 2 )
              )->get_pattern( ).
        DATA lr_dta TYPE REF TO data.
        CREATE DATA lr_dta TYPE HANDLE lo_tab_dyn.
        lo_worksheet->select( lo_pattern_data )->row_stream( )->operation->write_to(
            lr_dta )->set_value_transformation(
                xco_cp_xlsx_read_access=>value_transformation->string_value )->execute( ).
        ASSIGN lr_dta->* TO FIELD-SYMBOL(<lt_dta>).

        " 逐行逐列拼 JSON 对象
        LOOP AT <lt_dta> ASSIGNING FIELD-SYMBOL(<ls_dta>).
          DATA(lv_has_value) = abap_false.
          DO lv_col_count TIMES.
            ASSIGN COMPONENT sy-index OF STRUCTURE <ls_dta> TO FIELD-SYMBOL(<lv_any>).
            IF <lv_any> IS NOT INITIAL.
              lv_has_value = abap_true.
              EXIT.
            ENDIF.
          ENDDO.
          IF lv_has_value = abap_false.
            CONTINUE.
          ENDIF.

          " 键用列序号（COL0001..），不用表头文本：表头可能重复（金额/币种同名），
          " 用文本做键时重复键被 JSON.parse 后者覆盖前者，列数变少 → 前端映射错位丢字段
          DATA lt_pairs TYPE string_table.
          DATA lv_colno TYPE i.
          LOOP AT lt_names ASSIGNING FIELD-SYMBOL(<lv_name>).
            lv_colno = sy-tabix.
            ASSIGN COMPONENT lv_colno OF STRUCTURE <ls_dta> TO FIELD-SYMBOL(<lv_cell>).
            DATA(lv_key) = /ui2/cl_json=>serialize(
                             data = |COL{ lv_colno WIDTH = 4 ALIGN = RIGHT PAD = '0' }| ).
            DATA(lv_val) = /ui2/cl_json=>serialize( data = <lv_cell> ).
            APPEND lv_key && ':' && lv_val TO lt_pairs.
          ENDLOOP.
          APPEND '{' && concat_lines_of( table = lt_pairs sep = ',' ) && '}' TO lt_rows.
        ENDLOOP.

        " 表头单独回传：前端按列位置映射，表头仅用于报错提示/兜底匹配
        DATA lt_head_json TYPE string_table.
        LOOP AT lt_names ASSIGNING <lv_name>.
          APPEND /ui2/cl_json=>serialize( data = <lv_name> ) TO lt_head_json.
        ENDLOOP.

        ev_json = '{"heads":[' && concat_lines_of( table = lt_head_json sep = ',' )
                  && '],"rows":[' && concat_lines_of( table = lt_rows sep = ',' ) && ']}'.


      CATCH cx_root INTO DATA(lx_ex).
        ev_message = |Excel 解析失败：{ lx_ex->get_text( ) }|.
    ENDTRY.
  ENDMETHOD.
ENDCLASS.
