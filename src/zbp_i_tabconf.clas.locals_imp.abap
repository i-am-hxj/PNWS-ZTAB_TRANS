CLASS lhc_tabconf DEFINITION INHERITING FROM cl_abap_behavior_handler.
  PRIVATE SECTION.
    METHODS val_tabname FOR VALIDATE ON SAVE
      IMPORTING keys FOR tabconf~val_tabname.

    METHODS get_instance_authorizations FOR INSTANCE AUTHORIZATION
      IMPORTING keys REQUEST requested_authorizations FOR tabconf RESULT result.

    " 方案 C：Excel 上传/下载静态 action，逻辑全部委托 ZCL_TAB_TRANS_SRV
    METHODS upload_excel FOR MODIFY
      IMPORTING keys FOR ACTION tabconf~upload_excel RESULT result.

    METHODS download_excel FOR MODIFY
      IMPORTING keys FOR ACTION tabconf~download_excel RESULT result.

    METHODS parse_excel FOR MODIFY
      IMPORTING keys FOR ACTION tabconf~parse_excel RESULT result.
ENDCLASS.

CLASS lhc_tabconf IMPLEMENTATION.


  METHOD val_tabname.

    " 读取保存前的实例数据
    READ ENTITIES OF zi_tabconf IN LOCAL MODE
      ENTITY tabconf ALL FIELDS WITH CORRESPONDING #( keys )
      RESULT DATA(lt_conf).


    " 大小写口径：查询侧 upper() 不敏感（见 ZCL_TAB_TRANS_SRV），存侧允许混合大小写。
    " 注意：VALIDATE ON SAVE 在持久化之后运行，EML MODIFY 在此非法，故不做"存时归一"，
    " 只防"大写后重复"（I_Customer 与 I_CUSTOMER 并存会让下载只命中一行）。
    " 空键 = 读全表；用 keys 只读回本批，查不到库内其他行
    READ ENTITIES OF zi_tabconf IN LOCAL MODE
      ENTITY tabconf ALL FIELDS WITH VALUE #( ( ) )
      RESULT DATA(lt_all).


    LOOP AT lt_conf ASSIGNING FIELD-SYMBOL(<ls_conf>).
      " 大写后重复校验：与其他行（含库内已存行）大写相同即报错
      DATA(lv_cur_upper) = to_upper( <ls_conf>-tabname ).
      LOOP AT lt_all ASSIGNING FIELD-SYMBOL(<ls_other>)
        WHERE tabname IS NOT INITIAL.
        IF to_upper( <ls_other>-tabname ) = lv_cur_upper
          AND <ls_other>-%tky <> <ls_conf>-%tky.
          APPEND VALUE #( %tky = <ls_conf>-%tky ) TO failed-tabconf.
          APPEND VALUE #( %tky = <ls_conf>-%tky
                          %msg = new_message_with_text(
                                   severity = if_abap_behv_message=>severity-error
                                   text = |表名 { <ls_conf>-tabname } 与 { <ls_other>-tabname } 大小写归一后重复，只允许登记一条| ) )
                 TO reported-tabconf.
          EXIT.
        ENDIF.
      ENDLOOP.

      " 登记校验口径统一在 zcl_tab_trans_srv=>check_reg_tabname
      DATA(lv_msg) = zcl_tab_trans_srv=>check_reg_tabname(
                       iv_tabname  = CONV #( <ls_conf>-tabname )
                       iv_allowup  = <ls_conf>-allowup
                       iv_allowmod = <ls_conf>-allowmod ).

      IF lv_msg IS NOT INITIAL.
        APPEND VALUE #( %tky = <ls_conf>-%tky ) TO failed-tabconf.
        APPEND VALUE #( %tky = <ls_conf>-%tky
                        %msg = new_message_with_text(
                                 severity = if_abap_behv_message=>severity-error
                                 text = lv_msg ) )
               TO reported-tabconf.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.


  METHOD get_instance_authorizations.
    " 空实现 = 不做行级授权检查，全部放行
  ENDMETHOD.


  METHOD upload_excel.

    " 静态 action：keys 为空结构，参数取 %param
    READ TABLE keys INDEX 1 INTO DATA(ls_key).
    IF sy-subrc <> 0.
      APPEND VALUE #( ) TO failed-tabconf.
      RETURN.
    ENDIF.

    " RAP 修改期禁直接写库（BEHAVIOR_ILLEGAL_STATEMENT 实测），写库借道本系统
    " ICF 服务 ZTAB_TRANS_SRV：ICF handler 在 RAP 事务之外，写库/COMMIT/回滚
    " 语义完整。出站走 ZCL_HTTP_SEND_ES：get_info ifcode 传空 = 只取系统级
    " domainurl + 技术用户（不依赖接口条目），路径放 URL 后半段——与
    " ZCL_SD_OUT_DELIVERY_SRV 同套路（domainurl 以 /sap 结尾）。
    TRY.
        DATA(lo_es) = NEW zcl_http_send_es( ).
        DATA(ls_if) = lo_es->get_info( ifcode = '' ).

        IF ls_if IS INITIAL.
          APPEND VALUE #( ) TO failed-tabconf.
          APPEND VALUE #( %msg = new_message_with_text(
                                   severity = if_abap_behv_message=>severity-error
                                   text = '本系统接口配置未维护或未启用（ZI_IFSYS）' ) )
                 TO reported-tabconf.
          RETURN.
        ENDIF.

        " V4 网关已把请求里的 base64url 解码为 xstring，直接取用
        DATA(lv_xlsx) = ls_key-%param-exceldata.

        DATA(lo_client) = lo_es->create_client(
            url = |{ ls_if-domainurl }/bc/http/sap/ZTAB_TRANS_SRV?tabname={ ls_key-%param-tabname }| ).

        DATA(lo_request) = lo_client->get_http_request( ).
        lo_request->set_header_fields( VALUE #(
            ( name  = 'Content-Type'
              value = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ) ) ).
        lo_request->set_binary( lv_xlsx ).
        lo_request->set_authorization_basic( i_username = CONV #( ls_if-username )
                                             i_password = CONV #( ls_if-password ) ).

        DATA(lo_response) = lo_client->execute( i_method = if_web_http_client=>post ).
        DATA(ls_status) = lo_response->get_status( ).
        DATA(lv_body) = lo_response->get_text( ).

        " 成功时诊断串在 X-Upload-Diag 响应头（口径与前端直调 ICF 一致）
        DATA(lv_diag) = ''.
        LOOP AT lo_response->get_header_fields( ) INTO DATA(ls_head).
          IF to_upper( ls_head-name ) = 'X-UPLOAD-DIAG'.
            lv_diag = ls_head-value.
          ENDIF.
        ENDLOOP.

        lo_client->close( ).

      CATCH cx_static_check INTO DATA(lx_http).
        APPEND VALUE #( ) TO failed-tabconf.
        APPEND VALUE #( %msg = new_message_with_text(
                                 severity = if_abap_behv_message=>severity-error
                                 text = |上传调用失败：{ lx_http->get_text( ) }| ) )
               TO reported-tabconf.
        RETURN.
    ENDTRY.

    IF ls_status-code >= 200 AND ls_status-code < 300.
      " 成功：Result 行必带 KEYS 的 %CID，否则框架静默丢弃结果（响应全空根因）
      INSERT VALUE #( %cid           = ls_key-%cid
                      %param-message = 'OK'
                      %param-diag    = lv_diag )
             INTO TABLE result.
    ELSE.
      " 失败：静态 action 用空键 failed（阻断分支必须 failed，前端才能走 catch）
      APPEND VALUE #( ) TO failed-tabconf.
      APPEND VALUE #( %msg = new_message_with_text(
                               severity = if_abap_behv_message=>severity-error
                               text = COND #( WHEN lv_body IS NOT INITIAL
                                              THEN lv_body
                                              ELSE |HTTP { ls_status-code } { ls_status-reason }| ) ) )
             TO reported-tabconf.
    ENDIF.

  ENDMETHOD.


  METHOD download_excel.

    " 静态 action：keys 为空结构，参数取 %param
    READ TABLE keys INDEX 1 INTO DATA(ls_key_dl).
    IF sy-subrc <> 0.
      APPEND VALUE #( ) TO failed-tabconf.
      RETURN.
    ENDIF.

    DATA lo_srv_dl TYPE REF TO zcl_tab_trans_srv.
    lo_srv_dl = NEW #( ).

    DATA lv_binary TYPE xstring.
    DATA lv_msg TYPE string.
    lo_srv_dl->download( EXPORTING iv_tabname = ls_key_dl-%param-tabname
                                   iv_filter  = ls_key_dl-%param-filter
                                   iv_maxrows = ls_key_dl-%param-maxrows
                         IMPORTING ev_binary  = lv_binary
                                   ev_message = lv_msg ).

    IF lv_msg IS NOT INITIAL OR lv_binary IS INITIAL.
      " 失败：静态 action 用空键 failed（阻断分支必须 failed，前端才能走 catch）
      APPEND VALUE #( ) TO failed-tabconf.
      APPEND VALUE #( %msg = new_message_with_text(
                               severity = if_abap_behv_message=>severity-error
                               text = COND #( WHEN lv_msg IS NOT INITIAL THEN lv_msg
                                              ELSE '未生成任何数据' ) ) )
             TO reported-tabconf.
      RETURN.
    ENDIF.

    " 成功：Result 行必带 KEYS 的 %CID，否则框架静默丢弃结果（响应全空根因）
    INSERT VALUE #( %cid             = ls_key_dl-%cid
                    %param-message   = 'OK'
                    %param-exceldata = lv_binary
                    %param-filename  = |{ ls_key_dl-%param-tabname }.xlsx| )
           INTO TABLE result.

  ENDMETHOD.


  METHOD parse_excel.

    " CBO 上传第一步：Excel→JSON（表头+行），后续预检与 $batch 全在前端
    READ TABLE keys INDEX 1 INTO DATA(ls_key_pe).
    IF sy-subrc <> 0.
      APPEND VALUE #( ) TO failed-tabconf.
      RETURN.
    ENDIF.

    DATA lo_srv_pe TYPE REF TO zcl_tab_trans_srv.
    lo_srv_pe = NEW #( ).

    DATA lv_json TYPE string.
    DATA lv_msg TYPE string.
    lo_srv_pe->parse_excel( EXPORTING iv_binary  = ls_key_pe-%param-exceldata
                            IMPORTING ev_json    = lv_json
                                      ev_message = lv_msg ).

    IF lv_msg IS INITIAL.
      " Result 行必带 KEYS 的 %CID，否则框架静默丢弃结果（响应全空根因）
      INSERT VALUE #( %cid            = ls_key_pe-%cid
                      %param-jsondata = lv_json
                      %param-message  = 'OK' )
             INTO TABLE result.
    ELSE.
      APPEND VALUE #( ) TO failed-tabconf.
      APPEND VALUE #( %msg = new_message_with_text(
                               severity = if_abap_behv_message=>severity-error
                               text = lv_msg ) )
             TO reported-tabconf.
    ENDIF.

  ENDMETHOD.

ENDCLASS.

