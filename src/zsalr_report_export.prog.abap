*&---------------------------------------------------------------------*
*& Report ZSALR_REPORT_EXPORT
*&---------------------------------------------------------------------*
*& Ejecuta una serie de reportes estándar (transacción S_ALR_... +
*& variante opcional) y guarda su salida en PDF y/o XLSX igual que
*& desde SAP GUI. Sale en un solo mail, o uno por reporte (P_SPLIT).
*&
*& Cada reporte, además de su variante, puede filtrar por:
*&   - los deudores creados en el rango de la semana (KNA1-ERDAT)
*&   - la fecha de modificación, con el mismo rango
*& Ejemplo: 1) S_ALR_87012179 con los deudores creados en la semana
*&          2) S_ALR_87012215 y 3) S_ALR_87012182 por fecha de modif.
*&
*& Flujo (ver LCL_APP=>RUN):
*&   1. Busca el programa de la transacción (TSTC/TSTCP) -> LCL_REPORT
*&   2. Arma los filtros del reporte                    -> LCL_FILTER
*&   3. Lo ejecuta con SUBMIT:                          -> LCL_REPORT
*&      PDF : como "Imprimir" en pantalla. ALV: directo a spool. Lista
*&            clásica: lista de pantalla (132 col.) impresa con
*&            WRITE_LIST. Después, conversión del spool a PDF.
*&      XLSX: datos y catálogo del ALV (CL_SALV_BS_RUNTIME_INFO) con
*&            el motor de "Exportar > Hoja de cálculo"
*&   4. Los entrega (AL11; un mail o uno por reporte)  -> LCL_OUTPUT
*&
*& Cómo extender:
*&   - Otro reporte : una línea en la pantalla. Si usa filtros, sus
*&                    campos de selección van en LCL_FILTER=>FIELDS_OF.
*&   - Otro destino : un método en LCL_OUTPUT + una llamada en LCL_APP.
*&
*& Pensado para fondo (SM36). Compatible con SAP_BASIS 731.
*&---------------------------------------------------------------------*
REPORT zsalr_report_export LINE-SIZE 255 NO STANDARD PAGE HEADING.

*----------------------------------------------------------------------*
* Tipos compartidos
*----------------------------------------------------------------------*
TYPES ty_addresses  TYPE STANDARD TABLE OF ad_smtpadr WITH DEFAULT KEY.
TYPES ty_date_range TYPE RANGE OF sydatum.
TYPES ty_customers  TYPE SORTED TABLE OF kunnr WITH UNIQUE KEY table_line.

* Un reporte a ejecutar (una línea de la pantalla)
TYPES: BEGIN OF ty_report,
         number    TYPE i,
         tcode     TYPE tcode,
         program   TYPE programm,       "se completa desde TSTC
         variant   TYPE variant,
         use_keys  TYPE abap_bool,      "deudores creados en el rango
         use_date  TYPE abap_bool,      "fecha de modificación
         want_pdf  TYPE abap_bool,
         want_xlsx TYPE abap_bool,
       END OF ty_report.
TYPES ty_reports TYPE STANDARD TABLE OF ty_report WITH DEFAULT KEY.

* Parámetros de una ejecución (copia de la pantalla de selección)
TYPES: BEGIN OF ty_params,
         reports    TYPE ty_reports,
         date_range TYPE ty_date_range,
         printer    TYPE rspopname,
         to_server  TYPE abap_bool,
         directory  TYPE string,
         to_mail    TYPE abap_bool,
         mail_split TYPE abap_bool,
         mail_nodata TYPE abap_bool,      "mail aunque no haya datos
         simulate   TYPE abap_bool,       "no graba ni envía: solo el log
         sender     TYPE ad_smtpadr,
         recipients TYPE ty_addresses,
       END OF ty_params.

* Archivo generado: lo producen los formatos, lo consumen los destinos
TYPES: BEGIN OF ty_file,
         name     TYPE string,          "con extensión
         bcs_type TYPE so_obj_tp,       "tipo de adjunto para CL_BCS
         content  TYPE xstring,
       END OF ty_file.
TYPES ty_files TYPE STANDARD TABLE OF ty_file WITH DEFAULT KEY.

* Lo que dejó cada reporte (para el mail y el log)
TYPES: BEGIN OF ty_report_done,
         report  TYPE ty_report,
         status  TYPE string,           "texto para el mail
         error   TYPE string,           "error del reporte (los demás siguen)
         files   TYPE ty_files,
       END OF ty_report_done.
TYPES ty_reports_done TYPE STANDARD TABLE OF ty_report_done WITH DEFAULT KEY.

*----------------------------------------------------------------------*
* Pantalla de selección
*----------------------------------------------------------------------*
DATA: gv_mail TYPE ad_smtpadr,           "solo para tipar S_MAIL
      gv_date TYPE sydatum.              "solo para tipar S_FECHA

* Reportes: una línea por reporte. Columnas: transacción, variante,
* deudores creados en el rango, fecha de modificación, PDF, XLSX
SELECTION-SCREEN BEGIN OF BLOCK b1 WITH FRAME TITLE t_b01.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7)   c_hnum.
SELECTION-SCREEN COMMENT 9(16)  c_htc.
SELECTION-SCREEN COMMENT 27(14) c_hvar.
SELECTION-SCREEN COMMENT 43(9)  c_hkey.
SELECTION-SCREEN COMMENT 53(9)  c_hdat.
SELECTION-SCREEN COMMENT 63(4)  c_hpdf.
SELECTION-SCREEN COMMENT 69(5)  c_hxls.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_rep1.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tc1 TYPE tcode VISIBLE LENGTH 16 DEFAULT 'S_ALR_87012179'.
SELECTION-SCREEN POSITION 27.
PARAMETERS p_var1 TYPE variant DEFAULT 'REPORTE 179'.
SELECTION-SCREEN POSITION 46.
PARAMETERS p_key1 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN POSITION 56.
PARAMETERS p_dat1 AS CHECKBOX.
SELECTION-SCREEN POSITION 64.
PARAMETERS p_pdf1 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN POSITION 70.
PARAMETERS p_xls1 AS CHECKBOX.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_rep2.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tc2 TYPE tcode VISIBLE LENGTH 16 DEFAULT 'S_ALR_87012215'.
SELECTION-SCREEN POSITION 27.
PARAMETERS p_var2 TYPE variant.
SELECTION-SCREEN POSITION 46.
PARAMETERS p_key2 AS CHECKBOX.
SELECTION-SCREEN POSITION 56.
PARAMETERS p_dat2 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN POSITION 64.
PARAMETERS p_pdf2 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN POSITION 70.
PARAMETERS p_xls2 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_rep3.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tc3 TYPE tcode VISIBLE LENGTH 16 DEFAULT 'S_ALR_87012182'.
SELECTION-SCREEN POSITION 27.
PARAMETERS p_var3 TYPE variant.
SELECTION-SCREEN POSITION 46.
PARAMETERS p_key3 AS CHECKBOX.
SELECTION-SCREEN POSITION 56.
PARAMETERS p_dat3 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN POSITION 64.
PARAMETERS p_pdf3 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN POSITION 70.
PARAMETERS p_xls3 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_rep4.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tc4 TYPE tcode VISIBLE LENGTH 16.
SELECTION-SCREEN POSITION 27.
PARAMETERS p_var4 TYPE variant.
SELECTION-SCREEN POSITION 46.
PARAMETERS p_key4 AS CHECKBOX.
SELECTION-SCREEN POSITION 56.
PARAMETERS p_dat4 AS CHECKBOX.
SELECTION-SCREEN POSITION 64.
PARAMETERS p_pdf4 AS CHECKBOX.
SELECTION-SCREEN POSITION 70.
PARAMETERS p_xls4 AS CHECKBOX.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_rep5.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tc5 TYPE tcode VISIBLE LENGTH 16.
SELECTION-SCREEN POSITION 27.
PARAMETERS p_var5 TYPE variant.
SELECTION-SCREEN POSITION 46.
PARAMETERS p_key5 AS CHECKBOX.
SELECTION-SCREEN POSITION 56.
PARAMETERS p_dat5 AS CHECKBOX.
SELECTION-SCREEN POSITION 64.
PARAMETERS p_pdf5 AS CHECKBOX.
SELECTION-SCREEN POSITION 70.
PARAMETERS p_xls5 AS CHECKBOX.
SELECTION-SCREEN END OF LINE.
* Ayuda de la grilla
SELECTION-SCREEN COMMENT /1(79) c_hlp1.
SELECTION-SCREEN COMMENT /1(79) c_hlp2.
SELECTION-SCREEN COMMENT /1(79) c_hlp3.
SELECTION-SCREEN COMMENT /1(79) c_hlp4.
SELECTION-SCREEN SKIP.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(30) c_lfec FOR FIELD s_fecha.
SELECTION-SCREEN POSITION 33.
SELECT-OPTIONS s_fecha FOR gv_date.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN COMMENT /1(79) c_hfec.
SELECTION-SCREEN END OF BLOCK b1.

* PDF
SELECTION-SCREEN BEGIN OF BLOCK b2 WITH FRAME TITLE t_b02.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(30) c_ldest FOR FIELD p_dest.
SELECTION-SCREEN POSITION 33.
PARAMETERS p_dest TYPE rspopname DEFAULT 'ZPDF'.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN COMMENT /1(79) c_hlpd.
SELECTION-SCREEN END OF BLOCK b2.

* Destino: servidor
SELECTION-SCREEN BEGIN OF BLOCK b3 WITH FRAME TITLE t_b03.
SELECTION-SCREEN BEGIN OF LINE.
PARAMETERS p_serv AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN COMMENT 3(60) c_lserv FOR FIELD p_serv.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(30) c_ldir FOR FIELD p_dir.
SELECTION-SCREEN POSITION 33.
PARAMETERS p_dir TYPE char255 LOWER CASE VISIBLE LENGTH 45.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN END OF BLOCK b3.

* Destino: mail
SELECTION-SCREEN BEGIN OF BLOCK b4 WITH FRAME TITLE t_b04.
SELECTION-SCREEN BEGIN OF LINE.
PARAMETERS p_mail AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN COMMENT 3(60) c_lmail FOR FIELD p_mail.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
PARAMETERS p_split AS CHECKBOX.
SELECTION-SCREEN COMMENT 3(70) c_lsplit FOR FIELD p_split.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
PARAMETERS p_nodat AS CHECKBOX.
SELECTION-SCREEN COMMENT 3(70) c_lnodat FOR FIELD p_nodat.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(30) c_lsend FOR FIELD p_send.
SELECTION-SCREEN POSITION 33.
PARAMETERS p_send TYPE ad_smtpadr LOWER CASE VISIBLE LENGTH 40.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(30) c_lrcpt FOR FIELD s_mail.
SELECTION-SCREEN POSITION 33.
SELECT-OPTIONS s_mail FOR gv_mail NO INTERVALS LOWER CASE VISIBLE LENGTH 40.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN COMMENT /1(79) c_hmail.
SELECTION-SCREEN END OF BLOCK b4.

* Prueba
SELECTION-SCREEN BEGIN OF BLOCK b5 WITH FRAME TITLE t_b05.
SELECTION-SCREEN BEGIN OF LINE.
PARAMETERS p_test AS CHECKBOX.
SELECTION-SCREEN COMMENT 3(70) c_ltest FOR FIELD p_test.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN COMMENT /1(79) c_htest.
SELECTION-SCREEN END OF BLOCK b5.

*----------------------------------------------------------------------*
* LCX_ERROR: único error del programa. Corta la ejecución con un texto.
*----------------------------------------------------------------------*
CLASS lcx_error DEFINITION INHERITING FROM cx_static_check.
  PUBLIC SECTION.
    DATA mv_text TYPE string READ-ONLY.
    METHODS constructor IMPORTING iv_text TYPE csequence.
    CLASS-METHODS raise IMPORTING iv_text TYPE csequence
                        RAISING   lcx_error.
ENDCLASS.

CLASS lcx_error IMPLEMENTATION.
  METHOD constructor.
    super->constructor( ).
    mv_text = iv_text.
  ENDMETHOD.

  METHOD raise.
    RAISE EXCEPTION TYPE lcx_error
      EXPORTING
        iv_text = iv_text.
  ENDMETHOD.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_LOG: resumen de la ejecución (lista + log del job)
*----------------------------------------------------------------------*
CLASS lcl_log DEFINITION.
  PUBLIC SECTION.
    CLASS-METHODS add  IMPORTING iv_text TYPE csequence.
    CLASS-METHODS show.
  PRIVATE SECTION.
    CLASS-DATA gt_lines TYPE string_table.
ENDCLASS.

CLASS lcl_log IMPLEMENTATION.
  METHOD add.
    DATA lv_text TYPE string.

    lv_text = iv_text.
    APPEND lv_text TO gt_lines.
*   En fondo va enseguida al log del job: no se pierde si el job aborta
    IF sy-batch = abap_true.
      MESSAGE lv_text TYPE 'S'.
    ENDIF.
  ENDMETHOD.

  METHOD show.
    DATA lv_line TYPE string.

    WRITE / 'ZSALR_REPORT_EXPORT'.
    ULINE.
    LOOP AT gt_lines INTO lv_line.
      WRITE / lv_line.
    ENDLOOP.
  ENDMETHOD.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_FILTER: filtros que se suman a la variante de un reporte, como
* líneas de selección para SUBMIT (valores en formato interno).
* Los nombres de los campos de selección dependen de cada programa.
*----------------------------------------------------------------------*
CLASS lcl_filter DEFINITION.
  PUBLIC SECTION.
*   Deudores creados en el rango (KNA1-ERDAT)
    CLASS-METHODS customers_created
      IMPORTING it_range            TYPE ty_date_range
      RETURNING VALUE(rt_customers) TYPE ty_customers.

    CLASS-METHODS by_keys
      IMPORTING is_report           TYPE ty_report
                it_customers        TYPE ty_customers
      RETURNING VALUE(rt_selection) TYPE rsparams_tt
      RAISING   lcx_error.

    CLASS-METHODS by_date
      IMPORTING is_report           TYPE ty_report
                it_range            TYPE ty_date_range
      RETURNING VALUE(rt_selection) TYPE rsparams_tt
      RAISING   lcx_error.

*   El programa admite los filtros marcados (para validar antes)
    CLASS-METHODS check_supported
      IMPORTING is_report TYPE ty_report
      RAISING   lcx_error.

  PRIVATE SECTION.
*   Campo de deudor y de fecha de modificación de cada programa
    CLASS-METHODS fields_of
      IMPORTING iv_program    TYPE programm
      EXPORTING ev_key_field  TYPE rsscr_name
                ev_date_field TYPE rsscr_name.
ENDCLASS.

CLASS lcl_filter IMPLEMENTATION.
  METHOD customers_created.
    SELECT kunnr FROM kna1 INTO TABLE rt_customers
      WHERE erdat IN it_range.
  ENDMETHOD.

  METHOD fields_of.
    CLEAR: ev_key_field, ev_date_field.
    CASE iv_program.
      WHEN 'RFDKVZ00'.                  "S_ALR_87012179 Lista de deudores
        ev_key_field  = 'DD_KUNNR'.     "base de datos lógica DDF
      WHEN 'RFDKLIAB'.                  "S_ALR_87012215 Modif. gestión créditos
        ev_key_field  = 'KUNNR'.
        ev_date_field = 'DATUM'.
      WHEN 'RFDABL00'.                  "S_ALR_87012182 Modif. de deudores
        ev_key_field  = 'KUNNR'.
        ev_date_field = 'DATUM'.
    ENDCASE.
  ENDMETHOD.

  METHOD check_supported.
    DATA: lv_key  TYPE rsscr_name,
          lv_date TYPE rsscr_name.

    fields_of( EXPORTING iv_program    = is_report-program
               IMPORTING ev_key_field  = lv_key
                         ev_date_field = lv_date ).
    IF is_report-use_keys = abap_true AND lv_key IS INITIAL.
      lcx_error=>raise( |Paso { is_report-number }: { is_report-tcode } no admite el filtro Deudores| ).
    ENDIF.
    IF is_report-use_date = abap_true AND lv_date IS INITIAL.
      lcx_error=>raise( |Paso { is_report-number }: { is_report-tcode } no admite el filtro F. modif.| ).
    ENDIF.
  ENDMETHOD.

  METHOD by_keys.
    DATA: ls_sel      TYPE rsparams,
          lv_kunnr    TYPE kunnr,
          lv_key      TYPE rsscr_name,
          lv_date     TYPE rsscr_name.

    fields_of( EXPORTING iv_program    = is_report-program
               IMPORTING ev_key_field  = lv_key
                         ev_date_field = lv_date ).
    IF lv_key IS INITIAL.
      lcx_error=>raise( |{ is_report-tcode } no admite el filtro Deudores| ).
    ENDIF.

    LOOP AT it_customers INTO lv_kunnr.
      CLEAR ls_sel.
      ls_sel-selname = lv_key.
      ls_sel-kind    = 'S'.
      ls_sel-sign    = 'I'.
      ls_sel-option  = 'EQ'.
      ls_sel-low     = lv_kunnr.
      APPEND ls_sel TO rt_selection.
    ENDLOOP.
  ENDMETHOD.

  METHOD by_date.
    DATA: ls_range LIKE LINE OF it_range,
          ls_sel   TYPE rsparams,
          lv_key   TYPE rsscr_name,
          lv_date  TYPE rsscr_name.

    fields_of( EXPORTING iv_program    = is_report-program
               IMPORTING ev_key_field  = lv_key
                         ev_date_field = lv_date ).
    IF lv_date IS INITIAL.
      lcx_error=>raise( |{ is_report-tcode } no admite el filtro F. modif.| ).
    ENDIF.

    LOOP AT it_range INTO ls_range.
      CLEAR ls_sel.
      ls_sel-selname = lv_date.
      ls_sel-kind    = 'S'.
      ls_sel-sign    = ls_range-sign.
      ls_sel-option  = ls_range-option.
      ls_sel-low     = ls_range-low.
      IF ls_range-high IS NOT INITIAL.
        ls_sel-high = ls_range-high.
      ENDIF.
      APPEND ls_sel TO rt_selection.
    ENDLOOP.
  ENDMETHOD.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_REPORT: ejecuta un reporte estándar con SUBMIT y arma el archivo.
* Un método por formato.
*----------------------------------------------------------------------*
CLASS lcl_report DEFINITION.
  PUBLIC SECTION.
*   Ancho de las listas clásicas, como "Imprimir" en pantalla
    CONSTANTS gc_line_size TYPE i VALUE 132.

*   Programa que ejecuta la transacción
    CLASS-METHODS program_of
      IMPORTING iv_tcode          TYPE tcode
      RETURNING VALUE(rv_program) TYPE programm
      RAISING   lcx_error.

    CLASS-METHODS check_variant
      IMPORTING is_report TYPE ty_report
      RAISING   lcx_error.

*   PDF: salida a spool, como "Imprimir" desde la pantalla, y
*   conversión del spool. Vacío si el reporte no imprimió nada.
    CLASS-METHODS pdf
      IMPORTING is_report         TYPE ty_report
                it_selection      TYPE rsparams_tt
                iv_printer        TYPE rspopname
      RETURNING VALUE(rv_content) TYPE xstring
      RAISING   lcx_error.

*   XLSX: datos y catálogo del ALV con el motor de "Exportar > Hoja de
*   cálculo". Vacío si el reporte no devolvió datos. EV_NOT_ALV: el
*   reporte es una lista clásica (sin ALV la GUI no tiene XLSX).
    CLASS-METHODS xlsx
      IMPORTING is_report         TYPE ty_report
                it_selection      TYPE rsparams_tt
      EXPORTING ev_content        TYPE xstring
                ev_rows           TYPE i
                ev_not_alv        TYPE abap_bool
      RAISING   lcx_error.

  PRIVATE SECTION.
    CLASS-METHODS print_params
      IMPORTING is_report       TYPE ty_report
                iv_printer      TYPE rspopname
      RETURNING VALUE(rs_print) TYPE pri_params
      RAISING   lcx_error.

    CLASS-METHODS last_spool
      RETURNING VALUE(rv_spool_id) TYPE rspoid.

    CLASS-METHODS spool_to_pdf
      IMPORTING iv_spool_id       TYPE rspoid
      RETURNING VALUE(rv_content) TYPE xstring
      RAISING   lcx_error.
ENDCLASS.

CLASS lcl_report IMPLEMENTATION.
  METHOD program_of.
*   Transacción de reporte: el programa está en TSTC. Las S_ALR_... son
*   transacciones de parámetros que llaman a START_REPORT; el programa
*   va en TSTCP como D_SREPOVARI-REPORT=<programa>;
    DATA: lv_param TYPE tcdparam,
          lv_rest  TYPE string.

    SELECT SINGLE pgmna FROM tstc INTO rv_program
      WHERE tcode = iv_tcode.
    IF sy-subrc <> 0.
      lcx_error=>raise( |La transacción { iv_tcode } no existe| ).
    ENDIF.
    IF rv_program IS NOT INITIAL.
      RETURN.
    ENDIF.

    SELECT SINGLE param FROM tstcp INTO lv_param
      WHERE tcode = iv_tcode.
    FIND REGEX 'D_SREPOVARI-REPORT=([^;]+)' IN lv_param SUBMATCHES lv_rest.
    IF sy-subrc <> 0 OR lv_rest IS INITIAL.
      lcx_error=>raise( |La transacción { iv_tcode } no ejecuta un reporte| ).
    ENDIF.
    CONDENSE lv_rest.
    rv_program = lv_rest.
  ENDMETHOD.

  METHOD check_variant.
    DATA lv_rc TYPE sysubrc.

    IF is_report-variant IS INITIAL.
      RETURN.
    ENDIF.
    CALL FUNCTION 'RS_VARIANT_EXISTS'
      EXPORTING
        report  = is_report-program
        variant = is_report-variant
      IMPORTING
        r_c     = lv_rc
      EXCEPTIONS
        OTHERS  = 1.
    IF sy-subrc <> 0 OR lv_rc <> 0.
      lcx_error=>raise( |{ is_report-tcode }: la variante { is_report-variant } no existe para { is_report-program }| ).
    ENDIF.
  ENDMETHOD.

  METHOD pdf.
*   La GUI imprime distinto según el tipo de salida del reporte:
*   - ALV ("Imprimir lista ALV"): el ALV arma su propia impresión. Acá:
*     el reporte va directo a spool.
*   - Lista clásica ("Imprimir lista de pantalla"): se imprime la lista
*     ya armada en pantalla (sin cortes de página propios) partida en
*     hojas. Acá: la lista va a memoria y se imprime con WRITE_LIST.
*   Una primera ejecución con la lista a memoria dice cuál es el caso.
    DATA: ls_print  TYPE pri_params,
          lt_list   TYPE STANDARD TABLE OF abaplist,
          lr_data   TYPE REF TO data,
          lv_before TYPE rspoid,
          lv_spool  TYPE rspoid.

    ls_print = print_params( is_report = is_report
                             iv_printer = iv_printer ).

*   1. Lista a memoria (si es ALV, sus datos quedan en RUNTIME_INFO)
    cl_salv_bs_runtime_info=>set( display  = abap_false
                                  metadata = abap_false
                                  data     = abap_true ).
    IF is_report-variant IS INITIAL.
      SUBMIT (is_report-program)
        WITH SELECTION-TABLE it_selection
        LINE-SIZE gc_line_size LINE-COUNT 0
        EXPORTING LIST TO MEMORY
        AND RETURN.
    ELSE.
      SUBMIT (is_report-program)
        USING SELECTION-SET is_report-variant
        WITH SELECTION-TABLE it_selection
        LINE-SIZE gc_line_size LINE-COUNT 0
        EXPORTING LIST TO MEMORY
        AND RETURN.
    ENDIF.
    TRY.
        cl_salv_bs_runtime_info=>get_data_ref( IMPORTING r_data = lr_data ).
      CATCH cx_salv_bs_sc_runtime_info.
        CLEAR lr_data.
    ENDTRY.
    cl_salv_bs_runtime_info=>clear_all( ).

    CALL FUNCTION 'LIST_FROM_MEMORY'
      TABLES
        listobject = lt_list
      EXCEPTIONS
        OTHERS     = 1.
    CALL FUNCTION 'LIST_FREE_MEMORY'.

    lv_before = last_spool( ).
    IF lr_data IS BOUND.
*     2a. ALV: el reporte imprime directo a spool
      IF is_report-variant IS INITIAL.
        SUBMIT (is_report-program)
          WITH SELECTION-TABLE it_selection
          TO SAP-SPOOL SPOOL PARAMETERS ls_print WITHOUT SPOOL DYNPRO
          AND RETURN.
      ELSE.
        SUBMIT (is_report-program)
          USING SELECTION-SET is_report-variant
          WITH SELECTION-TABLE it_selection
          TO SAP-SPOOL SPOOL PARAMETERS ls_print WITHOUT SPOOL DYNPRO
          AND RETURN.
      ENDIF.
    ELSEIF lt_list IS NOT INITIAL.
*     2b. Lista clásica: se imprime la lista de pantalla
      NEW-PAGE PRINT ON PARAMETERS ls_print NO DIALOG.
      CALL FUNCTION 'WRITE_LIST'
        TABLES
          listobject = lt_list
        EXCEPTIONS
          OTHERS     = 1.
      NEW-PAGE PRINT OFF.
    ENDIF.

    lv_spool = last_spool( ).
    IF lv_spool IS INITIAL OR lv_spool = lv_before.
      RETURN.                           "no imprimió nada (sin datos)
    ENDIF.
    rv_content = spool_to_pdf( lv_spool ).
    lcl_log=>add( |  PDF generado desde el spool { lv_spool }| ).
  ENDMETHOD.

  METHOD print_params.
*   Listas clásicas: 132 columnas (X_65_132), como "Imprimir" en pantalla.
*   Los ALV fijan su propio ancho y no les afecta.
    DATA: lv_valid TYPE c LENGTH 1,
          lv_title TYPE pri_params-prtxt.

    lv_title = is_report-tcode.
    CALL FUNCTION 'GET_PRINT_PARAMETERS'
      EXPORTING
        destination            = iv_printer
        line_size              = gc_line_size
        immediately            = space
        release                = space
        new_list_id            = 'X'
        no_dialog              = 'X'
        list_text              = lv_title
      IMPORTING
        out_parameters         = rs_print
        valid                  = lv_valid
      EXCEPTIONS
        archive_info_not_found = 1
        invalid_print_params   = 2
        invalid_archive_params = 3
        OTHERS                 = 4.
    IF sy-subrc <> 0 OR lv_valid IS INITIAL.
      lcx_error=>raise( 'Parámetros de impresión inválidos (revisar dispositivo de salida)' ).
    ENDIF.
  ENDMETHOD.

  METHOD xlsx.
    DATA: lr_data     TYPE REF TO data,
          ls_metadata TYPE cl_salv_bs_runtime_info=>s_type_metadata,
          lt_fieldcat TYPE lvc_t_fcat,
          lo_table    TYPE REF TO cl_salv_ex_result_data_table,
          lx_root     TYPE REF TO cx_root,
          lt_list     TYPE STANDARD TABLE OF abaplist,
          lv_error    TYPE string.
    FIELD-SYMBOLS: <lt_data> TYPE STANDARD TABLE,
                   <ls_fcat> TYPE lvc_s_fcat.

    CLEAR: ev_content, ev_rows, ev_not_alv.

*   El ALV no se muestra: deja sus datos y su catálogo para leerlos acá
    cl_salv_bs_runtime_info=>set( display  = abap_false
                                  metadata = abap_true
                                  data     = abap_true ).
*   La lista va a memoria: si no hubo ALV pero sí lista, es lista clásica
    IF is_report-variant IS INITIAL.
      SUBMIT (is_report-program)
        WITH SELECTION-TABLE it_selection
        EXPORTING LIST TO MEMORY
        AND RETURN.
    ELSE.
      SUBMIT (is_report-program)
        USING SELECTION-SET is_report-variant
        WITH SELECTION-TABLE it_selection
        EXPORTING LIST TO MEMORY
        AND RETURN.
    ENDIF.

    TRY.
        cl_salv_bs_runtime_info=>get_data_ref( IMPORTING r_data = lr_data ).
        ls_metadata = cl_salv_bs_runtime_info=>get_metadata( ).
      CATCH cx_salv_bs_sc_runtime_info.
        CLEAR lr_data.
    ENDTRY.
    cl_salv_bs_runtime_info=>clear_all( ).

    CALL FUNCTION 'LIST_FROM_MEMORY'
      TABLES
        listobject = lt_list
      EXCEPTIONS
        OTHERS     = 1.
    CALL FUNCTION 'LIST_FREE_MEMORY'.

    IF lr_data IS NOT BOUND.
      IF lt_list IS NOT INITIAL.
        ev_not_alv = abap_true.         "lista clásica: no hay XLSX
      ENDIF.
      RETURN.                           "si no, sin datos
    ENDIF.
    ASSIGN lr_data->* TO <lt_data>.
    ev_rows = lines( <lt_data> ).
    IF ev_rows = 0.
      RETURN.
    ENDIF.

*   Mismo encabezado que la exportación de la grilla: el texto más largo
    lt_fieldcat = ls_metadata-t_fcat.
    LOOP AT lt_fieldcat ASSIGNING <ls_fcat> WHERE coltext IS INITIAL.
      <ls_fcat>-coltext = <ls_fcat>-scrtext_l.
      IF strlen( <ls_fcat>-scrtext_m ) > strlen( <ls_fcat>-coltext ).
        <ls_fcat>-coltext = <ls_fcat>-scrtext_m.
      ENDIF.
      IF strlen( <ls_fcat>-scrtext_s ) > strlen( <ls_fcat>-coltext ).
        <ls_fcat>-coltext = <ls_fcat>-scrtext_s.
      ENDIF.
      IF strlen( <ls_fcat>-reptext ) > strlen( <ls_fcat>-coltext ).
        <ls_fcat>-coltext = <ls_fcat>-reptext.
      ENDIF.
    ENDLOOP.

    TRY.
        lo_table = cl_salv_ex_util=>factory_result_data_table(
                     r_data         = lr_data
                     t_fieldcatalog = lt_fieldcat ).
        cl_salv_bs_tt_util=>if_salv_bs_tt_util~transform(
          EXPORTING
            xml_type      = if_salv_bs_xml=>c_type_xlsx
            xml_version   = cl_salv_bs_a_xml_base=>get_version( )
            r_result_data = lo_table
            xml_flavour   = if_salv_bs_c_tt=>c_tt_xml_flavour_export
            gui_type      = if_salv_bs_xml=>c_gui_type_gui
          IMPORTING
            xml           = ev_content ).
      CATCH cx_root INTO lx_root.
        lv_error = lx_root->get_text( ).
    ENDTRY.

    IF lv_error IS NOT INITIAL OR ev_content IS INITIAL.
      lcx_error=>raise( |{ is_report-tcode }: error al generar el XLSX: { lv_error }| ).
    ENDIF.
    lcl_log=>add( |  XLSX generado ({ ev_rows } filas)| ).
  ENDMETHOD.

  METHOD last_spool.
    SELECT MAX( rqident ) FROM tsp01 INTO rv_spool_id
      WHERE rqowner = sy-uname.
  ENDMETHOD.

  METHOD spool_to_pdf.
    DATA: lv_bytes TYPE i,
          lt_lines TYPE STANDARD TABLE OF tline,
          ls_line  TYPE tline.
    FIELD-SYMBOLS <lv_hex> TYPE x.

    CALL FUNCTION 'CONVERT_ABAPSPOOLJOB_2_PDF'
      EXPORTING
        src_spoolid   = iv_spool_id
        no_dialog     = 'X'
      IMPORTING
        pdf_bytecount = lv_bytes
      TABLES
        pdf           = lt_lines
      EXCEPTIONS
        OTHERS        = 1.
    IF sy-subrc <> 0 OR lv_bytes = 0.
      lcx_error=>raise( |No se pudo convertir el spool { iv_spool_id } a PDF| ).
    ENDIF.

*   Tabla de líneas -> xstring, recortado al tamaño real del PDF
    LOOP AT lt_lines INTO ls_line.
      ASSIGN ls_line TO <lv_hex> CASTING.
      CONCATENATE rv_content <lv_hex> INTO rv_content IN BYTE MODE.
    ENDLOOP.
    rv_content = rv_content(lv_bytes).
  ENDMETHOD.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_OUTPUT: entrega los archivos ya generados. Un método por destino.
*----------------------------------------------------------------------*
CLASS lcl_output DEFINITION.
  PUBLIC SECTION.
*   Simulación: los destinos solo escriben en el log qué harían
    CLASS-DATA gv_simulate TYPE abap_bool.

*   Directorio del servidor de aplicación (AL11)
    CLASS-METHODS save_to_server
      IMPORTING iv_directory TYPE string
                it_files     TYPE ty_files
      RAISING   lcx_error.

*   Mail con los archivos adjuntos (CL_BCS -> SCOT)
    CLASS-METHODS send_mail
      IMPORTING iv_subject    TYPE so_obj_des
                iv_body_html  TYPE string
                iv_sender     TYPE ad_smtpadr
                it_recipients TYPE ty_addresses
                it_files      TYPE ty_files
      RAISING   lcx_error.

  PRIVATE SECTION.
    CLASS-METHODS write_file
      IMPORTING iv_path    TYPE string
                iv_content TYPE xstring
      RAISING   lcx_error.
ENDCLASS.

CLASS lcl_output IMPLEMENTATION.
  METHOD save_to_server.
    DATA: ls_file TYPE ty_file,
          lv_dir  TYPE string,
          lv_path TYPE string,
          lv_sep  TYPE c LENGTH 1,
          lv_last TYPE i.

*   Asegura el separador final del directorio
    lv_dir = iv_directory.
    CONDENSE lv_dir.
    IF sy-opsys CS 'Windows'.
      lv_sep = '\'.
    ELSE.
      lv_sep = '/'.
    ENDIF.
    lv_last = strlen( lv_dir ) - 1.
    IF lv_last >= 0 AND lv_dir+lv_last(1) <> lv_sep.
      CONCATENATE lv_dir lv_sep INTO lv_dir.
    ENDIF.

    LOOP AT it_files INTO ls_file.
      CONCATENATE lv_dir ls_file-name INTO lv_path.
      IF gv_simulate = abap_true.
        lcl_log=>add( |Simulación: se grabaría { lv_path }| ).
        CONTINUE.
      ENDIF.
      write_file( iv_path    = lv_path
                  iv_content = ls_file-content ).
      lcl_log=>add( |Archivo grabado: { lv_path }| ).
    ENDLOOP.
  ENDMETHOD.

  METHOD write_file.
    DATA: lv_msg   TYPE string,
          lv_error TYPE string,
          lx_file  TYPE REF TO cx_sy_file_access_error.

    TRY.
        OPEN DATASET iv_path FOR OUTPUT IN BINARY MODE MESSAGE lv_msg.
        IF sy-subrc <> 0.
          lv_error = lv_msg.
        ELSE.
          TRANSFER iv_content TO iv_path.
          CLOSE DATASET iv_path.
          RETURN.
        ENDIF.
      CATCH cx_sy_file_access_error INTO lx_file.
        lv_error = lx_file->get_text( ).
    ENDTRY.

    lcx_error=>raise( |No se pudo grabar { iv_path }: { lv_error }| ).
  ENDMETHOD.

  METHOD send_mail.
    DATA: lo_request   TYPE REF TO cl_bcs,
          lo_document  TYPE REF TO cl_document_bcs,
          lo_recipient TYPE REF TO if_recipient_bcs,
          lo_sender    TYPE REF TO if_sender_bcs,
          lx_bcs       TYPE REF TO cx_bcs,
          lt_body      TYPE soli_tab,
          lt_content   TYPE solix_tab,
          lt_header    TYPE soli_tab,
          ls_header    TYPE soli,
          ls_file      TYPE ty_file,
          lv_address   TYPE ad_smtpadr,
          lv_size      TYPE so_obj_len,
          lv_title     TYPE so_obj_des,
          lv_error     TYPE string,
          lv_sent      TYPE os_boolean.

    IF gv_simulate = abap_true.
      lcl_log=>add( |Simulación: no se envía el mail "{ iv_subject }" a { lines( it_recipients ) } destinatario(s) con { lines( it_files ) } adjunto(s)| ).
      RETURN.
    ENDIF.

    TRY.
        lo_request = cl_bcs=>create_persistent( ).

        lt_body = cl_document_bcs=>string_to_soli( iv_body_html ).
        lo_document = cl_document_bcs=>create_document(
                        i_type    = 'HTM'
                        i_text    = lt_body
                        i_subject = iv_subject ).

        LOOP AT it_files INTO ls_file.
          lt_content = cl_bcs_convert=>xstring_to_solix( ls_file-content ).
          lv_size    = xstrlen( ls_file-content ).
          lv_title   = ls_file-name.
*         El nombre real del adjunto (con extensión) va en la cabecera
          CLEAR lt_header.
          CONCATENATE '&SO_FILENAME=' ls_file-name INTO ls_header-line.
          APPEND ls_header TO lt_header.
          lo_document->add_attachment(
            i_attachment_type    = ls_file-bcs_type
            i_attachment_subject = lv_title
            i_attachment_size    = lv_size
            i_att_content_hex    = lt_content
            i_attachment_header  = lt_header ).
        ENDLOOP.
        lo_request->set_document( lo_document ).

        IF iv_sender IS NOT INITIAL.
          lo_sender = cl_cam_address_bcs=>create_internet_address( iv_sender ).
          lo_request->set_sender( lo_sender ).
        ENDIF.

        LOOP AT it_recipients INTO lv_address.
          lo_recipient = cl_cam_address_bcs=>create_internet_address( lv_address ).
          lo_request->add_recipient( i_recipient = lo_recipient
                                     i_express   = 'X' ).
        ENDLOOP.

        lo_request->set_send_immediately( 'X' ).
        lv_sent = lo_request->send( i_with_error_screen = space ).
        COMMIT WORK.
      CATCH cx_bcs INTO lx_bcs.
        lv_error = lx_bcs->get_text( ).
        lcx_error=>raise( |Error al enviar el mail: { lv_error }| ).
    ENDTRY.

    IF lv_sent IS INITIAL.
      lcx_error=>raise( 'El mail no se pudo pasar a SAPconnect' ).
    ENDIF.
    lcl_log=>add( 'Mail enviado a SAPconnect (ver SOST / SCOT)' ).
  ENDMETHOD.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_SCREEN: único lugar que lee la pantalla de selección
*----------------------------------------------------------------------*
CLASS lcl_screen DEFINITION.
  PUBLIC SECTION.
    CLASS-METHODS set_labels.
    CLASS-METHODS default_directory.
    CLASS-METHODS f4_variant
      IMPORTING iv_tcode_field TYPE dynfnam
                iv_var_field   TYPE dynfnam.
    CLASS-METHODS get_params RETURNING VALUE(rs_params) TYPE ty_params.
*   Mismo chequeo que en fondo, como error sobre la pantalla
    CLASS-METHODS validate.

  PRIVATE SECTION.
    CLASS-METHODS add_report
      IMPORTING iv_number  TYPE i
                iv_tcode   TYPE tcode
                iv_variant TYPE variant
                iv_keys    TYPE abap_bool
                iv_date    TYPE abap_bool
                iv_pdf     TYPE abap_bool
                iv_xlsx    TYPE abap_bool
      CHANGING  ct_reports TYPE ty_reports.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_APP: valida los parámetros y coordina los reportes
*----------------------------------------------------------------------*
CLASS lcl_app DEFINITION.
  PUBLIC SECTION.
*   Punto de entrada de START-OF-SELECTION
    CLASS-METHODS main.

    CLASS-METHODS check_params
      IMPORTING is_params TYPE ty_params
      RAISING   lcx_error.

*   Contenido de cada reporte (transacción, variante, filtros admitidos).
*   Solo en pantalla: en el job, un reporte mal cargado falla solo él.
    CLASS-METHODS check_reports
      IMPORTING is_params TYPE ty_params
      RAISING   lcx_error.

  PRIVATE SECTION.
*   Una ejecución completa. Un error en un reporte o en un destino no
*   corta el resto: se devuelve en RT_ERRORS. Solo un error de
*   parámetros corta antes de empezar.
    CLASS-METHODS run
      IMPORTING is_params        TYPE ty_params
      RETURNING VALUE(rt_errors) TYPE string_table
      RAISING   lcx_error.

*   Un reporte. Si un formato falla se anota en RS_DONE-ERROR y se sigue
*   con el otro; un error antes de los archivos sale como excepción.
    CLASS-METHODS run_report
      IMPORTING is_params      TYPE ty_params
                is_report      TYPE ty_report
                it_customers   TYPE ty_customers
      RETURNING VALUE(rs_done) TYPE ty_report_done
      RAISING   lcx_error.

    CLASS-METHODS file_base_name
      IMPORTING is_report      TYPE ty_report
      RETURNING VALUE(rv_name) TYPE string.

    CLASS-METHODS mail_body
      IMPORTING is_params      TYPE ty_params
                it_done        TYPE ty_reports_done
      RETURNING VALUE(rv_html) TYPE string.

    CLASS-METHODS send_mail_all
      IMPORTING is_params TYPE ty_params
                it_done   TYPE ty_reports_done
                it_files  TYPE ty_files
      RAISING   lcx_error.

    CLASS-METHODS send_mail_per_report
      IMPORTING is_params TYPE ty_params
                it_done   TYPE ty_reports_done
      RAISING   lcx_error.
ENDCLASS.

CLASS lcl_screen IMPLEMENTATION.
  METHOD set_labels.
*   Textos de la pantalla (sin elementos de texto)
    t_b01 = 'Reportes: una línea por reporte, se ejecutan en orden'.
    t_b02 = 'PDF'.
    t_b03 = 'Guardar en el servidor'.
    t_b04 = 'Enviar por mail'.
    t_b05 = 'Prueba'.

    c_hnum = 'Paso'.
    c_htc  = 'Transacción'.
    c_hvar = 'Variante'.
    c_hkey = 'Deudores'.
    c_hdat = 'F. modif.'.
    c_hpdf = 'PDF'.
    c_hxls = 'XLSX'.
    c_rep1 = 'Paso 1'.
    c_rep2 = 'Paso 2'.
    c_rep3 = 'Paso 3'.
    c_rep4 = 'Paso 4'.
    c_rep5 = 'Paso 5'.

    c_hlp1 = 'Variante: la del reporte estándar. Vacía = valores por defecto.'.
    c_hlp2 = 'Deudores: filtra por los deudores creados en el rango (KNA1-ERDAT).'.
    c_hlp3 = 'F. modif.: filtra por la fecha de modificación con el mismo rango.'.
    c_hlp4 = 'Si no hay deudores creados en el rango, ese reporte no se ejecuta.'.

    c_lfec = 'Rango de la semana'.
    c_hfec = 'En el job lo llena la variante (de hoy - 7 a hoy).'.

    c_ldest = 'Dispositivo de salida del PDF'.
    c_hlpd  = 'El PDF es la impresión del reporte (spool convertido a PDF).'.

    c_lserv = 'Guardar los archivos en el servidor de aplicación (AL11)'.
    c_ldir  = 'Directorio'.

    c_lmail  = 'Enviar los archivos por mail'.
    c_lsplit = 'Un mail por reporte (si no, un solo mail con todos los adjuntos)'.
    c_lnodat = 'Avisar por mail aunque no haya datos (mail sin adjuntos)'.
    c_lsend  = 'Remitente (vacío = usuario)'.
    c_lrcpt  = 'Destinatarios'.
    c_hmail  = 'Los reportes sin datos no generan archivos ni mail (salvo el aviso).'.

    c_ltest = 'Simulación: ejecuta todo pero no graba en el servidor ni envía mail'.
    c_htest = 'Para probar sin efectos: el log muestra qué archivos y mails saldrían.'.
  ENDMETHOD.

  METHOD default_directory.
*   Propone el tmp del directorio de transportes (DIR_TRANS\tmp)
    DATA: lv_value TYPE char255,
          lv_sep   TYPE c LENGTH 1.

    CALL 'C_SAPGPARAM' ID 'NAME'  FIELD 'DIR_TRANS'
                       ID 'VALUE' FIELD lv_value.
    IF sy-opsys CS 'Windows'.
      lv_sep = '\'.
    ELSE.
      lv_sep = '/'.
    ENDIF.
    CONCATENATE lv_value lv_sep 'tmp' INTO p_dir.
  ENDMETHOD.

  METHOD f4_variant.
*   F4 de variantes del programa de la transacción de la misma línea
    DATA: lt_dynp    TYPE STANDARD TABLE OF dynpread,
          ls_dynp    TYPE dynpread,
          lv_tcode   TYPE tcode,
          lv_program TYPE programm,
          lv_variant TYPE variant,
          lx_error   TYPE REF TO lcx_error.

*   La transacción todavía no pasó por el PAI: se lee directo del dynpro
    ls_dynp-fieldname = iv_tcode_field.
    APPEND ls_dynp TO lt_dynp.
    CALL FUNCTION 'DYNP_VALUES_READ'
      EXPORTING
        dyname     = sy-repid
        dynumb     = sy-dynnr
      TABLES
        dynpfields = lt_dynp
      EXCEPTIONS
        OTHERS     = 1.
    IF sy-subrc = 0.
      READ TABLE lt_dynp INTO ls_dynp INDEX 1.
      lv_tcode = ls_dynp-fieldvalue.
    ENDIF.
    TRANSLATE lv_tcode TO UPPER CASE.

    TRY.
        lv_program = lcl_report=>program_of( lv_tcode ).
      CATCH lcx_error INTO lx_error.
        MESSAGE lx_error->mv_text TYPE 'S' DISPLAY LIKE 'E'.
        RETURN.
    ENDTRY.

    CALL FUNCTION 'RS_VARIANT_CATALOG'
      EXPORTING
        report      = lv_program
      IMPORTING
        sel_variant = lv_variant
      EXCEPTIONS
        OTHERS      = 1.
    IF sy-subrc <> 0 OR lv_variant IS INITIAL.
      RETURN.
    ENDIF.

    CLEAR lt_dynp.
    ls_dynp-fieldname  = iv_var_field.
    ls_dynp-fieldvalue = lv_variant.
    APPEND ls_dynp TO lt_dynp.
    CALL FUNCTION 'DYNP_VALUES_UPDATE'
      EXPORTING
        dyname     = sy-repid
        dynumb     = sy-dynnr
      TABLES
        dynpfields = lt_dynp
      EXCEPTIONS
        OTHERS     = 1.
  ENDMETHOD.

  METHOD validate.
    DATA: lx_error TYPE REF TO lcx_error,
          lv_error TYPE string.

    TRY.
        lcl_app=>check_params( get_params( ) ).
        lcl_app=>check_reports( get_params( ) ).
      CATCH lcx_error INTO lx_error.
        lv_error = lx_error->mv_text.
        MESSAGE lv_error TYPE 'E'.
    ENDTRY.
  ENDMETHOD.

  METHOD get_params.
    DATA ls_mail LIKE LINE OF s_mail.

    add_report( EXPORTING iv_number = 1 iv_tcode = p_tc1 iv_variant = p_var1
                          iv_keys = p_key1 iv_date = p_dat1
                          iv_pdf = p_pdf1 iv_xlsx = p_xls1
                CHANGING  ct_reports = rs_params-reports ).
    add_report( EXPORTING iv_number = 2 iv_tcode = p_tc2 iv_variant = p_var2
                          iv_keys = p_key2 iv_date = p_dat2
                          iv_pdf = p_pdf2 iv_xlsx = p_xls2
                CHANGING  ct_reports = rs_params-reports ).
    add_report( EXPORTING iv_number = 3 iv_tcode = p_tc3 iv_variant = p_var3
                          iv_keys = p_key3 iv_date = p_dat3
                          iv_pdf = p_pdf3 iv_xlsx = p_xls3
                CHANGING  ct_reports = rs_params-reports ).
    add_report( EXPORTING iv_number = 4 iv_tcode = p_tc4 iv_variant = p_var4
                          iv_keys = p_key4 iv_date = p_dat4
                          iv_pdf = p_pdf4 iv_xlsx = p_xls4
                CHANGING  ct_reports = rs_params-reports ).
    add_report( EXPORTING iv_number = 5 iv_tcode = p_tc5 iv_variant = p_var5
                          iv_keys = p_key5 iv_date = p_dat5
                          iv_pdf = p_pdf5 iv_xlsx = p_xls5
                CHANGING  ct_reports = rs_params-reports ).

    rs_params-date_range = s_fecha[].
    rs_params-printer    = p_dest.
    rs_params-to_server  = p_serv.
    rs_params-directory  = p_dir.
    rs_params-to_mail    = p_mail.
    rs_params-mail_split = p_split.
    rs_params-mail_nodata = p_nodat.
    rs_params-simulate   = p_test.
    rs_params-sender     = p_send.

    LOOP AT s_mail[] INTO ls_mail WHERE sign = 'I' AND low IS NOT INITIAL.
      APPEND ls_mail-low TO rs_params-recipients.
    ENDLOOP.
  ENDMETHOD.

  METHOD add_report.
*   Una línea vacía (sin transacción) no es un reporte
    DATA ls_report TYPE ty_report.

    IF iv_tcode IS INITIAL.
      RETURN.
    ENDIF.
    ls_report-number    = iv_number.
    ls_report-tcode     = iv_tcode.
    ls_report-variant   = iv_variant.
    ls_report-use_keys  = iv_keys.
    ls_report-use_date  = iv_date.
    ls_report-want_pdf  = iv_pdf.
    ls_report-want_xlsx = iv_xlsx.
    TRANSLATE ls_report-tcode TO UPPER CASE.
    APPEND ls_report TO ct_reports.
  ENDMETHOD.
ENDCLASS.

CLASS lcl_app IMPLEMENTATION.
  METHOD main.
    DATA: ls_params TYPE ty_params,
          lt_errors TYPE string_table,
          lx_error  TYPE REF TO lcx_error,
          lv_count  TYPE i,
          lv_error  TYPE string.

    ls_params = lcl_screen=>get_params( ).
    TRY.
        lt_errors = run( ls_params ).
      CATCH lcx_error INTO lx_error.
        APPEND lx_error->mv_text TO lt_errors.
        lcl_log=>add( |ERROR: { lx_error->mv_text }| ).
    ENDTRY.

    lcl_log=>show( ).

*   Lo que se pudo entregar ya se entregó; con algún error el job
*   termina igual como Cancelado para que se note en SM37
    lv_count = lines( lt_errors ).
    IF lv_count = 1.
      READ TABLE lt_errors INTO lv_error INDEX 1.
    ELSEIF lv_count > 1.
      READ TABLE lt_errors INTO lv_error INDEX 1.
      lv_error = |{ lv_count } errores. Primero: { lv_error }|.
    ENDIF.

    IF lv_error IS NOT INITIAL.
      IF sy-batch = abap_true.
        MESSAGE lv_error TYPE 'E'.      "el job termina como Cancelado
      ELSE.
        MESSAGE lv_error TYPE 'S' DISPLAY LIKE 'E'.
      ENDIF.
    ENDIF.
  ENDMETHOD.

  METHOD check_params.
    DATA ls_report TYPE ty_report.

    IF is_params-reports IS INITIAL.
      lcx_error=>raise( 'Cargá al menos un reporte (transacción)' ).
    ENDIF.
    LOOP AT is_params-reports INTO ls_report.
      IF ls_report-want_pdf IS INITIAL AND ls_report-want_xlsx IS INITIAL.
        lcx_error=>raise( |Paso { ls_report-number }: marcá PDF, XLSX o ambos| ).
      ENDIF.
      IF ( ls_report-use_keys = abap_true OR ls_report-use_date = abap_true )
         AND is_params-date_range IS INITIAL.
        lcx_error=>raise( |Paso { ls_report-number }: usa filtros pero el rango de la semana está vacío| ).
      ENDIF.
      IF ls_report-want_pdf = abap_true AND is_params-printer IS INITIAL.
        lcx_error=>raise( 'Indicá un dispositivo de salida para generar el PDF' ).
      ENDIF.
    ENDLOOP.

    IF is_params-to_server IS INITIAL AND is_params-to_mail IS INITIAL.
      lcx_error=>raise( 'Marcá al menos un destino (servidor o mail)' ).
    ENDIF.
    IF is_params-to_server = abap_true AND is_params-directory IS INITIAL.
      lcx_error=>raise( 'Indicá el directorio del servidor' ).
    ENDIF.
    IF is_params-to_mail = abap_true AND is_params-recipients IS INITIAL.
      lcx_error=>raise( 'Indicá al menos un destinatario de mail' ).
    ENDIF.
  ENDMETHOD.

  METHOD check_reports.
    DATA: ls_report TYPE ty_report,
          lx_error  TYPE REF TO lcx_error.

    LOOP AT is_params-reports INTO ls_report.
      TRY.
          ls_report-program = lcl_report=>program_of( ls_report-tcode ).
          lcl_report=>check_variant( ls_report ).
        CATCH lcx_error INTO lx_error.
          lcx_error=>raise( |Paso { ls_report-number }: { lx_error->mv_text }| ).
      ENDTRY.
      lcl_filter=>check_supported( ls_report ).
    ENDLOOP.
  ENDMETHOD.

  METHOD run.
    DATA: ls_report    TYPE ty_report,
          ls_done      TYPE ty_report_done,
          lt_done      TYPE ty_reports_done,
          lt_files     TYPE ty_files,
          lt_customers TYPE ty_customers,
          lv_count     TYPE i,
          lv_msg       TYPE string,
          lx_error     TYPE REF TO lcx_error.

*   Se valida también acá: en fondo no pasa por los chequeos de pantalla
    check_params( is_params ).
    IF is_params-simulate = abap_true.
      lcl_log=>add( 'SIMULACIÓN: no se graba en el servidor ni se envía mail' ).
    ENDIF.

*   Deudores creados en el rango: solo si algún reporte los usa
    READ TABLE is_params-reports TRANSPORTING NO FIELDS
      WITH KEY use_keys = abap_true.
    IF sy-subrc = 0.
      lt_customers = lcl_filter=>customers_created( is_params-date_range ).
      lv_count = lines( lt_customers ).
      lcl_log=>add( |Deudores creados en el rango (KNA1): { lv_count }| ).
    ENDIF.

*   1. Reportes, en orden
*   Si un reporte falla, se anota el error y se sigue con el próximo
    LOOP AT is_params-reports INTO ls_report.
      TRY.
          ls_done = run_report( is_params    = is_params
                                is_report    = ls_report
                                it_customers = lt_customers ).
        CATCH lcx_error INTO lx_error.
          CLEAR ls_done.
          ls_done-report = ls_report.
          ls_done-error  = lx_error->mv_text.
          lcl_log=>add( |  ERROR: { ls_done-error }| ).
      ENDTRY.
      IF ls_done-error IS NOT INITIAL.
        ls_done-status = |ERROR: { ls_done-error }|.
        lv_msg = |Paso { ls_report-number } ({ ls_report-tcode }): { ls_done-error }|.
        APPEND lv_msg TO rt_errors.
      ENDIF.
      APPEND LINES OF ls_done-files TO lt_files.
      APPEND ls_done TO lt_done.
    ENDLOOP.

    IF lt_files IS INITIAL AND rt_errors IS INITIAL.
      lcl_log=>add( 'Ningún reporte devolvió datos: no hay nada para entregar' ).
*     Opcional: un mail igual, para distinguir "sin novedades" de "no corrió"
      IF is_params-to_mail = abap_true AND is_params-mail_nodata = abap_true.
        lcl_output=>gv_simulate = is_params-simulate.
        TRY.
            send_mail_all( is_params = is_params
                           it_done   = lt_done
                           it_files  = lt_files ).
          CATCH lcx_error INTO lx_error.
            lcl_log=>add( |ERROR al enviar el mail: { lx_error->mv_text }| ).
            lv_msg = |Mail: { lx_error->mv_text }|.
            APPEND lv_msg TO rt_errors.
        ENDTRY.
      ENDIF.
      RETURN.
    ENDIF.

*   En simulación los destinos solo escriben en el log
    lcl_output=>gv_simulate = is_params-simulate.

*   2. Destinos: se entrega lo que haya. Cada destino por separado, así
*   un problema al grabar no impide el mail (y al revés). Con errores y
*   sin archivos igual sale el mail, para avisar.
    IF is_params-to_server = abap_true AND lt_files IS NOT INITIAL.
      TRY.
          lcl_output=>save_to_server( iv_directory = is_params-directory
                                      it_files     = lt_files ).
        CATCH lcx_error INTO lx_error.
          lcl_log=>add( |ERROR al grabar en el servidor: { lx_error->mv_text }| ).
          lv_msg = |Servidor: { lx_error->mv_text }|.
          APPEND lv_msg TO rt_errors.
      ENDTRY.
    ENDIF.
    IF is_params-to_mail = abap_true.
      TRY.
          IF is_params-mail_split = abap_true.
            send_mail_per_report( is_params = is_params
                                  it_done   = lt_done ).
          ELSE.
            send_mail_all( is_params = is_params
                           it_done   = lt_done
                           it_files  = lt_files ).
          ENDIF.
        CATCH lcx_error INTO lx_error.
          lcl_log=>add( |ERROR al enviar el mail: { lx_error->mv_text }| ).
          lv_msg = |Mail: { lx_error->mv_text }|.
          APPEND lv_msg TO rt_errors.
      ENDTRY.
    ENDIF.
  ENDMETHOD.

  METHOD run_report.
    DATA: lt_selection TYPE rsparams_tt,
          lt_filter    TYPE rsparams_tt,
          ls_file      TYPE ty_file,
          lv_base      TYPE string,
          lv_rows      TYPE i,
          lv_count     TYPE i,
          lv_not_alv   TYPE abap_bool,
          lx_error     TYPE REF TO lcx_error.

    rs_done-report = is_report.
*   El encabezado va antes: si el paso falla, el error queda debajo
    lcl_log=>add( |Paso { is_report-number }: { is_report-tcode }, variante "{ is_report-variant }"| ).
    rs_done-report-program = lcl_report=>program_of( is_report-tcode ).
    lcl_report=>check_variant( rs_done-report ).
    lcl_log=>add( |  Programa { rs_done-report-program }| ).

*   1. Filtros (se suman a la variante)
    IF is_report-use_keys = abap_true.
      IF it_customers IS INITIAL.
*       Sin deudores no se ejecuta: sin filtro listaría todos
        rs_done-status = 'No se ejecutó: no hay deudores creados en el rango'.
        lcl_log=>add( |  { rs_done-status }| ).
        RETURN.
      ENDIF.
      lt_filter = lcl_filter=>by_keys( is_report    = rs_done-report
                                       it_customers = it_customers ).
      APPEND LINES OF lt_filter TO lt_selection.
      lv_count = lines( it_customers ).
      lcl_log=>add( |  Filtro deudores: { lv_count }| ).
    ENDIF.
    IF is_report-use_date = abap_true.
      lt_filter = lcl_filter=>by_date( is_report = rs_done-report
                                       it_range  = is_params-date_range ).
      APPEND LINES OF lt_filter TO lt_selection.
      lcl_log=>add( '  Filtro fecha de modificación' ).
    ENDIF.

*   2. Archivos (un SUBMIT por formato)
    lv_base = file_base_name( rs_done-report ).

    IF is_report-want_pdf = abap_true.
      TRY.
          CLEAR ls_file.
          ls_file-name     = |{ lv_base }.pdf|.
          ls_file-bcs_type = 'PDF'.
          ls_file-content  = lcl_report=>pdf( is_report    = rs_done-report
                                              it_selection = lt_selection
                                              iv_printer   = is_params-printer ).
          IF ls_file-content IS NOT INITIAL.
            APPEND ls_file TO rs_done-files.
          ENDIF.
        CATCH lcx_error INTO lx_error.
          rs_done-error = |PDF: { lx_error->mv_text }|.
          lcl_log=>add( |  ERROR: { rs_done-error }| ).
      ENDTRY.
    ENDIF.

    IF is_report-want_xlsx = abap_true.
      TRY.
          CLEAR ls_file.
          ls_file-name     = |{ lv_base }.xlsx|.
          ls_file-bcs_type = 'BIN'.
          lcl_report=>xlsx( EXPORTING is_report    = rs_done-report
                                      it_selection = lt_selection
                            IMPORTING ev_content   = ls_file-content
                                      ev_rows      = lv_rows
                                      ev_not_alv   = lv_not_alv ).
          IF ls_file-content IS NOT INITIAL.
            APPEND ls_file TO rs_done-files.
          ENDIF.
          IF lv_not_alv = abap_true.
            lcl_log=>add( |  XLSX no disponible: { is_report-tcode } no es ALV (lista clásica)| ).
          ENDIF.
        CATCH lcx_error INTO lx_error.
          IF rs_done-error IS NOT INITIAL.
            rs_done-error = |{ rs_done-error }; |.
          ENDIF.
          rs_done-error = |{ rs_done-error }XLSX: { lx_error->mv_text }|.
          lcl_log=>add( |  ERROR: XLSX: { lx_error->mv_text }| ).
      ENDTRY.
    ENDIF.

*   XLSX pedido sobre una lista clásica: con PDF se avisa en el estado;
*   si era lo único pedido, es un error del paso (no "sin datos")
    IF lv_not_alv = abap_true AND rs_done-error IS INITIAL.
      IF rs_done-files IS INITIAL.
        rs_done-error = |XLSX no disponible: { is_report-tcode } no es ALV (lista clásica); marcá PDF|.
      ELSE.
        rs_done-status = 'PDF generado (sin XLSX: el reporte no es ALV)'.
        RETURN.
      ENDIF.
    ENDIF.

    IF rs_done-error IS NOT INITIAL.
      RETURN.                           "el estado lo pone RUN
    ELSEIF rs_done-files IS INITIAL.
      rs_done-status = 'Sin datos'.
      lcl_log=>add( '  Sin datos' ).
    ELSEIF is_report-want_xlsx = abap_true.
      rs_done-status = |{ lv_rows } filas|.
    ELSE.
      rs_done-status = 'PDF generado'.
    ENDIF.
  ENDMETHOD.

  METHOD file_base_name.
*   <paso>_<transacción>[_<variante>]_<fecha>_<hora>, solo con caracteres
*   seguros para un nombre de archivo (Windows y Unix)
    DATA lv_variant TYPE string.

    lv_variant = is_report-variant.
    CONDENSE lv_variant.
    IF lv_variant IS INITIAL.
      rv_name = |{ is_report-number }_{ is_report-tcode }_{ sy-datum }_{ sy-uzeit }|.
    ELSE.
      rv_name = |{ is_report-number }_{ is_report-tcode }_{ lv_variant }_{ sy-datum }_{ sy-uzeit }|.
    ENDIF.
    REPLACE ALL OCCURRENCES OF REGEX '[^A-Za-z0-9_-]' IN rv_name WITH '_'.
  ENDMETHOD.

  METHOD send_mail_all.
*   Un solo mail con los archivos de todos los reportes
    DATA lv_subject TYPE so_obj_des.

    lv_subject = |Reportes S_ALR { sy-sysid }/{ sy-mandt } - { sy-datum DATE = USER }|.
    LOOP AT it_done TRANSPORTING NO FIELDS WHERE error IS NOT INITIAL.
      lv_subject = |[ERROR] { lv_subject }|.
      EXIT.
    ENDLOOP.
    IF it_files IS INITIAL AND lv_subject(7) <> '[ERROR]'.
      lv_subject = |[SIN DATOS] { lv_subject }|.
    ENDIF.
    lcl_output=>send_mail( iv_subject    = lv_subject
                           iv_body_html  = mail_body( is_params = is_params
                                                      it_done   = it_done )
                           iv_sender     = is_params-sender
                           it_recipients = is_params-recipients
                           it_files      = it_files ).
  ENDMETHOD.

  METHOD send_mail_per_report.
*   Un mail por cada reporte que generó archivos, con solo sus adjuntos.
*   Un reporte con error manda su mail (con lo que haya), para avisar.
    DATA: ls_done    TYPE ty_report_done,
          lt_one     TYPE ty_reports_done,
          lv_subject TYPE so_obj_des.

    LOOP AT it_done INTO ls_done WHERE files IS NOT INITIAL OR error IS NOT INITIAL.
      CLEAR lt_one.
      APPEND ls_done TO lt_one.
      lv_subject = |Reporte { ls_done-report-tcode } - { sy-datum DATE = USER }|.
      IF ls_done-error IS NOT INITIAL.
        lv_subject = |[ERROR] { lv_subject }|.
      ENDIF.
      lcl_output=>send_mail( iv_subject    = lv_subject
                             iv_body_html  = mail_body( is_params = is_params
                                                        it_done   = lt_one )
                             iv_sender     = is_params-sender
                             it_recipients = is_params-recipients
                             it_files      = ls_done-files ).
    ENDLOOP.
  ENDMETHOD.

  METHOD mail_body.
    DATA: ls_done   TYPE ty_report_done,
          ls_range  LIKE LINE OF is_params-date_range,
          lv_rows   TYPE string,
          lv_status TYPE string,
          lv_errors TYPE i,
          lv_note   TYPE string,
          lv_dates  TYPE string.

    READ TABLE is_params-date_range INTO ls_range INDEX 1.
    IF sy-subrc = 0.
      lv_dates = |{ ls_range-low DATE = USER }|.
      IF ls_range-high IS NOT INITIAL.
        lv_dates = |{ lv_dates } al { ls_range-high DATE = USER }|.
      ENDIF.
    ENDIF.

    LOOP AT it_done INTO ls_done.
      lv_status = ls_done-status.
      IF ls_done-error IS NOT INITIAL.
        lv_status = |<span style="color:#c00">{ ls_done-status }</span>|.
        lv_errors = lv_errors + 1.
      ENDIF.
      lv_rows = lv_rows &&
        |<tr><td>{ ls_done-report-number }</td><td>{ ls_done-report-tcode }</td>| &&
        |<td>{ ls_done-report-variant }</td><td>{ lv_status }</td></tr>|.
    ENDLOOP.

    IF lv_errors > 0.
      lv_note = |<p style="color:#c00"><b>Atención: { lv_errors } reporte(s) terminaron con error.| &&
                | Se adjunta lo que se pudo generar.</b></p>|.
    ENDIF.
    LOOP AT it_done TRANSPORTING NO FIELDS WHERE files IS NOT INITIAL OR error IS NOT INITIAL.
      EXIT.
    ENDLOOP.
    IF sy-subrc <> 0.
      lv_note = |<p><b>Sin datos en el período: no hay archivos adjuntos.</b></p>|.
    ENDIF.

    rv_html =
      |<html><body style="font-family:Arial,sans-serif;font-size:13px">| &&
      lv_note &&
      |<p>Se adjuntan los reportes.</p>| &&
      |<p>Sistema { sy-sysid } / mandante { sy-mandt }<br>| &&
      |Rango: { lv_dates }<br>| &&
      |Fecha de ejecución: { sy-datum DATE = USER } { sy-uzeit TIME = USER }</p>| &&
      |<table border="1" cellpadding="4" style="border-collapse:collapse;font-size:13px">| &&
      |<tr><th>Paso</th><th>Transacción</th><th>Variante</th><th>Resultado</th></tr>| &&
      lv_rows &&
      |</table>| &&
      |<p style="color:#888">Generado por ZSALR_REPORT_EXPORT</p>| &&
      |</body></html>|.
  ENDMETHOD.
ENDCLASS.

*----------------------------------------------------------------------*
* Eventos
*----------------------------------------------------------------------*
INITIALIZATION.
  lcl_screen=>set_labels( ).
  lcl_screen=>default_directory( ).

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_var1.
  lcl_screen=>f4_variant( iv_tcode_field = 'P_TC1' iv_var_field = 'P_VAR1' ).

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_var2.
  lcl_screen=>f4_variant( iv_tcode_field = 'P_TC2' iv_var_field = 'P_VAR2' ).

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_var3.
  lcl_screen=>f4_variant( iv_tcode_field = 'P_TC3' iv_var_field = 'P_VAR3' ).

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_var4.
  lcl_screen=>f4_variant( iv_tcode_field = 'P_TC4' iv_var_field = 'P_VAR4' ).

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_var5.
  lcl_screen=>f4_variant( iv_tcode_field = 'P_TC5' iv_var_field = 'P_VAR5' ).

AT SELECTION-SCREEN.
* Al ejecutar (F8), en fondo (F9), imprimir o guardar la variante;
* no en cada Enter
  IF sy-ucomm = 'ONLI' OR sy-ucomm = 'SJOB' OR sy-ucomm = 'PRIN' OR sy-ucomm = 'SPOS'.
    lcl_screen=>validate( ).
  ENDIF.

START-OF-SELECTION.
  lcl_app=>main( ).
