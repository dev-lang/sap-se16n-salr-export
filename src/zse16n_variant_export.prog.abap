*&---------------------------------------------------------------------*
*& Report ZSE16N_VARIANT_EXPORT  (v4)
*&---------------------------------------------------------------------*
*& Ejecuta una serie de pasos SE16N (tabla + variante guardada) y genera
*& PDF y XLSX con la propia SE16N, para que salgan igual que exportando
*& desde SAP GUI. Sale en un solo mail, o uno por paso (P_SPLIT).
*&
*& Cada paso, además de su variante, puede filtrar por:
*&   - "Creado el" (ERDAT) con el rango de la pantalla (S_ERDAT)
*&   - los deudores (KUNNR) que devolvió un paso anterior
*& Ejemplo: 1) KNA1 por fecha  2) KNAT con los deudores del paso 1
*&          3) KNB1 por fecha
*&
*& Flujo (ver LCL_APP=>RUN):
*&   1. Lee la variante (SE16N_LT / SE16N_LTD)          -> LCL_SE16N
*&   2. Suma los filtros del paso                       -> LCL_FILTER
*&   3. Ejecuta SE16N_INTERFACE: datos + catálogo       -> LCL_SE16N
*&   4. Arma los archivos con los mismos motores que la -> LCL_FORMAT
*&      grilla de SE16N: XLSX (CL_SALV_BS_TT_UTIL) y PDF
*&      (lista ALV a spool, como "Imprimir")
*&   5. Los entrega (AL11; un mail o uno por paso)     -> LCL_OUTPUT
*&
*& Cómo extender:
*&   - Otro formato : un método en LCL_FORMAT + un bloque en
*&                    LCL_APP=>BUILD_FILES (agrega una fila a TY_FILES).
*&   - Otro destino : un método en LCL_OUTPUT que reciba TY_FILES + una
*&                    llamada en LCL_APP=>RUN.
*&   - Otro filtro  : un método en LCL_FILTER + un campo en TY_STEP.
*&   - Más pasos    : una línea más en la pantalla y en GET_PARAMS.
*&
*& Todo lo que depende de internos de SE16N está en LCL_SE16N.
*& Pensado para fondo (SM36). En diálogo solo genera el XLSX.
*& Compatible con SAP_BASIS 731 (sin sintaxis 7.40).
*&---------------------------------------------------------------------*
REPORT zse16n_variant_export LINE-SIZE 255 NO STANDARD PAGE HEADING.

*----------------------------------------------------------------------*
* Tipos compartidos
*----------------------------------------------------------------------*
TYPES ty_addresses     TYPE STANDARD TABLE OF ad_smtpadr   WITH DEFAULT KEY.
TYPES ty_selection     TYPE STANDARD TABLE OF se16n_seltab WITH DEFAULT KEY.
TYPES ty_output_fields TYPE STANDARD TABLE OF se16n_output WITH DEFAULT KEY.

TYPES ty_date_range    TYPE RANGE OF sydatum.

* Un paso: tabla + variante SE16N + filtros adicionales
TYPES: BEGIN OF ty_step,
         number    TYPE i,
         tab       TYPE tabname,
         variant   TYPE se16n_lt-name,
         use_date  TYPE abap_bool,        "filtra "Creado el" con S_ERDAT
         keys_from TYPE i,                "deudores del paso N (0 = no)
       END OF ty_step.
TYPES ty_steps TYPE STANDARD TABLE OF ty_step WITH DEFAULT KEY.

* Parámetros de una ejecución (copia de la pantalla de selección)
TYPES: BEGIN OF ty_params,
         steps      TYPE ty_steps,
         date_range TYPE ty_date_range,
         max_rows   TYPE sytabix,
         want_pdf   TYPE abap_bool,
         want_xlsx  TYPE abap_bool,
         printer    TYPE rspopname,
         to_server  TYPE abap_bool,
         directory  TYPE string,
         to_mail    TYPE abap_bool,
         mail_split TYPE abap_bool,       "un mail por paso
         mail_nodata TYPE abap_bool,      "mail aunque no haya datos
         simulate   TYPE abap_bool,       "no graba ni envía: solo el log
         sender     TYPE ad_smtpadr,
         recipients TYPE ty_addresses,
       END OF ty_params.

* Variante SE16N ya traducida a lo que espera SE16N_INTERFACE
TYPES: BEGIN OF ty_variant,
         tab           TYPE tabname,
         name          TYPE se16n_lt-name,
         uname         TYPE se16n_lt-uname,
         selection     TYPE ty_selection,
         output_fields TYPE ty_output_fields,
*        Ajustes globales de SE16N guardados en la variante (filas GD-*)
         max_lines     TYPE sytabix,        "GD-MAX_LINES (0 = no guardado)
         no_txt        TYPE char1,          "GD-NO_TXT
         no_convexit   TYPE char1,          "GD-NO_CONVEXIT
         tech_names    TYPE char1,          "GD-TECH_NAMES
         scroll        TYPE char1,          "GD-SCROLL
         alv_layout    TYPE slis_vari,      "GD-VARIANT (layout ALV)
       END OF ty_variant.

* Resultado de ejecutar SE16N
TYPES: BEGIN OF ty_result,
         row_count TYPE sytabix,
         max_rows  TYPE sytabix,        "máximo con el que se ejecutó
         at_limit  TYPE abap_bool,      "llegó al máximo: puede faltar algo
         data      TYPE REF TO data,    "tabla de datos (E_DREF)
         fieldcat  TYPE lvc_t_fcat,     "catálogo que armó SE16N
       END OF ty_result.

* Archivo generado: lo producen los formatos, lo consumen los destinos
TYPES: BEGIN OF ty_file,
         name     TYPE string,          "con extensión
         bcs_type TYPE so_obj_tp,       "tipo de adjunto para CL_BCS
         content  TYPE xstring,
       END OF ty_file.
TYPES ty_files TYPE STANDARD TABLE OF ty_file WITH DEFAULT KEY.

* Lo que dejó cada paso (lo usan los pasos siguientes y el mail)
TYPES: BEGIN OF ty_step_done,
         step    TYPE ty_step,
         variant TYPE ty_variant,
         result  TYPE ty_result,
         skipped TYPE string,             "motivo si no se ejecutó
         error   TYPE string,             "error del paso (los demás siguen)
         files   TYPE ty_files,           "archivos generados del paso
       END OF ty_step_done.
TYPES ty_steps_done TYPE STANDARD TABLE OF ty_step_done WITH DEFAULT KEY.


*----------------------------------------------------------------------*
* Pantalla de selección
*----------------------------------------------------------------------*
DATA: gv_mail TYPE ad_smtpadr,           "solo para tipar S_MAIL
      gv_date TYPE sydatum.              "solo para tipar S_ERDAT

* Pasos: una línea por paso. Columnas: tabla, variante SE16N, filtra
* "Creado el", toma los deudores del paso N (0 = no)
SELECTION-SCREEN BEGIN OF BLOCK b1 WITH FRAME TITLE t_b01.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7)   c_hstep.
SELECTION-SCREEN COMMENT 9(10)  c_htab.
SELECTION-SCREEN COMMENT 21(15) c_hvar.
SELECTION-SCREEN COMMENT 38(10) c_hdat.
SELECTION-SCREEN COMMENT 50(18) c_href.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_step1.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tab1 TYPE tabname VISIBLE LENGTH 10 DEFAULT 'KNA1'.
SELECTION-SCREEN POSITION 21.
PARAMETERS p_var1 TYPE se16n_lt-name DEFAULT 'REPORTE KNA1'.
SELECTION-SCREEN POSITION 41.
PARAMETERS p_dat1 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN POSITION 55.
PARAMETERS p_ref1 TYPE n LENGTH 1.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_step2.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tab2 TYPE tabname VISIBLE LENGTH 10 DEFAULT 'KNAT'.
SELECTION-SCREEN POSITION 21.
PARAMETERS p_var2 TYPE se16n_lt-name DEFAULT 'REPORTE KNAT'.
SELECTION-SCREEN POSITION 41.
PARAMETERS p_dat2 AS CHECKBOX.
SELECTION-SCREEN POSITION 55.
PARAMETERS p_ref2 TYPE n LENGTH 1 DEFAULT '1'.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_step3.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tab3 TYPE tabname VISIBLE LENGTH 10 DEFAULT 'KNB1'.
SELECTION-SCREEN POSITION 21.
PARAMETERS p_var3 TYPE se16n_lt-name DEFAULT 'REPORTE KNB1'.
SELECTION-SCREEN POSITION 41.
PARAMETERS p_dat3 AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN POSITION 55.
PARAMETERS p_ref3 TYPE n LENGTH 1.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_step4.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tab4 TYPE tabname VISIBLE LENGTH 10.
SELECTION-SCREEN POSITION 21.
PARAMETERS p_var4 TYPE se16n_lt-name.
SELECTION-SCREEN POSITION 41.
PARAMETERS p_dat4 AS CHECKBOX.
SELECTION-SCREEN POSITION 55.
PARAMETERS p_ref4 TYPE n LENGTH 1.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(7) c_step5.
SELECTION-SCREEN POSITION 9.
PARAMETERS p_tab5 TYPE tabname VISIBLE LENGTH 10.
SELECTION-SCREEN POSITION 21.
PARAMETERS p_var5 TYPE se16n_lt-name.
SELECTION-SCREEN POSITION 41.
PARAMETERS p_dat5 AS CHECKBOX.
SELECTION-SCREEN POSITION 55.
PARAMETERS p_ref5 TYPE n LENGTH 1.
SELECTION-SCREEN END OF LINE.
* Ayuda de la grilla
SELECTION-SCREEN COMMENT /1(79) c_hlp1.
SELECTION-SCREEN COMMENT /1(79) c_hlp2.
SELECTION-SCREEN COMMENT /1(79) c_hlp3.
SELECTION-SCREEN SKIP.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(30) c_lerd FOR FIELD s_erdat.
SELECTION-SCREEN POSITION 33.
SELECT-OPTIONS s_erdat FOR gv_date.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN COMMENT /1(79) c_herd.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(30) c_lmax FOR FIELD p_max.
SELECTION-SCREEN POSITION 33.
PARAMETERS p_max TYPE sytabix DEFAULT 500.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN COMMENT /1(79) c_hmax.
SELECTION-SCREEN END OF BLOCK b1.

* Archivos a generar
SELECTION-SCREEN BEGIN OF BLOCK b2 WITH FRAME TITLE t_b02.
SELECTION-SCREEN BEGIN OF LINE.
PARAMETERS p_pdf AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN COMMENT 3(60) c_lpdf FOR FIELD p_pdf.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
PARAMETERS p_xlsx AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN COMMENT 3(60) c_lxlsx FOR FIELD p_xlsx.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(30) c_ldest FOR FIELD p_dest.
SELECTION-SCREEN POSITION 33.
PARAMETERS p_dest TYPE rspopname DEFAULT 'ZPDF'.
SELECTION-SCREEN END OF LINE.
SELECTION-SCREEN COMMENT /1(79) c_hpdf.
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

    WRITE / 'ZSE16N_VARIANT_EXPORT'.
    ULINE.
    LOOP AT gt_lines INTO lv_line.
      WRITE / lv_line.
    ENDLOOP.
  ENDMETHOD.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_SE16N: todo lo que depende de SE16N (variante, ejecución, catálogo)
*----------------------------------------------------------------------*
CLASS lcl_se16n DEFINITION.
  PUBLIC SECTION.
*   Autorización de visualización de la tabla (S_TABU_DIS / S_TABU_NAM)
    CLASS-METHODS check_table
      IMPORTING iv_tab TYPE tabname
      RAISING   lcx_error.

    CLASS-METHODS read_variant
      IMPORTING iv_tab            TYPE tabname
                iv_name           TYPE se16n_lt-name
                iv_user           TYPE se16n_lt-uname
      RETURNING VALUE(rs_variant) TYPE ty_variant
      RAISING   lcx_error.

*   Ejecuta SE16N sin mostrar nada y devuelve sus datos y su catálogo
*   de campos (completado como lo hace la grilla de SE16N en pantalla)
    CLASS-METHODS execute
      IMPORTING is_variant       TYPE ty_variant
                iv_max_rows      TYPE sytabix
      RETURNING VALUE(rs_result) TYPE ty_result
      RAISING   lcx_error.

  PRIVATE SECTION.
*   OPTIO = 'MA' en SE16N_LTD: campo NO marcado como salida (LSE16NF60)
    CONSTANTS gc_not_output TYPE se16n_ltd-optio VALUE 'MA'.

    TYPES ty_details TYPE STANDARD TABLE OF se16n_ltd WITH DEFAULT KEY.

    CLASS-METHODS selection_of
      IMPORTING it_details          TYPE ty_details
      RETURNING VALUE(rt_selection) TYPE ty_selection.

    CLASS-METHODS apply_settings
      IMPORTING it_details TYPE ty_details
      CHANGING  cs_variant TYPE ty_variant.

    CLASS-METHODS output_fields_of
      IMPORTING iv_tab           TYPE tabname
                it_details       TYPE ty_details
      RETURNING VALUE(rt_fields) TYPE ty_output_fields
      RAISING   lcx_error.

    CLASS-METHODS read_fieldcat
      RETURNING VALUE(rt_fieldcat) TYPE lvc_t_fcat.

    CLASS-METHODS complete_fieldcat
      IMPORTING iv_tab      TYPE tabname
      CHANGING  ct_fieldcat TYPE lvc_t_fcat.
ENDCLASS.

CLASS lcl_se16n IMPLEMENTATION.
  METHOD check_table.
    CALL FUNCTION 'VIEW_AUTHORITY_CHECK'
      EXPORTING
        view_action                = 'S'
        view_name                  = iv_tab
        no_warning_for_clientindep = 'X'
      EXCEPTIONS
        table_not_found            = 1
        OTHERS                     = 2.
    IF sy-subrc = 1.
      lcx_error=>raise( |La tabla { iv_tab } no existe| ).
    ELSEIF sy-subrc <> 0.
      lcx_error=>raise( |Sin autorización para visualizar la tabla { iv_tab }| ).
    ENDIF.
  ENDMETHOD.

  METHOD read_variant.
    DATA: lt_headers TYPE STANDARD TABLE OF se16n_lt,
          ls_header  TYPE se16n_lt,
          lt_details TYPE ty_details.

    IF iv_user IS INITIAL.
      SELECT * FROM se16n_lt INTO TABLE lt_headers
        WHERE tab = iv_tab AND name = iv_name.
    ELSE.
      SELECT * FROM se16n_lt INTO TABLE lt_headers
        WHERE tab = iv_tab AND name = iv_name AND uname = iv_user.
    ENDIF.
    IF lt_headers IS INITIAL.
      lcx_error=>raise( |No existe la variante SE16N { iv_name } para la tabla { iv_tab }| ).
    ENDIF.

*   Varias con el mismo nombre (de distintos usuarios): prioriza la del
*   usuario que ejecuta; si no, la primera por orden de usuario.
    SORT lt_headers BY uname.
    READ TABLE lt_headers INTO ls_header WITH KEY uname = sy-uname.
    IF sy-subrc <> 0.
      READ TABLE lt_headers INTO ls_header INDEX 1.
    ENDIF.
    IF lines( lt_headers ) > 1.
      lcl_log=>add( |Aviso: hay varias variantes { iv_name }; se usa la de { ls_header-uname }| ).
    ENDIF.

    SELECT * FROM se16n_ltd INTO TABLE lt_details
      WHERE guid = ls_header-guid.
    SORT lt_details BY field counter.

    rs_variant-tab           = iv_tab.
    rs_variant-name          = ls_header-name.
    rs_variant-uname         = ls_header-uname.
    rs_variant-selection     = selection_of( lt_details ).
    rs_variant-output_fields = output_fields_of( iv_tab     = iv_tab
                                                 it_details = lt_details ).
    apply_settings( EXPORTING it_details = lt_details
                    CHANGING  cs_variant = rs_variant ).
  ENDMETHOD.

  METHOD selection_of.
*   Criterios de selección: tal cual los guardó SE16N. Se saltean las
*   filas GD-* (ajustes globales, no son campos de la tabla) y las filas
*   vacías (SE16N guarda "I EQ" sin valor para campos sin criterio).
    DATA: ls_detail TYPE se16n_ltd,
          ls_sel    TYPE se16n_seltab.

    LOOP AT it_details INTO ls_detail WHERE optio <> gc_not_output.
      IF ls_detail-field CP 'GD-*'.
        CONTINUE.
      ENDIF.
      IF ls_detail-low IS INITIAL AND ls_detail-high IS INITIAL
         AND ( ls_detail-optio IS INITIAL OR ls_detail-optio = 'EQ' ).
        CONTINUE.
      ENDIF.
      CLEAR ls_sel.
      ls_sel-field  = ls_detail-field.
      ls_sel-sign   = ls_detail-sign.
      ls_sel-option = ls_detail-optio.
      ls_sel-low    = ls_detail-low.
      ls_sel-high   = ls_detail-high.
      APPEND ls_sel TO rt_selection.
    ENDLOOP.
  ENDMETHOD.

  METHOD apply_settings.
*   Ajustes globales que SE16N guarda en la variante como filas GD-*.
*   Solo se usan los que tienen parámetro en SE16N_INTERFACE.
    DATA ls_detail TYPE se16n_ltd.

    LOOP AT it_details INTO ls_detail WHERE field CP 'GD-*'.
      CASE ls_detail-field.
        WHEN 'GD-MAX_LINES'.
          IF ls_detail-low CO ' 0123456789' AND ls_detail-low IS NOT INITIAL.
            cs_variant-max_lines = ls_detail-low.
          ENDIF.
        WHEN 'GD-NO_TXT'.
          cs_variant-no_txt = ls_detail-low.
        WHEN 'GD-NO_CONVEXIT'.
          cs_variant-no_convexit = ls_detail-low.
        WHEN 'GD-TECH_NAMES'.
          cs_variant-tech_names = ls_detail-low.
        WHEN 'GD-SCROLL'.
          cs_variant-scroll = ls_detail-low.
        WHEN 'GD-VARIANT'.
          cs_variant-alv_layout = ls_detail-low.
      ENDCASE.
    ENDLOOP.
  ENDMETHOD.

  METHOD output_fields_of.
*   Campos de salida: todos los de la tabla que no estén desmarcados
    DATA: lt_dfies TYPE STANDARD TABLE OF dfies,
          ls_dfies TYPE dfies,
          ls_field TYPE se16n_output.

    CALL FUNCTION 'DDIF_FIELDINFO_GET'
      EXPORTING
        tabname        = iv_tab
        langu          = sy-langu
      TABLES
        dfies_tab      = lt_dfies
      EXCEPTIONS
        not_found      = 1
        internal_error = 2
        OTHERS         = 3.
    IF sy-subrc <> 0.
      lcx_error=>raise( |No se pudo leer la estructura de la tabla { iv_tab }| ).
    ENDIF.

    LOOP AT lt_dfies INTO ls_dfies.
      IF ls_dfies-fieldname(1) = '.'.
        CONTINUE.                       ".INCLUDE y similares
      ENDIF.
      READ TABLE it_details TRANSPORTING NO FIELDS
        WITH KEY field = ls_dfies-fieldname optio = gc_not_output.
      IF sy-subrc = 0.
        CONTINUE.                       "desmarcado en la variante
      ENDIF.
      CLEAR ls_field.
      ls_field-field = ls_dfies-fieldname.
      APPEND ls_field TO rt_fields.
    ENDLOOP.

    IF rt_fields IS INITIAL.
      lcx_error=>raise( 'La variante no tiene campos de salida' ).
    ENDIF.
  ENDMETHOD.

  METHOD execute.
    DATA: lt_selection TYPE ty_selection,
          lt_fields    TYPE ty_output_fields,
          lv_max_rows  TYPE sytabix.

*   Los parámetros TABLES necesitan tablas modificables
    lt_selection = is_variant-selection.
    lt_fields    = is_variant-output_fields.

*   Máximo de registros: el guardado en la variante manda; si no hay,
*   el de la pantalla de selección (igual que en SE16N)
    IF is_variant-max_lines > 0.
      lv_max_rows = is_variant-max_lines.
    ELSE.
      lv_max_rows = iv_max_rows.
    ENDIF.

*   I_DISPLAY vacío: SE16N no muestra nada y devuelve los datos en E_DREF
    CALL FUNCTION 'SE16N_INTERFACE'
      EXPORTING
        i_tab            = is_variant-tab
        i_max_lines      = lv_max_rows
        i_display        = space
        i_no_txt         = is_variant-no_txt
        i_no_convexit    = is_variant-no_convexit
        i_tech_names     = is_variant-tech_names
        i_scroll         = is_variant-scroll
        i_variant        = is_variant-alv_layout
      IMPORTING
        e_line_nr        = rs_result-row_count
        e_dref           = rs_result-data
      TABLES
        it_selfields     = lt_selection
        it_output_fields = lt_fields
      EXCEPTIONS
        no_values        = 1
        OTHERS           = 2.
    IF sy-subrc > 1.
      lcx_error=>raise( 'Error al ejecutar SE16N_INTERFACE' ).
    ENDIF.
    IF sy-subrc = 1 OR rs_result-row_count = 0.
      CLEAR rs_result.                  "sin registros: nada que exportar
      RETURN.
    ENDIF.

*   Si trajo tantos registros como el máximo, puede haber más
    rs_result-max_rows = lv_max_rows.
    IF lv_max_rows > 0 AND rs_result-row_count >= lv_max_rows.
      rs_result-at_limit = abap_true.
    ENDIF.

    rs_result-fieldcat = read_fieldcat( ).
    complete_fieldcat( EXPORTING iv_tab      = is_variant-tab
                       CHANGING  ct_fieldcat = rs_result-fieldcat ).
  ENDMETHOD.

  METHOD read_fieldcat.
*   Catálogo de campos tal como lo armó SE16N. Es una variable global
*   del grupo de funciones SE16N, no una interfaz liberada: un cambio de
*   SP puede renombrarla o cambiarle el tipo. Por eso se lee de forma
*   genérica y, si no se puede, se devuelve vacío (sin dump).
    CONSTANTS lc_global TYPE string VALUE '(SAPLSE16N)GT_FIELDCAT'.

    DATA: lo_type TYPE REF TO cl_abap_typedescr,
          ls_fcat TYPE lvc_s_fcat.
    FIELD-SYMBOLS: <lv_any>  TYPE any,
                   <lt_any>  TYPE ANY TABLE,
                   <ls_line> TYPE any.

    ASSIGN (lc_global) TO <lv_any>.
    IF sy-subrc <> 0.
      RETURN.
    ENDIF.
    lo_type = cl_abap_typedescr=>describe_by_data( <lv_any> ).
    IF lo_type->kind <> cl_abap_typedescr=>kind_table.
      RETURN.
    ENDIF.

    ASSIGN <lv_any> TO <lt_any>.
    LOOP AT <lt_any> ASSIGNING <ls_line>.
      CLEAR ls_fcat.
      MOVE-CORRESPONDING <ls_line> TO ls_fcat.
      APPEND ls_fcat TO rt_fieldcat.
    ENDLOOP.
  ENDMETHOD.

  METHOD complete_fieldcat.
*   La grilla de SE16N completa el catálogo desde el diccionario antes de
*   mostrarlo, y en fondo SE16N lo deja incompleto (textos distintos, sin
*   decimales). Se completa igual que la grilla, con el catálogo estándar
*   de la tabla (LVC_FIELDCATALOG_MERGE):
*   - textos: siempre los del diccionario
*   - datos técnicos (tipo, decimales, etc.): solo si vienen vacíos
*   - lo propio de SE16N (columnas visibles, orden, colores) se conserva
*   - mandante oculto, como en la grilla
    DATA: lt_ddic TYPE lvc_t_fcat,
          ls_ddic TYPE lvc_s_fcat,
          lv_tab  TYPE dd02l-tabname.
    FIELD-SYMBOLS <ls_fcat> TYPE lvc_s_fcat.

    lv_tab = iv_tab.
    CALL FUNCTION 'LVC_FIELDCATALOG_MERGE'
      EXPORTING
        i_structure_name       = lv_tab
      CHANGING
        ct_fieldcat            = lt_ddic
      EXCEPTIONS
        inconsistent_interface = 1
        program_error          = 2
        OTHERS                 = 3.
    IF sy-subrc <> 0.
      RETURN.
    ENDIF.

    LOOP AT ct_fieldcat ASSIGNING <ls_fcat>.
      READ TABLE lt_ddic INTO ls_ddic WITH KEY fieldname = <ls_fcat>-fieldname.
      IF sy-subrc <> 0.
        CONTINUE.                       "campo propio de SE16N
      ENDIF.

      IF ls_ddic-datatype = 'CLNT'.
        <ls_fcat>-no_out = abap_true.   "la grilla no muestra el mandante
      ENDIF.

      <ls_fcat>-reptext   = ls_ddic-reptext.
      <ls_fcat>-scrtext_s = ls_ddic-scrtext_s.
      <ls_fcat>-scrtext_m = ls_ddic-scrtext_m.
      <ls_fcat>-scrtext_l = ls_ddic-scrtext_l.

      IF <ls_fcat>-datatype IS INITIAL.
        <ls_fcat>-datatype = ls_ddic-datatype.
      ENDIF.
      IF <ls_fcat>-inttype IS INITIAL.
        <ls_fcat>-inttype = ls_ddic-inttype.
      ENDIF.
      IF <ls_fcat>-intlen IS INITIAL.
        <ls_fcat>-intlen = ls_ddic-intlen.
      ENDIF.
      IF <ls_fcat>-decimals IS INITIAL.
        <ls_fcat>-decimals = ls_ddic-decimals.
      ENDIF.
      IF <ls_fcat>-domname IS INITIAL.
        <ls_fcat>-domname = ls_ddic-domname.
      ENDIF.
      IF <ls_fcat>-rollname IS INITIAL.
        <ls_fcat>-rollname = ls_ddic-rollname.
      ENDIF.
      IF <ls_fcat>-convexit IS INITIAL.
        <ls_fcat>-convexit = ls_ddic-convexit.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_FILTER: filtros que se suman a la variante de un paso. Devuelven
* criterios para SE16N_INTERFACE con los valores en formato interno
* (fecha AAAAMMDD, deudor con ceros), porque la interfaz no convierte.
*----------------------------------------------------------------------*
CLASS lcl_filter DEFINITION.
  PUBLIC SECTION.
*   Campos que usan los filtros (KNA1, KNB1 y KNAT los tienen)
    CONSTANTS: gc_date_field TYPE fieldname VALUE 'ERDAT',
               gc_key_field  TYPE fieldname VALUE 'KUNNR'.

*   "Creado el": el rango de la pantalla
    CLASS-METHODS by_date
      IMPORTING iv_tab              TYPE tabname
                it_range            TYPE ty_date_range
      RETURNING VALUE(rt_selection) TYPE ty_selection
      RAISING   lcx_error.

*   Deudores que devolvió otro paso (uno por criterio, I EQ)
    CLASS-METHODS by_keys
      IMPORTING iv_tab              TYPE tabname
                is_source           TYPE ty_result
      RETURNING VALUE(rt_selection) TYPE ty_selection
      RAISING   lcx_error.

*   La tabla tiene el campo (para validar antes de ejecutar)
    CLASS-METHODS check_field
      IMPORTING iv_tab   TYPE tabname
                iv_field TYPE fieldname
      RAISING   lcx_error.
ENDCLASS.

CLASS lcl_filter IMPLEMENTATION.
  METHOD by_date.
    DATA: ls_range LIKE LINE OF it_range,
          ls_sel   TYPE se16n_seltab.

    check_field( iv_tab = iv_tab iv_field = gc_date_field ).

    LOOP AT it_range INTO ls_range.
      CLEAR ls_sel.
      ls_sel-field  = gc_date_field.
      ls_sel-sign   = ls_range-sign.
      ls_sel-option = ls_range-option.
*     SE16N_INTERFACE no convierte: los valores van en formato interno
      IF ls_range-low IS NOT INITIAL.
        ls_sel-low = ls_range-low.
      ENDIF.
      IF ls_range-high IS NOT INITIAL.
        ls_sel-high = ls_range-high.
      ENDIF.
      APPEND ls_sel TO rt_selection.
    ENDLOOP.
  ENDMETHOD.

  METHOD by_keys.
    DATA: lt_keys TYPE SORTED TABLE OF se16n_seltab-low WITH UNIQUE KEY table_line,
          lv_key  TYPE se16n_seltab-low,
          ls_sel  TYPE se16n_seltab.
    FIELD-SYMBOLS: <lt_data>  TYPE STANDARD TABLE,
                   <ls_row>   TYPE any,
                   <lv_value> TYPE any.

    check_field( iv_tab = iv_tab iv_field = gc_key_field ).

    ASSIGN is_source-data->* TO <lt_data>.
    LOOP AT <lt_data> ASSIGNING <ls_row>.
      ASSIGN COMPONENT gc_key_field OF STRUCTURE <ls_row> TO <lv_value>.
      IF sy-subrc <> 0.
        lcx_error=>raise( |El paso de origen no tiene el campo { gc_key_field }| ).
      ENDIF.
*     Formato interno (con ceros a la izquierda): SE16N_INTERFACE no
*     aplica la conversion ALPHA a los valores que recibe
      lv_key = <lv_value>.
      INSERT lv_key INTO TABLE lt_keys.
    ENDLOOP.

    LOOP AT lt_keys INTO lv_key.
      CLEAR ls_sel.
      ls_sel-field  = gc_key_field.
      ls_sel-sign   = 'I'.
      ls_sel-option = 'EQ'.
      ls_sel-low    = lv_key.
      APPEND ls_sel TO rt_selection.
    ENDLOOP.
  ENDMETHOD.

  METHOD check_field.
    DATA lv_field TYPE fieldname.

    SELECT SINGLE fieldname FROM dd03l INTO lv_field
      WHERE tabname   = iv_tab
        AND fieldname = iv_field
        AND as4local  = 'A'.
    IF sy-subrc <> 0.
      lcx_error=>raise( |La tabla { iv_tab } no tiene el campo { iv_field }| ).
    ENDIF.
  ENDMETHOD.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_FORMAT: convierte el resultado de SE16N en el contenido de un
* archivo. Un método por formato.
*----------------------------------------------------------------------*
CLASS lcl_format DEFINITION.
  PUBLIC SECTION.
*   XLSX: mismo motor que "Exportar > Hoja de cálculo > XLSX" de la
*   grilla (CL_SALV_BS_TT_UTIL) con el catálogo de SE16N
    CLASS-METHODS xlsx
      IMPORTING is_result         TYPE ty_result
      RETURNING VALUE(rv_content) TYPE xstring
      RAISING   lcx_error.

*   PDF: mismo camino que "Imprimir" de la grilla (lista ALV a spool) y
*   conversión del spool. Solo en fondo.
    CLASS-METHODS pdf
      IMPORTING is_result         TYPE ty_result
                iv_printer        TYPE rspopname
                iv_title          TYPE csequence
      RETURNING VALUE(rv_content) TYPE xstring
      RAISING   lcx_error.

  PRIVATE SECTION.
    CLASS-METHODS print_to_spool
      IMPORTING is_result          TYPE ty_result
                iv_printer         TYPE rspopname
                iv_title           TYPE csequence
      RETURNING VALUE(rv_spool_id) TYPE rspoid
      RAISING   lcx_error.

*   Encabezados como los imprime la grilla de SE16N
    CLASS-METHODS print_fieldcat
      IMPORTING is_result          TYPE ty_result
      RETURNING VALUE(rt_fieldcat) TYPE lvc_t_fcat.

    CLASS-METHODS spool_to_pdf
      IMPORTING iv_spool_id       TYPE rspoid
      RETURNING VALUE(rv_content) TYPE xstring
      RAISING   lcx_error.
ENDCLASS.

CLASS lcl_format IMPLEMENTATION.
  METHOD xlsx.
    DATA: lo_table    TYPE REF TO cl_salv_ex_result_data_table,
          lt_fieldcat TYPE lvc_t_fcat,
          lx_root     TYPE REF TO cx_root,
          lv_error    TYPE string.
    FIELD-SYMBOLS <ls_fcat> TYPE lvc_s_fcat.

    IF is_result-data IS NOT BOUND.
      lcx_error=>raise( 'XLSX: SE16N no devolvió los datos (E_DREF)' ).
    ENDIF.
    IF is_result-fieldcat IS INITIAL.
      lcx_error=>raise( 'XLSX: no se pudo leer el catálogo de campos de SE16N' ).
    ENDIF.

*   La exportación de la grilla usa como encabezado el texto más largo
*   del diccionario (largo, medio, corto o encabezado); la impresión, en
*   cambio, usa el corto
    lt_fieldcat = is_result-fieldcat.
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
                     r_data         = is_result-data
                     t_fieldcatalog = lt_fieldcat ).
        cl_salv_bs_tt_util=>if_salv_bs_tt_util~transform(
          EXPORTING
            xml_type      = if_salv_bs_xml=>c_type_xlsx
            xml_version   = cl_salv_bs_a_xml_base=>get_version( )
            r_result_data = lo_table
            xml_flavour   = if_salv_bs_c_tt=>c_tt_xml_flavour_export
            gui_type      = if_salv_bs_xml=>c_gui_type_gui
          IMPORTING
            xml           = rv_content ).
      CATCH cx_root INTO lx_root.
        lv_error = lx_root->get_text( ).
    ENDTRY.

    IF lv_error IS NOT INITIAL OR rv_content IS INITIAL.
      lcx_error=>raise( |Error al generar el XLSX: { lv_error }| ).
    ENDIF.
  ENDMETHOD.

  METHOD pdf.
    DATA lv_spool_id TYPE rspoid.

    IF is_result-data IS NOT BOUND OR is_result-fieldcat IS INITIAL.
      lcx_error=>raise( 'PDF: faltan los datos o el catálogo de SE16N' ).
    ENDIF.
    lv_spool_id = print_to_spool( is_result  = is_result
                                  iv_printer = iv_printer
                                  iv_title   = iv_title ).
    rv_content = spool_to_pdf( lv_spool_id ).
    lcl_log=>add( |PDF generado desde el spool { lv_spool_id }| ).
  ENDMETHOD.

  METHOD print_to_spool.
*   En fondo, el ALV de grilla sale como lista ALV, igual que al usar
*   "Imprimir" desde la grilla en pantalla
    DATA: ls_print        TYPE pri_params,
          ls_alv_print    TYPE lvc_s_prnt,
          lt_fieldcat     TYPE lvc_t_fcat,
          lv_valid        TYPE c LENGTH 1,
          lv_title        TYPE pri_params-prtxt,
          lv_spool_before TYPE sy-spono.
    FIELD-SYMBOLS <lt_data> TYPE STANDARD TABLE.

    lv_title = iv_title.
    CALL FUNCTION 'GET_PRINT_PARAMETERS'
      EXPORTING
        destination            = iv_printer
        immediately            = space
        release                = space
        new_list_id            = 'X'
        no_dialog              = 'X'
        list_text              = lv_title
      IMPORTING
        out_parameters         = ls_print
        valid                  = lv_valid
      EXCEPTIONS
        archive_info_not_found = 1
        invalid_print_params   = 2
        invalid_archive_params = 3
        OTHERS                 = 4.
    IF sy-subrc <> 0 OR lv_valid IS INITIAL.
      lcx_error=>raise( 'Parámetros de impresión inválidos (revisar dispositivo de salida)' ).
    ENDIF.

*   Sin hojas de información de lista ni de selección, como la impresión
*   desde la grilla
    ls_alv_print-prntlstinf = abap_false.
    ls_alv_print-prntselinf = abap_false.

    lt_fieldcat = print_fieldcat( is_result ).
    ASSIGN is_result-data->* TO <lt_data>.
    lv_spool_before = sy-spono.

    NEW-PAGE PRINT ON PARAMETERS ls_print NO DIALOG.
    CALL FUNCTION 'REUSE_ALV_GRID_DISPLAY_LVC'
      EXPORTING
        i_callback_program = sy-repid
        it_fieldcat_lvc    = lt_fieldcat
        is_print_lvc       = ls_alv_print
      TABLES
        t_outtab           = <lt_data>
      EXCEPTIONS
        OTHERS             = 1.
    NEW-PAGE PRINT OFF.

    IF sy-spono IS INITIAL OR sy-spono = lv_spool_before.
      lcx_error=>raise( 'No se generó el spool para el PDF' ).
    ENDIF.
    rv_spool_id = sy-spono.
  ENDMETHOD.

  METHOD print_fieldcat.
*   La impresión de la grilla y la lista ALV en fondo eligen el mismo
*   título para las columnas con datos. Difieren en las columnas sin
*   ningún valor: la grilla las angosta al mínimo y usa el texto más
*   corto del diccionario (a igual largo, el encabezado). Para esas
*   columnas se fija el título en COLTEXT; el resto queda como está.
    TYPES ty_texts TYPE STANDARD TABLE OF scrtext_l WITH DEFAULT KEY.
    DATA: lt_texts TYPE ty_texts,
          lv_text  TYPE scrtext_l,
          lv_short TYPE scrtext_l,
          lv_empty TYPE abap_bool.
    FIELD-SYMBOLS: <ls_fcat>  TYPE lvc_s_fcat,
                   <lt_data>  TYPE STANDARD TABLE,
                   <ls_row>   TYPE any,
                   <lv_value> TYPE any.

    rt_fieldcat = is_result-fieldcat.
    ASSIGN is_result-data->* TO <lt_data>.
    IF <lt_data> IS INITIAL.
      RETURN.
    ENDIF.

    LOOP AT rt_fieldcat ASSIGNING <ls_fcat>
         WHERE no_out IS INITIAL AND tech IS INITIAL AND coltext IS INITIAL.

*     ¿La columna está vacía en todas las filas?
      lv_empty = abap_true.
      LOOP AT <lt_data> ASSIGNING <ls_row>.
        ASSIGN COMPONENT <ls_fcat>-fieldname OF STRUCTURE <ls_row> TO <lv_value>.
        IF sy-subrc <> 0 OR <lv_value> IS NOT INITIAL.
          lv_empty = abap_false.
          EXIT.
        ENDIF.
      ENDLOOP.
      IF lv_empty = abap_false.
        CONTINUE.
      ENDIF.

*     Texto más corto; a igual largo gana el primero (encabezado)
      CLEAR: lt_texts, lv_short.
      APPEND <ls_fcat>-reptext   TO lt_texts.
      APPEND <ls_fcat>-scrtext_s TO lt_texts.
      APPEND <ls_fcat>-scrtext_m TO lt_texts.
      APPEND <ls_fcat>-scrtext_l TO lt_texts.
      LOOP AT lt_texts INTO lv_text WHERE table_line IS NOT INITIAL.
        IF lv_short IS INITIAL OR strlen( lv_text ) < strlen( lv_short ).
          lv_short = lv_text.
        ENDIF.
      ENDLOOP.
      <ls_fcat>-coltext = lv_short.
    ENDLOOP.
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
      IMPORTING iv_tab_field TYPE dynfnam
                iv_var_field TYPE dynfnam.
    CLASS-METHODS get_params RETURNING VALUE(rs_params) TYPE ty_params.
*   Mismo chequeo que en fondo, como error sobre la pantalla
    CLASS-METHODS validate.

  PRIVATE SECTION.
    CLASS-METHODS add_step
      IMPORTING iv_number  TYPE i
                iv_tab     TYPE tabname
                iv_variant TYPE se16n_lt-name
                iv_date    TYPE abap_bool
                iv_ref     TYPE n
      CHANGING  ct_steps   TYPE ty_steps.
ENDCLASS.

*----------------------------------------------------------------------*
* LCL_APP: valida los parámetros y coordina los pasos
*----------------------------------------------------------------------*
CLASS lcl_app DEFINITION.
  PUBLIC SECTION.
*   Punto de entrada de START-OF-SELECTION
    CLASS-METHODS main.

    CLASS-METHODS check_params
      IMPORTING is_params TYPE ty_params
      RAISING   lcx_error.

*   Contenido de cada paso (tabla, variante, campos de los filtros).
*   Solo en pantalla: en el job, un paso mal cargado falla solo él.
    CLASS-METHODS check_steps
      IMPORTING is_params TYPE ty_params
      RAISING   lcx_error.

*   Una ejecución completa: todos los pasos, en orden, y una entrega.
*   Un error en un paso o en un destino no corta el resto: se devuelve
*   en RT_ERRORS. Solo un error de parámetros corta antes de empezar.
    CLASS-METHODS run
      IMPORTING is_params        TYPE ty_params
      RETURNING VALUE(rt_errors) TYPE string_table
      RAISING   lcx_error.

  PRIVATE SECTION.
*   Un paso: variante + filtros + SE16N
    CLASS-METHODS run_step
      IMPORTING is_params      TYPE ty_params
                is_step        TYPE ty_step
                it_done        TYPE ty_steps_done
      RETURNING VALUE(rs_done) TYPE ty_step_done
      RAISING   lcx_error.

*   Archivos del paso. Si un formato falla, se anota en CS_DONE-ERROR y
*   se sigue con el otro (no se pierde lo ya generado).
    CLASS-METHODS build_files
      IMPORTING is_params TYPE ty_params
      CHANGING  cs_done   TYPE ty_step_done.

    CLASS-METHODS file_base_name
      IMPORTING is_done        TYPE ty_step_done
      RETURNING VALUE(rv_name) TYPE string.

    CLASS-METHODS mail_body
      IMPORTING is_params      TYPE ty_params
                it_done        TYPE ty_steps_done
      RETURNING VALUE(rv_html) TYPE string.

    CLASS-METHODS send_mail_all
      IMPORTING is_params TYPE ty_params
                it_done   TYPE ty_steps_done
                it_files  TYPE ty_files
      RAISING   lcx_error.

    CLASS-METHODS send_mail_per_step
      IMPORTING is_params TYPE ty_params
                it_done   TYPE ty_steps_done
      RAISING   lcx_error.
ENDCLASS.

CLASS lcl_screen IMPLEMENTATION.
  METHOD set_labels.
*   Títulos de la grilla de pasos (sin elementos de texto)
    t_b01 = 'Pasos: una línea por tabla, se ejecutan en orden'.
    t_b02 = 'Archivos'.
    t_b03 = 'Guardar en el servidor'.
    t_b04 = 'Enviar por mail'.
    t_b05 = 'Prueba'.

    c_hstep = 'Paso'.
    c_htab  = 'Tabla'.
    c_hvar  = 'Variante SE16N'.
    c_hdat  = 'Creado el'.
    c_href  = 'Deudores de paso'.
    c_step1 = 'Paso 1'.
    c_step2 = 'Paso 2'.
    c_step3 = 'Paso 3'.
    c_step4 = 'Paso 4'.
    c_step5 = 'Paso 5'.

*   Ayuda de la grilla
    c_hlp1 = 'Creado el: filtra el paso por el rango de abajo (campo ERDAT).'.
    c_hlp2 = 'Deudores de paso N: filtra por los deudores (KUNNR) que trajo el paso N.'.
    c_hlp3 = 'Vacío = sin ese filtro. Si el paso N no trae deudores, este no se ejecuta.'.

    c_lerd = 'Rango "Creado el"'.
    c_herd = 'Vale para los pasos marcados. En el job lo llena la variante (hoy-7 a hoy).'.
    c_lmax = 'Máximo de registros por tabla'.
    c_hmax = 'Si la variante SE16N tiene su propio máximo, se usa el de la variante.'.

    c_lpdf  = 'PDF (igual a "Imprimir" de la grilla de SE16N)'.
    c_lxlsx = 'XLSX (igual a "Exportar > Hoja de cálculo")'.
    c_ldest = 'Dispositivo de salida del PDF'.
    c_hpdf  = 'El PDF sale de un spool: solo se genera en fondo (job).'.

    c_lserv = 'Guardar los archivos en el servidor de aplicación (AL11)'.
    c_ldir  = 'Directorio'.

    c_lmail  = 'Enviar los archivos por mail'.
    c_lsplit = 'Un mail por tabla (si no, un solo mail con todos los adjuntos)'.
    c_lnodat = 'Avisar por mail aunque no haya datos (mail sin adjuntos)'.
    c_lsend  = 'Remitente (vacío = usuario)'.
    c_lrcpt  = 'Destinatarios'.
    c_hmail  = 'Las tablas sin registros no generan archivos ni mail (salvo el aviso).'.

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
*   F4 de variantes SE16N de la tabla escrita en la misma línea
    TYPES: BEGIN OF ty_f4,
             name  TYPE se16n_lt-name,
             uname TYPE se16n_lt-uname,
             txt   TYPE se16n_lt-txt,
           END OF ty_f4.
    DATA: lt_f4     TYPE STANDARD TABLE OF ty_f4,
          lt_return TYPE STANDARD TABLE OF ddshretval,
          lt_dynp   TYPE STANDARD TABLE OF dynpread,
          ls_dynp   TYPE dynpread,
          lv_tab    TYPE tabname.

*   La tabla todavía no pasó por el PAI: se lee directo del dynpro
    ls_dynp-fieldname = iv_tab_field.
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
      lv_tab = ls_dynp-fieldvalue.
    ENDIF.
    TRANSLATE lv_tab TO UPPER CASE.

    SELECT name uname txt FROM se16n_lt INTO TABLE lt_f4
      WHERE tab = lv_tab.

    CALL FUNCTION 'F4IF_INT_TABLE_VALUE_REQUEST'
      EXPORTING
        retfield    = 'NAME'
        dynpprog    = sy-repid
        dynpnr      = sy-dynnr
        dynprofield = iv_var_field
        value_org   = 'S'
      TABLES
        value_tab   = lt_f4
        return_tab  = lt_return
      EXCEPTIONS
        OTHERS      = 1.
  ENDMETHOD.

  METHOD validate.
    DATA: lx_error TYPE REF TO lcx_error,
          lv_error TYPE string.

    TRY.
        lcl_app=>check_params( get_params( ) ).
        lcl_app=>check_steps( get_params( ) ).
*       Online (F8) el PDF no se genera: solo PDF no daría ningún archivo
        IF sy-ucomm = 'ONLI' AND p_pdf = abap_true AND p_xlsx IS INITIAL.
          lcx_error=>raise( 'El PDF solo se genera en fondo: usá F9 (en fondo) o marcá también XLSX' ).
        ENDIF.
      CATCH lcx_error INTO lx_error.
        lv_error = lx_error->mv_text.
        MESSAGE lv_error TYPE 'E'.
    ENDTRY.
  ENDMETHOD.

  METHOD get_params.
    DATA ls_mail LIKE LINE OF s_mail.

    add_step( EXPORTING iv_number = 1 iv_tab = p_tab1 iv_variant = p_var1
                        iv_date = p_dat1 iv_ref = p_ref1
              CHANGING  ct_steps = rs_params-steps ).
    add_step( EXPORTING iv_number = 2 iv_tab = p_tab2 iv_variant = p_var2
                        iv_date = p_dat2 iv_ref = p_ref2
              CHANGING  ct_steps = rs_params-steps ).
    add_step( EXPORTING iv_number = 3 iv_tab = p_tab3 iv_variant = p_var3
                        iv_date = p_dat3 iv_ref = p_ref3
              CHANGING  ct_steps = rs_params-steps ).
    add_step( EXPORTING iv_number = 4 iv_tab = p_tab4 iv_variant = p_var4
                        iv_date = p_dat4 iv_ref = p_ref4
              CHANGING  ct_steps = rs_params-steps ).
    add_step( EXPORTING iv_number = 5 iv_tab = p_tab5 iv_variant = p_var5
                        iv_date = p_dat5 iv_ref = p_ref5
              CHANGING  ct_steps = rs_params-steps ).

    rs_params-date_range = s_erdat[].
    rs_params-max_rows   = p_max.
    rs_params-want_pdf   = p_pdf.
    rs_params-want_xlsx  = p_xlsx.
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

  METHOD add_step.
*   Una línea vacía (sin tabla) no es un paso
    DATA ls_step TYPE ty_step.

    IF iv_tab IS INITIAL.
      RETURN.
    ENDIF.
    ls_step-number    = iv_number.
    ls_step-tab       = iv_tab.
    ls_step-variant   = iv_variant.
    ls_step-use_date  = iv_date.
    ls_step-keys_from = iv_ref.
    TRANSLATE ls_step-tab TO UPPER CASE.
    APPEND ls_step TO ct_steps.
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
    DATA ls_step TYPE ty_step.

    IF is_params-steps IS INITIAL.
      lcx_error=>raise( 'Cargá al menos un paso (tabla y variante)' ).
    ENDIF.
    LOOP AT is_params-steps INTO ls_step.
      IF ls_step-variant IS INITIAL.
        lcx_error=>raise( |Paso { ls_step-number }: falta la variante SE16N| ).
      ENDIF.
      IF ls_step-use_date = abap_true AND is_params-date_range IS INITIAL.
        lcx_error=>raise( |Paso { ls_step-number }: filtra por "Creado el" pero el rango está vacío| ).
      ENDIF.
      IF ls_step-keys_from > 0.
        IF ls_step-keys_from >= ls_step-number.
          lcx_error=>raise( |Paso { ls_step-number }: solo puede tomar deudores de un paso anterior| ).
        ENDIF.
        READ TABLE is_params-steps TRANSPORTING NO FIELDS
          WITH KEY number = ls_step-keys_from.
        IF sy-subrc <> 0.
          lcx_error=>raise( |Paso { ls_step-number }: el paso { ls_step-keys_from } está vacío| ).
        ENDIF.
      ENDIF.
    ENDLOOP.

    IF is_params-want_pdf IS INITIAL AND is_params-want_xlsx IS INITIAL.
      lcx_error=>raise( 'Marcá al menos un formato (PDF o XLSX)' ).
    ENDIF.
    IF is_params-to_server IS INITIAL AND is_params-to_mail IS INITIAL.
      lcx_error=>raise( 'Marcá al menos un destino (servidor o mail)' ).
    ENDIF.
    IF is_params-to_server = abap_true AND is_params-directory IS INITIAL.
      lcx_error=>raise( 'Indicá el directorio del servidor' ).
    ENDIF.
    IF is_params-to_mail = abap_true AND is_params-recipients IS INITIAL.
      lcx_error=>raise( 'Indicá al menos un destinatario de mail' ).
    ENDIF.
    IF is_params-want_pdf = abap_true AND is_params-printer IS INITIAL.
      lcx_error=>raise( 'Indicá un dispositivo de salida para generar el PDF' ).
    ENDIF.
  ENDMETHOD.

  METHOD check_steps.
    DATA: ls_step  TYPE ty_step,
          lx_error TYPE REF TO lcx_error.

    LOOP AT is_params-steps INTO ls_step.
      TRY.
          lcl_se16n=>check_table( ls_step-tab ).
        CATCH lcx_error INTO lx_error.
          lcx_error=>raise( |Paso { ls_step-number }: { lx_error->mv_text }| ).
      ENDTRY.

      SELECT COUNT(*) FROM se16n_lt
        WHERE tab = ls_step-tab AND name = ls_step-variant.
      IF sy-dbcnt = 0.
        lcx_error=>raise( |Paso { ls_step-number }: no existe la variante SE16N { ls_step-variant } para { ls_step-tab }| ).
      ENDIF.

      IF ls_step-use_date = abap_true.
        TRY.
            lcl_filter=>check_field( iv_tab = ls_step-tab iv_field = lcl_filter=>gc_date_field ).
          CATCH lcx_error.
            lcx_error=>raise( |Paso { ls_step-number }: { ls_step-tab } no tiene { lcl_filter=>gc_date_field }; desmarcá "Creado el"| ).
        ENDTRY.
      ENDIF.
      IF ls_step-keys_from > 0.
        TRY.
            lcl_filter=>check_field( iv_tab = ls_step-tab iv_field = lcl_filter=>gc_key_field ).
          CATCH lcx_error.
            lcx_error=>raise( |Paso { ls_step-number }: { ls_step-tab } no tiene { lcl_filter=>gc_key_field }; no puede usar "Deudores de paso"| ).
        ENDTRY.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.

  METHOD run.
    DATA: ls_step       TYPE ty_step,
          ls_done       TYPE ty_step_done,
          lt_done       TYPE ty_steps_done,
          lt_files      TYPE ty_files,
          lv_msg        TYPE string,
          lx_error      TYPE REF TO lcx_error.

*   Se valida también acá: en fondo no pasa por los chequeos de pantalla
    check_params( is_params ).
    IF is_params-simulate = abap_true.
      lcl_log=>add( 'SIMULACIÓN: no se graba en el servidor ni se envía mail' ).
    ENDIF.
    IF is_params-want_pdf = abap_true AND sy-batch = abap_false.
      lcl_log=>add( 'Aviso: el PDF solo se genera ejecutando en fondo' ).
    ENDIF.

*   1. Pasos, en orden (un paso puede usar el resultado de uno anterior)
*   Si un paso falla, se anota el error y se sigue con el próximo
    LOOP AT is_params-steps INTO ls_step.
*     El encabezado va antes: si el paso falla, el error queda debajo
      lcl_log=>add( |Paso { ls_step-number }: tabla { ls_step-tab }, variante { ls_step-variant }| ).
      TRY.
          ls_done = run_step( is_params = is_params
                              is_step   = ls_step
                              it_done   = lt_done ).
        CATCH lcx_error INTO lx_error.
          CLEAR ls_done.
          ls_done-step         = ls_step.
          ls_done-variant-tab  = ls_step-tab.
          ls_done-variant-name = ls_step-variant.
          ls_done-error        = lx_error->mv_text.
          lcl_log=>add( |  ERROR: { ls_done-error }| ).
      ENDTRY.
      IF ls_done-error IS INITIAL AND ls_done-result-row_count > 0.
        build_files( EXPORTING is_params = is_params
                     CHANGING  cs_done   = ls_done ).
      ENDIF.
      IF ls_done-error IS NOT INITIAL.
        lv_msg = |Paso { ls_step-number } ({ ls_step-tab }): { ls_done-error }|.
        APPEND lv_msg TO rt_errors.
      ENDIF.
      APPEND LINES OF ls_done-files TO lt_files.
      APPEND ls_done TO lt_done.
    ENDLOOP.

    IF lt_files IS INITIAL AND rt_errors IS INITIAL.
      lcl_log=>add( 'Ningún paso devolvió registros: no hay nada para entregar' ).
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
            send_mail_per_step( is_params = is_params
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

  METHOD send_mail_all.
*   Un solo mail con los archivos de todos los pasos
    DATA lv_subject TYPE so_obj_des.

    lv_subject = |Reportes SE16N { sy-sysid }/{ sy-mandt } - { sy-datum DATE = USER }|.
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

  METHOD send_mail_per_step.
*   Un mail por cada paso que generó archivos, con solo sus adjuntos.
*   Un paso con error manda su mail sin adjuntos, para avisar.
*   Los pasos sin registros no mandan mail.
    DATA: ls_done    TYPE ty_step_done,
          lt_one     TYPE ty_steps_done,
          lv_variant TYPE string,
          lv_subject TYPE so_obj_des.

    LOOP AT it_done INTO ls_done WHERE files IS NOT INITIAL OR error IS NOT INITIAL.
      CLEAR lt_one.
      APPEND ls_done TO lt_one.
      lv_variant = ls_done-variant-name.
      CONDENSE lv_variant.
      lv_subject = |Reporte { ls_done-variant-tab } - { lv_variant } - { sy-datum DATE = USER }|.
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

  METHOD run_step.
    DATA: lt_filter TYPE ty_selection,
          ls_source TYPE ty_step_done,
          lv_count  TYPE i.

    rs_done-step = is_step.
    lcl_se16n=>check_table( is_step-tab ).

*   1. Variante
    rs_done-variant = lcl_se16n=>read_variant( iv_tab  = is_step-tab
                                               iv_name = is_step-variant
                                               iv_user = space ).
    lcl_log=>add( |  Variante del usuario { rs_done-variant-uname }| ).

*   2. Filtros adicionales (se suman a los criterios de la variante)
    IF is_step-use_date = abap_true.
      lt_filter = lcl_filter=>by_date( iv_tab   = is_step-tab
                                       it_range = is_params-date_range ).
      APPEND LINES OF lt_filter TO rs_done-variant-selection.
      lcl_log=>add( |  Filtro "Creado el" ({ lcl_filter=>gc_date_field })| ).
    ENDIF.

    IF is_step-keys_from > 0.
      READ TABLE it_done INTO ls_source WITH KEY step-number = is_step-keys_from.
      IF ls_source-error IS NOT INITIAL.
        rs_done-skipped = |el paso { is_step-keys_from } terminó con error|.
        lcl_log=>add( |  No se ejecuta: { rs_done-skipped }| ).
        RETURN.
      ENDIF.
      IF ls_source-result-row_count = 0.
*       Sin deudores de origen no se ejecuta: sin filtro traería todo
        rs_done-skipped = |el paso { is_step-keys_from } no devolvió deudores|.
        lcl_log=>add( |  No se ejecuta: { rs_done-skipped }| ).
        RETURN.
      ENDIF.
      IF ls_source-result-at_limit = abap_true.
        lcl_log=>add( |  ATENCIÓN: el paso { is_step-keys_from } llegó a su máximo; los deudores pueden estar incompletos| ).
      ENDIF.
      lt_filter = lcl_filter=>by_keys( iv_tab     = is_step-tab
                                       is_source  = ls_source-result ).
      APPEND LINES OF lt_filter TO rs_done-variant-selection.
      lv_count = lines( lt_filter ).
      lcl_log=>add( |  Filtro { lcl_filter=>gc_key_field }: { lv_count } deudor(es) del paso { is_step-keys_from }| ).
    ENDIF.

*   3. SE16N
    rs_done-result = lcl_se16n=>execute( is_variant  = rs_done-variant
                                         iv_max_rows = is_params-max_rows ).
    lcl_log=>add( |  Registros: { rs_done-result-row_count }| ).
    IF rs_done-result-at_limit = abap_true.
      lcl_log=>add( |  ATENCIÓN: llegó al máximo de { rs_done-result-max_rows } registros; puede estar incompleto| ).
    ENDIF.
  ENDMETHOD.

  METHOD build_files.
*   Un bloque por formato. Cada uno agrega un archivo a la lista.
    DATA: ls_file  TYPE ty_file,
          lv_base  TYPE string,
          lx_error TYPE REF TO lcx_error.

    lv_base = file_base_name( cs_done ).

    IF is_params-want_xlsx = abap_true.
      TRY.
          CLEAR ls_file.
          ls_file-name     = |{ lv_base }.xlsx|.
          ls_file-bcs_type = 'BIN'.
          ls_file-content  = lcl_format=>xlsx( cs_done-result ).
          APPEND ls_file TO cs_done-files.
          lcl_log=>add( '  XLSX generado' ).
        CATCH lcx_error INTO lx_error.
          cs_done-error = |XLSX: { lx_error->mv_text }|.
          lcl_log=>add( |  ERROR: { cs_done-error }| ).
      ENDTRY.
    ENDIF.

*   El PDF sale de un spool: solo se genera ejecutando en fondo
    IF is_params-want_pdf = abap_true AND sy-batch = abap_true.
      TRY.
          CLEAR ls_file.
          ls_file-name     = |{ lv_base }.pdf|.
          ls_file-bcs_type = 'PDF'.
          ls_file-content  = lcl_format=>pdf(
                               is_result  = cs_done-result
                               iv_printer = is_params-printer
                               iv_title   = |{ cs_done-variant-tab } { cs_done-variant-name }| ).
          APPEND ls_file TO cs_done-files.
        CATCH lcx_error INTO lx_error.
          IF cs_done-error IS NOT INITIAL.
            cs_done-error = |{ cs_done-error }; |.
          ENDIF.
          cs_done-error = |{ cs_done-error }PDF: { lx_error->mv_text }|.
          lcl_log=>add( |  ERROR: PDF: { lx_error->mv_text }| ).
      ENDTRY.
    ENDIF.
  ENDMETHOD.

  METHOD file_base_name.
*   <paso>_<tabla>_<variante>_<fecha>_<hora>, solo con caracteres seguros
*   para un nombre de archivo (Windows y Unix)
    DATA lv_variant TYPE string.

    lv_variant = is_done-variant-name.
    CONDENSE lv_variant.
    rv_name = |{ is_done-step-number }_{ is_done-variant-tab }_{ lv_variant }_{ sy-datum }_{ sy-uzeit }|.
    REPLACE ALL OCCURRENCES OF REGEX '[^A-Za-z0-9_-]' IN rv_name WITH '_'.
  ENDMETHOD.

  METHOD mail_body.
    DATA: ls_done   TYPE ty_step_done,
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
      IF ls_done-error IS NOT INITIAL.
        lv_status = |<span style="color:#c00">ERROR: { ls_done-error }</span>|.
        lv_errors = lv_errors + 1.
      ELSEIF ls_done-skipped IS NOT INITIAL.
        lv_status = |No se ejecutó: { ls_done-skipped }|.
      ELSE.
        lv_status = |{ ls_done-result-row_count }|.
        IF ls_done-result-at_limit = abap_true.
          lv_status = |{ lv_status } <span style="color:#c60">(llegó al máximo de | &&
                      |{ ls_done-result-max_rows }: puede estar incompleto)</span>|.
        ENDIF.
      ENDIF.
      lv_rows = lv_rows &&
        |<tr><td>{ ls_done-step-number }</td><td>{ ls_done-variant-tab }</td>| &&
        |<td>{ ls_done-variant-name }</td><td>{ lv_status }</td></tr>|.
    ENDLOOP.

    IF lv_errors > 0.
      lv_note = |<p style="color:#c00"><b>Atención: { lv_errors } paso(s) terminaron con error.| &&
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
      |<p>Se adjuntan los reportes SE16N.</p>| &&
      |<p>Sistema { sy-sysid } / mandante { sy-mandt }<br>| &&
      |Creado el: { lv_dates }<br>| &&
      |Fecha de ejecución: { sy-datum DATE = USER } { sy-uzeit TIME = USER }</p>| &&
      |<table border="1" cellpadding="4" style="border-collapse:collapse;font-size:13px">| &&
      |<tr><th>Paso</th><th>Tabla</th><th>Variante</th><th>Registros</th></tr>| &&
      lv_rows &&
      |</table>| &&
      |<p style="color:#888">Generado por ZSE16N_VARIANT_EXPORT</p>| &&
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
  lcl_screen=>f4_variant( iv_tab_field = 'P_TAB1' iv_var_field = 'P_VAR1' ).

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_var2.
  lcl_screen=>f4_variant( iv_tab_field = 'P_TAB2' iv_var_field = 'P_VAR2' ).

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_var3.
  lcl_screen=>f4_variant( iv_tab_field = 'P_TAB3' iv_var_field = 'P_VAR3' ).

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_var4.
  lcl_screen=>f4_variant( iv_tab_field = 'P_TAB4' iv_var_field = 'P_VAR4' ).

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_var5.
  lcl_screen=>f4_variant( iv_tab_field = 'P_TAB5' iv_var_field = 'P_VAR5' ).

AT SELECTION-SCREEN.
* Al ejecutar (F8), en fondo (F9), imprimir o guardar la variante;
* no en cada Enter
  IF sy-ucomm = 'ONLI' OR sy-ucomm = 'SJOB' OR sy-ucomm = 'PRIN' OR sy-ucomm = 'SPOS'.
    lcl_screen=>validate( ).
  ENDIF.

START-OF-SELECTION.
  lcl_app=>main( ).
