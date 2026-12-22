# Ported legacy routines

Functions in `vistatype_lp.legacy_ports` (and `cleanup_text_artifacts` in `vistatype_lp.conversions`) that port
VBA routines which had no Python counterpart. Word's modal dialogs and selection/temporary-document handling are
replaced by explicit parameters: pass the paragraphs or table to work on (`writer_util.selected_paragraphs(doc)` gives the
current selection), or just `doc` for whole-document operations. Every function listed here has a live test in
`tests/test_live_ports.py`.

| VBA routine | Python |
|---|---|
| `Lp_Add_Hidden_PN_to_Page_Number_Bar` | `add_hidden_pn_to_page_number_bar` |
| `Lp_Add_Para_After_Image` | `add_paragraph_after_inline_images` |
| `Lp_Attach_Lp_Template` | `attach_lp_template, installed_font` |
| `Lp_Check_Compatibility` | `check_compatibility` |
| `Lp_Compress_Linear_Math` | `compress_linear_math, compress_linear_math_text` |
| `Lp_DoesRangeHaveATOCStyle` | `range_has_toc_style` |
| `Lp_Fix_Common_File_Errors` | `cleanup_text_artifacts` |
| `Lp_IsEmptyPara` | `is_empty_paragraph, is_empty_paragraph_text` |
| `Lp_Is_Lp_Template_Attached` | `is_lp_template_attached` |
| `Lp_Is_The_Attached_Template_LP` | `is_lp_template_attached` |
| `Lp_Italics_To_Dashed_Underline` | `replace_italics_with_dashed_underline` |
| `Lp_Make_All_Pictures_In_Selected_Table_Inline` | `make_pictures_in_table_inline` |
| `Lp_Manual_Tag_with_Dollar_pg` | `manual_tag_with_dollar_pg` |
| `Lp_Para_To_Next_Page` | `toggle_page_break_before` |
| `Lp_Remove_Box_Bullets_Bullets_and_Numbers` | `remove_box_bullets_bullets_and_numbers` |
| `Lp_Remove_Txt_Bxs_And_Frames` | `remove_text_boxes_and_frames` |
| `Lp_Replace_Section_Break_With_Page_Break` | `replace_section_breaks_with_page_breaks` |
| `Lp_Replace_Strong_With_Bold` | `replace_strong_with_bold` |
| `Lp_SetSelectedTableBorderWeight` | `set_selected_table_border_weight, set_table_border_weight` |
| `Lp_Set_Display_For_Large_Print` | `set_display_for_large_print` |
| `Lp_Set_Page_To_Black` | `set_page_to_black` |
| `Lp_Set_Page_To_White` | `set_page_to_white` |
| `Lp_Set_TOC_and_Print_Page_Num_Tab_Stops` | `set_toc_and_print_page_num_tab_stops` |
| `Lp_Table_Apply_Character_Case_To_Column_Headers` | `apply_character_case_to_column_headers` |
| `Lp_Table_Apply_Character_Case_To_Row_Headers` | `apply_character_case_to_row_headers` |
| `Lp_Table_Convert_RC_Table_To_List` | `convert_rc_table_to_list` |
| `Lp_Table_Insert_Transcriber_Note` | `insert_table_transcriber_note` |
| `Lp_Table_Is_R1C1_Empty` | `table_first_cell_is_empty` |
| `Lp_Table_Mark_Keep_With_Next` | `table_mark_keep_with_next` |
| `Lp_Table_Row_Column_Header_Setup` | `table_row_column_header_setup` |
| `Lp_Table_Style_InCell_Para_And_Image` | `style_in_cell_paragraph_and_image` |
| `Lp_Toggle_Page_Color` | `toggle_page_color` |
| `Lp_ValidateTableIntegrityForListOrRotation` | `validate_table_integrity_for_list_or_rotation` |
| `Lp_Validate_Dollar_PG` | `validate_dollar_pg` |
| `Lp_Write_Lp_Template_Path_Into_Document_Header` | `write_lp_template_path` |
| `Sh_Apply_Title_Case_Capitalization` | `title_case_text, apply_title_case` |
| `Sh_Color_Dollar_PG_Red` | `color_dollar_pg_red` |
| `Sh_Fix_Ref_Pages_Before_and_After_Tables` | `fix_reference_pages_around_tables` |
| `Sh_GetLastDocEvent` | `DocumentEventRecorder.last_event` |
| `Sh_HandleDocumentClosing` | `install_document_event_listener` |
| `Sh_HandleDocumentNew` | `install_document_event_listener` |
| `Sh_HandleDocumentOpened` | `install_document_event_listener` |
| `Sh_Keep_Lines_Of_Para_Together` | `toggle_keep_lines_together` |
| `Sh_Move_Paragraph_To_Next_Page` | `toggle_page_break_before` |
| `Sh_Para_Before_Dollar` | `start_pg_tags_on_own_paragraph` |
| `Sh_Read_Document_Variables` | `read_document_variable` |
| `Sh_Remove_DollarPG_For_Retag` | `remove_dollar_pg_for_retag` |
| `Sh_Remove_Empty_Para_Before_Tables` | `remove_empty_paragraphs_before_tables` |
| `Sh_Replace_White_Text_With_Automatic` | `replace_white_text_with_automatic` |
| `Sh_Text_Frame_Warning_To_Red` | `text_frame_warning_to_red` |
| `Sh_Write_Document_Variables` | `write_document_variable` |

## Not ported

- `Lp_Format_Exercise_Lv_1_and_Lv_2`: about 400 selection-dependent find/replace steps.
- `Lp_Selected_File_CleanUp`: menu form that needs range-scoped find/replace.
- `Lp_AutoTag_Page_Numbers` and `Lp_Attach_The_Template` are ported only in part (see `autotag_page_numbers`, `attach_lp_template`).
- `Sh_Copy_Ref_Pg_Tags_To_Temp_File`: Word temp-file plumbing with no Writer equivalent.

## Writer differences worth knowing

- A paragraph cannot be inserted above a table that is the first thing in a document; `fix_reference_pages_around_tables` reports such tables.
- `remove_text_boxes_and_frames` and `remove_headers_and_footers` are destructive and are opt-in or manual.
- `convert_r_only_table_to_list` and `convert_rc_table_to_list` copy images into the new paragraphs (an inline image cannot be re-anchored) and keep bold, italic, underline and color.
- Tab positions are rounded by Writer (a 17000 request can read back as 17001).
