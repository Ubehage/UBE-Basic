Attribute VB_Name = "GtkCalls"
' GTK 4 and what it stands on. Lib "~name": loaded when a program calls it first, never linked; GtkAddress knows the names of the files.
' Each is called on GTK's own thread (GtkThread.bas): "~gtk" waits until it is done; "~gtk>" does not, so nothing it does may be told to the form at once, and no address in
' it may be one of the program's (but a text of U's goes along); "~gtk*" is called where the program is: it makes something new, or touches nothing of GTK's.
' Texts are UTF-8: U gives one, GtkText reads one.
Option Explicit

Public Declare Function gtk_init_check Lib "~gtk" () As Long
Public Declare Sub gdk_set_allowed_backends Lib "~gtk" (ByVal backends As LongPtr)
Public Declare Function gdk_display_get_default Lib "~gtk*" () As LongPtr
Public Declare Sub g_object_set_property Lib "~gobject" (ByVal obj As LongPtr, ByVal name As LongPtr, ByVal value As LongPtr)
Public Declare Function gtk_settings_get_default Lib "~gtk" () As LongPtr
Public Declare Function gtk_css_provider_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_css_provider_load_from_data Lib "~gtk>" (ByVal provider As LongPtr, ByVal data As LongPtr, ByVal length As LongPtr)
Public Declare Sub gtk_style_context_add_provider_for_display Lib "~gtk>" (ByVal display As LongPtr, ByVal provider As LongPtr, ByVal priority As Long)
Public Declare Sub gtk_style_context_remove_provider_for_display Lib "~gtk>" (ByVal display As LongPtr, ByVal provider As LongPtr)

Public Declare Function gtk_widget_get_visible Lib "~gtk" (ByVal widget As LongPtr) As Long
Public Declare Sub gtk_widget_set_visible Lib "~gtk" (ByVal widget As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_widget_set_sensitive Lib "~gtk" (ByVal widget As LongPtr, ByVal isOn As Long)
Public Declare Sub SetsSensitive Lib "~gtk>" Alias "gtk_widget_set_sensitive" (ByVal widget As LongPtr, ByVal isOn As Long)
Public Declare Function gtk_widget_grab_focus Lib "~gtk" (ByVal widget As LongPtr) As Long
Public Declare Function gtk_widget_is_ancestor Lib "~gtk" (ByVal widget As LongPtr, ByVal ancestor As LongPtr) As Long
Public Declare Sub gtk_widget_size_allocate Lib "~gtk" (ByVal widget As LongPtr, ByVal place As LongPtr, ByVal baseLine As Long)
Public Declare Sub gtk_widget_measure Lib "~gtk" (ByVal widget As LongPtr, ByVal way As Long, ByVal forSize As Long, ByVal least As LongPtr, _
    ByVal natural As LongPtr, ByVal leastBase As LongPtr, ByVal naturalBase As LongPtr)
Public Declare Sub gtk_widget_queue_allocate Lib "~gtk>" (ByVal widget As LongPtr)
Public Declare Sub gtk_widget_queue_draw Lib "~gtk>" (ByVal widget As LongPtr)
Public Declare Sub gtk_widget_set_layout_manager Lib "~gtk>" (ByVal widget As LongPtr, ByVal layout As LongPtr)
Public Declare Function gtk_custom_layout_new Lib "~gtk" (ByVal request As LongPtr, ByVal measure As LongPtr, ByVal allocate As LongPtr) As LongPtr
Public Declare Sub gtk_widget_set_overflow Lib "~gtk>" (ByVal widget As LongPtr, ByVal overflow As Long)
Public Declare Sub gtk_widget_add_css_class Lib "~gtk>" (ByVal widget As LongPtr, ByVal name As LongPtr)
Public Declare Sub gtk_widget_remove_css_class Lib "~gtk>" (ByVal widget As LongPtr, ByVal name As LongPtr)
Public Declare Sub gtk_widget_set_name Lib "~gtk>" (ByVal widget As LongPtr, ByVal name As LongPtr)
Public Declare Sub gtk_widget_insert_after Lib "~gtk>" (ByVal widget As LongPtr, ByVal parent As LongPtr, ByVal sibling As LongPtr)
Public Declare Sub gtk_widget_insert_before Lib "~gtk>" (ByVal widget As LongPtr, ByVal parent As LongPtr, ByVal sibling As LongPtr)
Public Declare Function gtk_widget_get_parent Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Sub gtk_widget_unrealize Lib "~gtk" (ByVal widget As LongPtr)
Public Declare Sub gtk_widget_unparent Lib "~gtk" (ByVal widget As LongPtr)
Public Declare Sub gtk_widget_add_controller Lib "~gtk>" (ByVal widget As LongPtr, ByVal controller As LongPtr)
Public Declare Sub gtk_widget_set_can_target Lib "~gtk>" (ByVal widget As LongPtr, ByVal can As Long)
Public Declare Sub gtk_widget_set_can_focus Lib "~gtk>" (ByVal widget As LongPtr, ByVal can As Long)
Public Declare Sub gtk_widget_set_focusable Lib "~gtk>" (ByVal widget As LongPtr, ByVal can As Long)
Public Declare Sub gtk_widget_set_receives_default Lib "~gtk>" (ByVal widget As LongPtr, ByVal can As Long)
Public Declare Sub gtk_widget_set_tooltip_text Lib "~gtk>" (ByVal widget As LongPtr, ByVal text As LongPtr)
Public Declare Sub gtk_widget_set_cursor Lib "~gtk" (ByVal widget As LongPtr, ByVal cursor As LongPtr)
Public Declare Sub gtk_widget_set_direction Lib "~gtk>" (ByVal widget As LongPtr, ByVal way As Long)
Public Declare Sub gtk_widget_realize Lib "~gtk" (ByVal widget As LongPtr)
Public Declare Function gtk_widget_pick Lib "~gtk" (ByVal widget As LongPtr, ByVal x As Double, ByVal y As Double, ByVal flags As Long) As LongPtr
Public Declare Function gtk_widget_get_scale_factor Lib "~gtk" (ByVal widget As LongPtr) As Long
Public Declare Function gdk_cursor_new_from_texture Lib "~gtk*" (ByVal texture As LongPtr, ByVal x As Long, ByVal y As Long, ByVal otherwise As LongPtr) As LongPtr
Public Declare Function gdk_cursor_new_from_name Lib "~gtk*" (ByVal name As LongPtr, ByVal otherwise As LongPtr) As LongPtr

Public Declare Function gtk_box_new Lib "~gtk" (ByVal way As Long, ByVal spacing As Long) As LongPtr
Public Declare Sub gtk_box_append Lib "~gtk>" (ByVal box As LongPtr, ByVal child As LongPtr)
Public Declare Sub gtk_box_prepend Lib "~gtk>" (ByVal box As LongPtr, ByVal child As LongPtr)
Public Declare Sub gtk_box_remove Lib "~gtk" (ByVal box As LongPtr, ByVal child As LongPtr)
Public Declare Sub gtk_widget_set_vexpand Lib "~gtk>" (ByVal widget As LongPtr, ByVal expand As Long)

Public Declare Function gtk_window_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_window_set_child Lib "~gtk>" (ByVal window As LongPtr, ByVal child As LongPtr)
Public Declare Sub gtk_window_set_title Lib "~gtk>" (ByVal window As LongPtr, ByVal title As LongPtr)
Public Declare Sub gtk_window_set_default_size Lib "~gtk>" (ByVal window As LongPtr, ByVal wide As Long, ByVal high As Long)
Public Declare Sub gtk_window_set_resizable Lib "~gtk>" (ByVal window As LongPtr, ByVal can As Long)
Public Declare Sub gtk_window_set_decorated Lib "~gtk>" (ByVal window As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_window_set_modal Lib "~gtk>" (ByVal window As LongPtr, ByVal modal As Long)
Public Declare Sub gtk_window_set_transient_for Lib "~gtk>" (ByVal window As LongPtr, ByVal parent As LongPtr)
Public Declare Sub gtk_window_set_default_widget Lib "~gtk>" (ByVal window As LongPtr, ByVal widget As LongPtr)
Public Declare Sub gtk_window_set_focus_visible Lib "~gtk>" (ByVal window As LongPtr, ByVal isOn As Long)
Public Declare Function gtk_window_get_focus Lib "~gtk" (ByVal window As LongPtr) As LongPtr
Public Declare Sub gtk_window_set_focus Lib "~gtk" (ByVal window As LongPtr, ByVal widget As LongPtr)
Public Declare Sub gtk_window_present Lib "~gtk" (ByVal window As LongPtr)
Public Declare Sub gtk_window_destroy Lib "~gtk" (ByVal window As LongPtr)
Public Declare Sub gtk_window_minimize Lib "~gtk>" (ByVal window As LongPtr)
Public Declare Sub gtk_window_unminimize Lib "~gtk>" (ByVal window As LongPtr)
Public Declare Sub gtk_window_maximize Lib "~gtk>" (ByVal window As LongPtr)
Public Declare Sub gtk_window_unmaximize Lib "~gtk>" (ByVal window As LongPtr)
Public Declare Function gtk_window_is_active Lib "~gtk" (ByVal window As LongPtr) As Long
Public Declare Function gtk_window_is_maximized Lib "~gtk" (ByVal window As LongPtr) As Long
Public Declare Function gtk_native_get_surface Lib "~gtk*" (ByVal native As LongPtr) As LongPtr
Public Declare Function gtk_native_get_for_surface Lib "~gtk" (ByVal surface As LongPtr) As LongPtr
Public Declare Function gtk_native_get_renderer Lib "~gtk" (ByVal native As LongPtr) As LongPtr
Public Declare Function gdk_toplevel_get_state Lib "~gtk" (ByVal toplevel As LongPtr) As Long

Public Declare Function gtk_event_controller_motion_new Lib "~gtk" () As LongPtr
Public Declare Function gtk_event_controller_key_new Lib "~gtk" () As LongPtr
Public Declare Function gtk_event_controller_focus_new Lib "~gtk" () As LongPtr
Public Declare Function gtk_event_controller_focus_is_focus Lib "~gtk" (ByVal controller As LongPtr) As Long
Public Declare Sub gtk_event_controller_set_propagation_phase Lib "~gtk>" (ByVal controller As LongPtr, ByVal phase As Long)
Public Declare Function gtk_event_controller_get_current_event_state Lib "~gtk" (ByVal controller As LongPtr) As Long
Public Declare Function gtk_im_context_simple_new Lib "~gtk" () As LongPtr
Public Declare Function gtk_im_context_filter_keypress Lib "~gtk" (ByVal context As LongPtr, ByVal ev As LongPtr) As Long
Public Declare Sub gtk_im_context_reset Lib "~gtk>" (ByVal context As LongPtr)
Public Declare Function gtk_im_context_get_type Lib "~gtk*" () As LongPtr
Public Declare Function gtk_event_controller_key_get_type Lib "~gtk*" () As LongPtr
Public Declare Function gtk_event_controller_key_get_im_context Lib "~gtk" (ByVal controller As LongPtr) As LongPtr
Public Declare Function gtk_widget_observe_controllers Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Function gdk_keyval_to_unicode Lib "~gtk*" (ByVal key As Long) As Long

Public Declare Function gtk_label_new Lib "~gtk" (ByVal text As LongPtr) As LongPtr
Public Declare Sub gtk_label_set_text Lib "~gtk>" (ByVal label As LongPtr, ByVal text As LongPtr)
Public Declare Sub gtk_label_set_text_with_mnemonic Lib "~gtk>" (ByVal label As LongPtr, ByVal text As LongPtr)
Public Declare Sub gtk_label_set_wrap Lib "~gtk>" (ByVal label As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_label_set_wrap_mode Lib "~gtk>" (ByVal label As LongPtr, ByVal mode As Long)
Public Declare Sub gtk_label_set_xalign Lib "~gtk>" (ByVal label As LongPtr, ByVal at As Single)
Public Declare Sub gtk_label_set_yalign Lib "~gtk>" (ByVal label As LongPtr, ByVal at As Single)
Public Declare Sub gtk_label_set_justify Lib "~gtk>" (ByVal label As LongPtr, ByVal how As Long)

Public Declare Function gtk_button_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_button_set_child Lib "~gtk>" (ByVal button As LongPtr, ByVal child As LongPtr)
Public Declare Function gtk_check_button_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_check_button_set_label Lib "~gtk>" (ByVal button As LongPtr, ByVal text As LongPtr)
Public Declare Sub gtk_check_button_set_active Lib "~gtk" (ByVal button As LongPtr, ByVal isOn As Long)
Public Declare Function gtk_check_button_get_active Lib "~gtk" (ByVal button As LongPtr) As Long
Public Declare Sub gtk_check_button_set_inconsistent Lib "~gtk>" (ByVal button As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_check_button_set_group Lib "~gtk" (ByVal button As LongPtr, ByVal other As LongPtr)
Public Declare Function gtk_toggle_button_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_toggle_button_set_active Lib "~gtk" (ByVal button As LongPtr, ByVal isOn As Long)
Public Declare Function gtk_toggle_button_get_active Lib "~gtk" (ByVal button As LongPtr) As Long
Public Declare Sub gtk_toggle_button_set_group Lib "~gtk" (ByVal button As LongPtr, ByVal other As LongPtr)
Public Declare Function gtk_frame_new Lib "~gtk" (ByVal text As LongPtr) As LongPtr
Public Declare Sub gtk_frame_set_label_widget Lib "~gtk>" (ByVal frame As LongPtr, ByVal label As LongPtr)

Public Declare Function gtk_entry_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_entry_set_max_length Lib "~gtk" (ByVal entry As LongPtr, ByVal most As Long)
Public Declare Sub gtk_entry_set_visibility Lib "~gtk>" (ByVal entry As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_entry_set_invisible_char Lib "~gtk>" (ByVal entry As LongPtr, ByVal character As Long)
Public Declare Sub gtk_entry_set_has_frame Lib "~gtk>" (ByVal entry As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_entry_set_alignment Lib "~gtk>" (ByVal entry As LongPtr, ByVal at As Single)
Public Declare Function gtk_editable_get_text Lib "~gtk" (ByVal entry As LongPtr) As LongPtr
Public Declare Sub gtk_editable_set_text Lib "~gtk" (ByVal entry As LongPtr, ByVal text As LongPtr)
Public Declare Sub gtk_editable_insert_text Lib "~gtk" (ByVal entry As LongPtr, ByVal text As LongPtr, ByVal bytes As Long, ByVal place As LongPtr)
Public Declare Sub gtk_editable_delete_text Lib "~gtk" (ByVal entry As LongPtr, ByVal first As Long, ByVal last As Long)
Public Declare Function gtk_editable_get_selection_bounds Lib "~gtk" (ByVal entry As LongPtr, ByVal first As LongPtr, ByVal last As LongPtr) As Long
Public Declare Sub gtk_editable_select_region Lib "~gtk" (ByVal entry As LongPtr, ByVal first As Long, ByVal last As Long)
Public Declare Function gtk_editable_get_position Lib "~gtk" (ByVal entry As LongPtr) As Long
Public Declare Sub gtk_editable_set_position Lib "~gtk" (ByVal entry As LongPtr, ByVal place As Long)
Public Declare Sub gtk_editable_set_editable Lib "~gtk>" (ByVal entry As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_editable_set_width_chars Lib "~gtk>" (ByVal entry As LongPtr, ByVal count As Long)
Public Declare Function gtk_editable_get_delegate Lib "~gtk" (ByVal entry As LongPtr) As LongPtr

Public Declare Function gtk_text_view_new Lib "~gtk" () As LongPtr
Public Declare Function gtk_text_view_get_buffer Lib "~gtk" (ByVal view As LongPtr) As LongPtr
Public Declare Sub gtk_text_view_set_editable Lib "~gtk>" (ByVal view As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_text_view_set_wrap_mode Lib "~gtk>" (ByVal view As LongPtr, ByVal mode As Long)
Public Declare Sub gtk_text_view_set_justification Lib "~gtk>" (ByVal view As LongPtr, ByVal how As Long)
Public Declare Sub gtk_text_view_set_accepts_tab Lib "~gtk>" (ByVal view As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_text_view_scroll_mark_onscreen Lib "~gtk>" (ByVal view As LongPtr, ByVal mark As LongPtr)
Public Declare Sub gtk_text_buffer_set_text Lib "~gtk" (ByVal buffer As LongPtr, ByVal text As LongPtr, ByVal bytes As Long)
Public Declare Function gtk_text_buffer_get_text Lib "~gtk" (ByVal buffer As LongPtr, ByVal first As LongPtr, ByVal last As LongPtr, _
    ByVal hidden As Long) As LongPtr
Public Declare Sub gtk_text_buffer_get_bounds Lib "~gtk" (ByVal buffer As LongPtr, ByVal first As LongPtr, ByVal last As LongPtr)
Public Declare Function gtk_text_buffer_get_selection_bounds Lib "~gtk" (ByVal buffer As LongPtr, ByVal first As LongPtr, ByVal last As LongPtr) As Long
Public Declare Sub gtk_text_buffer_get_iter_at_offset Lib "~gtk" (ByVal buffer As LongPtr, ByVal iter As LongPtr, ByVal place As Long)
Public Declare Sub gtk_text_buffer_select_range Lib "~gtk" (ByVal buffer As LongPtr, ByVal first As LongPtr, ByVal last As LongPtr)
Public Declare Function gtk_text_buffer_get_insert Lib "~gtk" (ByVal buffer As LongPtr) As LongPtr
Public Declare Function gtk_text_buffer_delete_selection Lib "~gtk" (ByVal buffer As LongPtr, ByVal byUser As Long, ByVal isEditable As Long) As Long
Public Declare Sub gtk_text_buffer_insert_at_cursor Lib "~gtk" (ByVal buffer As LongPtr, ByVal text As LongPtr, ByVal bytes As Long)
Public Declare Function gtk_text_buffer_get_char_count Lib "~gtk" (ByVal buffer As LongPtr) As Long
Public Declare Function gtk_text_view_get_iter_at_location Lib "~gtk" (ByVal view As LongPtr, ByVal iter As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Public Declare Function gtk_text_view_get_iter_at_position Lib "~gtk" (ByVal view As LongPtr, ByVal iter As LongPtr, ByVal trailing As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Public Declare Sub gtk_text_view_get_iter_location Lib "~gtk" (ByVal view As LongPtr, ByVal iter As LongPtr, ByVal place As LongPtr)
Public Declare Sub gtk_text_view_window_to_buffer_coords Lib "~gtk" (ByVal view As LongPtr, ByVal win As Long, ByVal x As Long, ByVal y As Long, ByVal outX As LongPtr, ByVal outY As LongPtr)
Public Declare Sub gtk_text_view_buffer_to_window_coords Lib "~gtk" (ByVal view As LongPtr, ByVal win As Long, ByVal x As Long, ByVal y As Long, ByVal outX As LongPtr, ByVal outY As LongPtr)
Public Declare Sub gtk_text_compute_cursor_extents Lib "~gtk" (ByVal text As LongPtr, ByVal place As LongPtr, ByVal strong As LongPtr, ByVal weak As LongPtr)
Public Declare Sub gtk_text_buffer_begin_user_action Lib "~gtk" (ByVal buffer As LongPtr)
Public Declare Sub gtk_text_buffer_end_user_action Lib "~gtk" (ByVal buffer As LongPtr)
Public Declare Function gtk_text_iter_get_offset Lib "~gtk" (ByVal iter As LongPtr) As Long

Public Declare Function gtk_scrolled_window_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_scrolled_window_set_child Lib "~gtk>" (ByVal box As LongPtr, ByVal child As LongPtr)
Public Declare Sub gtk_scrolled_window_set_has_frame Lib "~gtk>" (ByVal box As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_scrolled_window_set_policy Lib "~gtk>" (ByVal box As LongPtr, ByVal across As Long, ByVal down As Long)
Public Declare Sub gtk_scrolled_window_set_overlay_scrolling Lib "~gtk>" (ByVal box As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_label_set_ellipsize Lib "~gtk>" (ByVal label As LongPtr, ByVal way As Long)
Public Declare Function gtk_scrolled_window_get_vadjustment Lib "~gtk" (ByVal box As LongPtr) As LongPtr
Public Declare Function gtk_string_list_new Lib "~gtk" (ByVal texts As LongPtr) As LongPtr
Public Declare Sub gtk_string_list_splice Lib "~gtk" (ByVal list As LongPtr, ByVal at As Long, ByVal gone As Long, ByVal texts As LongPtr)
Public Declare Function gtk_string_object_get_string Lib "~gtk" (ByVal item As LongPtr) As LongPtr
Public Declare Function gtk_single_selection_new Lib "~gtk" (ByVal list As LongPtr) As LongPtr
Public Declare Sub gtk_single_selection_set_autoselect Lib "~gtk" (ByVal choice As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_single_selection_set_can_unselect Lib "~gtk" (ByVal choice As LongPtr, ByVal isOn As Long)
Public Declare Function gtk_single_selection_get_selected Lib "~gtk" (ByVal choice As LongPtr) As Long
Public Declare Sub gtk_single_selection_set_selected Lib "~gtk" (ByVal choice As LongPtr, ByVal at As Long)
Public Declare Function gtk_multi_selection_new Lib "~gtk" (ByVal list As LongPtr) As LongPtr
Public Declare Function gtk_selection_model_is_selected Lib "~gtk" (ByVal model As LongPtr, ByVal at As Long) As Long
Public Declare Function gtk_selection_model_select_item Lib "~gtk" (ByVal model As LongPtr, ByVal at As Long, ByVal alone As Long) As Long
Public Declare Function gtk_selection_model_unselect_item Lib "~gtk" (ByVal model As LongPtr, ByVal at As Long) As Long
Public Declare Function gtk_signal_list_item_factory_new Lib "~gtk" () As LongPtr
Public Declare Function gtk_list_item_get_item Lib "~gtk" (ByVal row As LongPtr) As LongPtr
Public Declare Function gtk_list_item_get_position Lib "~gtk" (ByVal row As LongPtr) As Long
Public Declare Function gtk_list_item_get_child Lib "~gtk" (ByVal row As LongPtr) As LongPtr
Public Declare Sub gtk_list_item_set_child Lib "~gtk" (ByVal row As LongPtr, ByVal child As LongPtr)
Public Declare Function gtk_popover_get_type Lib "~gtk*" () As LongPtr
Public Declare Function gtk_event_controller_get_widget Lib "~gtk*" (ByVal controller As LongPtr) As LongPtr
Public Declare Function gtk_list_view_get_type Lib "~gtk*" () As LongPtr
Public Declare Function gtk_label_get_type Lib "~gtk*" () As LongPtr
Public Declare Sub gtk_widget_set_valign Lib "~gtk>" (ByVal widget As LongPtr, ByVal align As Long)
Public Declare Function gtk_grid_view_new Lib "~gtk" (ByVal choice As LongPtr, ByVal factory As LongPtr) As LongPtr
Public Declare Sub gtk_grid_view_set_max_columns Lib "~gtk>" (ByVal view As LongPtr, ByVal most As Long)
Public Declare Sub gtk_orientable_set_orientation Lib "~gtk>" (ByVal thing As LongPtr, ByVal way As Long)
Public Declare Function gtk_scrolled_window_get_hadjustment Lib "~gtk" (ByVal window As LongPtr) As LongPtr
Public Declare Function gtk_list_view_new Lib "~gtk" (ByVal choice As LongPtr, ByVal factory As LongPtr) As LongPtr

Public Declare Function gtk_widget_get_first_child Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Function gtk_widget_get_last_child Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Function gtk_widget_get_next_sibling Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Function gtk_widget_get_width Lib "~gtk" (ByVal widget As LongPtr) As Long
Public Declare Function gtk_widget_get_height Lib "~gtk" (ByVal widget As LongPtr) As Long
Public Declare Sub gtk_widget_set_hexpand Lib "~gtk>" (ByVal widget As LongPtr, ByVal expand As Long)
Public Declare Function gtk_widget_activate_action_variant Lib "~gtk" (ByVal widget As LongPtr, ByVal name As LongPtr, ByVal value As LongPtr) As Long
Public Declare Function g_variant_new_uint32 Lib "~glib*" (ByVal value As Long) As LongPtr
Public Declare Function g_variant_ref_sink Lib "~glib*" (ByVal value As LongPtr) As LongPtr
Public Declare Sub g_variant_unref Lib "~glib>" (ByVal value As LongPtr)
Public Declare Function gtk_drop_down_new Lib "~gtk" (ByVal model As LongPtr, ByVal expression As LongPtr) As LongPtr
Public Declare Function gtk_drop_down_get_selected Lib "~gtk" (ByVal list As LongPtr) As Long
Public Declare Sub gtk_drop_down_set_factory Lib "~gtk>" (ByVal list As LongPtr, ByVal factory As LongPtr)
Public Declare Sub gtk_widget_set_margin_start Lib "~gtk>" (ByVal widget As LongPtr, ByVal margin As Long)
Public Declare Function gtk_image_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_image_set_pixel_size Lib "~gtk>" (ByVal image As LongPtr, ByVal size As Long)
Public Declare Sub gtk_image_set_from_paintable Lib "~gtk>" (ByVal image As LongPtr, ByVal paintable As LongPtr)
Public Declare Sub gtk_drop_down_set_selected Lib "~gtk" (ByVal list As LongPtr, ByVal at As Long)
Public Declare Function gtk_menu_button_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_menu_button_set_popover Lib "~gtk>" (ByVal button As LongPtr, ByVal popover As LongPtr)
Public Declare Sub gtk_menu_button_popup Lib "~gtk" (ByVal button As LongPtr)
Public Declare Sub gtk_menu_button_popdown Lib "~gtk" (ByVal button As LongPtr)
Public Declare Sub gtk_widget_set_halign Lib "~gtk>" (ByVal widget As LongPtr, ByVal how As Long)
Public Declare Function gdk_event_get_event_type Lib "~gtk" (ByVal ev As LongPtr) As Long
Public Declare Function gdk_event_get_modifier_state Lib "~gtk" (ByVal ev As LongPtr) As Long
Public Declare Function gdk_event_get_position Lib "~gtk" (ByVal ev As LongPtr, ByVal x As LongPtr, ByVal y As LongPtr) As Long
Public Declare Function gdk_button_event_get_button Lib "~gtk" (ByVal ev As LongPtr) As Long
Public Declare Function gtk_widget_get_native Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Sub gtk_native_get_surface_transform Lib "~gtk" (ByVal native As LongPtr, ByVal x As LongPtr, ByVal y As LongPtr)
Public Declare Function gtk_widget_translate_coordinates Lib "~gtk" (ByVal from As LongPtr, ByVal into As LongPtr, ByVal x As Double, ByVal y As Double, _
    ByVal outX As LongPtr, ByVal outY As LongPtr) As Long
Public Declare Function gtk_popover_new Lib "~gtk" () As LongPtr
Public Declare Sub gtk_popover_set_child Lib "~gtk>" (ByVal popover As LongPtr, ByVal child As LongPtr)
Public Declare Sub gtk_popover_set_has_arrow Lib "~gtk>" (ByVal popover As LongPtr, ByVal has As Long)
Public Declare Sub gtk_scrolled_window_set_propagate_natural_height Lib "~gtk>" (ByVal box As LongPtr, ByVal isOn As Long)
Public Declare Sub gtk_scrolled_window_set_max_content_height Lib "~gtk>" (ByVal box As LongPtr, ByVal high As Long)
Public Declare Function gtk_adjustment_get_upper Lib "~gtk" (ByVal a As LongPtr) As Double
Public Declare Function gtk_adjustment_new Lib "~gtk" (ByVal value As Double, ByVal lower As Double, ByVal upper As Double, ByVal small As Double, _
    ByVal large As Double, ByVal page As Double) As LongPtr
Public Declare Sub gtk_adjustment_configure Lib "~gtk" (ByVal a As LongPtr, ByVal value As Double, ByVal lower As Double, ByVal upper As Double, _
    ByVal small As Double, ByVal large As Double, ByVal page As Double)
Public Declare Function gtk_adjustment_get_value Lib "~gtk" (ByVal a As LongPtr) As Double
Public Declare Sub gtk_adjustment_set_value Lib "~gtk" (ByVal a As LongPtr, ByVal value As Double)
Public Declare Function gtk_scrollbar_new Lib "~gtk" (ByVal way As Long, ByVal a As LongPtr) As LongPtr

Public Declare Function gtk_picture_new Lib "~gtk" () As LongPtr
Public Declare Function gtk_widget_get_state_flags Lib "~gtk" (ByVal widget As LongPtr) As Long
Public Declare Sub gtk_widget_set_opacity Lib "~gtk>" (ByVal widget As LongPtr, ByVal opacity As Double)
Public Declare Sub gtk_picture_set_paintable Lib "~gtk>" (ByVal picture As LongPtr, ByVal paintable As LongPtr)
Public Declare Function gtk_widget_get_mapped Lib "~gtk" (ByVal widget As LongPtr) As Long
Public Declare Function gtk_widget_get_style_context Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Function gtk_style_context_lookup_color Lib "~gtk" (ByVal context As LongPtr, ByVal name As LongPtr, ByVal color As LongPtr) As Long
Public Declare Function gdk_memory_texture_new Lib "~gtk*" (ByVal wide As Long, ByVal high As Long, ByVal format As Long, ByVal bytes As LongPtr, ByVal stride As LongPtr) As LongPtr
Public Declare Sub gdk_toplevel_set_icon_list Lib "~gtk>" (ByVal toplevel As LongPtr, ByVal list As LongPtr)
Public Declare Function g_malloc Lib "~glib*" (ByVal size As LongPtr) As LongPtr
Public Declare Function g_bytes_new_take Lib "~glib*" (ByVal data As LongPtr, ByVal size As LongPtr) As LongPtr
Public Declare Sub g_bytes_unref Lib "~glib*" (ByVal bytes As LongPtr)
Public Declare Function g_list_append Lib "~glib*" (ByVal list As LongPtr, ByVal thing As LongPtr) As LongPtr
Public Declare Sub g_list_free Lib "~glib>" (ByVal list As LongPtr)

Public Declare Function g_menu_new Lib "~gio*" () As LongPtr
Public Declare Sub g_menu_remove_all Lib "~gio>" (ByVal menu As LongPtr)
Public Declare Sub g_menu_append_item Lib "~gio>" (ByVal menu As LongPtr, ByVal item As LongPtr)
Public Declare Sub g_menu_append_section Lib "~gio>" (ByVal menu As LongPtr, ByVal label As LongPtr, ByVal section As LongPtr)
Public Declare Function g_menu_item_new Lib "~gio*" (ByVal label As LongPtr, ByVal action As LongPtr) As LongPtr
Public Declare Sub g_menu_item_set_attribute_value Lib "~gio>" (ByVal item As LongPtr, ByVal name As LongPtr, ByVal value As LongPtr)
Public Declare Sub g_menu_item_set_submenu Lib "~gio>" (ByVal item As LongPtr, ByVal menu As LongPtr)
Public Declare Function g_simple_action_group_new Lib "~gio*" () As LongPtr
Public Declare Sub g_action_map_add_action Lib "~gio>" (ByVal group As LongPtr, ByVal action As LongPtr)
Public Declare Function g_simple_action_new Lib "~gio*" (ByVal name As LongPtr, ByVal kind As LongPtr) As LongPtr
Public Declare Function g_simple_action_new_stateful Lib "~gio*" (ByVal name As LongPtr, ByVal kind As LongPtr, ByVal state As LongPtr) As LongPtr
Public Declare Sub g_simple_action_set_enabled Lib "~gio>" (ByVal action As LongPtr, ByVal isOn As Long)
Public Declare Function g_variant_new_string Lib "~glib*" (ByVal text As LongPtr) As LongPtr
Public Declare Function g_variant_new_boolean Lib "~glib*" (ByVal value As Long) As LongPtr
Public Declare Function g_type_check_instance_is_a Lib "~gobject*" (ByVal thing As LongPtr, ByVal kind As LongPtr) As Long
Public Declare Function gtk_popover_menu_get_type Lib "~gtk*" () As LongPtr
Public Declare Function gtk_popover_menu_bar_new_from_model Lib "~gtk" (ByVal model As LongPtr) As LongPtr
Public Declare Function gtk_popover_menu_new_from_model_full Lib "~gtk" (ByVal model As LongPtr, ByVal flags As Long) As LongPtr
Public Declare Sub gtk_popover_set_pointing_to Lib "~gtk" (ByVal popover As LongPtr, ByVal place As LongPtr)
Public Declare Sub gtk_popover_popup Lib "~gtk" (ByVal popover As LongPtr)
Public Declare Sub gtk_popover_popdown Lib "~gtk" (ByVal popover As LongPtr)
Public Declare Sub gtk_widget_insert_action_group Lib "~gtk>" (ByVal widget As LongPtr, ByVal name As LongPtr, ByVal group As LongPtr)
Public Declare Sub gtk_widget_set_parent Lib "~gtk>" (ByVal widget As LongPtr, ByVal parent As LongPtr)
Public Declare Function gdk_display_get_default_seat Lib "~gtk" (ByVal display As LongPtr) As LongPtr
Public Declare Function gdk_seat_get_pointer Lib "~gtk" (ByVal seat As LongPtr) As LongPtr
Public Declare Function gdk_surface_get_device_position Lib "~gtk" (ByVal surface As LongPtr, ByVal device As LongPtr, ByVal x As LongPtr, ByVal y As LongPtr, ByVal mask As LongPtr) As Long

Public Declare Function g_signal_connect_data Lib "~gobject" (ByVal instance As LongPtr, ByVal signal As LongPtr, ByVal handler As LongPtr, _
    ByVal data As LongPtr, ByVal destroy As LongPtr, ByVal flags As Long) As LongLong
Public Declare Function g_object_ref_sink Lib "~gobject" (ByVal thing As LongPtr) As LongPtr
Public Declare Function g_object_ref Lib "~gobject*" (ByVal thing As LongPtr) As LongPtr
Public Declare Sub g_object_unref Lib "~gobject>" (ByVal thing As LongPtr)
Public Declare Sub g_object_set_data Lib "~gobject>" (ByVal thing As LongPtr, ByVal key As LongPtr, ByVal data As LongPtr)
Public Declare Function g_object_get_data Lib "~gobject" (ByVal thing As LongPtr, ByVal key As LongPtr) As LongPtr
Public Declare Sub g_object_get_property Lib "~gobject" (ByVal thing As LongPtr, ByVal name As LongPtr, ByVal value As LongPtr)
Public Declare Function g_value_get_string Lib "~gobject*" (ByVal value As LongPtr) As LongPtr
Public Declare Sub g_value_unset Lib "~gobject*" (ByVal value As LongPtr)
Public Declare Function g_list_model_get_n_items Lib "~gio" (ByVal list As LongPtr) As Long
Public Declare Function g_list_model_get_item Lib "~gio" (ByVal list As LongPtr, ByVal at As Long) As LongPtr
Public Declare Function g_idle_add_full Lib "~glib" (ByVal priority As Long, ByVal handler As LongPtr, ByVal data As LongPtr, ByVal gone As LongPtr) As Long
Public Declare Function g_signal_lookup Lib "~gobject*" (ByVal name As LongPtr, ByVal kind As LongPtr) As Long
Public Declare Function g_signal_handler_find Lib "~gobject" (ByVal thing As LongPtr, ByVal mask As Long, ByVal signal As Long, ByVal detail As Long, _
    ByVal closure As LongPtr, ByVal handler As LongPtr, ByVal data As LongPtr) As LongPtr
Public Declare Sub g_signal_stop_emission_by_name Lib "~gobject" (ByVal thing As LongPtr, ByVal signal As LongPtr)
Public Declare Function g_strndup Lib "~glib*" (ByVal text As LongPtr, ByVal count As LongPtr) As LongPtr
Public Declare Sub gtk_text_buffer_insert Lib "~gtk" (ByVal buffer As LongPtr, ByVal iter As LongPtr, ByVal text As LongPtr, ByVal count As Long)
Public Declare Sub g_return_if_fail_warning Lib "~glib*" (ByVal domain As LongPtr, ByVal place As LongPtr, ByVal expected As LongPtr)
Public Declare Function g_signal_add_emission_hook Lib "~gobject" (ByVal signal As Long, ByVal detail As Long, ByVal hook As LongPtr, ByVal data As LongPtr, _
    ByVal gone As LongPtr) As LongPtr
Public Declare Sub g_signal_handler_block Lib "~gobject>" (ByVal thing As LongPtr, ByVal id As LongPtr)
Public Declare Sub g_signal_handler_unblock Lib "~gobject>" (ByVal thing As LongPtr, ByVal id As LongPtr)
Public Declare Function g_signal_handler_is_connected Lib "~gobject" (ByVal thing As LongPtr, ByVal id As LongPtr) As Long
Public Declare Sub g_signal_emit_by_name Lib "~gobject" (ByVal thing As LongPtr, ByVal name As LongPtr, ByVal value As LongPtr, ByVal result As LongPtr)
Public Declare Function gdk_event_get_time Lib "~gtk" (ByVal ev As LongPtr) As Long
Public Declare Function gdk_key_event_get_keyval Lib "~gtk" (ByVal ev As LongPtr) As Long
Public Declare Function gdk_key_event_get_keycode Lib "~gtk" (ByVal ev As LongPtr) As Long
Public Declare Sub gdk_scroll_event_get_deltas Lib "~gtk" (ByVal ev As LongPtr, ByVal x As LongPtr, ByVal y As LongPtr)
Public Declare Function gdk_scroll_event_get_direction Lib "~gtk" (ByVal ev As LongPtr) As Long
Public Declare Function gtk_widget_get_root Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Function gtk_window_get_toplevels Lib "~gtk" () As LongPtr
Public Declare Sub g_object_set_data_full Lib "~gobject" (ByVal thing As LongPtr, ByVal key As LongPtr, ByVal data As LongPtr, ByVal gone As LongPtr)
Public Declare Function gdk_event_ref Lib "~gtk*" (ByVal ev As LongPtr) As LongPtr
Public Declare Sub gdk_event_unref Lib "~gtk>" (ByVal ev As LongPtr)
Public Declare Function gdk_event_get_surface Lib "~gtk" (ByVal ev As LongPtr) As LongPtr
Public Declare Function gdk_surface_get_mapped Lib "~gtk" (ByVal surface As LongPtr) As Long
Public Declare Sub g_free Lib "~glib*" (ByVal p As LongPtr)
Public Declare Function g_get_monotonic_time Lib "~glib*" () As LongLong
Public Declare Function g_strdup Lib "~glib*" (ByVal text As LongPtr) As LongPtr
Public Declare Function g_main_context_acquire Lib "~glib" (ByVal context As LongPtr) As Long
Public Declare Function g_main_context_iteration Lib "~glib" (ByVal context As LongPtr, ByVal block As Long) As Long
Public Declare Sub gtk_widget_set_size_request Lib "~gtk>" (ByVal widget As LongPtr, ByVal wide As Long, ByVal high As Long)

Public Declare Function gtk_widget_get_frame_clock Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Sub gtk_widget_unset_state_flags Lib "~gtk" (ByVal widget As LongPtr, ByVal flags As Long)
Public Declare Function gtk_widget_paintable_new Lib "~gtk" (ByVal widget As LongPtr) As LongPtr
Public Declare Function gdk_paintable_get_intrinsic_width Lib "~gtk" (ByVal paintable As LongPtr) As Long
Public Declare Function gdk_paintable_get_intrinsic_height Lib "~gtk" (ByVal paintable As LongPtr) As Long
Public Declare Sub gdk_paintable_snapshot Lib "~gtk" (ByVal paintable As LongPtr, ByVal snapshot As LongPtr, ByVal wide As Double, ByVal high As Double)
Public Declare Function gtk_snapshot_new Lib "~gtk" () As LongPtr
Public Declare Function gtk_snapshot_free_to_node Lib "~gtk" (ByVal snapshot As LongPtr) As LongPtr
Public Declare Function gsk_renderer_render_texture Lib "~gtk" (ByVal renderer As LongPtr, ByVal node As LongPtr, ByVal area As LongPtr) As LongPtr
Public Declare Sub gsk_render_node_unref Lib "~gtk" (ByVal node As LongPtr)
Public Declare Function gdk_texture_get_width Lib "~gtk" (ByVal texture As LongPtr) As Long
Public Declare Function gdk_texture_get_height Lib "~gtk" (ByVal texture As LongPtr) As Long
Public Declare Sub gdk_texture_download Lib "~gtk" (ByVal texture As LongPtr, ByVal data As LongPtr, ByVal stride As LongPtr)

' (PerThread, not PerFormThread: GTK's thread makes some too, also in a program that has only one of its own)
Private PerThread mTexts(0 To 15) As LongLong      ' the last texts that U made for this thread
Private PerThread mText As Long

' The function Entry (a BSTR) of the library Lib (a BSTR). Slot keeps its address. Errors 53: it is not there; 453: it is too old.
Public Function GtkAddress(Slot As LongLong, ByVal Lib As LongLong, ByVal Entry As LongLong) As LongLong
    Dim a As LongLong, h As LongLong, files() As String, i As Long, name As String
    a = AtomicAdd(Slot, 0)
    If a <> 0 Then GtkAddress = a: Exit Function
    name = Mid$(StrTake(StrCopy(Lib)), 2)
    If Right$(name, 1) = ">" Or Right$(name, 1) = "*" Then name = Left$(name, Len(name) - 1)
    files = Split(GtkPlace.GtkFiles(name), "|")
    For i = 0 To UBound(files)
        If SysLoadLibrary(files(i), h) = 0 Then Exit For
        h = 0
    Next
    If h = 0 Then NoGtk files(0)
    name = StrTake(StrCopy(Entry))
    a = SysProcAddress(h, name, 0)
    If a = 0 Then Err.Raise 453, , "This program needs a newer GTK 4 than this computer has (" & name & " in " & files(0) & ")"
    AtomicCompareExchange Slot, a, 0
    GtkAddress = a
End Function

' Which file is missing: GTK, one that it needs, or it cannot be known.
Private Sub NoGtk(ByVal File As String)
    Dim gone As String, i As Long, gtk() As String
    gtk = Split(GtkPlace.GtkFiles("gtk"), "|")
    For i = 0 To UBound(gtk)
        gone = GtkPlace.MissingFile(gtk(i), "")
        If gone <> gtk(i) Then Exit For
    Next
    If gone = "" Then
        If GtkPlace.MissingFile(File, "") = "" Then Err.Raise 48, , "This program needs GTK 4, which could not be loaded (" & File & ")"
        gone = File
    End If
    If i > UBound(gtk) Then Err.Raise 53, , "This program needs GTK 4, which was not found on this computer (" & gtk(0) & ")"
    Err.Raise 53, , "This program needs GTK 4, but a file that belongs to it was not found: " & gone
End Sub

' Text for a call of GTK; it is there until 16 others have been made.
Public Function U(ByRef Text As String) As LongLong
    Dim n As LongLong
    mText = (mText + 1) And 15
    If mTexts(mText) <> 0 Then MemFree mTexts(mText)
    mTexts(mText) = Utf8Of(Text, n)
    U = mTexts(mText)
End Function

' This thread makes no more of them.
Public Sub TextsEnd()
    Dim i As Long
    For i = 0 To 15
        If mTexts(i) <> 0 Then MemFree mTexts(i): mTexts(i) = 0
    Next
End Sub

' The text at Text goes along with a call that nobody waits for (GtkThread): it is not freed here any more. False: it is none of U's.
Public Function TextGoes(ByVal Text As LongLong) As Boolean
    Dim i As Long
    For i = 0 To 15
        If mTexts(i) = Text Then mTexts(i) = 0: TextGoes = True: Exit Function
    Next
End Function

Public Function GtkText(ByVal Text As LongLong) As String
    Dim n As LongLong, p As LongLong, d As LongLong, i As LongLong, c As Long, k As Long
    If Text = 0 Then Exit Function
    Do While MemByte(Text + n) <> 0: n = n + 1: Loop
    If n = 0 Then Exit Function
    GtkText = String$(n, 32)
    p = StrPtr(GtkText): d = p
    ' (GTK's texts are always whole UTF-8)
    Do While i < n
        c = MemByte(Text + i): i = i + 1
        If c >= 192 Then
            If c >= 240 Then k = 3: c = c And 7 Else If c >= 224 Then k = 2: c = c And 15 Else k = 1: c = c And 31
            For k = k To 1 Step -1
                c = c * 64 Or (MemByte(Text + i) And 63): i = i + 1
            Next
        End If
        If c > 65535 Then
            c = c - 65536
            MemInteger(d) = (c \ 1024) - 10240: d = d + 2                 ' &HD800
            c = 56320 + (c And 1023)
        End If
        MemInteger(d) = IIf(c > 32767, c - 65536, c): d = d + 2
    Loop
    GtkText = Left$(GtkText, (d - p) \ 2)
End Function
