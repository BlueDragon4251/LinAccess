#pragma once
#include <QStringList>
namespace linaccess::native_form_control_metadata {
inline const QStringList types{"TextBox","Label","CommandButton","CheckBox","ComboBox","ListBox","OptionGroup","Subform","Tab","Page"};
inline const QStringList keys{"type","name","caption","control_source","left","top","width","height","row_source_type","row_source","onclick","column_count","bound_column","column_widths","default_value","format","input_mask","source_object","link_master_field","link_child_field","link_edit_existing","link_add_new","link_delete_existing","container","tab_style"};
inline const QStringList stateKeys{"visible","enabled","locked","tab_stop","tab_index","tag","control_tip_text","auto_tab","triple_state","enter_key_behavior"};
inline const QStringList listPolicyKeys{"list_rows","list_width_twips","column_heads","limit_to_list","auto_expand","multi_select"};
inline const QStringList styleKeys{"font","fore_color","back_color","back_style","text_align"};
}
