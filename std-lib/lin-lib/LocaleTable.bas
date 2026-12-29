Attribute VB_Name = "LocaleTable"
' The locales of Linux with the values Windows has for them (vb6-lang/00-foundations.md "Where locale data comes from").
' Made by tools/locale-table/make-table.pl: do not edit. SysLin.SysLocale reads it.
Option Explicit

' One locale is: # name | digits | marks | minus | currency symbol | date separator | time separator | short date | long date |
' time | AM | PM | number of its names. The digits: group size, IDIGITS, ILZERO, INEGNUMBER, the group size of money, ICURRDIGITS,
' ICURRENCY, INEGCURR (hex), ITIMEMARKPOSN, IFIRSTDAYOFWEEK, IFIRSTWEEKOFYEAR. The marks: the point and the thousands separator,
' and those of money. A minus that is not given is "-".
Public Const LOCALE_ROWS As String = _
    "#aa_DJ|32113001050|.,.,||Fdj|/|:|dd/MM/yyyy|dddd, MMMM dd, yyyy|h:mm:ss tt|saaku|carra|0" & _
    "#aa_ER|32113201000|.,.,||Nfk|/|:|dd/MM/yyyy|dddd, MMMM dd, yyyy|h:mm:ss tt|saaku|carra|1" & _
    "#aa_ET|32113201060|.,.,||Br|/|:|dd/MM/yyyy|dddd, MMMM dd, yyyy|h:mm:ss tt|saaku|carra|1" & _
    "#af_ZA|32113201060|, , ||R|-|:|yyyy-MM-dd|dddd dd MMMM yyyy|HH:mm:ss|vm.|nm.|2" & _
    "#ak_GH|32113201000|.,.,||GH₵|/|:|yyyy/MM/dd|dddd, yyyy MMMM dd|h:mm:ss tt|AN|EW|3" & _
    "#am_ET|32113201060|.,.,||ብር|/|:|dd/MM/yyyy|yyyy MMMM d, dddd|h:mm:ss tt|ጥዋት|ከሰዓት|4" & _
    "#ar_AE|32113238050|.,.,||د.إ.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|5" & _
    "#ar_BH|32113338050|.,.,||د.ب.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|6" & _
    "#ar_DZ|32113238050|.,.,||د.ج.‏|-|:|dd-MM-yyyy|dd MMMM, yyyy|H:mm:ss|ص|م|7" & _
    "#ar_EG|32113238050|.,.,||ج.م.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|5" & _
    "#ar_IN|3211322C060|.,.,||₹|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|5" & _
    "#ar_IQ|32113238050|.,.,||د.ع.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|8" & _
    "#ar_JO|32113338050|.,.,||د.ا.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|8" & _
    "#ar_KW|32113338050|.,.,||د.ك.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|5" & _
    "#ar_LB|32113238000|.,.,||ل.ل.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|8" & _
    "#ar_LY|32113338050|.,.,||د.ل.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|5" & _
    "#ar_MA|32113238000|.,.,||د.م.‏|-|:|dd-MM-yyyy|dd MMMM, yyyy|H:mm:ss|ص|م|9" & _
    "#ar_OM|32113338060|.,.,||ر.ع.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|5" & _
    "#ar_QA|32113238050|.,.,||ر.ق.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|5" & _
    "#ar_SA|3211322C060|.,.,||⃁|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|5" & _
    "#ar_SD|32113238050|.,.,||ج.س.|/|:|d/M/yyyy|dddd، d MMMM yyyy|h:mm:ss tt|ص|م|10" & _
    "#ar_SS|32113238000|.,.,||£|/|:|d/M/yyyy|dddd، d MMMM yyyy|h:mm:ss tt|ص|م|10" & _
    "#ar_SY|32113238050|.,.,||ل.س.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|8" & _
    "#ar_TN|32113338000|.,.,||د.ت.‏|-|:|dd-MM-yyyy|dd MMMM, yyyy|H:mm:ss|ص|م|7" & _
    "#ar_YE|32113238050|.,.,||ر.ي.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ص|م|5" & _
    "#az_AZ|32113238000|,.,.||₼|.|:|dd.MM.yyyy|d MMMM yyyy, dddd|HH:mm:ss|AM|PM|11" & _
    "#az_IR|32113238000|,.,.||ريال|.|:|dd.MM.yyyy|d MMMM yyyy, dddd|HH:mm:ss|AM|PM|11" & _
    "#as_IN|3211322C160|.,.,||₹|-|:|dd-MM-yyyy|yyyy,MMMM dd, dddd|tt h:mm:ss|পূৰ্বাহ্ন|অপৰাহ্ন|12" & _
    "#ast_ES|32113238002|,.,.||€|/|:|d/M/yyyy|dddd, d MMMM 'de' yyyy|HH:mm:ss|AM|PM|13" & _
    "#be_BY|32113238000|, , ||Br|.|:|dd.MM.yy|d MMMM yyyy|HH:mm:ss|||14" & _
    "#be_BY@latin|32113238000|, , ||Br|.|:|dd.MM.yy|d MMMM yyyy|HH:mm:ss|||14" & _
    "#bem_ZM|32113201000|.,.,||K|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|uluchelo|akasuba|15" & _
    "#ber_DZ|32113238050|, , ||DA|-|:|dd-MM-yyyy|dd MMMM, yyyy|H:mm:ss|||16" & _
    "#bg_BG|32113238002|, , ||лв.|.|:|d.M.yyyy 'г.'|dd MMMM yyyy 'г.'|H:mm:ss|||17" & _
    "#bho_IN|32113201060|.,.,||₹|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|h:mm:ss tt|AM|PM|18" & _
    "#bho_NP|32113201060|.,.,||रु|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|h:mm:ss tt|AM|PM|18" & _
    "#bn_BD|32113215060|.,.,||৳|/|:|d/M/yyyy|dddd, d MMMM, yyyy|h:mm:ss tt|AM|PM|19" & _
    "#bn_IN|3211322C060|.,.,||₹|-|.|dd-MM-yy|dd MMMM yyyy|HH.mm.ss|AM|PM|20" & _
    "#bo_CN|32113202000|.,.,||¥|/|:|yyyy/M/d|yyyy'ལོའི་ཟླ' M'ཚེས' d|HH:mm:ss|སྔ་དྲོ|ཕྱི་དྲོ|21" & _
    "#bo_IN|32113229060|.,.,||₹|-|:|yyyy-MM-dd|yyyy MMMMའི་ཚེས་d, dddd|h:mm:ss tt|སྔ་དྲོ་|ཕྱི་དྲོ་|22" & _
    "#br_FR|32113238002|, , ||€|/|:|dd/MM/yyyy|dddd d MMMM yyyy|HH:mm:ss|A.M.|G.M.|23" & _
    "#brx_IN|32113229160|.,.,||₹|-|:|dd-MM-yyyy|d MMMM yyyy, dddd|tt h:mm:ss|फुं|बेलासे|24" & _
    "#bs_BA|32113238000|,.,.||KM|. |:|d. M. yyyy.|dddd, d. MMMM yyyy.|HH:mm:ss|AM|PM|25" & _
    "#byn_ER|32113201000|.,.,||Nfk|/|:|dd/MM/yyyy|dddd፡ dd MMMM ግርጋ yyyy gg|h:mm:ss tt|ፋዱስ ጃብ|ፋዱስ ደምቢ|26" & _
    "#ca_AD|32113238002|,.,.||€|/|:|d/M/yyyy|dddd, d MMMM 'de' yyyy|H:mm:ss|a. m.|p. m.|27" & _
    "#ca_ES|32113238002|,.,.||€|/|:|d/M/yyyy|dddd, d MMMM 'de' yyyy|H:mm:ss|a. m.|p. m.|27" & _
    "#ca_ES@valencia|32113238002|,.,.||€|/|:|d/M/yyyy|dddd, d MMMM 'de' yyyy|H:mm:ss|a. m.|p. m.|27" & _
    "#ca_FR|32113238002|,.,.||€|/|:|d/M/yyyy|dddd, d MMMM 'de' yyyy|H:mm:ss|a. m.|p. m.|27" & _
    "#ca_IT|32113238002|,.,.||€|/|:|d/M/yyyy|dddd, d MMMM 'de' yyyy|H:mm:ss|a. m.|p. m.|27" & _
    "#ce_RU|32113238002|.,.,||₽|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|AM|PM|28" & _
    "#chr_US|32113201060|.,.,||$|/|:|M/d/yyyy|dddd, MMMM dd,yyyy|h:mm:ss tt|AM|PM|29" & _
    "#ckb_IQ|32113202060|.,.,||د.ع.‏|/|:|yyyy/MM/dd|dddd, dd MMMM, yyyy|hh:mm:ss tt|پ.ن|د.ن|30" & _
    "#cs_CZ|32113238002|, , ||Kč|.|:|dd.MM.yyyy|dddd d. MMMM yyyy|H:mm:ss|dop.|odp.|31" & _
    "#cv_RU|32113238002|, , ||₽|.|:|dd.MM.yyyy|dddd, d MMMM yyyy 'ҫ'.|HH:mm:ss|AM|PM|32" & _
    "#cy_GB|32113201002|.,.,||£|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|HH:mm:ss|AM|PM|33" & _
    "#da_DK|32113238002|,.,.||kr.|-|:|dd-MM-yyyy|d. MMMM yyyy|HH:mm:ss|||34" & _
    "#de_AT|32113229002|, ,.||€|.|:|dd.MM.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|AM|PM|35" & _
    "#de_BE|32113238002|,.,.||€|.|:|dd.MM.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|AM|PM|36" & _
    "#de_CH|32113222002|.’.’||CHF|.|:|dd.MM.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|AM|PM|36" & _
    "#de_DE|32113238002|,.,.||€|.|:|dd.MM.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|||37" & _
    "#de_IT|32113238002|,.,.||€|.|:|dd.MM.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|AM|PM|35" & _
    "#de_LI|32113229002|.’.’||CHF|.|:|dd.MM.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|AM|PM|36" & _
    "#de_LU|32113238002|,.,.||€|.|:|dd.MM.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|AM|PM|36" & _
    "#doi_IN|32113201060|.,.,||₹|/|:|d/M/yyyy|dddd, d, MMMM yyyy|h:mm:ss tt|सवेर|स’ञ|38" & _
    "#dsb_DE|32113238002|,.,.||€|. |:|d. M. yyyy|dddd, d. MMMM yyyy|HH:mm:ss|||39" & _
    "#dv_MV|3211323A060|.,.,||ރ.|/|:|dd/MM/yy|ddd, yyyy MMMM dd|HH:mm:ss|މކ|މފ|40" & _
    "#dz_BT|32113201060|.,.,||Nu.|-|:|yyyy-MM-dd|dddd, སྤྱི་ལོ་yyyy MMMM ཚེས་dd|ཆུ་ཚོད་h:mm:ss tt|སྔ་ཆ་|ཕྱི་ཆ་|41" & _
    "#el_GR|32113238002|,.,.||€|/|:|d/M/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|πμ|μμ|42" & _
    "#el_CY|32113238000|,.,.||€|/|:|d/M/yyyy|dddd d MMMM yyyy|h:mm:ss tt|π.μ.|μ.μ.|43" & _
    "#en_AG|32113201060|.,.,||$|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|am|pm|44" & _
    "#en_AU|32113201000|.,.,||$|/|:|d/MM/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|AM|PM|45" & _
    "#en_BW|32113201060|.,.,||P|/|:|dd/MM/yyyy|dddd, dd MMMM yyyy|HH:mm:ss|am|pm|44" & _
    "#en_CA|32113201060|.,.,||$|-|:|yyyy-MM-dd|MMMM d, yyyy|h:mm:ss tt|AM|PM|45" & _
    "#en_DK|32113238002|,.,.||kr.|/|.|dd/MM/yyyy|dddd, d MMMM yyyy|HH.mm.ss|am|pm|44" & _
    "#en_GB|32113201002|.,.,||£|/|:|dd/MM/yyyy|dd MMMM yyyy|HH:mm:ss|AM|PM|45" & _
    "#en_HK|32113201060|.,.,||$|/|:|d/M/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|am|pm|44" & _
    "#en_IE|32113201002|.,.,||€|/|:|dd/MM/yyyy|dddd d MMMM yyyy|HH:mm:ss|am|pm|44" & _
    "#en_IL|32113201060|.,.,||₪|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|H:mm:ss|am|pm|44" & _
    "#en_IN|3211322C060|.,.,||₹|-|:|dd-MM-yyyy|dd MMMM yyyy|HH:mm:ss|AM|PM|45" & _
    "#en_NG|32113201000|.,.,||₦|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|HH:mm:ss|am|pm|44" & _
    "#en_NZ|32113201000|.,.,||$|/|:|d/MM/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|am|pm|44" & _
    "#en_PH|32113201060|.,.,||₱|/|:|M/d/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|AM|PM|45" & _
    "#en_SC|32113201000|.,.,||SR|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|HH:mm:ss|am|pm|44" & _
    "#en_SG|32113201060|.,.,||$|/|:|d/M/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|am|pm|44" & _
    "#en_US|32113200060|.,.,||$|/|:|M/d/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|AM|PM|45" & _
    "#en_ZA|32113201060|, , ||R|/|:|yyyy/MM/dd|dddd, dd MMMM yyyy|HH:mm:ss|am|pm|44" & _
    "#en_ZM|32113201000|.,.,||K|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|am|pm|44" & _
    "#en_ZW|32113201060|.,.,||US$|/|:|d/M/yyyy|dddd, dd MMMM yyyy|HH:mm:ss|am|pm|44" & _
    "#eo|32113229000|, , ||XDR|-|:|yyyy-MM-dd|dddd, d-'a' 'de' MMMM yyyy|HH:mm:ss|atm|ptm|46" & _
    "#eo_US|32113229000|, , ||$|-|:|yyyy-MM-dd|dddd, d-'a' 'de' MMMM yyyy|HH:mm:ss|atm|ptm|46" & _
    "#es_AR|32113229000|,.,.||$|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|47" & _
    "#es_BO|32113201000|,.,.||Bs|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|47" & _
    "#es_CL|32113002000|,.,.||$|-|:|dd-MM-yyyy|dddd, d 'de' MMMM 'de' yyyy|H:mm:ss|a. m.|p. m.|48" & _
    "#es_CO|32113229060|,.,.||$|/|:|d/MM/yyyy|dddd, d 'de' MMMM 'de' yyyy|h:mm:ss tt|a. m.|p. m.|48" & _
    "#es_CR|32113201000|, , ||₡|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|47" & _
    "#es_CU|32113201000|.,.,||$|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|47" & _
    "#es_DO|32113200060|.,.,||$|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|h:mm:ss tt|a. m.|p. m.|47" & _
    "#es_EC|32113202000|,.,.||$|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|H:mm:ss|a. m.|p. m.|47" & _
    "#es_ES|32113238002|,.,.||€|/|:|dd/MM/yyyy|dddd, d' de 'MMMM' de 'yyyy|H:mm:ss|||49" & _
    "#es_GT|32113201060|.,.,||Q|/|:|d/MM/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|47" & _
    "#es_HN|32113201060|.,.,||L|/|:|d/M/yyyy|dddd dd 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|47" & _
    "#es_MX|32113201060|.,.,||$|/|:|dd/MM/yyyy|dddd, d' de 'MMMM' de 'yyyy|hh:mm:ss tt|a. m.|p. m.|50" & _
    "#es_NI|32113201060|.,.,||C$|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|47" & _
    "#es_PA|32113201060|.,.,||B/.|/|:|MM/dd/yyyy|dddd, d 'de' MMMM 'de' yyyy|h:mm:ss tt|a. m.|p. m.|47" & _
    "#es_PE|32113229060|.,.,||S/|/|:|d/MM/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|51" & _
    "#es_PR|32113201060|.,.,||$|/|:|MM/dd/yyyy|dddd, d 'de' MMMM 'de' yyyy|h:mm:ss tt|a. m.|p. m.|47" & _
    "#es_PY|3211302C060|,.,.||₲|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|48" & _
    "#es_SV|32113201060|.,.,||$|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a. m.|p. m.|47" & _
    "#es_US|32113200060|.,.,||$|/|:|M/d/yyyy|dddd, MMMM dd, yyyy|h:mm:ss tt|AM|PM|52" & _
    "#es_UY|32113229000|,.,.||$|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|H:mm:ss|a. m.|p. m.|51" & _
    "#es_VE|32113202060|,.,.||Bs.S|/|:|d/M/yyyy|dddd, d 'de' MMMM 'de' yyyy|h:mm:ss tt|a. m.|p. m.|48" & _
    "#et_EE|32113238002|, , ||€|.|:|dd.MM.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|AM|PM|53" & _
    "#eu_ES|32113238002|,.,.||€|/|:|yyyy/M/d|yyyy('e')'ko' MMMM'ren' d('a'), dddd|HH:mm:ss|AM|PM|54" & _
    "#eu_FR|32113238002|,.,.||€|/|:|yyyy/M/d|yyyy('e')'ko' MMMM'ren' d('a'), dddd|HH:mm:ss|AM|PM|54" & _
    "#fa_IR|32133216050|/,/,||ريال|/|:|dd/MM/yyyy|dddd, dd MMMM yyyy|hh:mm:ss tt|ق.ظ|ب.ظ|55" & _
    "#ff_SN|32113238000|, , ||CFA|/|:|dd/MM/yyyy|dddd d MMMM yyyy|HH:mm:ss|||56" & _
    "#fi_FI|32113238002|, , ||€|.|.|d.M.yyyy|dddd d. MMMM yyyy|H.mm.ss|ap.|ip.|57" & _
    "#fil_PH|32113201060|.,.,||₱|/|:|M/d/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|AM|PM|58" & _
    "#fo_FO|32113238002|,.,.||kr|.|:|dd.MM.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|um fyr.|um sein.|59" & _
    "#fr_BE|32113238002|,.,.||€|-|:|dd-MM-yy|dddd d MMMM yyyy|HH:mm:ss|||60" & _
    "#fr_CA|3211323F060|, , ||$|-|:|yyyy-MM-dd|d MMMM yyyy|HH:mm:ss|||60" & _
    "#fr_CH|32113238002|, . ||CHF|.|:|dd.MM.yyyy|dddd, d MMMM yyyy|HH:mm:ss|AM|PM|60" & _
    "#fr_FR|32113238002|, , ||€|/|:|dd/MM/yyyy|dddd d MMMM yyyy|HH:mm:ss|||60" & _
    "#fr_LU|32113238002|,.,.||€|/|:|dd/MM/yyyy|dddd d MMMM yyyy|HH:mm:ss|AM|PM|60" & _
    "#fur_IT|32113229002|,.,.||€|/|:|dd/MM/yyyy|dddd d 'di' MMMM 'dal' yyyy|HH:mm:ss|a.|p.|61" & _
    "#fy_NL|3211322B002|,.,.||€|-|:|dd-MM-yyyy|dddd d MMMM yyyy|HH:mm:ss|AM|PM|62" & _
    "#fy_DE|3211322B002|,.,.||€|-|:|dd-MM-yyyy|dddd d MMMM yyyy|HH:mm:ss|AM|PM|62" & _
    "#ga_IE|32113201002|.,.,||€|/|:|dd/MM/yyyy|dddd d MMMM yyyy|HH:mm:ss|r.n.|i.n.|63" & _
    "#gd_GB|32113201002|.,.,||£|/|:|dd/MM/yyyy|dddd, d'mh' MMMM yyyy|HH:mm:ss|m|f|64" & _
    "#gl_ES|32113238002|,.,.||€|/|:|dd/MM/yyyy|dddd, d 'de' MMMM 'de' yyyy|HH:mm:ss|a.m.|p.m.|65" & _
    "#gu_IN|3211320C060|.,.,||₹|-|:|dd-MM-yy|dd MMMM yyyy|HH:mm:ss|પૂર્વ મધ્યાહ્ન|ઉત્તર મધ્યાહ્ન|66" & _
    "#gv_GB|32113201002|.,.,||£|/|:|dd/MM/yyyy|dddd dd MMMM yyyy|HH:mm:ss|a.m.|p.m.|67" & _
    "#ha_NG|32113229000|.,.,||₦|/|:|d/M/yyyy|dddd d MMMM, yyyy|HH:mm:ss|SF|YM|68" & _
    "#he_IL|32113222060|.,.,||₪|/|:|dd/MM/yyyy|dddd dd MMMM yyyy|HH:mm:ss|AM|PM|69" & _
    "#hi_IN|3211320C060|.,.,||₹|-|:|dd-MM-yyyy|dd MMMM yyyy|HH:mm:ss|पूर्वाह्न|अपराह्न|70" & _
    "#hr_HR|32113238000|,.,.||€|.|:|d.M.yyyy.|d. MMMM yyyy.|H:mm:ss|||71" & _
    "#hsb_DE|32113238002|,.,.||€|.|:|d.M.yyyy|dddd, d. MMMM yyyy|H:mm:ss|dop.|pop.|72" & _
    "#hu_HU|32113238002|, , ||Ft|. |:|yyyy. MM. dd.|yyyy. MMMM d., dddd|H:mm:ss|de.|du.|73" & _
    "#hy_AM|32113238000|.,.,||֏|.|:|dd.MM.yyyy|d MMMM, yyyy|HH:mm:ss|||74" & _
    "#ia_FR|32113229000|,.,.||€|-|:|dd-MM-yyyy|dddd 'le' d 'de' MMMM yyyy|HH:mm:ss|AM|PM|75" & _
    "#id_ID|32113201060|,.,.||Rp|/|.|dd/MM/yyyy|dddd, dd MMMM yyyy|HH.mm.ss|AM|PM|76" & _
    "#ig_NG|32113201000|.,.,||₦|/|:|d/M/yyyy|dddd, d MMMM yyyy|HH:mm:ss|A.M.|P.M.|77" & _
    "#is_IS|32113038002|,.,.||kr.|.|:|d.M.yyyy|dddd, d. MMMM yyyy|HH:mm:ss|f.h.|e.h.|78" & _
    "#it_CH|32113222002|.’.’||CHF|.|:|dd.MM.yyyy|dddd, d MMMM yyyy|HH:mm:ss|AM|PM|79" & _
    "#it_IT|32113238002|,.,.||€|/|:|dd/MM/yyyy|dddd d MMMM yyyy|HH:mm:ss|||79" & _
    "#iu_CA|32113201060|.,.,||$|/|:|d/M/yyyy|dddd,MMMM dd,yyyy|h:mm:ss tt|AM|PM|80" & _
    "#ja_JP|32113001060|.,.,||¥|/|:|yyyy/MM/dd|yyyy'年'M'月'd'日'|H:mm:ss|午前|午後|81" & _
    "#ka_GE|32113238000|, , ||₾|.|:|dd.MM.yyyy|dddd, dd MMMM, yyyy|HH:mm:ss|AM|PM|82" & _
    "#kab_DZ|32113215050|, , ||DA|/|:|d/M/yyyy|dddd d MMMM yyyy|h:mm:ss tt|n tufat|n tmeddit|83" & _
    "#kk_KZ|32113238000|, , ||₸|.|:|dd.MM.yyyy|yyyy 'ж'. d MMMM, dddd|HH:mm:ss|AM|PM|84" & _
    "#kl_GL|3211320C000|,.,.||kr.|-|:|dd-MM-yyyy|MMMM d'.-at, 'yyyy|HH:mm:ss|||85" & _
    "#km_KH|32123215060|.,.,||៛|/|:|dd/MM/yy|d MMMM yyyy|HH:mm:ss|ព្រឹក|ល្ងាច|86" & _
    "#kn_IN|3211320C060|.,.,||₹|-|:|dd-MM-yy|dd MMMM yyyy|HH:mm:ss|ಪೂರ್ವಾಹ್ನ|ಅಪರಾಹ್ನ|87" & _
    "#ko_KR|32113001160|.,.,||₩|-|:|yyyy-MM-dd|yyyy'년' M'월' d'일' dddd|tt h:mm:ss|오전|오후|88" & _
    "#kok_IN|3211322C060|.,.,||₹|-|:|dd-MM-yyyy|dd MMMM yyyy|HH:mm:ss|म.पू.|म.नं.|89" & _
    "#ks_IN|32113201060|.،.،||₹|/|:|M/d/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|AM|PM|90" & _
    "#ks_IN@devanagari|3211322C160|.,.,||₹|/|:|d/M/yyyy|dddd, d MMMM yyyy|tt h:mm:ss|AM|PM|91" & _
    "#ku_TR|32113202060|.,.,||₺|/|:|yyyy/MM/dd|dddd, dd MMMM, yyyy|hh:mm:ss tt|پ.ن|د.ن|30" & _
    "#kw_GB|32113201002|.,.,||£|/|:|dd/MM/yyyy|dddd d MMMM yyyy|HH:mm:ss|a.m.|p.m.|92" & _
    "#ky_KG|32113238000|, , ||сом|/|:|d/M/yyyy|yyyy-'ж'., d-MMMM, dddd|HH:mm:ss|тң|тк|93" & _
    "#lb_LU|32113238002|, , ||€|.|:|dd.MM.yy|d. MMMM yyyy|HH:mm:ss|||94" & _
    "#lg_UG|32113015000|.,.,||USh|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|HH:mm:ss|AM|PM|95" & _
    "#ln_CD|32113238000|,.,.||FC|/|:|d/M/yyyy|dddd d MMMM yyyy|HH:mm:ss|ntɔ́ngɔ́|mpókwa|96" & _
    "#lo_LA|32113002060|,.,.||₭|/|:|d/M/yyyy|dddd ທີ d MMMM gg yyyy|H:mm:ss|ກ່ອນທ່ຽງ|ຫຼັງທ່ຽງ|97" & _
    "#lt_LT|32113238002|, , ||€|-|:|yyyy-MM-dd|yyyy 'm'. MMMM d 'd'., dddd|HH:mm:ss|priešpiet|popiet|98" & _
    "#lv_LV|32113238000|, , ||€|.|:|dd.MM.yyyy|dddd, yyyy. 'gada' d. MMMM|HH:mm:ss|priekšp.|pēcp.|99" & _
    "#mai_IN|32113229060|.,.,||₹|/|:|d/M/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|भोर|सांझ|100" & _
    "#mai_NP|32113229060|.,.,||रु|/|:|d/M/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|भोर|सांझ|100" & _
    "#mfe_MU|32113229000|. . ||Rs|/|:|d/M/yyyy|dddd d MMMM yyyy|HH:mm:ss|AM|PM|101" & _
    "#mg_MG|32113029000|.,.,||Ar|-|:|yyyy-MM-dd|dddd d MMMM yyyy|HH:mm:ss|AM|PM|102" & _
    "#mi_NZ|32113201000|.,.,||$|-|:|dd-MM-yyyy|dddd, d MMMM yyyy|h:mm:ss tt|AM|PM|103" & _
    "#mk_MK|32113238000|,.,.||ден.|.|:|d.M.yyyy|dddd, d MMMM yyyy|HH:mm:ss|претпл.|попл.|104" & _
    "#ml_IN|32113201060|.,.,||₹|/|:|d/M/yyyy|yyyy, MMMM d, dddd|h:mm:ss tt|AM|PM|105" & _
    "#mn_MN|32113229000|.,.,||₮|.|:|yyyy.MM.dd|yyyy 'оны' MMMM'ын' d, dddd 'гараг'|HH:mm:ss|ү.ө.|ү.х.|106" & _
    "#mni_IN|32113229060|.,.,||₹|/|:|d/M/yyyy|MMMM d, yyyy, dddd|h:mm:ss tt|নুমাং|PM|107" & _
    "#mr_IN|3211320C060|.,`,||₹|-|:|dd-MM-yyyy|dd MMMM yyyy|HH:mm:ss|म.पू.|म.नं.|108" & _
    "#ms_MY|32113201000|.,.,||RM|/|:|d/MM/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|PG|PTG|109" & _
    "#mt_MT|32113201060|.,.,||€|/|:|dd/MM/yyyy|dddd, d 'ta'’ MMMM yyyy|HH:mm:ss|AM|PM|110" & _
    "#my_MM|32113038060|.,.,||K|/|:|d/M/yyyy|yyyy၊ MMMM d၊ dddd|H:mm:ss|နံနက်|ညနေ|111" & _
    "#nb_NO|3211322C002|, , ||kr|.|:|dd.MM.yyyy|dddd d. MMMM yyyy|HH:mm:ss|a.m.|p.m.|112" & _
    "#nds_DE|32113238002|,.,.||€|.|.|d.MM.yyyy|dddd, 'de' d. MMMM yyyy|'Klock' H.mm:ss|vm|nm|113" & _
    "#nds_NL|32113238002|,.,.||€|.|.|d.MM.yyyy|dddd, 'de' d. MMMM yyyy|'Klock' H.mm:ss|vm|nm|113" & _
    "#ne_NP|32113229060|.,.,||रु|/|:|M/d/yyyy|dddd, MMMM dd, yyyy|h:mm:ss tt|पूर्वाह्न|अपराह्न|114" & _
    "#nl_AW|3211322C000|,.,.||Afl.|-|:|dd-MM-yyyy|dddd d MMMM yyyy|HH:mm:ss|a.m.|p.m.|115" & _
    "#nl_BE|3211322C002|,.,.||€|/|:|d/MM/yyyy|dddd d MMMM yyyy|H:mm:ss|||115" & _
    "#nl_NL|3211322C002|,.,.||€|-|:|d-M-yyyy|dddd d MMMM yyyy|HH:mm:ss|||115" & _
    "#nn_NO|32113238002|, , ||kr|.|:|dd.MM.yyyy|dddd d. MMMM yyyy|HH:mm:ss|f.m.|e.m.|116" & _
    "#nr_ZA|32113201060|, , ||R|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|AM|PM|117" & _
    "#nso_ZA|32113229060|. . ||R|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|AM|PM|118" & _
    "#oc_FR|32113215002|, , ||€|/|h|d/MM/yyyy|dddd d MMMM 'de' yyyy|H'h'mm:ss|AM|PM|119" & _
    "#om_ET|32113201060|.,.,||Br|/|:|dd/MM/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|WD|WB|120" & _
    "#om_KE|32113201060|.,.,||Ksh|/|:|dd/MM/yyyy|dddd, MMMM d, yyyy|HH:mm:ss|WD|WB|120" & _
    "#or_IN|3211322C060|.,.,||₹|-|:|dd-MM-yy|dd MMMM yyyy|HH:mm:ss|AM|PM|121" & _
    "#os_RU|32113229002|, , ||₽|.|:|dd.MM.yyyy|dddd, d MMMM, yyyy 'аз'|HH:mm:ss|AM|PM|122" & _
    "#pa_IN|3211322C160|.,.,||₹|-|:|dd-MM-yy|dd MMMM yyyy dddd|tt hh:mm:ss|ਸਵੇਰ|ਸ਼ਾਮ|123" & _
    "#pa_PK|32123229000|.,.,||Rs|-|.|dd-MM-yy|dd MMMM yyyy dddd|h.mm.ss tt|AM|PM|124" & _
    "#pap_AW|32113201000|.,.,||ƒ|-|:|d-M-yyyy|dddd d MMMM yyyy|H:mm:ss|a.m.|p.m.|125" & _
    "#pap_CW|32113201000|.,.,||NAƒ|-|:|d-M-yyyy|dddd d MMMM yyyy|H:mm:ss|a.m.|p.m.|125" & _
    "#pl_PL|32113238002|, , ||zł|.|:|d.MM.yyyy|dddd, d MMMM yyyy|HH:mm:ss|AM|PM|126" & _
    "#ps_AF|32113001050|,.,.||؋|/|:|yyyy/M/d|dddd د yyyy د MMMM d|H:mm:ss|غ.م.|غ.و.|127" & _
    "#pt_BR|32113229060|,.,.||R$|/|:|dd/MM/yyyy|dddd, d' de 'MMMM' de 'yyyy|HH:mm:ss|||128" & _
    "#pt_PT|32113238062|, , ||€|/|:|dd/MM/yyyy|d' de 'MMMM' de 'yyyy|HH:mm:ss|||128" & _
    "#quz_PE|3211322C000|.,.,||S/|/|:|dd/MM/yyyy|dddd, d MMMM, yyyy|hh:mm:ss tt|a.m.|p.m.|129" & _
    "#raj_IN|32113229060|.,.,||₹|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|h:mm:ss tt|AM|PM|130" & _
    "#ro_RO|32113238000|,.,.||lei|.|:|dd.MM.yyyy|dddd, d MMMM yyyy|HH:mm:ss|a.m.|p.m.|131" & _
    "#ru_RU|32113238002|, , ||₽|.|:|dd.MM.yyyy|d MMMM yyyy 'г.'|H:mm:ss|||132" & _
    "#ru_UA|32113238000|, , ||₴|.|:|dd.MM.yyyy|dddd, d MMMM yyyy 'г'.|HH:mm:ss|AM|PM|133" & _
    "#rw_RW|32113029000|,.,.||RF|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|AM|PM|134" & _
    "#sa_IN|32113201060|.,.,||₹|/|:|d/M/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|AM|PM|135" & _
    "#sah_RU|32113238002|, , ||₽|.|:|dd.MM.yyyy|dddd, yyyy 'с.' MMMM d 'күнэ'|HH:mm:ss|ЭИ|ЭК|136" & _
    "#sat_IN|32113229060|.,.,||₹|/|:|d/M/yyyy|dddd, d MMMM yyyy|h:mm:ss tt|AM|PM|137" & _
    "#sc_IT|32113238002|,.,.||€|/|:|dd/MM/yyyy|dddd d 'de' MMMM 'de' 'su' yyyy|HH:mm:ss|AM|PM|138" & _
    "#sd_IN|32113229060|.,.,||₹|/|:|M/d/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|AM|PM|139" & _
    "#sd_IN@devanagari|32113229060|.,.,||₹|/|:|M/d/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|AM|PM|139" & _
    "#sd_PK|32133229001|.,.,||Rs|/|:|dd/MM/yyyy|dddd, dd MMMM, yyyy|h:mm:ss tt|AM|PM|140" & _
    "#se_NO|32113238002|, , ||kr|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|i.b.|e.b.|141" & _
    "#si_LK|32113201000|.,.,||රු.|-|.|yyyy-MM-dd|yyyy MMMM d, dddd|HH.mm.ss|පෙ.ව.|ප.ව.|142" & _
    "#sk_SK|32113238002|, , ||€|. |:|d. M. yyyy|dddd d. MMMM yyyy|H:mm:ss|AM|PM|143" & _
    "#sl_SI|32113238000|,.,.||€|. |:|d. MM. yyyy|dddd, d. MMMM yyyy|HH:mm:ss|dop.|pop.|144" & _
    "#so_DJ|32113001050|.,.,||Fdj|/|:|dd/MM/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|GH|GD|145" & _
    "#so_ET|32113201060|.,.,||Br|/|:|dd/MM/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|GH|GD|145" & _
    "#so_KE|32113201060|.,.,||Ksh|/|:|dd/MM/yyyy|dddd, MMMM d, yyyy|HH:mm:ss|GH|GD|145" & _
    "#so_SO|32113001000|.,.,||S|/|:|dd/MM/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|GH|GD|145" & _
    "#sq_AL|32113038000|, , ||Lekë|.|:|d.M.yyyy|dddd, d MMMM yyyy|h:mm:ss tt|p.d.|m.d.|146" & _
    "#sq_MK|32113238000|, , ||den|.|:|d.M.yyyy|dddd, d MMMM yyyy|HH:mm:ss|p.d.|m.d.|146" & _
    "#sr_ME|32113238000|,.,.||€|.|:|d.M.yyyy.|d. MMMM yyyy.|H:mm:ss|||147" & _
    "#sr_RS|32113238000|,.,.||дин.|.|:|dd.MM.yyyy.|d. MMMM yyyy.|H:mm:ss|||148" & _
    "#sr_RS@latin|32113038000|,.,.||RSD|.|:|d.M.yyyy.|dddd, d. MMMM yyyy.|HH:mm:ss|AM|PM|149" & _
    "#ss_ZA|32113201060|, , ||R|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|AM|PM|150" & _
    "#ssy_ER|32113201000|.,.,||Nfk|/|:|dd/MM/yyyy|dddd, MMMM dd, yyyy|h:mm:ss tt|saaku|carra|151" & _
    "#st_ZA|32113201060|, , ||R|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|AM|PM|152" & _
    "#su_ID|32113201060|,.,.||Rp|/|.|d/M/yyyy|dddd, d MMMM yyyy|H.mm.ss|AM|PM|153" & _
    "#sv_FI|32113238002|, , ||€|-|:|yyyy-MM-dd|dddd d MMMM yyyy|HH:mm:ss|fm|em|154" & _
    "#sv_SE|32113238002|, , ||kr|-|:|yyyy-MM-dd|'den 'd MMMM yyyy|HH:mm:ss|||155" & _
    "#sw_KE|32113201060|.,.,||Ksh|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|HH:mm:ss|AM|PM|156" & _
    "#sw_TZ|32113229000|.,.,||TSh|/|:|dd/MM/yyyy|dddd, d MMMM yyyy|HH:mm:ss|AM|PM|156" & _
    "#syr|32113238060|.,.,||ܠ.ܣ.‏|/|:|dd/MM/yyyy|dd MMMM, yyyy|hh:mm:ss tt|ܩ.ܛ|ܒ.ܛ|157" & _
    "#ta_IN|3211322C060|.,.,||₹|-|:|dd-MM-yyyy|dd MMMM yyyy|HH:mm:ss|காலை|மாலை|158" & _
    "#ta_LK|32113201000|.,.,||Rs.|/|:|d/M/yyyy|dddd, d MMMM, yyyy|HH:mm:ss|முற்பகல்|பிற்பகல்|159" & _
    "#te_IN|32113201000|.,.,||₹|-|:|dd-MM-yyyy|d, MMMM yyyy, dddd|h:mm:ss tt|AM|PM|160" & _
    "#tg_TJ|32113238000|, , ||смн|.|:|dd.MM.yyyy|d MMMM yyyy' с.'|HH:mm:ss|||161" & _
    "#th_TH|32113201000|.,.,||฿|/|:|d/M/yyyy|'วัน'dddd'ที่' d MMMM yyyy|H:mm:ss|AM|PM|162" & _
    "#ti_ER|32113201000|.,.,||Nfk|/|:|dd/MM/yyyy|dddd፣ d MMMM yyyy|h:mm:ss tt|ቅ.ቀ.|ድ.ቀ.|163" & _
    "#ti_ET|32113201060|.,.,||Br|/|:|dd/MM/yyyy|dddd፣ d MMMM yyyy|h:mm:ss tt|ቅ.ቀ.|ድ.ቀ.|163" & _
    "#tig_ER|32113201000|.,.,||Nfk|/|:|dd/MM/yyyy|dddd፡ dd MMMM ዮም yyyy gg|h:mm:ss tt|ቀደም ሰርምዕል|ሓቆ ስርምዕል|164" & _
    "#tk_TM|32113215000|, , ||m.|.|:|dd.MM.yy 'ý.'|yyyy'-nji ýylyň 'd'-nji 'MMMM|HH:mm:ss|||165" & _
    "#tl_PH|32113201060|.,.,||₱|/|:|M/d/yyyy|dddd, MMMM d, yyyy|h:mm:ss tt|AM|PM|58" & _
    "#tn_ZA|32113201060|. . ||R|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|AM|PM|166" & _
    "#to_TO|32113229000|.,.,||T$|/|:|d/M/yyyy|dddd d MMMM yyyy|h:mm:ss tt|AM|PM|167" & _
    "#tr_CY|32113201000|,.,.||€|.|:|d.MM.yyyy|d MMMM yyyy dddd|h:mm:ss tt|ÖÖ|ÖS|168" & _
    "#tr_TR|32113201000|,.,.||₺|.|:|d.MM.yyyy|d MMMM yyyy dddd|HH:mm:ss|ÖÖ|ÖS|168" & _
    "#ts_ZA|32113229060|, , ||R|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|AM|PM|169" & _
    "#tt_RU|32113238002|, , ||₽|.|:|dd.MM.yyyy|dd MMMM yyyy' ел'|HH:mm:ss|||170" & _
    "#tt_RU@iqtelif|32113238002|, , ||₽|.|:|dd.MM.yyyy|dd MMMM yyyy' ел'|HH:mm:ss|||170" & _
    "#ug_CN|32113202000|.,.,||¥|-|:|yyyy-M-d|yyyy-'يىل' d-MMMM|H:mm:ss|چۈشتىن بۇرۇن|چۈشتىن كېيىن|171" & _
    "#ug_CN@latin|32113202000|.,.,||¥|-|:|yyyy-M-d|yyyy-'يىل' d-MMMM|H:mm:ss|چۈشتىن بۇرۇن|چۈشتىن كېيىن|171" & _
    "#uk_UA|32113238000|, , ||₴|.|:|dd.MM.yyyy|d MMMM yyyy' р.'|H:mm:ss|||172" & _
    "#ur_IN|32113201060|.,.,||₹|/|:|d/M/yy|dddd, d MMMM, yyyy|h:mm:ss tt|دن|رات|173" & _
    "#ur_PK|32113201000|.,.,||Rs|/|:|dd/MM/yyyy|dd MMMM, yyyy|h:mm:ss tt|AM|PM|174" & _
    "#uz_UZ|32113238000|, , ||soʻm|/|:|dd/MM/yyyy|dddd, d-MMMM, yyyy|HH:mm:ss|TO|TK|175" & _
    "#uz_UZ@cyrillic|32113238000|, , ||сўм|/|:|dd/MM/yyyy|dddd, dd MMMM, yyyy|HH:mm:ss|ТО|ТК|176" & _
    "#ve_ZA|32113201060|, , ||R|-|:|yyyy-MM-dd|yyyy MMMM d, dddd|HH:mm:ss|AM|PM|177" & _
    "#vi_VN|32113038000|,.,.||₫|/|:|dd/MM/yyyy|dd MMMM yyyy|h:mm:ss tt|SA|CH|178" & _
    "#wae_CH|32113229002|,’,’||CHF|-|:|yyyy-MM-dd|dddd, d. MMMM yyyy|HH:mm:ss|AM|PM|179" & _
    "#wal_ET|32113201060|.’.’||Br|/|:|dd/MM/yyyy|dddd፥ dd MMMM ጋላሳ yyyy gg|h:mm:ss tt|ማለዶ|ቃማ|180" & _
    "#wo_SN|32113029000|,.,.||F CFA|-|:|dd-MM-yyyy|dddd, d MMM, yyyy|HH:mm:ss|Sub|Ngo|181" & _
    "#xh_ZA|32113201060|. . ||R|/|:|M/d/yyyy|dddd, MMMM d, yyyy|HH:mm:ss|AM|PM|182" & _
    "#yi_US|32113229000|.,.,||XDR|/|:|dd/MM/yyyy|dddd, dטן MMMM yyyy|HH:mm:ss|פֿאַרמיטאָג|נאָכמיטאָג|183" & _
    "#yo_NG|32113201000|.,.,||₦|/|:|d/M/yyyy|dddd, d MMM yyyy|H:m:s|Àárọ̀|Ọ̀sán|184" & _
    "#zgh_MA|32113215000|, , ||MAD|/|:|d/M/yyyy|dddd d MMMM yyyy|HH:mm:ss|ⵜⵉⴼⴰⵡⵜ|ⵜⴰⴷⴳⴳⵯⴰⵜ|185" & _
    "#zh_CN|32113202000|.,.,||¥|/|:|yyyy/M/d|yyyy'年'M'月'd'日'|H:mm:ss|上午|下午|186" & _
    "#zh_HK|32113200060|.,.,||HK$|/|:|d/M/yyyy|yyyy'年'M'月'd'日'|H:mm:ss|上午|下午|187" & _
    "#zh_SG|32113201160|.,.,||$|/|:|d/M/yyyy|yyyy'年'M'月'd'日'|tt h:mm:ss|上午|下午|188" & _
    "#zh_TW|32113201160|.,.,||NT$|/|:|yyyy/M/d|yyyy'年'M'月'd'日'|tt hh:mm:ss|上午|下午|187" & _
    "#zu_ZA|32113201060|.,.,||R|/|:|M/d/yyyy|dddd, MMMM d, yyyy|HH:mm:ss|AM|PM|189"

' The names of a language, after a ~: the days from Sunday, the months, the short days, the short months; Polish and Russian have
' then the months as they are after a day. A number as a short name: that many letters of the full one.
Public Const LOCALE_NAMES As String = _
    "~Acaada|Etleeni|Talaata|Arbaqa|Kamiisi|Gumqata|Sabti|Qunxa Garablu|Kudo|Ciggilta Kudo|Agda Baxis|Caxah Alsa|Qasa Dirri|Qado Dirri|Leqeeni|Waysu|Diteli|Ximoli|Kaxxa Garablu|3|3|3|3|3|3|3|3|Nah|3|3|3|3|3|3|3|3|3|3" & _
    "~Acaada|Etleeni|Talaata|Arbaqa|Kamiisi|Gumqata|Sabti|Qunxa Garablu|Kudo|Ciggilta Kudo|Agda Baxis|Caxah Alsa|Qasa Dirri|Qado Dirri|Liiqen|Waysu|Diteli|Ximoli|Kaxxa Garablu|3|3|3|3|3|3|3|3|Nah|3|3|3|3|3|Leq|3|3|3|3" & _
    "~Sondag|Maandag|Dinsdag|Woensdag|Donderdag|Vrydag|Saterdag|Januarie|Februarie|Maart|April|Mei|Junie|Julie|Augustus|September|Oktober|November|Desember|So.|Ma.|Di.|Wo.|Do.|Vr.|Sa.|Jan.|Feb.|Mrt.|Apr.|3|Jun.|Jul.|Aug.|Sep.|Okt.|Nov.|Des." & _
    "~Kwesida|Dwowda|Benada|Wukuda|Yawda|Fida|Memeneda|Sanda-Ɔpɛpɔn|Kwakwar-Ɔgyefuo|Ebɔw-Ɔbenem|Ebɔbira-Oforisuo|Esusow Aketseaba-Kɔtɔnimba|Obirade-Ayɛwohomumu|Ayɛwoho-Kitawonsa|Difuu-Ɔsandaa|Fankwa-Ɛbɔ|Ɔbɛsɛ-Ahinime|Ɔberɛfɛw-Obubuo|Mumu-Ɔpɛnimba|3|3|3|3|3|Fia|3|S-Ɔ|K-Ɔ|E-Ɔ|E-O|E-K|O-A|A-K|D-Ɔ|F-Ɛ|Ɔ-A|Ɔ-O|M-Ɔ" & _
    "~እሑድ|ሰኞ|ማክሰኞ|ረቡዕ|ሐሙስ|ዓርብ|ቅዳሜ|ጃንዩወሪ|ፌብሩወሪ|ማርች|ኤፕሪል|ሜይ|ጁን|ጁላይ|ኦገስት|ሴፕቴምበር|ኦክቶበር|ኖቬምበር|ዲሴምበር|3|2|3|3|3|3|3|3|3|3|3|2|2|3|3|3|3|3|3" & _
    "~الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت|يناير|فبراير|مارس|أبريل|مايو|يونيو|يوليو|أغسطس|سبتمبر|أكتوبر|نوفمبر|ديسمبر|5|7|8|8|6|6|5|5|6|4|5|4|5|5|5|6|6|6|6" & _
    "~الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت|يناير|فبراير|مارس|أبريل|مايو|يونيو|يوليو|أغسطس|سبتمبر|أكتوبر|نوفمبر|ديسمبر|5|7|8|8|6|6|5|5|6|4|ابريل|4|5|5|اغسطس|6|اكتوبر|6|6" & _
    "~الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت|جانفييه|فيفرييه|مارس|أفريل|مي|جوان|جوييه|أوت|سبتمبر|أكتوبر|نوفمبر|ديسمبر|5|7|8|8|6|6|5|7|7|4|5|2|4|5|3|6|6|6|6" & _
    "~الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت|كانون الثاني|شباط|آذار|نيسان|أيار|حزيران|تموز|آب|أيلول|تشرين الأول|تشرين الثاني|كانون الأول|5|7|8|8|6|6|5|كانون الثاني|4|4|5|4|6|4|2|5|تشرين الأول|تشرين الثاني|كانون الأول" & _
    "~الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت|يناير|فبراير|مارس|أبريل|ماي|يونيو|يوليوز|غشت|شتنبر|أكتوبر|نونبر|دجنبر|5|7|8|8|6|6|5|5|6|4|5|3|5|6|3|5|6|5|5" & _
    "~الأحد|الاثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت|يناير|فبراير|مارس|أبريل|مايو|يونيو|يوليو|أغسطس|سبتمبر|أكتوبر|نوفمبر|ديسمبر|5|7|8|8|6|6|5|5|6|4|5|4|5|5|5|6|6|6|6" & _
    "~bazar|bazar ertəsi|çərşənbə axşamı|çərşənbə|cümə axşamı|cümə|şənbə|yanvar|fevral|mart|aprel|may|iyun|iyul|avqust|sentyabr|oktyabr|noyabr|dekabr|B.|B.E.|Ç.A.|Ç.|C.A.|C.|Ş.|3|3|3|3|3|iyn|iyl|3|3|3|3|3" & _
    "~ৰবিবাৰ|সোমবাৰ|মঙ্গলবাৰ|বুধবাৰ|বৃহস্পতিবাৰ|শুক্রবাৰ|শনিবাৰ|জানুৱাৰী|ফেব্রুৱাৰী|মার্চ|এপ্রিল|মে|জুন|জুলাই|আগষ্ট|চেপ্টেম্বৰ|অক্টোবৰ|নবেম্বৰ|ডিচেম্বৰ|ৰবি.|সোম.|মঙ্গল.|বুধ.|বৃহ.|শুক্র.|শনি.|4|6|5|6|2|3|5|5|6|5|3|4" & _
    "~domingu|llunes|martes|miércoles|xueves|vienres|sábadu|xineru|febreru|marzu|abril|mayu|xunu|xunetu|agostu|setiembre|ochobre|payares|avientu|3|3|3|3|3|3|3|Xin|Feb|Mar|Abr|May|Xun|Xnt|Ago|Set|Och|Pay|Avi" & _
    "~нядзеля|панядзелак|аўторак|серада|чацвер|пятніца|субота|студзень|люты|сакавік|красавік|май|чэрвень|ліпень|жнівень|верасень|кастрычнік|лістапад|снежань|нд|пн|3|ср|чц|пт|сб|5|3|3|4|3|4|3|2|3|5|4|4" & _
    "~Pa Mulungu|Palichimo|Palichibuli|Palichitatu|Palichine|Palichisano|Pachibelushi|Januari|Februari|Machi|Epreo|Mei|Juni|Julai|Ogasti|Septemba|Oktoba|Novemba|Disemba|Pa Mulungu|9|Palichibuli|Palichitatu|9|Palichisano|Pachibelushi|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~lh'ed|letnayen|ttlata|larebâa|lexmis|ldjemâa|ssebt|Yennayer|Furar|Meghres|Yebrir|Magu|Yunyu|Yulyu|Ghuct|Cutenber|Tuber|Nunember|Dujanbir|lh'd|3|3|3|3|3|3|3|3|4|3|May|3|3|3|3|3|3|3" & _
    "~неделя|понеделник|вторник|сряда|четвъртък|петък|събота|януари|февруари|март|април|май|юни|юли|август|септември|октомври|ноември|декември|3|3|2|2|4|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~रबीबार|सोमबार|मंगलबार|बुधबार|बृहस्पतिबार|शुक्रबार|सनीचर|जनवरी|फरवरी|मार्च|अप्रैल|मई|जून|जुलाई|अगस्त|सितम्बर|अक्टूबर|नवंबर|दिसंबर|6|6|7|6|बृहस्पतिबार|8|5|5|5|5|6|2|3|5|5|7|7|5|6" & _
    "~রবিবার|সোমবার|মঙ্গলবার|বুধবার|বৃহস্পতিবার|শুক্রবার|শনিবার|জানুয়ারী|ফেব্রুয়ারী|মার্চ|এপ্রিল|মে|জুন|জুলাই|আগস্ট|সেপ্টেম্বর|অক্টোবর|নভেম্বর|ডিসেম্বর|3|3|5|3|8|5|3|4|3|5|6|2|3|5|5|সেপ্টেম্বর|7|7|8" & _
    "~রবিবার|সোমবার|মঙ্গলবার|বুধবার|বৃহস্পতিবার|শুক্রবার|শনিবার|জানুয়ারী|ফেব্রুয়ারী|মার্চ|এপ্রিল|মে|জুন|জুলাই|আগস্ট|সেপ্টেম্বর|অক্টোবর|নভেম্বর|ডিসেম্বর|রবি.|সোম.|মঙ্গল.|বুধ.|বৃহস্পতি.|শুক্র.|শনি.|জানু.|ফেব্রু.|5|6|2|3|5|আগ.|সেপ্টে.|অক্টো.|নভে.|ডিসে." & _
    "~གཟའ་ཉི་མ།|གཟའ་ཟླ་བ།|གཟའ་མིག་དམར།|གཟའ་ལྷག་པ།|གཟའ་ཕུར་བུ།|གཟའ་པ་སངས།|གཟའ་སྤེན་པ།|སྤྱི་ཟླ་དང་པོ།|སྤྱི་ཟླ་གཉིས་པ།|སྤྱི་ཟླ་གསུམ་པ།|སྤྱི་ཟླ་བཞི་པ།|སྤྱི་ཟླ་ལྔ་པ།|སྤྱི་ཟླ་དྲུག་པ།|སྤྱི་ཟླ་བདུན་པ།|སྤྱི་ཟླ་བརྒྱད་པ།|སྤྱི་ཟླ་དགུ་པ།|སྤྱི་ཟླ་བཅུ་པ།|སྤྱི་ཟླ་བཅུ་གཅིག་པ།|སྤྱི་ཟླ་བཅུ་གཉིས་པ།|ཉི་མ།|ཟླ་བ།|མིག་དམར།|ལྷག་པ།|ཕུར་བུ།|པ་སངས།|སྤེན་པ།|ཟླ་ ༡|ཟླ་ ༢|ཟླ་ ༣|ཟླ་ ༤|ཟླ་ ༥|ཟླ་ ༦|ཟླ་ ༧|ཟླ་ ༨|ཟླ་ ༩|ཟླ་ ༡༠|ཟླ་ ༡༡|ཟླ་ ༡༢" & _
    "~གཟའ་ཉི་མ་|གཟའ་ཟླ་བ་|གཟའ་མིག་དམར་|གཟའ་ལྷག་པ་|གཟའ་ཕུར་བུ་|གཟའ་པ་སངས་|གཟའ་སྤེན་པ་|ཟླ་བ་དང་པོ་|ཟླ་བ་གཉིས་པ་|ཟླ་བ་གསུམ་པ་|ཟླ་བ་བཞི་པ་|ཟླ་བ་ལྔ་པ་|ཟླ་བ་དྲུག་པ་|ཟླ་བ་བདུན་པ་|ཟླ་བ་བརྒྱད་པ་|ཟླ་བ་དགུ་པ་|ཟླ་བ་བཅུ་པ་|ཟླ་བ་བཅུ་གཅིག་པ་|ཟླ་བ་བཅུ་གཉིས་པ་|ཉི་མ་|ཟླ་བ་|མིག་དམར་|ལྷག་པ་|ཕུར་བུ་|པ་སངས་|སྤེན་པ་|ཟླ་༡|ཟླ་༢|ཟླ་༣|ཟླ་༤|ཟླ་༥|ཟླ་༦|ཟླ་༧|ཟླ་༨|ཟླ་༩|ཟླ་༡༠|ཟླ་༡༡|ཟླ་༡༢" & _
    "~Sul|Lun|Meurzh|Mercʼher|Yaou|Gwener|Sadorn|Genver|Cʼhwevrer|Meurzh|Ebrel|Mae|Mezheven|Gouere|Eost|Gwengolo|Here|Du|Kerzu|3|3|Meu.|Mer.|4|Gwe.|Sad.|Gen.|Cʼhwe.|Meur.|Ebr.|3|Mezh.|Goue.|4|Gwen.|4|2|Kzu." & _
    "~रबिबार|समबार|मंगलबार|बुधबार|बिस्थिबार|सुखुरबार|सनिबार|जानुवारी|फेब्रूवारी|मार्च|एप्रिल|मे|जुन|जुलाई|आगष्ट|सेप्थेम्बर|अक्ट’बर|नवेम्बर|डिसेम्बर|3|2|4|3|6|5|3|3|3|5|5|2|3|3|2|3|5|3|4" & _
    "~nedjelja|ponedjeljak|utorak|srijeda|četvrtak|petak|subota|januar|februar|mart|april|maj|juni|juli|august|septembar|oktobar|novembar|decembar|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~ሰንበር ቅዳዅ|ሰኑ|ሰሊጝ|ለጓ ወሪ ለብዋ|ኣምድ|ኣርብ|ሰንበር ሽጓዅ|ልደትሪ|ካብኽብቲ|ክብላ|ፋጅኺሪ|ክቢቅሪ|ምኪኤል ትጟኒሪ|ኰርኩ|ማርያም ትሪ|ያኸኒ መሳቅለሪ|መተሉ|ምኪኤል መሽወሪ|ተሕሳስሪ|ሰ/ቅ|2|3|2|3|3|ሰ/ሽ|3|3|3|3|3|ም/ት|2|3|3|3|ም/ም|3" & _
    "~diumenge|dilluns|dimarts|dimecres|dijous|divendres|dissabte|gener|febrer|març|abril|maig|juny|juliol|agost|setembre|octubre|novembre|desembre|dg.|dl.|dt.|dc.|dj.|dv.|ds.|gen.|febr.|4|abr.|4|4|jul.|ag.|set.|oct.|nov.|des." & _
    "~кӀира|оршот|шинара|кхаара|еара|пӀераска|шуот|январь|февраль|март|апрель|май|июнь|июль|август|сентябрь|октябрь|ноябрь|декабрь|3|2|2|3|2|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~ᎤᎾᏙᏓᏆᏍᎬ|ᎤᎾᏙᏓᏉᏅᎯ|ᏔᎵᏁᎢᎦ|ᏦᎢᏁᎢᎦ|ᏅᎩᏁᎢᎦ|ᏧᎾᎩᎶᏍᏗ|ᎤᎾᏙᏓᏈᏕᎾ|ᎤᏃᎸᏔᏅ|ᎧᎦᎵ|ᎠᏅᏱ|ᏝᏬᏂ|ᎠᏂᏍᎬᏘ|ᏕᎭᎷᏱ|ᎫᏰᏉᏂ|ᎦᎶᏂ|ᏚᎵᏍᏗ|ᏚᏂᏅᏗ|ᏅᏓᏕᏆ|ᎤᏍᎩᏱ|ᏆᏍᎬ|ᏉᏅᎯ|3|3|3|3|ᏈᏕᎾ|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~یەکشەممە|دووشەممە|سێشەممە|چوارشەممە|پێنجشەممە|ھەینی|شەممە|کانوونی دووەم|شوبات|ئازار|نیسان|ئایار|حوزەیران|تەمووز|ئاب|ئەیلوول|تشرینی یەکەم|تشرینی دووەم|کانونی یەکەم|8|8|7|9|9|5|5|کانوونی دووەم|5|5|5|5|8|6|3|7|تشرینی یەکەم|تشرینی دووەم|کانونی یەکەم" & _
    "~neděle|pondělí|úterý|středa|čtvrtek|pátek|sobota|leden|únor|březen|duben|květen|červen|červenec|srpen|září|říjen|listopad|prosinec|2|2|2|2|2|2|2|3|3|3|3|3|čvn|čvc|3|3|3|3|3" & _
    "~вырсарникун|тунтикун|ытларикун|юнкун|кӗҫнерникун|эрнекун|шӑматкун|кӑрлач|нарӑс|пуш|ака|ҫу|ҫӗртме|утӑ|ҫурла|авӑн|юпа|чӳк|раштав|выр.|тун.|ытл.|юн.|кӗҫ.|эр.|шӑм.|кӑр.|нар.|3|3|2|ҫӗр.|3|ҫур.|4|3|3|раш." & _
    "~Dydd Sul|Dydd Llun|Dydd Mawrth|Dydd Mercher|Dydd Iau|Dydd Gwener|Dydd Sadwrn|Ionawr|Chwefror|Mawrth|Ebrill|Mai|Mehefin|Gorffennaf|Awst|Medi|Hydref|Tachwedd|Rhagfyr|Sul|Llun|Maw|Mer|Iau|Gwe|Sad|3|3|3|3|3|3|3|4|4|3|4|4" & _
    "~søndag|mandag|tirsdag|onsdag|torsdag|fredag|lørdag|januar|februar|marts|april|maj|juni|juli|august|september|oktober|november|december|2|2|2|2|2|2|2|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Sonntag|Montag|Dienstag|Mittwoch|Donnerstag|Freitag|Samstag|Jänner|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember|2|2|2|2|2|2|2|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Sonntag|Montag|Dienstag|Mittwoch|Donnerstag|Freitag|Samstag|Januar|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember|2|2|2|2|2|2|2|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Sonntag|Montag|Dienstag|Mittwoch|Donnerstag|Freitag|Samstag|Januar|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember|2|2|2|2|2|2|2|3|3|Mrz|3|3|3|3|3|3|3|3|3" & _
    "~ऐतबार|सोमबार|मंगलबार|बुधबार|बीरबार|शुक्रबार|शनिबार|जनवरी|फरवरी|मार्च|अप्रैल|मेई|जून|जुलाई|अगस्त|सितंबर|अक्तूबर|नवंबर|दिसंबर|2|3|4|3|3|5|3|जन.|फर.|5|6|3|3|5|अग.|सित.|अक्तू.|नव.|दिस." & _
    "~njeźela|ponjeźele|wałtora|srjoda|stwórtk|pětk|sobota|januar|februar|měrc|apryl|maj|junij|julij|awgust|september|oktober|nowember|december|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~އާދީއްތަ|ހޯމަ|އަންގާރަ|ބުދަ|ބުރާސްފަތި|ހުކުރު|ހޮނިހިރު|ޖަނަވަރީ|ފެބްރުއަރީ|މާރޗް|އޭޕްރިލް|މެއި|ޖޫން|ޖުލައި|އޮގަސްޓް|ސެޕްޓެމްބަރ|އޮކްޓޯބަރ|ނޮވެމްބަރ|ޑިސެމްބަރ|8|4|8|4|ބުރާސްފަތި|6|8|8|ފެބްރުއަރީ|5|8|4|4|6|8|ސެޕްޓެމްބަރ|9|9|9" & _
    "~གཟའ་ཟླ་བ་|གཟའ་མིག་དམར་|གཟའ་ལྷག་པ་|གཟའ་ཕུར་བུ་|གཟའ་པ་སངས་|གཟའ་སྤེན་པ་|གཟའ་ཉི་མ་|སྤྱི་ཟླ་དངཔ་|སྤྱི་ཟླ་གཉིས་པ་|སྤྱི་ཟླ་གསུམ་པ་|སྤྱི་ཟླ་བཞི་པ|སྤྱི་ཟླ་ལྔ་པ་|སྤྱི་ཟླ་དྲུག་པ|སྤྱི་ཟླ་བདུན་པ་|སྤྱི་ཟླ་བརྒྱད་པ་|སྤྱི་ཟླ་དགུ་པ་|སྤྱི་ཟླ་བཅུ་པ་|སྤྱི་ཟླ་བཅུ་གཅིག་པ་|སྤྱི་ཟླ་བཅུ་གཉིས་པ་|ཟླ་|མིར་|ལྷག་|ཕུར་|སངས་|སྤེན་|ཉི་|ཟླ་༡|ཟླ་༢|ཟླ་༣|ཟླ་༤|ཟླ་༥|ཟླ་༦|ཟླ་༧|ཟླ་༨|ཟླ་༩|ཟླ་༡༠|ཟླ་༡༡|ཟླ་༡༢" & _
    "~Κυριακή|Δευτέρα|Τρίτη|Τετάρτη|Πέμπτη|Παρασκευή|Σάββατο|Ιανουάριος|Φεβρουάριος|Μάρτιος|Απρίλιος|Μάιος|Ιούνιος|Ιούλιος|Αύγουστος|Σεπτέμβριος|Οκτώβριος|Νοέμβριος|Δεκέμβριος|3|3|Τρι|3|Πεμ|3|Σαβ|3|3|Μαρ|3|Μαϊ|Ιουν|Ιουλ|Αυγ|3|3|Νοε|3" & _
    "~Κυριακή|Δευτέρα|Τρίτη|Τετάρτη|Πέμπτη|Παρασκευή|Σάββατο|Ιανουάριος|Φεβρουάριος|Μάρτιος|Απρίλιος|Μάιος|Ιούνιος|Ιούλιος|Αύγουστος|Σεπτέμβριος|Οκτώβριος|Νοέμβριος|Δεκέμβριος|3|3|3|3|3|3|3|3|3|3|3|3|4|4|3|3|3|3|3" & _
    "~Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|January|February|March|April|May|June|July|August|September|October|November|December|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|4|3|3|3" & _
    "~Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|January|February|March|April|May|June|July|August|September|October|November|December|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~dimanĉo|lundo|mardo|merkredo|ĵaŭdo|vendredo|sabato|januaro|februaro|marto|aprilo|majo|junio|julio|aŭgusto|septembro|oktobro|novembro|decembro|2|2|2|2|2|2|2|Jan|Feb|Mar|Apr|Maj|Jun|Jul|Aŭg|Sep|Okt|Nov|Dec" & _
    "~domingo|lunes|martes|miércoles|jueves|viernes|sábado|enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|4|3|3|3" & _
    "~domingo|lunes|martes|miércoles|jueves|viernes|sábado|enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre|3|3|3|3|3|3|3|ene.|feb.|mar.|abr.|may.|jun.|jul.|ago.|sept.|oct.|nov.|dic." & _
    "~domingo|lunes|martes|miércoles|jueves|viernes|sábado|enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre|do.|lu.|ma.|mi.|ju.|vi.|sá.|ene.|feb.|mar.|abr.|may.|jun.|jul.|ago.|sep.|oct.|nov.|dic." & _
    "~domingo|lunes|martes|miércoles|jueves|viernes|sábado|enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre|dom.|lun.|mar.|mié.|jue.|vie.|sáb.|ene.|feb.|mar.|abr.|may.|jun.|jul.|ago.|sep.|oct.|nov.|dic." & _
    "~domingo|lunes|martes|miércoles|jueves|viernes|sábado|Enero|Febrero|Marzo|Abril|Mayo|Junio|Julio|Agosto|Setiembre|Octubre|Noviembre|Diciembre|3|3|3|3|3|3|3|Ene.|Feb.|Mar.|Abr.|May.|Jun.|Jul.|Ago.|Set.|Oct.|Nov.|Dic." & _
    "~domingo|lunes|martes|miércoles|jueves|viernes|sábado|enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~pühapäev|esmaspäev|teisipäev|kolmapäev|neljapäev|reede|laupäev|jaanuar|veebruar|märts|aprill|mai|juuni|juuli|august|september|oktoober|november|detsember|P|E|T|K|N|R|L|4|5|5|3|3|5|5|3|4|3|3|4" & _
    "~igandea|astelehena|asteartea|asteazkena|osteguna|ostirala|larunbata|urtarrila|otsaila|martxoa|apirila|maiatza|ekaina|uztaila|abuztua|iraila|urria|azaroa|abendua|ig.|al.|ar.|az.|og.|or.|lr.|urt.|ots.|mar.|api.|mai.|eka.|uzt.|abu.|ira.|urr.|aza.|abe." & _
    "~يكشنبه|دوشنبه|سه شنبه|چهارشنبه|پنجشنبه|جمعه|شنبه|ژانويه|فوريه|مارس|آوريل|مه|ژوئن|ژوئيه|اوت|سپتامبر|اُكتبر|نوامبر|دسامبر|6|6|7|8|7|4|4|6|5|4|5|2|4|5|3|7|6|6|6" & _
    "~alete|altine|talaata|alarba|alkamiisa|aljumaa|asete|samwiee|feeburyee|marsa|awril|me|suyeŋ|sulyee|ut|satambara|oktoobar|nowamburu|deesamburu|4|alt.|tal.|alar.|alk.|alj.|4|4|4|3|3|2|3|3|2|3|3|3|4" & _
    "~sunnuntai|maanantai|tiistai|keskiviikko|torstai|perjantai|lauantai|tammikuu|helmikuu|maaliskuu|huhtikuu|toukokuu|kesäkuu|heinäkuu|elokuu|syyskuu|lokakuu|marraskuu|joulukuu|2|2|2|2|2|2|2|5|5|6|5|5|4|5|3|4|4|6|5" & _
    "~Linggo|Lunes|Martes|Miyerkules|Huwebes|Biyernes|Sabado|Enero|Pebrero|Marso|Abril|Mayo|Hunyo|Hulyo|Agosto|Setyembre|Oktubre|Nobyembre|Disyembre|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~sunnudagur|mánadagur|týsdagur|mikudagur|hósdagur|fríggjadagur|leygardagur|januar|februar|mars|apríl|mai|juni|juli|august|september|oktober|november|desember|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~dimanche|lundi|mardi|mercredi|jeudi|vendredi|samedi|janvier|février|mars|avril|mai|juin|juillet|août|septembre|octobre|novembre|décembre|dim.|lun.|mar.|mer.|jeu.|ven.|sam.|janv.|févr.|4|avr.|3|4|juil.|4|sept.|oct.|nov.|déc." & _
    "~domenie|lunis|martars|miercus|joibe|vinars|sabide|Zenâr|Fevrâr|Març|Avrîl|Mai|Jugn|Lui|Avost|Setembar|Otubar|Novembar|Dicembar|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~snein|moandei|tiisdei|woansdei|tongersdei|freed|sneon|Jannewaris|Febrewaris|Maart|April|Maaie|Juny|July|Augustus|Septimber|Oktober|Novimber|Desimber|si|2|2|2|2|2|so|3|3|Mrt|3|Mai|3|3|3|3|3|3|3" & _
    "~Dé Domhnaigh|Dé Luain|Dé Máirt|Dé Céadaoin|Déardaoin|Dé hAoine|Dé Sathairn|Eanáir|Feabhra|Márta|Aibreán|Bealtaine|Meitheamh|Iúil|Lúnasa|Meán Fómhair|Deireadh Fómhair|Samhain|Nollaig|Domh|Luan|Máirt|Céad|4|Aoine|Sath|3|5|5|3|4|5|4|3|MFómh|DFómh|4|4" & _
    "~DiDòmhnaich|DiLuain|DiMàirt|DiCiadain|DiarDaoin|DihAoine|DiSathairne|Am Faoilleach|An Gearran|Am Màrt|An Giblean|An Cèitean|An t-Ògmhios|An t-Iuchar|An Lùnastal|An t-Sultain|An Dàmhair|An t-Samhain|An Dùbhlachd|3|3|3|3|3|3|3|Faoi|Gearr|Màrt|Gibl|Cèit|Ògmh|Iuch|Lùna|Sult|Dàmh|Samh|Dùbh" & _
    "~domingo|luns|martes|mércores|xoves|venres|sábado|Xaneiro|Febreiro|Marzo|Abril|Maio|Xuño|Xullo|Agosto|Setembro|Outubro|Novembro|Decembro|Dom.|Luns|Mar.|Mér.|Xov.|Ven.|Sáb.|Xan.|Feb.|Mar.|Abr.|4|4|Xul.|Ago.|Set.|Out.|Nov.|Dec." & _
    "~રવિવાર|સોમવાર|મંગળવાર|બુધવાર|ગુરુવાર|શુક્રવાર|શનિવાર|જાન્યુઆરી|ફેબ્રુઆરી|માર્ચ|એપ્રિલ|મે|જૂન|જુલાઈ|ઑગસ્ટ|સપ્ટેમ્બર|ઑક્ટોબર|નવેમ્બર|ડિસેમ્બર|3|3|4|3|4|5|3|6|6|5|6|2|3|5|2|5|5|3|4" & _
    "~Jedoonee|Jelhein|Jemayrt|Jercean|Jerdein|Jeheiney|Jesarn|Jerrey-geuree|Toshiaght-arree|Mayrnt|Averil|Boaldyn|Mean-souree|Jerrey-souree|Luanistyn|Mean-fouyir|Jerrey-fouyir|Mee Houney|Mee ny Nollick|3|3|3|4|4|3|3|J-guer|T-arree|6|Avrril|7|M-souree|J-souree|9|M-fouyir|J-fouyir|M-Houney|M-Nollick" & _
    "~Lahadi|Litinin|Talata|Laraba|Alhamis|Jummaʼa|Asabar|Janairu|Faburairu|Maris|Afirilu|Mayu|Yuni|Yuli|Agusta|Satumba|Oktoba|Nuwamba|Disamba|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~יום ראשון|יום שני|יום שלישי|יום רביעי|יום חמישי|יום שישי|שבת|ינואר|פברואר|מרץ|אפריל|מאי|יוני|יולי|אוגוסט|ספטמבר|אוקטובר|נובמבר|דצמבר|יום א|יום ב|יום ג|יום ד|יום ה|יום ו|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~रविवार|सोमवार|मंगलवार|बुधवार|गुरुवार|शुक्रवार|शनिवार|जनवरी|फरवरी|मार्च|अप्रैल|मई|जून|जुलाई|अगस्त|सितम्बर|अक्तूबर|नवम्बर|दिसम्बर|रवि.|सोम.|मंगल.|बुध.|गुरु.|शुक्र.|शनि.|5|5|5|6|2|3|5|5|7|7|6|7" & _
    "~nedjelja|ponedjeljak|utorak|srijeda|četvrtak|petak|subota|siječanj|veljača|ožujak|travanj|svibanj|lipanj|srpanj|kolovoz|rujan|listopad|studeni|prosinac|3|3|3|3|3|3|3|3|vlj|3|3|3|3|3|3|3|3|3|3" & _
    "~njedźela|póndźela|wutora|srjeda|štwórtk|pjatk|sobota|januar|februar|měrc|apryl|meja|junij|julij|awgust|september|oktober|nowember|december|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~vasárnap|hétfő|kedd|szerda|csütörtök|péntek|szombat|január|február|március|április|május|június|július|augusztus|szeptember|október|november|december|V|H|K|Sze|Cs|P|Szo|jan.|febr.|márc.|ápr.|máj.|jún.|júl.|aug.|szept.|okt.|nov.|dec." & _
    "~Կիրակի|Երկուշաբթի|Երեքշաբթի|Չորեքշաբթի|Հինգշաբթի|Ուրբաթ|Շաբաթ|Հունվար|Փետրվար|Մարտ|Ապրիլ|Մայիս|Հունիս|Հուլիս|Օգոստոս|Սեպտեմբեր|Հոկտեմբեր|Նոյեմբեր|Դեկտեմբեր|3|3|Երք|Չրք|Հնգ|3|Շբթ|Հնվ|Փտվ|Մրտ|3|Մյս|Հնս|Հլս|Օգս|Սպտ|Հկտ|Նյմ|Դկտ" & _
    "~dominica|lunedi|martedi|mercuridi|jovedi|venerdi|sabbato|januario|februario|martio|april|maio|junio|julio|augusto|septembre|octobre|novembre|decembre|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Minggu|Senin|Selasa|Rabu|Kamis|Jumat|Sabtu|Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Sọndee|Mọnde|Tiuzdee|Wenezdee|Tọọzdee|Fraịdee|Satọdee|Jenụwarị|Febrụwarị|Maachị|Epreel|Mee|Juun|Julaị|Ọgọọst|Septemba|Ọktoba|Novemba|Disemba|3|3|3|3|3|4|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~sunnudagur|mánudagur|þriðjudagur|miðvikudagur|fimmtudagur|föstudagur|laugardagur|janúar|febrúar|mars|apríl|maí|júní|júlí|ágúst|september|október|nóvember|desember|sun.|mán.|þri.|mið.|fim.|fös.|lau.|jan.|feb.|mar.|apr.|3|jún.|júl.|ágú.|sep.|okt.|nóv.|des." & _
    "~domenica|lunedì|martedì|mercoledì|giovedì|venerdì|sabato|gennaio|febbraio|marzo|aprile|maggio|giugno|luglio|agosto|settembre|ottobre|novembre|dicembre|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~ᓈᑦᑏᖑᔭ|ᓇᒡᒐᔾᔭᐅ|ᐊᐃᑉᐱᖅ|ᐱᖓᑦᓯᖅ|ᓯᑕᒻᒥᖅ|ᑕᓪᓕᕐᒥᖅ|ᓯᕙᑖᕐᕕᒃ|ᔮᓐᓄᐊᕆ|ᕖᕝᕗᐊᕆ|ᒫᑦᓯ|ᐄᐳᕆ|ᒪᐃ|ᔫᓂ|ᔪᓚᐃ|ᐋᒡᒌᓯ|ᓯᑎᐱᕆ|ᐅᑐᐱᕆ|ᓄᕕᐱᕆ|ᑎᓯᐱᕆ|3|3|4|4|2|3|6|3|3|3|3|2|2|3|3|3|3|3|3" & _
    "~日曜日|月曜日|火曜日|水曜日|木曜日|金曜日|土曜日|1月|2月|3月|4月|5月|6月|7月|8月|9月|10月|11月|12月|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|2|2|2" & _
    "~კვირა|ორშაბათი|სამშაბათი|ოთხშაბათი|ხუთშაბათი|პარასკევი|შაბათი|იანვარი|თებერვალი|მარტი|აპრილი|მაისი|ივნისი|ივლისი|აგვისტო|სექტემბერი|ოქტომბერი|ნოემბერი|დეკემბერი|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Yanass|Sanass|Kraḍass|Kuẓass|Samass|Sḍisass|Sayass|Yennayer|Fuṛar|Meɣres|Yebrir|Mayyu|Yunyu|Yulyu|Ɣuct|Ctembeṛ|Tubeṛ|Nunembeṛ|Duǧembeṛ|Ace|Ari|Ara|Aha|Amh|Sem|Sed|3|Fur|3|3|3|3|3|3|3|3|3|3" & _
    "~жексенбі|дүйсенбі|сейсенбі|сәрсенбі|бейсенбі|жұма|сенбі|Қаңтар|Ақпан|Наурыз|Сәуір|Мамыр|Маусым|Шілде|Тамыз|Қыркүйек|Қазан|Қараша|Желтоқсан|жс|дс|сс|ср|бс|жм|сб|қаң.|ақп.|нау.|сәу.|мам.|мау.|шіл.|там.|қыр.|қаз.|қар.|жел." & _
    "~sapaat|ataasinngorneq|marlunngorneq|pingasunngorneq|sisamanngorneq|tallimanngorneq|arfininngorneq|januaari|februaari|marsi|apriili|maaji|juuni|juuli|aggusti|septembari|oktobari|novembari|decembari|sap.|at.|marl.|ping.|sis.|tall.|arf.|3|3|3|3|mai|jun|jul|aug|3|3|3|3" & _
    "~ថ្ងៃអាទិត្យ|ថ្ងៃច័ន្ទ|ថ្ងៃអង្គារ|ថ្ងៃពុធ|ថ្ងៃព្រហស្បតិ៍|ថ្ងៃសុក្រ|ថ្ងៃសៅរ៍|មករា|កុម្ភៈ|មិនា|មេសា|ឧសភា|មិថុនា|កក្កដា|សីហា|កញ្ញា|តុលា|វិច្ឆិកា|ធ្នូ|អាទិ.|ច.|អ.|ពុ|ព្រហ.|សុ.|ស.|១|២|៣|៤|៥|៦|៧|៨|៩|១០|១១|១២" & _
    "~ಭಾನುವಾರ|ಸೋಮವಾರ|ಮಂಗಳವಾರ|ಬುಧವಾರ|ಗುರುವಾರ|ಶುಕ್ರವಾರ|ಶನಿವಾರ|ಜನವರಿ|ಫೆಬ್ರವರಿ|ಮಾರ್ಚ್|ಏಪ್ರೀಲ್|ಮೇ|ಜೂನ್|ಜುಲೈ|ಆಗಸ್ಟ್|ಸೆಪ್ಟಂಬರ್|ಅಕ್ಟೋಬರ್|ನವೆಂಬರ್|ಡಿಸೆಂಬರ್|ಭಾನು.|ಸೋಮ.|ಮಂಗಳ.|ಬುಧ.|ಗುರು.|ಶುಕ್ರ.|ಶನಿ.|5|8|6|ಎಪ್ರಿಲ್|2|4|4|6|9|8|7|8" & _
    "~일요일|월요일|화요일|수요일|목요일|금요일|토요일|1월|2월|3월|4월|5월|6월|7월|8월|9월|10월|11월|12월|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|2|2|2" & _
    "~आयतार|सोमार|मंगळार|बुधवार|बिरेस्तार|सुक्रार|शेनवार|जानेवारी|फेब्रुवारी|मार्च|एप्रिल|मे|जून|जुलै|ऑगस्ट|सप्टेंबर|ऑक्टोबर|नोवेम्बर|डिसेंबर|आय.|सोम.|मंगळ.|बुध.|बिरे.|सुक्र.|शेन.|4|6|5|6|2|3|4|ऑग.|सप्टें.|ऑक्टो.|नोवे.|5" & _
    "~اَتھوار|ژٔندرٕروار|بۆموار|بودوار|برؠسوار|جُمہ|بٹوار|جنؤری|فرؤری|مارٕچ|اپریل|مئی|جوٗن|جوٗلایی|اگست|ستمبر|اکتوٗبر|نومبر|دسمبر|آتھوار|ژٔندٕروار|6|6|7|4|5|5|5|5|5|3|4|7|4|5|7|5|5" & _
    "~आथवार|चंदिरवार|बुवार|बोदवार|ब्रेसवार|जुम्मा|बटवार|जनवरी|फ़रवरी|मार्च|अप्रैल|मे|जून|जुलाई|अगस्त|सतुंबर|अकतुम्बर|नवूमबर|दसूमबर|Sun|Mon|Tue|Wed|Thu|Fri|Sat|5|6|5|6|2|3|5|5|6|8|6|6" & _
    "~dy Sul|dy Lun|dy Meurth|dy Merher|dy Yow|dy Gwener|dy Sadorn|mis Genver|mis Hwevrer|mis Meurth|mis Ebrel|mis Me|mis Metheven|mis Gortheren|mis Est|mis Gwynngala|mis Hedra|mis Du|mis Kevardhu|Sul|Lun|Mth|Mhr|Yow|Gwe|Sad|Gen|Hwe|Meu|Ebr|Me|Met|Gor|Est|Gwn|Hed|Du|Kev" & _
    "~жекшемби|дүйшөмбү|шейшемби|шаршемби|бейшемби|жума|ишемби|Январь|Февраль|Март|Апрель|Май|Июнь|Июль|Август|Сентябрь|Октябрь|Ноябрь|Декабрь|жек.|дүй.|шейш.|шарш.|бейш.|4|ишм.|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Sonndeg|Méindeg|Dënschdeg|Mëttwoch|Donneschdeg|Freideg|Samschdeg|Januar|Februar|Mäerz|Abrëll|Mee|Juni|Juli|August|September|Oktober|November|Dezember|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Sabbiiti|Balaza|Lwakubiri|Lwakusatu|Lwakuna|Lwakutaano|Lwamukaaga|Janwaliyo|Febwaliyo|Marisi|Apuli|Maayi|Juuni|Julaayi|Agusito|Sebuttemba|Okitobba|Novemba|Desemba|3|3|Lw2|Lw3|Lw4|Lw5|Lw6|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~eyenga|mokɔlɔ mwa yambo|mokɔlɔ mwa míbalé|mokɔlɔ mwa mísáto|mokɔlɔ ya mínéi|mokɔlɔ ya mítáno|mpɔ́sɔ|sánzá ya yambo|sánzá ya míbalé|sánzá ya mísáto|sánzá ya mínei|sánzá ya mítáno|sánzá ya motóbá|sánzá ya nsambo|sánzá ya mwambe|sánzá ya libwa|sánzá ya zómi|sánzá ya zómi na mɔ̌kɔ́|sánzá ya zómi na míbalé|3|ybo|mbl|mst|min|mtn|mps|yan|fbl|msi|apl|mai|yun|yul|agt|stb|ɔtb|nvb|dsb" & _
    "~ວັນອາທິດ|ວັນຈັນ|ວັນອັງຄານ|ວັນພຸດ|ວັນພະຫັດ|ວັນສຸກ|ວັນເສົາ|ມັງກອນ|ກຸມພາ|ມີນາ|ເມສາ|ພຶດສະພາ|ມິຖຸນາ|ກໍລະກົດ|ສິງຫາ|ກັນຍາ|ຕຸລາ|ພະຈິກ|ທັນວາ|ອາທິດ|ຈັນ|ອັງຄານ|ພຸດ|ພະຫັດ|ສຸກ|ເສົາ|ມ.ກ.|ກ.ພ.|ມ.ນ.|ມ.ສ.|ພ.ພ.|ມິ.ຖ.|ກ.ລ.|ສ.ຫ.|ກ.ຍ.|ຕ.ລ.|ພ.ຈ.|ທ.ວ." & _
    "~sekmadienis|pirmadienis|antradienis|trečiadienis|ketvirtadienis|penktadienis|šeštadienis|sausis|vasaris|kovas|balandis|gegužė|birželis|liepa|rugpjūtis|rugsėjis|spalis|lapkritis|gruodis|sk|pr|2|2|kt|pn|št|saus.|vas.|kov.|bal.|geg.|birž.|liep.|rugp.|rugs.|spal.|lapkr.|gruod." & _
    "~svētdiena|pirmdiena|otrdiena|trešdiena|ceturtdiena|piektdiena|sestdiena|janvāris|februāris|marts|aprīlis|maijs|jūnijs|jūlijs|augusts|septembris|oktobris|novembris|decembris|Svētd.|Pirmd.|Otrd.|Trešd.|Ceturtd.|Piektd.|Sestd.|janv.|febr.|5|apr.|5|jūn.|jūl.|aug.|sept.|okt.|nov.|dec." & _
    "~रवि दिन|सोम दिन|मंगल दिन|बुध दिन|बृहस्पति दिन|शुक्र दिन|शनि दिन|जनवरी|फरवरी|मार्च|अप्रैल|मई|जून|जुलाई|अगस्त|सितंबर|अक्टूबर|नवंबर|दिसंबर|3|3|4|3|गुरु|5|3|जन॰|फर॰|5|6|2|3|जुल॰|अग॰|सित॰|अक्तू॰|नव॰|दिस॰" & _
    "~dimans|lindi|mardi|merkredi|zedi|vandredi|samdi|zanvie|fevriye|mars|avril|me|zin|zilye|out|septam|oktob|novam|desam|3|3|3|3|2|3|3|3|3|3|3|2|3|3|3|3|3|3|3" & _
    "~Alahady|Alatsinainy|Talata|Alarobia|Alakamisy|Zoma|Asabotsy|Janoary|Febroary|Martsa|Aprily|Mey|Jona|Jolay|Aogositra|Septambra|Oktobra|Novambra|Desambra|4|5|3|4|4|3|4|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Rātapu|Mane|Tūrei|Wenerei|Tāite|Paraire|Rāhoroi|Hānuere|Pēpuere|Māehe|Āpereira|Mei|Hune|Hūrae|Ākuhata|Hepetema|Oketopa|Noema|Tīhema|3|4|3|4|4|3|3|3|3|3|3|3|4|3|3|3|3|4|4" & _
    "~недела|понеделник|вторник|среда|четврток|петок|сабота|јануари|февруари|март|април|мај|јуни|јули|август|септември|октомври|ноември|декември|нед.|пон.|вто.|сре.|чет.|пет.|саб.|јан.|фев.|мар.|апр.|3|јун.|јул.|авг.|септ.|окт.|ноем.|дек." & _
    "~ഞായറാഴ്‌ച|തിങ്കളാഴ്‌ച|ചൊവ്വാഴ്ച|ബുധനാഴ്‌ച|വ്യാഴാഴ്‌ച|വെള്ളിയാഴ്‌ച|ശനിയാഴ്‌ച|ജനുവരി|ഫെബ്രുവരി|മാർച്ച്|ഏപ്രിൽ|മേയ്|ജൂൺ|ജൂലൈ|ഓഗസ്റ്റ്|സെപ്റ്റംബർ|ഒക്‌ടോബർ|നവംബർ|ഡിസംബർ|ഞായർ|തിങ്കൾ|5|ബുധൻ|വ്യാഴം|6|3|3|6|3|5|4|3|4|2|8|ഒക്ടോ|3|4" & _
    "~ням|даваа|мягмар|лхагва|пүрэв|баасан|бямба|Нэгдүгээр сар|Хоёрдугаар сар|Гуравдугаар сар|Дөрөвдүгээр сар|Тавдугаар сар|Зургаадугаар сар|Долоодугаар сар|Наймдугаар сар|Есдүгээр сар|Аравдугаар сар|Арван нэгдүгээр сар|Арван хоёрдугаар сар|Ня|Да|Мя|Лх|Пү|Ба|Бя|1-р сар|2-р сар|3-р сар|4-р сар|5-р сар|6-р сар|7-р сар|8-р сар|9-р сар|10-р сар|11-р сар|12-р сар" & _
    "~নোংমাইজিং|নিংথৌকাবা|লৈবাকপোকপা|য়ুমশকৈশা|শগোলশেন|ইরাই|থাংজ|জানুৱারি|ফেব্রুৱারি|মার্চ|এপ্রিল|মে|জুন|জুলাই|ওগষ্ট|সেপ্টেম্বর|ওক্টোবর|নবেম্বর|ডিসেম্বর|9|9|লৈবাকপোকপা|9|7|4|4|4|6|3|5|2|3|4|আগ|5|5|নভে|4" & _
    "~रविवार|सोमवार|मंगळवार|बुधवार|गुरुवार|शुक्रवार|शनिवार|जानेवारी|फेब्रुवारी|मार्च|एप्रिल|मे|जून|जुलै|ऑगस्ट|सप्टेंबर|ऑक्टोबर|नोव्हेंबर|डिसेंबर|रवि.|सोम.|मंगळ.|बुध.|गुरु.|शुक्र.|शनि.|जाने.|फेब्रु.|5|5|2|3|4|ऑग.|सप्टें.|ऑक्टो.|नोव्हें.|डिसें." & _
    "~Ahad|Isnin|Selasa|Rabu|Khamis|Jumaat|Sabtu|Januari|Februari|Mac|April|Mei|Jun|Julai|Ogos|September|Oktober|November|Disember|Ahd|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Il-Ħadd|It-Tnejn|It-Tlieta|L-Erbgħa|Il-Ħamis|Il-Ġimgħa|Is-Sibt|Jannar|Frar|Marzu|April|Mejju|Ġunju|Lulju|Awwissu|Settembru|Ottubru|Novembru|Diċembru|Ħad|Tne|Tli|Erb|Ħam|Ġim|Sib|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~တနင်္ဂနွေ|တနင်္လာ|အင်္ဂါ|ဗုဒ္ဓဟူး|ကြာသပတေး|သောကြာ|စနေ|ဇန်နဝါရီ|ဖေဖော်ဝါရီ|မတ်|ဧပြီ|မေ|ဇွန်|ဇူလိုင်|ဩဂုတ်|စက်တင်ဘာ|အောက်တိုဘာ|နိုဝင်ဘာ|ဒီဇင်ဘာ|9|7|6|8|8|6|3|3|2|3|1|2|4|2|1|3|5|3|2" & _
    "~søndag|mandag|tirsdag|onsdag|torsdag|fredag|lørdag|januar|februar|mars|april|mai|juni|juli|august|september|oktober|november|desember|søn.|man.|tir.|ons.|tor.|fre.|lør.|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Sünndag|Maandag|Dingsdag|Middeweken|Dunnersdag|Freedag|Sünnavend|Januaar|Februaar|März|April|Mai|Juni|Juli|August|September|Oktover|November|Dezember|Sü.|Ma.|Di.|Mi.|Du.|Fr.|Sa.|Jan.|Feb.|4|Apr.|3|4|4|Aug.|Sep.|Okt.|Nov.|Dez." & _
    "~आइतवार|सोमवार|मङ्गलवार|बुधवार|बिहीवार|शुक्रवार|शनिवार|जनवरी|फेब्रुअरी|मार्च|अप्रिल|मे|जून|जुलाई|अगस्त|सेप्टेम्बर|अक्टोबर|नोभेम्बर|डिसेम्बर|3|3|5|3|4|5|3|2|3|5|6|2|3|5|2|5|4|3|3" & _
    "~zondag|maandag|dinsdag|woensdag|donderdag|vrijdag|zaterdag|januari|februari|maart|april|mei|juni|juli|augustus|september|oktober|november|december|2|2|2|2|2|2|2|3|3|mrt|3|3|3|3|3|3|3|3|3" & _
    "~søndag|måndag|tysdag|onsdag|torsdag|fredag|laurdag|januar|februar|mars|april|mai|juni|juli|august|september|oktober|november|desember|3|3|3|3|3|3|3|jan.|feb.|4|apr.|3|4|4|aug.|sep.|okt.|nov.|des." & _
    "~uSonto|uMvulo|uLesibili|Lesithathu|uLesine|ngoLesihlanu|umGqibelo|Janabari|uFeberbari|uMatjhi|u-Apreli|Meyi|Juni|Julayi|Arhostosi|Septemba|Oktoba|Usinyikhaba|Disemba|Son|Mvu|Bil|Tha|Ne|Hla|Gqi|3|Feb|Mat|Apr|3|3|3|3|3|3|3|3" & _
    "~Lamorena|Musopologo|Labobedi|Laboraro|Labone|Labohlano|Mokibelo|Pherekgong|Dibokwane|Hlakola|Moranang|Mopitlo|Phupu|Mosegemanye|Phato|Lewedi|Diphalane|Dibatsela|Manthole|3|Mos|Bed|Rar|Ne|Hla|3|5|4|4|4|4|5|4|5|4|5|4|5" & _
    "~dimenge|diluns|dimars|dimècres|dijòus|divendres|dissabte|genièr|febrièr|març|abril|mai|junh|julhet|agost|setembre|octòbre|novembre|decembre|7|6|6|8|6|9|8|gen.|feb.|4|abr.|3|4|jul.|ago.|set.|oct.|nov.|dec." & _
    "~Dilbata|Wiixata|Qibxata|Roobii|Kamiisa|Jimaata|Sanbata|Amajjii|Guraandhala|Bitooteessa|Elba|Caamsa|Waxabajjii|Adooleessa|Hagayya|Fuulbana|Onkololeessa|Sadaasa|Muddee|3|Wix|3|Rob|3|3|3|3|3|3|3|Cam|3|3|3|Ful|3|3|3" & _
    "~ରବିବାର|ସୋମବାର|ମଙ୍ଗଳବାର|ବୁଧବାର|ଗୁରୁବାର|ଶୁକ୍ରବାର|ଶନିବାର|ଜାନୁୟାରୀ|ଫେବୃଆରୀ|ମାର୍ଚ୍ଚ|ଏପ୍ରିଲ୍‌|ମେ|ଜୁନ୍‌|ଜୁଲାଇ|ଅଗଷ୍ଟ|ସେପ୍ଟେମ୍ବର|ଅକ୍ଟୋବର|ନଭେମ୍ବର|ଡିସେମ୍ବର|ରବି.|ସୋମ.|ମଙ୍ଗଳ.|ବୁଧ.|ଗୁରୁ.|ଶୁକ୍ର.|ଶନି.|8|7|7|8|2|5|5|5|ସେପ୍ଟେମ୍ବର|7|7|8" & _
    "~хуыцаубон|къуырисӕр|дыццӕг|ӕртыццӕг|цыппӕрӕм|майрӕмбон|сабат|Январь|Февраль|Мартъи|Апрель|Май|Июнь|Июль|Август|Сентябрь|Октябрь|Ноябрь|Декабрь|Хцб|Крс|Дцг|Ӕрт|Цпр|Мрб|Сбт|Янв.|Февр.|Март.|Апр.|3|4|4|Авг.|Сент.|Окт.|Нояб.|Дек." & _
    "~ਐਤਵਾਰ|ਸੋਮਵਾਰ|ਮੰਗਲਵਾਰ|ਬੁੱਧਵਾਰ|ਵੀਰਵਾਰ|ਸ਼ੁੱਕਰਵਾਰ|ਸ਼ਨਿੱਚਰਵਾਰ|ਜਨਵਰੀ|ਫ਼ਰਵਰੀ|ਮਾਰਚ|ਅਪ੍ਰੈਲ|ਮਈ|ਜੂਨ|ਜੁਲਾਈ|ਅਗਸਤ|ਸਤੰਬਰ|ਅਕਤੂਬਰ|ਨਵੰਬਰ|ਦਸੰਬਰ|ਐਤ.|ਸੋਮ.|ਮੰਗਲ.|ਬੁੱਧ.|ਵੀਰ.|ਸ਼ੁਕਰ.|ਸ਼ਨਿੱਚਰ.|5|5|4|6|2|3|5|4|5|6|5|5" & _
    "~پير|منگل|بدھ|جمعرات|جمعه|هفته|اتوار|جنوری|فروری|مارچ|اپریل|مئی|جون|جولائی|اگست|ستمبر|اکتوبر|نومبر|دسمبر|3|4|3|6|4|4|5|5|5|4|5|3|3|6|4|5|6|5|5" & _
    "~diadomingo|dialuna|diamars|diawebs|diarazon|diabierna|diasabra|januari|februari|maart|april|mei|juni|juli|augustus|september|oktober|november|december|dom|lun|mar|web|raz|bie|sab|3|3|mrt|3|3|3|3|3|3|3|3|3" & _
    "~niedziela|poniedziałek|wtorek|środa|czwartek|piątek|sobota|styczeń|luty|marzec|kwiecień|maj|czerwiec|lipiec|sierpień|wrzesień|październik|listopad|grudzień|niedz.|pon.|wt.|śr.|czw.|pt.|sob.|3|3|3|3|3|3|3|3|3|3|3|3|stycznia|lutego|marca|kwietnia|maja|czerwca|lipca|sierpnia|września|października|listopada|grudnia" & _
    "~يونۍ|دونۍ|درېنۍ|څلرنۍ|پينځنۍ|جمعه|اونۍ|جنوري|فېبروري|مارچ|اپریل|مۍ|جون|جولای|اګست|سپتمبر|اکتوبر|نومبر|دسمبر|4|4|5|5|6|4|4|5|فبروري|4|5|2|3|5|4|6|6|5|5" & _
    "~domingo|segunda-feira|terça-feira|quarta-feira|quinta-feira|sexta-feira|sábado|janeiro|fevereiro|março|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Domingo|Lunes|Martes|Miércoles|Jueves|Viernes|Sábado|Qulla puquy|Hatun puquy|Pauqar waray|ayriwa|Aymuray|Inti raymi|Anta Sitwa|Qhapaq Sitwa|Uma raymi|Kantaray|Ayamarq'a|Kapaq Raymi|3|3|3|3|3|3|Sab|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~रविवार|सोमवार|मंगलवार|बुधवार|गुरुवार|शुक्रवार|शनिवार|जनवरी|फरवरी|मार्च|अप्रैल|मई|जून|जुलाई|अगस्त|सितम्बर|अक्टूबर|नवंबर|दिसंबर|6|6|7|6|7|8|6|5|5|5|6|2|3|5|5|7|7|5|6" & _
    "~duminică|luni|marți|miercuri|joi|vineri|sâmbătă|ianuarie|februarie|martie|aprilie|mai|iunie|iulie|august|septembrie|octombrie|noiembrie|decembrie|dum.|lun.|mar.|mie.|3|vin.|sâm.|ian.|feb.|mar.|apr.|3|iun.|iul.|aug.|sept.|oct.|nov.|dec." & _
    "~воскресенье|понедельник|вторник|среда|четверг|пятница|суббота|Январь|Февраль|Март|Апрель|Май|Июнь|Июль|Август|Сентябрь|Октябрь|Ноябрь|Декабрь|Вс|Пн|Вт|Ср|Чт|Пт|Сб|янв|фев|мар|апр|май|июн|июл|авг|сен|окт|ноя|дек|января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря" & _
    "~воскресенье|понедельник|вторник|среда|четверг|пятница|суббота|январь|февраль|март|апрель|май|июнь|июль|август|сентябрь|октябрь|ноябрь|декабрь|вс|пн|2|2|чт|пт|сб|янв.|февр.|4|апр.|3|4|4|авг.|сент.|окт.|нояб.|дек.|января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря" & _
    "~Ku cyumweru|Kuwa mbere|Kuwa kabiri|Kuwa gatatu|Kuwa kane|Kuwa gatanu|Kuwa gatandatu|Mutarama|Gashyantare|Werurwe|Mata|Gicurasi|Kamena|Nyakanga|Kanama|Nzeli|Ukwakira|Ugushyingo|Ukuboza|cyu.|mbe.|kab.|gtu.|kan.|gnu.|gnd.|mut.|gas.|wer.|mat.|gic.|kam.|nya.|kan.|nze.|ukw.|ugu.|uku." & _
    "~रविवासरः|सोमवासरः|मंगलवासरः|बुधवासरः|गुरुवासर:|शुक्रवासरः|शनिवासरः|जनवरीमासः|फरवरीमासः|मार्चमासः|अप्रैलमासः|मईमासः|जूनमासः|जुलाईमासः|अगस्तमासः|सितंबरमासः|अक्तूबरमासः|नवंबरमासः|दिसंबरमासः|3|3|4|3|4|5|3|जनवरी:|फरवरी:|मार्च:|अप्रैल:|2|जून:|जुलाई:|अगस्त:|सितंबर:|अक्तूबर:|नवंबर:|दिसंबर:" & _
    "~баскыһыанньа|бэнидиэнньик|оптуорунньук|сэрэдэ|чэппиэр|Бээтиҥсэ|субуота|тохсунньу|олунньу|кулун тутар|муус устар|ыам ыйа|бэс ыйа|от ыйа|атырдьых ыйа|балаҕан ыйа|алтынньы|сэтинньи|ахсынньы|бс|бн|2|2|чп|бэ|сб|Тохс|Олун|Клн|Мсу|Ыам|Бэс|Отй|Атр|Блҕ|Алт|Сэт|Ахс" & _
    "~ᱥᱤᱸᱜᱮ|ᱚᱛᱮ|ᱵᱟᱞᱮ|ᱥᱟᱹᱜᱩᱱ|ᱥᱟᱹᱨᱫᱤ|ᱡᱟᱹᱨᱩᱢ|ᱧᱩᱦᱩᱢ|ᱡᱟᱱᱣᱟᱨᱤ|ᱯᱷᱟᱨᱣᱟᱨᱤ|ᱢᱟᱨᱪ|ᱟᱯᱨᱮᱞ|ᱢᱮ|ᱡᱩᱱ|ᱡᱩᱞᱟᱭ|ᱟᱜᱟᱥᱛ|ᱥᱮᱯᱴᱮᱢᱵᱟᱨ|ᱚᱠᱴᱚᱵᱟᱨ|ᱱᱟᱣᱟᱢᱵᱟᱨ|ᱫᱤᱥᱟᱢᱵᱟᱨ|3|2|2|3|4|3|2|3|3|3|3|2|3|3|3|3|3|3|3" & _
    "~domìniga|lunis|martis|mèrcuris|giòbia|chenàbura|sàbadu|ghennàrgiu|freàrgiu|martzu|abrile|maju|làmpadas|trìulas|austu|cabudanni|santugaine|santandria|nadale|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|stG|stA|3" & _
    "~आर्तवार|सूमर|मंगलु|बु॒धर|विस्पत|जुमो|छंछर|जनवरी|फरवरी|मार्चु|अप्रैल|मई|जून|जुलाई|अगस्ट|सप्टेंबर|ऑक्टोबर|नवंबर|डिसंबर|1|2|2|बुध|3|2|3|2|2|5|5|2|3|4|2|5|5|3|4" & _
    "~سومر|اڱارو|اربع|خميس|جمعو|ڇنڇر|آچر|جنوري|فروري|مارچ|اپريل|مٔي|جون|جولاءِ|آگست|ستمبر|آکتوبر|نومبر|ڊسمبر|2|2|2|2|4|2|2|5|5|4|5|3|3|6|4|5|6|5|5" & _
    "~sotnabeaivi|vuossárga|maŋŋebárga|gaskavahkku|duorasdat|bearjadat|lávvardat|ođđajagemánnu|guovvamánnu|njukčamánnu|cuoŋománnu|miessemánnu|geassemánnu|suoidnemánnu|borgemánnu|čakčamánnu|golggotmánnu|skábmamánnu|juovlamánnu|4|4|3|4|4|4|3|ođđj|4|4|3|4|4|4|4|4|4|4|4" & _
    "~ඉරිදා|සඳුදා|අඟහරුවාදා|බදාදා|බ්‍රහස්පතින්දා|සිකුරාදා|සෙනසුරාදා|ජනවාරි|පෙබරවාරි|මාර්තු|අප්‍රේල්|මැයි|ජූනි|ජූලි|අගෝස්තු|සැප්තැම්බර්|ඔක්තෝබර්|නොවැම්බර්|දෙසැම්බර්|5|5|3|5|7|4|3|2|3|4|8|4|4|4|3|4|3|4|4" & _
    "~nedeľa|pondelok|utorok|streda|štvrtok|piatok|sobota|január|február|marec|apríl|máj|jún|júl|august|september|október|november|december|2|2|2|2|2|2|2|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~nedelja|ponedeljek|torek|sreda|četrtek|petek|sobota|januar|februar|marec|april|maj|junij|julij|avgust|september|oktober|november|december|ned.|pon.|tor.|sre.|čet.|pet.|sob.|jan.|feb.|mar.|apr.|3|jun.|jul.|avg.|sep.|okt.|nov.|dec." & _
    "~Axad|Isniin|Talaado|Arbaco|Khamiis|Jimco|Sabti|Jannaayo|Febraayo|Maarso|Abriil|May|Juun|Luuliyo|Ogosto|Sebteembar|Oktoobar|Noofeembar|Diseembar|Axd|3|Tldo|Arbc|Khms|Jmc|Sbti|3|3|Mar|3|3|Jun|Lul|Ogs|3|3|Nof|3" & _
    "~e diel|e hënë|e martë|e mërkurë|e enjte|e premte|e shtunë|janar|shkurt|mars|prill|maj|qershor|korrik|gusht|shtator|tetor|nëntor|dhjetor|die|hën|mar|mër|enj|pre|sht|3|3|3|3|3|3|4|4|3|3|3|3" & _
    "~недеља|понедјељак|уторак|сриједа|четвртак|петак|субота|јануар|фебруар|март|април|мај|јун|јул|август|септембар|октобар|новембар|децембар|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~недеља|понедељак|уторак|среда|четвртак|петак|субота|јануар|фебруар|март|април|мај|јун|јул|август|септембар|октобар|новембар|децембар|нед.|пон.|ут.|ср.|чет.|пет.|суб.|јан.|феб.|4|апр.|3|3|3|авг.|септ.|окт.|нов.|дец." & _
    "~nedelja|ponedeljak|utorak|sreda|četvrtak|petak|subota|januar|februar|mart|april|maj|jun|jul|avgust|septembar|oktobar|novembar|decembar|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Lisontfo|uMsombuluko|Lesibili|Lesitsatfu|Lesine|Lesihlanu|uMgcibelo|Bhimbidvwane|iNdlovana|iNdlovu-lenkhulu|Mabasa|iNkhwekhweti|iNhlaba|Kholwane|iNgci|iNyoni|iMphala|Lweti|iNgongoni|Son|Mso|Bil|Tsa|Ne|Hla|Mgc|3|Van|Vol|3|Nkh|Nhl|3|Ngc|Nyo|Mph|3|Ngo" & _
    "~Naba Sambat|Sani|Salus|Rabuq|Camus|Jumqata|Qunxa Sambat|Qunxa Garablu|Kudo|Ciggilta Kudo|Agda Baxis|Caxah Alsa|Qasa Dirri|Qado Dirri|Liiqen|Waysu|Diteli|Ximoli|Kaxxa Garablu|3|3|3|3|3|3|3|3|Nah|3|3|3|3|3|Leq|3|3|3|3" & _
    "~Sontaha|Mmantaha|Labobedi|Laboraru|Labone|Labohlane|Moqebelo|Phesekgong|Hlakola|Hlakubele|Mmese|Motsheanong|Phupjane|Phupu|Phata|Leotshe|Mphalane|Pundungwane|Tshitwe|3|3|Bed|Rar|Ne|Hla|3|3|Kol|Ube|3|3|Jan|Upu|3|3|3|3|3" & _
    "~Minggu|Senén|Salasa|Rebo|Kemis|Jumaah|Saptu|Januari|Pébruari|Maret|April|Méi|Juni|Juli|Agustus|Séptémber|Oktober|Nopémber|Désémber|Mng|3|3|3|3|3|3|3|3|3|3|3|3|3|Ags|3|3|3|3" & _
    "~söndag|måndag|tisdag|onsdag|torsdag|fredag|lördag|januari|februari|mars|april|maj|juni|juli|augusti|september|oktober|november|december|3|3|3|3|4|3|3|jan.|feb.|4|apr.|3|4|4|aug.|sep.|okt.|nov.|dec." & _
    "~söndag|måndag|tisdag|onsdag|torsdag|fredag|lördag|januari|februari|mars|april|maj|juni|juli|augusti|september|oktober|november|december|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Jumapili|Jumatatu|Jumanne|Jumatano|Alhamisi|Ijumaa|Jumamosi|Januari|Februari|Machi|Aprili|Mei|Juni|Julai|Agosti|Septemba|Oktoba|Novemba|Desemba|8|8|7|8|8|6|8|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~ܚܕ ܒܫܒܐ|ܬܪܝܢ ܒܫܒܐ|ܬܠܬܐ ܒܫܒܐ|ܐܪܒܥܐ ܒܫܒܐ|ܚܡܫܐ ܒܫܒܐ|ܥܪܘܒܬܐ|ܫܒܬܐ|ܟܢܘܢ ܐܚܪܝ|ܫܒܛ|ܐܕܪ|ܢܝܣܢ|ܐܝܪ|ܚܙܝܪܢ|ܬܡܘܙ|ܐܒ|ܐܝܠܘܠ|ܬܫܪܝ ܩܕܝܡ|ܬܫܪܝ ܐܚܪܝ|ܟܢܘܢ ܩܕܝܡ|܏ܐ ܏ܒܫ|܏ܒ ܏ܒܫ|܏ܓ ܏ܒܫ|܏ܕ ܏ܒܫ|܏ܗ ܏ܒܫ|܏ܥܪܘܒ|܏ܫܒ|܏ܟܢ ܏ܒ|3|3|4|3|5|4|2|5|܏ܬܫ ܏ܐ|܏ܬܫ ܏ܒ|܏ܟܢ ܏ܐ" & _
    "~ஞாயிற்றுக்கிழமை|திங்கள்கிழமை|செவ்வாய்க்கிழமை|புதன்கிழமை|வியாழக்கிழமை|வெள்ளிக்கிழமை|சனிக்கிழமை|ஜனவரி|பிப்ரவரி|மார்ச்|ஏப்ரல்|மே|ஜூன்|ஜூலை|ஆகஸ்ட்|செப்டம்பர்|அக்டோபர்|நவம்பர்|டிசம்பர்|ஞாயிறு|7|8|5|வியாழன்|6|3|5|8|6|6|2|4|4|6|செப்டம்பர்|8|7|8" & _
    "~ஞாயிறு|திங்கள்|செவ்வாய்|புதன்|வியாழன்|வெள்ளி|சனி|ஜனவரி|பிப்ரவரி|மார்ச்|ஏப்ரல்|மே|ஜூன்|ஜூலை|ஆகஸ்ட்|செப்டம்பர்|அக்டோபர்|நவம்பர்|டிசம்பர்|ஞாயி.|திங்.|செவ்.|புத.|வியா.|வெள்.|3|ஜன.|பிப்.|மார்.|ஏப்.|2|4|4|ஆக.|செப்.|அக்.|நவ.|டிச." & _
    "~ఆదివారం|సోమవారం|మంగళవారం|బుధవారం|గురువారం|శుక్రవారం|శనివారం|జనవరి|ఫిబ్రవరి|మార్చి|ఏప్రిల్|మే|జూన్|జులై|ఆగస్టు|సెప్టెంబర్|అక్టోబర్|నవంబర్|డిసెంబర్|3|3|4|3|4|5|3|2|5|6|5|2|4|4|2|7|5|3|5" & _
    "~якшанбе|душанбе|сешанбе|чоршанбе|панҷшанбе|ҷумъа|шанбе|январ|феврал|март|апрел|май|июн|июл|август|сентябр|октябр|ноябр|декабр|пкш|дшб|сшб|чшб|пшб|3|шнб|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~อาทิตย์|จันทร์|อังคาร|พุธ|พฤหัสบดี|ศุกร์|เสาร์|มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม|อา.|จ.|อ.|พ.|พฤ.|ศ.|ส.|ม.ค.|ก.พ.|มี.ค.|เม.ย.|พ.ค.|มิ.ย.|ก.ค.|ส.ค.|ก.ย.|ต.ค.|พ.ย.|ธ.ค." & _
    "~ሰንበት|ሰኑይ|ሰሉስ|ረቡዕ|ሓሙስ|ዓርቢ|ቀዳም|ጥሪ|ለካቲት|መጋቢት|ሚያዝያ|ግንቦት|ሰነ|ሓምለ|ነሓሰ|መስከረም|ጥቅምቲ|ሕዳር|ታሕሳስ|2|2|2|2|2|2|2|2|2|2|2|2|2|2|2|2|2|2|2" & _
    "~ሰንበት ዓባይ|ሰኖ|ታላሸኖ|ኣረርባዓ|ከሚሽ|ጅምዓት|ሰንበት ንኢሽ|ጃንዩወሪ|ፌብሩወሪ|ማርች|ኤፕረል|ሜይ|ጁን|ጁላይ|ኦገስት|ሴፕቴምበር|ኦክተውበር|ኖቬምበር|ዲሴምበር|ሰ/ዓ|2|3|3|3|3|ሰ/ን|3|3|3|3|2|2|3|3|3|3|3|3" & _
    "~Ýekşenbe|Duşenbe|Sişenbe|Çarşenbe|Penşenbe|Anna|Şenbe|Ýanwar|Fewral|Mart|Aprel|Maý|lýun|lýul|Awgust|Sentýabr|Oktýabr|Noýabr|Dekabr|Ýb|Db|Sb|Çb|Pb|2|Şb|3|3|4|3|3|4|4|3|3|3|3|3" & _
    "~Tshipi|Mosopulogo|Labobedi|Laboraro|Labone|Labotlhano|Matlhatso|Ferikgong|Tlhakole|Mopitlo|Moranang|Motsheganang|Seetebosigo|Phukwi|Phatwe|Lwetse|Diphalane|Ngwanatsele|Sedimonthole|3|3|Labb|Labr|Labn|Labt|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Sāpate|Mōnite|Tūsite|Pulelulu|Tuʻapulelulu|Falaite|Tokonaki|Sānuali|Fēpueli|Maʻasi|ʻEpeleli|Mē|Sune|Siulai|ʻAokosi|Sepitema|ʻOkatopa|Nōvema|Tīsema|3|3|3|3|4|3|3|3|3|4|4|2|3|3|4|3|4|3|3" & _
    "~Pazar|Pazartesi|Salı|Çarşamba|Perşembe|Cuma|Cumartesi|Ocak|Şubat|Mart|Nisan|Mayıs|Haziran|Temmuz|Ağustos|Eylül|Ekim|Kasım|Aralık|3|Pzt|3|3|3|3|Cmt|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Sonta|Musumbhunuku|Ravumbirhi|Ravunharhu|Ravumune|Ravuntlhanu|Mugqivela|Sunguti|Nyenyenyani|Nyenyankulu|Dzivamisoko|Mudyaxihi|Khotavuxika|Mawuwani|Mhawuri|Ndzhati|Nhlangula|Hukuri|N’wendzamhala|3|3|Bir|Har|Ne|Tlh|3|3|Yan|Kul|3|3|3|3|3|3|3|3|3" & _
    "~якшәмбе|дүшәмбе|сишәмбе|чәршәмбе|пәнҗешәмбе|җомга|шимбә|гыйнвар|февраль|март|апрель|май|июнь|июль|август|сентябрь|октябрь|ноябрь|декабрь|якш.|дүш.|сиш.|чәрш.|пәнҗ.|җом.|шим.|гыйн.|фев.|мар.|апр.|3|4|4|авг.|сен.|окт.|нояб.|дек." & _
    "~يەكشەنبە|دۈشەنبە|سەيشەنبە|چارشەنبە|پەيشەنبە|جۈمە|شەنبە|يانۋار|فېۋرال|مارت|ئاپرېل|ماي|ئىيۇن|ئىيۇل|ئاۋغۇست|سېنتەبىر|ئۆكتەبىر|نويابىر|دېكابىر|2|2|2|2|2|2|2|1-ئاي|2-ئاي|3-ئاي|4-ئاي|5-ئاي|6-ئاي|7-ئاي|8-ئاي|9-ئاي|10-ئاي|11-ئاي|12-ئاي" & _
    "~неділя|понеділок|вівторок|середа|четвер|п'ятниця|субота|січень|лютий|березень|квітень|травень|червень|липень|серпень|вересень|жовтень|листопад|грудень|Нд|Пн|Вт|Ср|Чт|Пт|Сб|Січ|Лют|Бер|Кві|Тра|Чер|Лип|Сер|Вер|Жов|Лис|Гру" & _
    "~اتوار|پیر|منگل|بدھ|جمعرات|جمعہ|ہفتہ|جنوری|فروری|مارچ|اپریل|مئی|جون|جولائی|اگست|ستمبر|اکتوبر|نومبر|دسمبر|5|3|4|3|6|4|4|5|5|4|5|3|3|6|4|5|6|5|5" & _
    "~اتوار|پير|منگل|بدھ|جمعرات|جمعه|هفته|جنوری|فروری|مارچ|اپریل|مئی|جون|جولائی|اگست|ستمبر|اکتوبر|نومبر|دسمبر|5|3|4|3|6|4|4|5|5|4|5|3|3|6|4|5|6|5|5" & _
    "~yakshanba|dushanba|seshanba|chorshanba|payshanba|juma|shanba|Yanvar|Fevral|Mart|Aprel|May|Iyun|Iyul|Avgust|Sentabr|Oktabr|Noyabr|Dekabr|Yak|Dush|Sesh|Chor|Pay|Jum|Shan|3|3|3|3|3|Iyn|Iyl|3|3|3|3|3" & _
    "~якшанба|душанба|сешанба|чоршанба|пайшанба|жума|шанба|январ|феврал|март|апрел|май|июн|июл|август|сентябр|октябр|ноябр|декабр|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~Swondaha|Musumbuluwo|Ḽavhuvhili|Ḽavhuraru|Ḽavhuṋa|Ḽavhuṱanu|Mugivhela|Phando|Luhuhi|Ṱhafamuhwe|Lambamai|Shundunthule|Fulwi|Fulwana|Ṱhangule|Khubvumedzi|Tshimedzi|Ḽara|Nyendavhusiku|3|3|Vhi|Rar|Ṋa|Ṱan|3|3|3|Ṱhf|3|3|Lwi|Lwa|3|3|3|3|3" & _
    "~Chủ Nhật|Thứ Hai|Thứ Ba|Thứ Tư|Thứ Năm|Thứ Sáu|Thứ Bảy|Tháng Giêng|Tháng Hai|Tháng Ba|Tháng Tư|Tháng Năm|Tháng Sáu|Tháng Bảy|Tháng Tám|Tháng Chín|Tháng Mười|Tháng Mười Một|Tháng Mười Hai|CN|T2|T3|T4|T5|T6|T7|Thg1|Thg2|Thg3|Thg4|Thg5|Thg6|Thg7|Thg8|Thg9|Thg10|Thg11|Thg12" & _
    "~Sunntag|Mäntag|Zištag|Mittwuč|Fróntag|Fritag|Samštag|Jenner|Hornig|Märze|Abrille|Meije|Bráčet|Heiwet|Öigšte|Herbštmánet|Wímánet|Wintermánet|Chrištmánet|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~ወጋ|ሳይኖ|ማቆሳኛ|አሩዋ|ሃሙሳ|አርባ|ቄራ|ጃንዩወሪ|ፌብሩወሪ|ማርች|ኤፕረል|ሜይ|ጁን|ጁላይ|ኦገስት|ሴፕቴምበር|ኦክተውበር|ኖቬምበር|ዲሴምበር|2|3|4|3|3|3|2|3|3|3|3|2|2|3|3|3|3|3|3" & _
    "~Dibéer|Altine|Talaata|Àlarba|Alxamis|Àjjuma|Aseer|Samwiyee|Fewriyee|Mars|Awril|Mee|Suwe|Sulet|Ut|Sàttumbar|Oktoobar|Nowàmbar|Desàmbar|3|3|3|3|3|3|3|3|3|3|3|3|3|3|2|3|3|3|3" & _
    "~Cawe|Mvulo|Lwesibini|Lwesithathu|Lwesine|Lwesihlanu|Mgqibelo|Janyuwari|Februwari|Matshi|Epreli|Meyi|Juni|Julayi|Agasti|Septemba|Okthoba|Novemba|Disemba|3|3|Bin|Tha|Sin|Hla|3|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~זונטיק|מאָנטיק|דינסטיק|מיטוואך|דאנערשטיק|פֿרײַטיק|שבת|יאַנואַר|פֿעברואַר|מערץ|אַפּריל|מיי|יוני|יולי|אויגוסט|סעפּטעמבער|אקטאבער|נאוועמבער|דעצעמבער|6|7|7|7|9|8|3|4|4|4|5|3|4|4|4|4|3|4|3" & _
    "~Ọjọ́ Àìkú|Ọjọ́ Ajé|Ọjọ́ Ìsẹ́gun|Ọjọ́rú|Ọjọ́bọ|Ọjọ́ Ẹtì|Ọjọ́ Àbámẹ́ta|Ṣẹ́rẹ́|Èrèlè|Ẹrẹ̀nà|Ìgbé|Ẹ̀bibi|Òkúdu|Agẹmọ|Ògún|Owewe|Ọ̀wàrà|Bélú|Ọ̀pẹ̀|Àìk|Aj|Ìsẹ́g|5|5|Ẹt|Àbám|3|2|2|2|3|2|2|2|2|3|2|3" & _
    "~ⴰⵙⴰⵎⴰⵙ|ⴰⵢⵏⴰⵙ|ⴰⵙⵉⵏⴰⵙ|ⴰⴽⵕⴰⵙ|ⴰⴽⵡⴰⵙ|ⴰⵙⵉⵎⵡⴰⵙ|ⴰⵙⵉⴹⵢⴰⵙ|ⵉⵏⵏⴰⵢⵔ|ⴱⵕⴰⵢⵕ|ⵎⴰⵕⵚ|ⵉⴱⵔⵉⵔ|ⵎⴰⵢⵢⵓ|ⵢⵓⵏⵢⵓ|ⵢⵓⵍⵢⵓⵣ|ⵖⵓⵛⵜ|ⵛⵓⵜⴰⵏⴱⵉⵔ|ⴽⵜⵓⴱⵔ|ⵏⵓⵡⴰⵏⴱⵉⵔ|ⴷⵓⵊⴰⵏⴱⵉⵔ|3|3|3|3|3|4|4|3|3|3|3|3|3|3|3|3|3|3|3" & _
    "~星期日|星期一|星期二|星期三|星期四|星期五|星期六|一月|二月|三月|四月|五月|六月|七月|八月|九月|十月|十一月|十二月|周日|周一|周二|周三|周四|周五|周六|1月|2月|3月|4月|5月|6月|7月|8月|9月|10月|11月|12月" & _
    "~星期日|星期一|星期二|星期三|星期四|星期五|星期六|一月|二月|三月|四月|五月|六月|七月|八月|九月|十月|十一月|十二月|週日|週一|週二|週三|週四|週五|週六|2|2|2|2|2|2|2|2|2|2|3|3" & _
    "~星期日|星期一|星期二|星期三|星期四|星期五|星期六|一月|二月|三月|四月|五月|六月|七月|八月|九月|十月|十一月|十二月|周日|周一|周二|周三|周四|周五|周六|2|2|2|2|2|2|2|2|2|2|3|3" & _
    "~ISonto|UMsombuluko|ULwesibili|ULwesithathu|ULwesine|ULwesihlanu|UMgqibelo|Januwari|Februwari|Mashi|Ephreli|Meyi|Juni|Julayi|Agasti|Septhemba|Okthoba|Novemba|Disemba|Son|Mso|Bil|Tha|Sin|Hla|Mgq|3|3|3|3|3|3|3|3|3|3|3|3"
