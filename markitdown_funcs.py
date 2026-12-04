"""مولّد تلقائياً — مكتبة markitdown لـ APL.

مكتبة markitdown للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية markitdown، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

MARKITDOWN_FUNCS = {
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_بر_بروسيس_بر_بروسيس_دوكس": "markitdown.converter_utils.docx.pre_process.pre_process_docx",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_بر": "markitdown.converter_utils.docx.math.omml.Pr",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_بر_دو_برك": "markitdown.converter_utils.docx.math.omml.Pr.do_brk",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_بر_دو_كومون": "markitdown.converter_utils.docx.math.omml.Pr.do_common",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_تاج_2_ميثود": "markitdown.converter_utils.docx.math.omml.Tag2Method",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_تاج_2_ميثود_استدعاء_ميثود": "markitdown.converter_utils.docx.math.omml.Tag2Method.call_method",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_تاج_2_ميثود_بروسيس_تشيلدرين": "markitdown.converter_utils.docx.math.omml.Tag2Method.process_children",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_تاج_2_ميثود_بروسيس_تشيلدرين_قائمة": "markitdown.converter_utils.docx.math.omml.Tag2Method.process_children_list",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_تاج_2_ميثود_بروسيس_تشيلدرين_قاموس": "markitdown.converter_utils.docx.math.omml.Tag2Method.process_children_dict",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_تاج_2_ميثود_بروسيس_ونكنو": "markitdown.converter_utils.docx.math.omml.Tag2Method.process_unknow",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_جلب_حرف": "markitdown.converter_utils.docx.math.omml.get_char",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_جلب_فال": "markitdown.converter_utils.docx.math.omml.get_val",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_حمّل": "markitdown.converter_utils.docx.math.omml.load",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_حمّل_نص": "markitdown.converter_utils.docx.math.omml.load_string",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس": "markitdown.converter_utils.docx.math.omml.oMath2Latex",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_بروسيس_ونكنو": "markitdown.converter_utils.docx.math.omml.oMath2Latex.process_unknow",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_اك": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_acc",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_بار": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_bar",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_جراوبتشر": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_groupchr",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_د": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_d",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_ر": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_r",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_راد": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_rad",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_سبر": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_spre",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_سوب": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_sub",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_سوب_2": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_sup",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_ف": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_f",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_فنام": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_fname",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_فونك": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_func",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_ليم": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_lim",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_ليملو": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_limlow",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_ليموب": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_limupp",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_م": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_m",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_مر": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_mr",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_ناري": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_nary",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_و_ماث_2_لاتيكس_دو_يقار": "markitdown.converter_utils.docx.math.omml.oMath2Latex.do_eqarr",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_يسكاب_لاتيكس": "markitdown.converter_utils.docx.math.omml.escape_latex",
}

MARKITDOWN_CONSTS = {
    "ماركيتدون_بريوريتي_جينيريك_FILE_فورمات": "markitdown.PRIORITY_GENERIC_FILE_FORMAT",
    "ماركيتدون_بريوريتي_سبيسيفيك_FILE_فورمات": "markitdown.PRIORITY_SPECIFIC_FILE_FORMAT",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_بر_بروسيس_MATH_ROOT_تيمبلات": "markitdown.converter_utils.docx.pre_process.MATH_ROOT_TEMPLATE",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_بر_بروسيس_OMML_NS": "markitdown.converter_utils.docx.pre_process.OMML_NS",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_ALN": "markitdown.converter_utils.docx.math.latex_dict.ALN",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_ARR": "markitdown.converter_utils.docx.math.latex_dict.ARR",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_BLANK": "markitdown.converter_utils.docx.math.latex_dict.BLANK",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_BRK": "markitdown.converter_utils.docx.math.latex_dict.BRK",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_D": "markitdown.converter_utils.docx.math.latex_dict.D",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_FUNC_PLACE": "markitdown.converter_utils.docx.math.latex_dict.FUNC_PLACE",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_F_افتراضي": "markitdown.converter_utils.docx.math.latex_dict.F_DEFAULT",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_LIM_UPP": "markitdown.converter_utils.docx.math.latex_dict.LIM_UPP",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_M": "markitdown.converter_utils.docx.math.latex_dict.M",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_RAD": "markitdown.converter_utils.docx.math.latex_dict.RAD",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_RAD_افتراضي": "markitdown.converter_utils.docx.math.latex_dict.RAD_DEFAULT",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_SUB": "markitdown.converter_utils.docx.math.latex_dict.SUB",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_SUP": "markitdown.converter_utils.docx.math.latex_dict.SUP",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_لاتيكس_قاموس_باكسلاش": "markitdown.converter_utils.docx.math.latex_dict.BACKSLASH",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_ALN": "markitdown.converter_utils.docx.math.omml.ALN",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_ARR": "markitdown.converter_utils.docx.math.omml.ARR",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_BLANK": "markitdown.converter_utils.docx.math.omml.BLANK",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_BRK": "markitdown.converter_utils.docx.math.omml.BRK",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_D": "markitdown.converter_utils.docx.math.omml.D",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_FUNC_PLACE": "markitdown.converter_utils.docx.math.omml.FUNC_PLACE",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_F_افتراضي": "markitdown.converter_utils.docx.math.omml.F_DEFAULT",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_LIM_UPP": "markitdown.converter_utils.docx.math.omml.LIM_UPP",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_M": "markitdown.converter_utils.docx.math.omml.M",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_OMML_NS": "markitdown.converter_utils.docx.math.omml.OMML_NS",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_RAD": "markitdown.converter_utils.docx.math.omml.RAD",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_RAD_افتراضي": "markitdown.converter_utils.docx.math.omml.RAD_DEFAULT",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_SUB": "markitdown.converter_utils.docx.math.omml.SUB",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_SUP": "markitdown.converter_utils.docx.math.omml.SUP",
    "ماركيتدون_كونفيرتير_وتيلس_دوكس_ماث_ومل_باكسلاش": "markitdown.converter_utils.docx.math.omml.BACKSLASH",
}

IMPORT_MODULES = ['markitdown', 'markitdown.converter_utils.docx.math.latex_dict', 'markitdown.converter_utils.docx.math.omml', 'markitdown.converter_utils.docx.pre_process']
IMPORT_CHECK = r"(?<![\w.])(?:markitdown)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

MARKITDOWN_HELP = [
    "# markitdown - مكتبة markitdown للغة APL",
]

_MARKITDOWN_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _markitdown_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in MARKITDOWN_CONSTS:
        return MARKITDOWN_CONSTS[word]
    if word in MARKITDOWN_FUNCS:
        return MARKITDOWN_FUNCS[word] + (open_paren or "")
    return match.group(0)


def MARKITDOWN_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _MARKITDOWN_TOKEN.sub(_markitdown_replace, text)
