"""Centralized OOXML/WFM namespaces and bounded QName cache."""

from functools import lru_cache

from docx.oxml.ns import qn as _qn

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_V = "urn:schemas-microsoft-com:vml"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_O = "urn:schemas-microsoft-com:office:office"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

STRICT_W = "http://purl.oclc.org/ooxml/wordprocessingml/main"
STRICT_R = "http://purl.oclc.org/ooxml/officeDocument/relationships"
STRICT_M = "http://purl.oclc.org/ooxml/officeDocument/math"

OOXML_NAMESPACES = {"w": NS_W, "r": NS_R, "m": NS_M, "v": NS_V, "a": NS_A}
STRICT_NAMESPACE_MAP = {STRICT_W: NS_W, STRICT_R: NS_R, STRICT_M: NS_M}

XML_SPACE_ATTR = "{http://www.w3.org/XML/1998/namespace}space"
WFM_ORIGINAL_BORDERS_ATTR = "{urn:word-format-master:format}originalBorders"
WFM_MANAGED_HEADER_ATTR = "{urn:word-format-master}managed-header"

qn = lru_cache(maxsize=256)(_qn)
