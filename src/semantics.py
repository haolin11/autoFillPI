from typing import Dict, Optional, Tuple, List
from rapidfuzz import fuzz, process


CANONICAL_SYNONYMS: Dict[str, List[str]] = {
    '姓名': ['姓名', '名字', 'Name', 'Full Name', '联系人', 'Contact Name', '承诺人签字'],
    '手机': ['手机', '手机号', '移动电话', 'Mobile', '手机号码', '电话', 'Phone', '联系电话', '联系电话'],
    '邮箱': ['邮箱', '电子邮箱', 'Email', 'E-mail', '邮件'],
    '地址': ['地址', '住址', '家庭住址', '联系地址', '通信地址', 'Address', 'Street Address', '详细地址'],
    '省': ['省', '省份', 'Province'],
    '市': ['市', '城市', 'City'],
    '区': ['区', '县', 'District', 'County'],
    '邮编': ['邮编', '邮政编码', 'Postcode', 'Zip', 'ZIP Code', 'Postal Code'],
    '身份证': ['身份证', '身份证号', '身份证号码', '证件号', 'ID Number', 'National ID'],
    '出生日期': ['出生日期', '出生', '生日', 'DOB', 'Date of Birth', '出生年月', '出生年月日'],
    '公司': ['公司', '单位', '公司名称', 'Employer', 'Organization', '工作单位'],
    '职位': ['职位', '职务', '岗位', 'Title', 'Job Title', 'Position'],
    '性别': ['性别', 'Gender'],
    '国籍': ['国籍', 'Nationality', '国家'],
    '民族': ['民族'],
    '籍贯': ['籍贯', '籍 贯'],
    '政治面貌': ['政治面貌', '政治'],
    '考生编号': ['考生编号', '报名号', '准考证号'],
    '考生来源': ['考生来源'],
    '报考学院': ['报考学院', '学院'],
    '报考专业': ['报考专业', '专业'],
    '报考类别': ['报考类别', '类别'],
    '导师': ['导师', '报考导师', '导师姓名'],
    '人事档案单位': ['考生人事档案所在单位', '人事档案所在单位', '档案单位', '档案所在地'],
    '现工作单位': ['现学习与工作单位', '工作单位', '现工作单位', '现单位'],
    '通讯地址': ['考生通信地址', '通信地址', '联系地址'],
    '联系电话': ['考生联系电话', '联系电话', '电话', '手机', '联系电话号码'],
    # 本科/学士
    '学士学位单位': ['学士学位单位', '学士学位授予单位'],
    '本科毕业单位': ['本科毕业单位', '本科毕业学校', '本科院校'],
    '本科毕业专业': ['本科毕业专业', '本科专业'],
    '本科毕业证书编号': ['本科毕业证书编号', '本科毕业证编号'],
    '学士学位证书编号': ['学士学位证书编号', '学士学位证编号'],
    # 硕士
    '硕士学位单位': ['硕士学位单位', '硕士学位授予单位'],
    '获得硕士学位年月': ['获得硕士学位年月', '硕士学位获得时间', '硕士学位时间'],
    '硕士毕业单位': ['硕士毕业单位', '硕士毕业学校', '硕士院校'],
    '硕士毕业专业': ['硕士毕业专业', '硕士专业'],
    '硕士毕业证书编号': ['硕士毕业证书编号', '硕士毕业证编号'],
    '硕士学位证书编号': ['硕士学位证书编号', '硕士学位证编号'],
    # 其他
    '最高学历时间': ['获得最高学历时间', '获得最高学位时间', '最高学历时间'],
}


def normalize(label: str) -> str:
    # 去除所有空白（含全角），统一为小写，便于“姓 名”“邮 政 编 码”等匹配
    return ''.join(ch.lower() for ch in label if ch.strip())


def build_label_space() -> List[str]:
    labels: List[str] = []
    for canon, syns in CANONICAL_SYNONYMS.items():
        labels.append(canon)
        labels.extend(syns)
    return labels


def _build_normalized_label_map() -> Dict[str, str]:
    """构建 归一化标签 -> 规范名 的映射。
    例如 "姓 名"、"姓名" 都会映射到规范名 "姓名"。
    """
    mapping: Dict[str, str] = {}
    for canon, syns in CANONICAL_SYNONYMS.items():
        all_labels = [canon] + list(syns)
        for lab in all_labels:
            mapping[normalize(lab)] = canon
    return mapping


def resolve_canonical(label: str, score_cutoff: int = 85) -> Optional[str]:
    # 先基于去空白的小写形式进行匹配，解决“字段名中夹杂空格”的情况
    norm_map = _build_normalized_label_map()
    norm_keys = list(norm_map.keys())
    q = normalize(label)
    result = process.extractOne(q, norm_keys, scorer=fuzz.token_set_ratio, score_cutoff=score_cutoff)
    if result is None:
        return None
    matched_norm = result[0]
    return norm_map.get(matched_norm)


def canonicalize_data(data: Dict[str, str]) -> Dict[str, str]:
    out: Dict[str, str] = {}
    for k, v in data.items():
        canon = resolve_canonical(k) or k
        out[canon] = v
    return out


def find_value_for_label(label: str, data: Dict[str, str]) -> Optional[str]:
    if not label:
        return None
    canon = resolve_canonical(label)
    if canon and canon in data:
        return data[canon]
    # fallback: 在数据键名上也做去空白匹配
    norm_key_to_orig: Dict[str, str] = {normalize(k): k for k in data.keys()}
    result = process.extractOne(normalize(label), list(norm_key_to_orig.keys()), scorer=fuzz.token_set_ratio, score_cutoff=85)
    if result is None:
        return None
    orig_key = norm_key_to_orig[result[0]]
    return data[orig_key]
