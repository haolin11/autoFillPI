from typing import Dict

CITY_TO_POSTCODE = {
    '北京市': '100000', '北京': '100000',
    '上海市': '200000', '上海': '200000',
    '广州市': '510000', '广州': '510000',
    '深圳市': '518000', '深圳': '518000',
    '杭州市': '310000', '杭州': '310000',
    '成都市': '610000', '成都': '610000',
    '南京市': '210000', '南京': '210000',
    '武汉市': '430000', '武汉': '430000',
    '西安市': '710000', '西安': '710000',
    '重庆市': '400000', '重庆': '400000',
    '天津市': '300000', '天津': '300000',
}


def enrich_info(data: Dict[str, str]) -> Dict[str, str]:
    out = dict(data)

    # 邮编推断
    if ('邮编' not in out or not out.get('邮编')):
        city = out.get('市') or out.get('城市')
        addr = out.get('地址') or ''
        guess = None
        if city:
            guess = CITY_TO_POSTCODE.get(city)
        if not guess:
            for k, v in CITY_TO_POSTCODE.items():
                if k in addr:
                    guess = v
                    break
        if guess:
            out['邮编'] = guess

    return out
