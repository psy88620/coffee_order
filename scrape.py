# 브랜드 공식 홈페이지 메뉴(이름+사진 주소) → menus.json  (가격은 홈페이지에 없는 브랜드가 많아 생략)
import re, json, html, urllib.request, urllib.parse
UA = {"User-Agent": "Mozilla/5.0"}
def get(u, data=None, ref=None):
    h = dict(UA); ref and h.update(Referer=ref)
    return urllib.request.urlopen(urllib.request.Request(u, data, h), timeout=30).read().decode("utf8", "ignore")
clean = lambda s: html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", s))).strip()
uniq = lambda ps: list({n: {"n": n, "i": i} for n, i in ps}.values())  # 이름 중복 제거

def mega():
    out = {}
    for c1, name in [(1, "음료"), (2, "디저트·푸드")]:  # 3은 굿즈라 제외
        items, p = [], 1
        while True:
            t = get(f"https://www.mega-mgccoffee.com/menu/menu.php?page={p}&menu_category1={c1}&menu_category2={c1}&category=&list_checkbox_all=all",
                    ref="https://www.mega-mgccoffee.com/menu/")
            ps = re.findall(r'<li>\s*<a class="inner_modal_open">.*?<img src="([^"]+)".*?<b>(.*?)</b>', t, re.S)
            if not ps: break
            items += [(clean(n), i) for i, n in ps]; p += 1
        out[name] = uniq(items)
    return out

def starbucks():
    out = {}
    for code, name in [("W0000171","콜드브루"),("W0000060","브루드"),("W0000003","에스프레소"),("W0000004","프라푸치노"),
                       ("W0000005","블렌디드"),("W0000422","리프레셔"),("W0000061","피지오"),("W0000075","티"),("W0000053","기타"),("W0000062","주스"),
                       ("W0000013","디저트·베이커리"),("W0000032","디저트·케이크"),("W0000033","디저트·샌드위치·샐러드"),("W0000054","디저트·따뜻한 푸드"),
                       ("W0000055","디저트·과일·요거트"),("W0000056","디저트·스낵"),("W0000064","디저트·아이스크림")]:
        d = json.loads(get("https://www.starbucks.co.kr/menu/productListAjax.do",
                           urllib.parse.urlencode({"CATE_CD": code, "SOLD_OUT": "1"}).encode(),
                           "https://www.starbucks.co.kr/menu/drink_list.do"))
        out[name] = uniq((x["product_NM"].strip(), x["img_UPLOAD_PATH"].replace("www", "image") + x["file_PATH"]) for x in d["list"])
    return out

def paik():
    out = {}
    for slug, name in [("menu_coffee","커피"),("menu_drink","음료"),("menu_ccino","스무디·빽스치노"),("menu_dessert","디저트")]:
        t = get(f"https://paikdabang.com/menu/{slug}/")
        out[name] = uniq((clean(n), i) for i, n in re.findall(r'class="thumb"><img src="([^"]+)".*?class="menu_tit"[^>]*>(.*?)<', t, re.S))
    return out

def compose():
    base = "https://composecoffee.com/index.php?mid=compose&act=dispCafemenuGalleryList&category_srl="
    out = {}
    for srl, name in [(303364,"커피·콜드브루"),(303365,"베버리지"),(303366,"프라페·스무디"),(303367,"밀크쉐이크"),(303368,"에이드·주스"),(303369,"티"),(308857,"디저트·푸드"),(303371,"디저트·아이스크림")]:
        items, p = [], 1
        while p < 15:
            t = get(f"{base}{srl}&page={p}")
            ps = [(clean(n), "https://composecoffee.com" + i) for i, n in
                  re.findall(r'cafemenu-menu-item">.*?<img src="([^"]+)".*?cafemenu-menu-name">(.*?)</div>', t, re.S)]
            if not ps or all(n in dict(items) for n, _ in ps): break
            items += ps; p += 1
        out[name] = uniq(items)
    return out

if __name__ == "__main__":
    res = {}
    for k, f in [("메가MGC커피", mega), ("스타벅스", starbucks), ("빽다방", paik), ("컴포즈커피", compose)]:
        try: res[k] = {c: v for c, v in f().items() if v}  # 빈 카테고리 제외
        except Exception as e: print(k, "실패:", e)
    json.dump(res, open("menus.json", "w", encoding="utf8"), ensure_ascii=False, indent=1)
    for b, c in res.items(): print(b, {k: len(v) for k, v in c.items()})
