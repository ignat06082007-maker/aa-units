"""Anime Crusaders X — сбор данных из ВНУТРИИГРОВОЙ вики (Units Wiki) снимками экрана.
Только читает экран и кликает по вики (как человек); файлы игры не трогает.
Окно Roblox развёрнуто на весь экран 1920×1080, открыта Units Wiki → Units.

  python -I tools/acx_wiki_grab.py grid            — снимки сетки юнитов (для списка имён)
  python -I tools/acx_wiki_grab.py units names.txt — по каждому имени: поиск → страница → снимки до конца
Снимки: wiki_shots/grid_*.png, wiki_shots/units/<NNN>_<имя>/*.png
Стоп: F8 (или увести мышь в левый верхний угол экрана)."""
import ctypes, os, re, sys, time
sys.stdout.reconfigure(encoding='utf-8')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, r'D:\1111\ignat\aa-agent\src')
from capture import WindowCapture
import cv2, numpy as np, pydirectinput as pd

pd.PAUSE = 0.02
pd.FAILSAFE = True
OUT = os.path.join(ROOT, 'wiki_shots')
U = ctypes.windll.user32
C = WindowCapture()

# координаты в окне 1920×1080
SEARCH = (1170, 234)
CELL0 = (672, 435)          # первая клетка сетки
GRID = (630, 395, 1495, 845)  # x0,y0,x1,y1 области сетки
BACK = (945, 233)          # кнопка ‹ Back на странице юнита
PAGE = (620, 290, 1500, 860)  # вся страница юнита (левая+правая колонки)
RIGHT_PT = (1250, 600)      # точка в правой колонке (апгрейды/пассивки) для прокрутки


def stop():
    return U.GetAsyncKeyState(0x77) & 0x8000  # F8


def org():
    l, t, w, h = C.window_bbox()
    return l, t


def move(x, y):
    l, t = org(); pd.moveTo(l + x, t + y); pd.moveRel(2, 0, relative=True); time.sleep(0.03); pd.moveRel(-2, 0, relative=True)


def click(x, y):
    C.ensure_foreground(); move(x, y); time.sleep(0.08); pd.mouseDown(); time.sleep(0.06); pd.mouseUp()


def wheel(x, y, ticks):
    C.ensure_foreground(); move(x, y); time.sleep(0.1)
    for _ in range(abs(ticks)):
        U.mouse_event(0x0800, 0, 0, -120 if ticks > 0 else 120, 0); time.sleep(0.06)


def grab(box=None):
    img = C.grab_window()
    if box:
        x0, y0, x1, y1 = box; img = img[y0:y1, x0:x1]
    return img


def same(a, b):
    return a.shape == b.shape and float(np.mean(cv2.absdiff(a, b))) < 1.0


def type_text(s):
    pd.keyDown('ctrl'); pd.press('a'); pd.keyUp('ctrl'); pd.press('backspace'); time.sleep(0.1)
    for ch in s:
        if ch.isupper(): pd.keyDown('shift'); pd.press(ch.lower()); pd.keyUp('shift')
        elif ch == '(': pd.keyDown('shift'); pd.press('9'); pd.keyUp('shift')
        elif ch == ')': pd.keyDown('shift'); pd.press('0'); pd.keyUp('shift')
        elif ch == ' ': pd.press('space')
        else: pd.press(ch)
    time.sleep(0.8)


def shots_until_end(dirn, box, pt, step=4, limit=40):
    """Снимок → прокрутка → снимок … пока картинка не перестанет меняться (дошли до конца)."""
    prev = None; n = 0
    for i in range(limit):
        if stop(): raise KeyboardInterrupt
        img = grab(box)
        if prev is not None and same(prev, img): break
        cv2.imwrite(os.path.join(dirn, f'{i:02d}.png'), img); n += 1; prev = img
        wheel(*pt, step); time.sleep(0.45)
    return n


def do_grid():
    """Сетка сверху вниз: прокрутка на 3 щелчка, ждём подгрузки картинок."""
    d = os.path.join(OUT, 'grid'); os.makedirs(d, exist_ok=True)
    wheel(1060, 620, -40); move(1700, 950); time.sleep(2.5)
    prev = None
    for i in range(40):
        img = grab(GRID)
        if prev is not None and same(prev, img): break
        cv2.imwrite(os.path.join(d, f'{i:02d}.png'), img); prev = img
        wheel(1060, 620, 2); move(1700, 950); time.sleep(3)
    print('снимков сетки:', i)


def safe(s):
    return re.sub(r'[^\w().\- ]+', '_', s).strip()[:60]


def do_units(names_file):
    names = [l.strip() for l in open(names_file, encoding='utf-8') if l.strip() and not l.startswith('#')]
    base = os.path.join(OUT, 'units'); os.makedirs(base, exist_ok=True)
    for k, n in enumerate(names):
        d = os.path.join(base, f'{k:03d}_{safe(n)}')
        if os.path.isdir(d) and os.listdir(d):
            continue  # уже снято — можно перезапускать
        if stop(): print('стоп F8'); return
        os.makedirs(d, exist_ok=True)
        click(*SEARCH); type_text(n); time.sleep(0.6)
        click(*CELL0); time.sleep(1.6)
        cv2.imwrite(os.path.join(d, 'page.png'), grab(PAGE))
        cnt = shots_until_end(d, PAGE, RIGHT_PT, step=4)
        print(f'{k + 1}/{len(names)} {n}: снимков {cnt}', flush=True)
        click(*BACK); time.sleep(1.0)


COLS = [672 + 85 * c for c in range(10)]
ROW0, PITCH = 435, 85
RIGHT = (985, 290, 1495, 860)   # правая колонка страницы юнита (апгрейды, пассивки)
LV100 = (788, 720)


def gray(img):
    return np.float32(cv2.cvtColor(img, cv2.COLOR_BGR2GRAY))


def shift(a, b):
    """На сколько пикселей картинка b уехала ВВЕРХ относительно a (прокрутка вниз = +)."""
    (dx, dy), _ = cv2.phaseCorrelate(gray(a), gray(b))
    return -dy


def grid_frame():
    move(1700, 950); time.sleep(0.4)
    return grab(GRID)


FILTERS = (630, 300, 1400, 380)   # полоса фильтров «All / Hero / …» — есть только на сетке
GRID_SIG = None


def is_grid():
    return GRID_SIG is not None and float(np.mean(cv2.absdiff(grab(FILTERS), GRID_SIG))) < 12


OKAY = (960, 600)


def coming_soon():
    """Окно «Coming Soon — New units are not available to view yet» с зелёной кнопкой Okay."""
    b, g, r = grab()[585:615, 900:1020].reshape(-1, 3).mean(0)
    return g > 140 and g > r + 35 and g > b + 35


def wait_page(t=4.0):
    """Ждём, пока сетка сменится страницей юнита."""
    end = time.time() + t
    while time.time() < end:
        time.sleep(0.3)
        if coming_soon(): return 'soon'
        if not is_grid():
            time.sleep(0.8)
            return 'soon' if coming_soon() else True
    return False


def back_to_grid():
    for _ in range(4):
        if coming_soon(): click(*OKAY); time.sleep(0.8)
        if is_grid(): return True
        click(*BACK)
        end = time.time() + 3
        while time.time() < end:
            time.sleep(0.3)
            if is_grid(): time.sleep(0.4); return True
    return False


def shoot_unit(d):
    os.makedirs(d, exist_ok=True)
    move(1700, 950); time.sleep(0.3)
    cv2.imwrite(os.path.join(d, 'page.png'), grab(PAGE))
    click(*LV100); time.sleep(0.5); move(1700, 950); time.sleep(0.2)
    cv2.imwrite(os.path.join(d, 'lv100.png'), grab((620, 600, 980, 830)))
    prev = grab(RIGHT); i = 0
    for i in range(1, 40):
        if stop(): raise KeyboardInterrupt
        wheel(*RIGHT_PT, 3); move(1700, 950); time.sleep(0.45)
        cur = grab(RIGHT)
        if abs(shift(prev, cur)) < 2 and float(np.mean(cv2.absdiff(prev, cur))) < 6: break
        cv2.imwrite(os.path.join(d, f'r{i:02d}.png'), cur); prev = cur
    return i


DONE, LIMIT = 0, int(os.environ.get('ACX_LIMIT', '0'))


def do_walk(start_row=0):
    """Обход сетки сверху вниз, слева направо. offset — на сколько пикселей прокручена сетка."""
    base = os.path.join(OUT, 'walk'); os.makedirs(base, exist_ok=True)
    log = open(os.path.join(base, 'log.txt'), 'a', encoding='utf-8')
    global GRID_SIG
    click(501, 375); time.sleep(2.0)                 # «Units» слева — открыть сетку
    move(1700, 950); time.sleep(0.5); GRID_SIG = grab(FILTERS)
    prev = grid_frame(); same_n = 0               # наверх, пока сетка не перестанет двигаться
    for _ in range(40):
        wheel(1060, 620, -8); time.sleep(0.8); cur = grid_frame()
        if abs(shift(prev, cur)) < 2 and float(np.mean(cv2.absdiff(prev, cur))) < 8:
            same_n += 1
            if same_n >= 2: break
        else: same_n = 0
        prev = cur
    time.sleep(1.5)
    miss = open(os.path.join(base, 'misses.txt'), 'a', encoding='utf-8')
    offset = 0.0; ref = grid_frame(); r = start_row; still = 0; guard = 0
    while True:
        guard += 1
        if guard > 3000: print('защита от зацикливания'); return
        if stop(): print('стоп F8'); return
        y = ROW0 + PITCH * r - offset
        if y > 790:                                  # ряд ниже видимой области — прокрутить
            wheel(1060, 620, 1); time.sleep(1.2)
            cur = grid_frame(); s = shift(ref, cur); offset += s; ref = cur
            if abs(s) < 2:
                still += 1
                if still >= 3: break                 # дальше не крутится — конец сетки
            else:
                still = 0
            continue
        if y < 420:                                  # ряд уехал вверх (не должен) — назад
            print('ряд выше окна, offset', round(offset), flush=True)
            wheel(1060, 620, -1); time.sleep(1.2); cur = grid_frame(); offset += shift(ref, cur); ref = cur; continue
        empty = []
        for c, x in enumerate(COLS):
            d = os.path.join(base, f'r{r:02d}c{c}')
            if os.path.isdir(d) and (os.path.exists(os.path.join(d, 'page.png')) or os.path.exists(os.path.join(d, 'soon.txt'))):
                continue
            if not is_grid() and not back_to_grid():
                print('не могу вернуться в сетку — стоп'); return
            opened = False
            for attempt in range(2):                 # пустая клетка — только если не открылась дважды
                click(x, int(round(y)))
                opened = wait_page(4.0 if attempt == 0 else 6.0)
                if opened: break
            if opened == 'soon':                     # юнит ещё нельзя смотреть
                click(*OKAY); time.sleep(0.8)
                os.makedirs(d, exist_ok=True); open(os.path.join(d, 'soon.txt'), 'w').write('Coming Soon')
                print(f'ряд {r} кл {c}: Coming Soon', flush=True); log.write(f'r{r:02d}c{c} soon' + chr(10)); log.flush()
                continue
            if not opened:
                empty.append(c); continue
            if empty:                                # перед этой клеткой были «пустые» — это пропуски
                for e in empty: miss.write(f'r{r:02d}c{e}' + chr(10)); print(f'ПРОПУСК ряд {r} кл {e}', flush=True)
                miss.flush(); empty = []
            n = shoot_unit(d)
            global DONE; DONE += 1
            if LIMIT and DONE >= LIMIT: back_to_grid(); print('лимит'); return
            print(f'ряд {r} кл {c}: снимков {n}', flush=True); log.write(f'r{r:02d}c{c} {n}\n'); log.flush()
            if not back_to_grid(): print('не могу вернуться в сетку — стоп'); return
            cur = grid_frame(); offset += shift(ref, cur); ref = cur; y = ROW0 + PITCH * r - offset
        done_row = sum(os.path.exists(os.path.join(base, f'r{r:02d}c{c}', f)) for c in range(10) for f in ('page.png', 'soon.txt'))
        if done_row == 0 and len(empty) == len(COLS): break   # ряд целиком пуст — конец сетки
        r += 1
    print('обход закончен, рядов:', r)


if __name__ == '__main__':
    if len(sys.argv) > 1 and sys.argv[1] == 'walk':
        C.ensure_foreground(); time.sleep(0.3); do_walk(int(sys.argv[2]) if len(sys.argv) > 2 else 0); sys.exit()
    C.ensure_foreground(); time.sleep(0.3)
    if sys.argv[1] == 'grid': do_grid()
    elif sys.argv[1] == 'units': do_units(sys.argv[2])
