# -*- coding: utf-8 -*-
import io

P = '/home/user/Ee/.work/build_tsp6.py'
s = io.open(P, encoding='utf-8').read()

helper = '''
def _stem(tok):
    return tok[:5] if len(tok) > 5 else tok


def hit_anchor(low, a):
    """Якорь может быть фразой: все его основы должны встретиться в тексте."""
    for tok in a.split():
        st = _stem(tok)
        if len(st) < 3:
            continue
        if st not in low:
            return False
    return True
'''

s = s.replace('def anchors_of(num):', helper + '\n\ndef anchors_of(num):', 1)

s = s.replace("""        ah = sum(1 for a in anch if a in low)""",
              """        ah = sum(1 for a in anch if hit_anchor(low, a))""")

io.open(P, 'w', encoding='utf-8').write(s)
print('ok', s.count('hit_anchor('))
