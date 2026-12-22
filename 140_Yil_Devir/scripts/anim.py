"""Small helper that writes PowerPoint <p:timing> XML for auto-playing slide animations.
Patterns mirror the reference decks (AMG GT / ODMD): everything is 'withEffect' under one
group that starts on slide begin, so no clicks are needed."""


class Timeline:
    def __init__(self):
        self.effects = []          # xml strings (with {ID} placeholders resolved at build)
        self.bld = []              # (spid, grpId) for text shapes
        self.video = None
        self.video_loop = []
        self._grp = {}

    # ---- internals
    def _grp_for(self, spid, is_text):
        g = self._grp.get(spid, -1) + 1
        self._grp[spid] = g
        if is_text:
            self.bld.append((spid, g))
        return g

    def _wrap(self, preset, cls, sub, delay, body, spid, text, extra=""):
        g = self._grp_for(spid, text) if cls in ("entr", "exit", "emph") else None
        grp = f' grpId="{g}"' if (g is not None and text) else ''
        self.effects.append(
            f'<p:par><p:cTn id="{{ID}}" presetID="{preset}" presetClass="{cls}" presetSubtype="{sub}"{extra} fill="hold"{grp} '
            f'nodeType="withEffect"><p:stCondLst><p:cond delay="{int(delay)}"/></p:stCondLst><p:childTnLst>{body}'
            f'</p:childTnLst></p:cTn></p:par>')

    @staticmethod
    def _set(spid, val):
        return (f'<p:set><p:cBhvr><p:cTn id="{{ID}}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f'</p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility'
                f'</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="{val}"/></p:to></p:set>')

    # ---- entrances
    def appear(self, spid, delay, text=False):
        self._wrap(1, "entr", 0, delay, self._set(spid, "visible"), spid, text)

    def fade_in(self, spid, delay, dur=800, text=False):
        body = self._set(spid, "visible") + (
            f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{{ID}}" dur="{dur}"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>')
        self._wrap(10, "entr", 0, delay, body, spid, text)

    def fade_up(self, spid, delay, dur=1000, rise=0.04, text=False):
        """'Ascend'-style: fade + slide up a little (presetID 42, as in the references)."""
        body = self._set(spid, "visible") + (
            f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{{ID}}" dur="{dur}"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
            f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{{ID}}" dur="{dur}" '
            f'decel="100000" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_y'
            f'</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_y+{rise}"/>'
            f'</p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>')
        self._wrap(42, "entr", 0, delay, body, spid, text)

    def wipe_in(self, spid, delay, dur=1000, direction="left", text=False, lin=True):
        sub = {"left": 8, "right": 2, "up": 1, "down": 4}[direction]
        body = self._set(spid, "visible") + (
            f'<p:animEffect transition="in" filter="wipe({direction})"><p:cBhvr><p:cTn id="{{ID}}" dur="{dur}"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>')
        self._wrap(22, "entr", sub, delay, body, spid, text)

    # ---- exits
    def fade_out(self, spid, delay, dur=400, text=False):
        body = (f'<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn id="{{ID}}" dur="{dur}"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                f'<p:set><p:cBhvr><p:cTn id="{{ID}}" dur="1" fill="hold"><p:stCondLst><p:cond delay="{dur - 1}"/>'
                f'</p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>'
                f'style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set>')
        self._wrap(10, "exit", 0, delay, body, spid, text)

    def disappear(self, spid, delay, text=False):
        self._wrap(1, "exit", 0, delay, self._set(spid, "hidden"), spid, text)

    # ---- emphasis / motion
    def scale(self, spid, delay, dur, pct, loop=False, autorev=False, text=False, accel=30000, decel=30000):
        extra = ''
        if loop:
            extra += ' repeatCount="indefinite"'
        if accel:
            extra += f' accel="{accel}"'
        if decel:
            extra += f' decel="{decel}"'
        if autorev:
            extra += ' autoRev="1"'
        v = int(pct * 1000)
        body = (f'<p:animScale><p:cBhvr><p:cTn id="{{ID}}" dur="{dur}" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/>'
                f'</p:tgtEl></p:cBhvr><p:by x="{v}" y="{v}"/></p:animScale>')
        self._wrap(6, "emph", 0, delay, body, spid, text, extra)

    def move(self, spid, delay, dur, dx, dy=0.0, loop=False, autorev=False, accel=0, decel=0, text=False):
        """dx/dy are fractions of slide width/height (relative motion path)."""
        extra = ''
        if loop:
            extra += ' repeatCount="indefinite"'
        if accel:
            extra += f' accel="{accel}"'
        if decel:
            extra += f' decel="{decel}"'
        if autorev:
            extra += ' autoRev="1"'
        body = (f'<p:animMotion origin="layout" path="M 0 0 L {dx:.5f} {dy:.5f} E" pathEditMode="relative" rAng="0" '
                f'ptsTypes="AA"><p:cBhvr><p:cTn id="{{ID}}" dur="{dur}" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/>'
                f'</p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>'
                f'</p:cBhvr><p:rCtr x="0" y="0"/></p:animMotion>')
        self._wrap(0, "path", 0, delay, body, spid, text, extra)

    def play_video(self, spid, dur_ms, delay=0, mute=True, loop=True):
        self.vopts = getattr(self, 'vopts', {}); self.vopts[spid] = (mute, loop)
        self.effects.append(
            f'<p:par><p:cTn id="{{ID}}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" '
            f'nodeType="withEffect"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>'
            f'<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="{{ID}}" dur="{dur_ms}" fill="hold"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>')
        self.video = spid

    # ---- output
    def xml(self):
        n = [2]

        def nid():
            n[0] += 1
            return str(n[0])
        head_ids = None
        inner = "".join(self.effects)
        # allocate ids: tmRoot=1, mainSeq=2, group=3, sub=4, then effects
        out = []
        parts = inner.split("{ID}")
        ids = [str(5 + i) for i in range(len(parts) - 1)]
        for i, p in enumerate(parts):
            out.append(p)
            if i < len(ids):
                out.append(ids[i])
        inner = "".join(out)
        last = 5 + len(ids)
        video = ""
        vids = list(dict.fromkeys(([self.video] if self.video is not None else []) + self.video_loop))
        for j, v in enumerate(vids):
            mute, loop = getattr(self, 'vopts', {}).get(v, (True, True))
            video += (f'<p:video><p:cMediaNode vol="{80000 if mute else 100000}" mute="{1 if mute else 0}"><p:cTn id="{last + j}"'
                      + (' repeatCount="indefinite"' if loop else '') + ' '
                      f'fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn>'
                      f'<p:tgtEl><p:spTgt spid="{v}"/></p:tgtEl></p:cMediaNode></p:video>')
        bld = ""
        if self.bld:
            bld = "<p:bldLst>" + "".join(f'<p:bldP spid="{s}" grpId="{g}"/>' for s, g in self.bld) + "</p:bldLst>"
        return (
            '<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
            '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0">'
            '<p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst>'
            f'<p:cond delay="0"/></p:stCondLst><p:childTnLst>{inner}</p:childTnLst></p:cTn></p:par></p:childTnLst>'
            '</p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/>'
            '</p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/>'
            f'</p:tgtEl></p:cond></p:nextCondLst></p:seq>{video}</p:childTnLst></p:cTn></p:par></p:tnLst>{bld}</p:timing>')


def _spin(self, spid, delay, dur, loop=True):
    extra = ' repeatCount="indefinite"' if loop else ''
    body = (f'<p:animRot by="21600000"><p:cBhvr><p:cTn id="{{ID}}" dur="{dur}" fill="hold"/><p:tgtEl>'
            f'<p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst>'
            f'</p:cBhvr></p:animRot>')
    self._wrap(8, "emph", 0, delay, body, spid, False, extra)


Timeline.spin = _spin
