#!/usr/bin/env python3
"""
Aelix Echo product-video builder.

  python3 _pipeline/build.py "Aelix-IQ"

Renders each scene as a base plate plus one transparent layer per animation group,
narrates with Piper (neural TTS), then composites real element animation in ffmpeg.

Why layers: animating in ffmpeg means elements fade and rise by whole pixels, so
typography is never resampled. A whole-frame zoom over text shimmers; this does not.
"""
import glob, hashlib, json, os, shutil, subprocess, sys

PIPE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(PIPE)
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
TTS_HOME = os.path.expanduser("~/.local/share/aelix-tts")
PIPER = os.path.join(TTS_HOME, "venv", "bin", "piper")
KOKORO_PY = os.path.join(TTS_HOME, "kokoro-venv", "bin", "python")
VID_PY = os.path.expanduser("~/.local/share/aelix-video/venv/bin/python")
ESPEAK_DATA = "/opt/homebrew/share/espeak-ng-data"

SEEK_JS = """
window.__seek = function(t){
  document.querySelectorAll('[data-count]').forEach(function(el){
    var to=+el.dataset.count, d=+(el.dataset.cd||0), du=+(el.dataset.cdur||1200);
    var p=Math.max(0,Math.min(1,(t-d)/du));
    el.textContent = Math.round(to*(1-Math.pow(1-p,3)));
  });
};"""

FPS, W, H = 30, 1920, 1080
XFADE = 0.75
LEAD = 0.55
TAIL = 1.05
RISE = 22          # px an element travels upward as it fades in
FX_DUR = 0.62      # per-element animation length


def run(cmd, **kw):
    r = subprocess.run(cmd, capture_output=True, text=True, **kw)
    if r.returncode != 0:
        sys.exit(f"FAILED: {' '.join(map(str, cmd))[:200]}\n{r.stderr[-1500:]}")
    return r


def dur(path):
    return float(subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration",
                                 "-of", "csv=p=0", path], capture_output=True,
                                text=True).stdout.strip())


def srt_time(t):
    h, rem = divmod(t, 3600); m, s = divmod(rem, 60)
    return f"{int(h):02d}:{int(m):02d}:{int(s):02d},{int(round((s%1)*1000)):03d}"


def shot(html_path, png_path, transparent=False):
    cmd = [CHROME, "--headless", "--disable-gpu", "--no-sandbox", "--hide-scrollbars",
           "--force-device-scale-factor=1", f"--window-size={W},{H}",
           f"--screenshot={png_path}", "--virtual-time-budget=3000"]
    if transparent:
        cmd.append("--default-background-color=00000000")
    run(cmd + [html_path])


def resolve(root, product):
    """Products live at <root>/<Industry>/<Product>. Accept either that path or the bare
    product name, so the commands in the docs keep working after the suite folders landed."""
    direct = os.path.join(root, product)
    if os.path.exists(os.path.join(direct, "script.json")):
        return direct
    hits = sorted(glob.glob(os.path.join(root, "*", os.path.basename(product), "script.json")))
    if len(hits) == 1:
        return os.path.dirname(hits[0])
    if len(hits) > 1:
        sys.exit(f"'{product}' exists in {len(hits)} suites. Pass the full <Industry>/<Product>")
    sys.exit(f"no product '{product}' under {root}")


def build(product):
    pdir = resolve(ROOT, product)
    product = os.path.basename(pdir.rstrip(os.sep))      # output files are named for the product
    spec = json.load(open(os.path.join(pdir, "script.json"), encoding="utf-8"))
    work = os.path.join(pdir, "build")
    os.makedirs(work, exist_ok=True)

    css_src = open(os.path.join(PIPE, "scene.css"), encoding="utf-8").read()
    shutil.copy(os.path.join(PIPE, "scene.css"), work)
    shutil.copy(os.path.join(PIPE, "aelix-logo.png"), work)
    shutil.copytree(os.path.join(PIPE, "fonts"), os.path.join(work, "fonts"), dirs_exist_ok=True)
    if spec.get("product_logo"):
        shutil.copy(os.path.join(PIPE, "product-logos", spec["product_logo"]),
                    os.path.join(work, "product-logo.png"))

    def digest(path):
        return hashlib.sha1(open(path, "rb").read()).hexdigest()[:12]

    asset_hashes = {name: digest(os.path.join(work, name))
                    for name in ("aelix-logo.png", "product-logo.png")
                    if os.path.exists(os.path.join(work, name))}

    scenes = spec["scenes"]
    print(f"{product}: {len(scenes)} scenes, tts={spec.get('tts','piper')}")

    # 1 . render each scene as a real frame sequence
    HEAD = ('<!doctype html><html><head><meta charset="utf-8">'
            '<link rel="stylesheet" href="scene.css"></head><body>{body}'
            '<script>{js}</script></body></html>')
    for sc in scenes:
        hp = os.path.join(work, sc["id"] + ".html")
        page = HEAD.format(body=sc["html"], js=SEEK_JS)
        open(hp, "w", encoding="utf-8").write(page)
        fdir = os.path.join(work, sc["id"] + ".frames")
        done = os.path.join(fdir, ".done")
        # The cache is keyed on the rendered page and the stylesheet, not just the scene id.
        # Editing graphics.py or scene.css changes neither, so a count-only cache silently
        # kept stale frames and a "fix" shipped unchanged. Hash what actually gets rendered.
        # Images the page pulls in are inputs too. Swapping a product mark changes no HTML
        # and no CSS, so without this a corrected logo would keep serving cached frames.
        extra = "".join(h for name, h in asset_hashes.items() if name in page)
        stamp = hashlib.sha1((page + css_src + extra).encode("utf-8")).hexdigest()[:12]
        if os.path.exists(done):
            rec = open(done).read().split()
            if len(rec) == 2 and rec[1] == stamp:
                sc["_frames"] = int(rec[0])
                print(f"  cached   {sc['id']}  {sc['_frames']} frames"); continue
            print(f"  changed  {sc['id']}  re-rendering")
        shutil.rmtree(fdir, ignore_errors=True)
        r = subprocess.run([VID_PY, os.path.join(PIPE, "render.py"), hp, fdir,
                            str(sc.get("anim", 6.0))], capture_output=True, text=True)
        if r.returncode != 0:
            sys.exit(f"render failed on {sc['id']}:\n{r.stderr[-1200:]}")
        sc["_frames"] = int(r.stdout.strip().splitlines()[-1])
        open(done, "w").write(f"{sc['_frames']} {stamp}")
        print(f"  rendered {sc['id']}  {sc['_frames']} frames @ {FPS}fps")

    # 2 . narration
    engine = spec.get("tts", "piper")
    for sc in scenes:
        raw = os.path.join(work, sc["id"] + ".raw.wav")
        wav = os.path.join(work, sc["id"] + ".wav")
        # Narration is cached on a hash of the line and the voice settings, not on the wav
        # merely existing. Editing a vo line used to leave the old audio in place: the frames
        # re-rendered, the build reported success, and the video said the previous words.
        vstamp = hashlib.sha1(
            (sc["vo"] + "|" + str(spec.get("tts")) + "|" + str(spec.get("kokoro_voice"))
             + "|" + str(spec.get("kokoro_speed"))).encode("utf-8")).hexdigest()[:12]
        vfile = os.path.join(work, sc["id"] + ".vo.sha")
        if os.path.exists(wav) and os.path.exists(vfile) \
                and open(vfile).read().strip() == vstamp:
            sc["_vo"] = dur(wav); sc["_d"] = round(LEAD + sc["_vo"] + TAIL, 3)
            print(f"  cached   {sc['id']}  scene {sc['_d']:.2f}s"); continue
        if engine == "elevenlabs" or os.environ.get("ELEVENLABS_API_KEY"):
            # Commercial neural TTS. The only option that reliably passes as human.
            # Set ELEVENLABS_API_KEY and it is used automatically, no other change.
            import urllib.request, json as _json
            vid = spec.get("elevenlabs_voice", "JBFqnCBsd6RMkjVDRZzb")
            req = urllib.request.Request(
                f"https://api.elevenlabs.io/v1/text-to-speech/{vid}?output_format=mp3_44100_128",
                data=_json.dumps({"text": sc["vo"], "model_id": "eleven_multilingual_v2",
                                  "voice_settings": {"stability": 0.45, "similarity_boost": 0.75,
                                                     "style": 0.25, "use_speaker_boost": True}}).encode(),
                headers={"xi-api-key": os.environ["ELEVENLABS_API_KEY"],
                         "Content-Type": "application/json"})
            mp3 = raw.replace(".raw.wav", ".raw.mp3")
            with urllib.request.urlopen(req, timeout=120) as resp, open(mp3, "wb") as f:
                f.write(resp.read())
            run(["ffmpeg", "-y", "-i", mp3, raw])
            r = subprocess.CompletedProcess([], 0, "", "")
        elif engine == "kokoro":
            code = (
                "import soundfile as sf, numpy as np, sys\n"
                "from kokoro import KPipeline\n"
                "p=KPipeline(lang_code='a')\n"
                "txt=sys.stdin.read()\n"
                "chunks=[a for _,_,a in p(txt, voice=%r, speed=%r)]\n"
                "sf.write(%r, np.concatenate(chunks), 24000)\n"
                % (spec.get("kokoro_voice", "af_heart"),
                   spec.get("kokoro_speed", 0.95), raw))
            kenv = dict(os.environ, VIRTUAL_ENV=os.path.join(TTS_HOME, "kokoro-venv"))
            r = subprocess.run([KOKORO_PY, "-c", code], input=sc["vo"], text=True,
                               capture_output=True, env=kenv)
        else:
            kenv = dict(os.environ, ESPEAK_DATA_PATH=ESPEAK_DATA)
            r = subprocess.run([PIPER, "-m", os.path.join(TTS_HOME, "voices",
                                spec.get("piper_voice", "en_US-lessac-high") + ".onnx"),
                                "-f", raw, "--length-scale", str(spec.get("length_scale", 1.06)),
                                "--sentence-silence", str(spec.get("sentence_silence", 0.4))],
                               input=sc["vo"], text=True, capture_output=True, env=kenv)
        if r.returncode != 0 or not os.path.exists(raw) or os.path.getsize(raw) < 2000:
            sys.exit(f"{engine} failed on {sc['id']}:\n{r.stderr[-900:]}")
        run(["ffmpeg", "-y", "-i", raw, "-ar", "48000", "-ac", "2",
             "-af", "highpass=f=70,acompressor=threshold=-19dB:ratio=2.2:attack=18:release=250,"
                    "loudnorm=I=-16:TP=-1.5:LRA=11", wav])
        open(vfile, "w").write(vstamp)
        sc["_vo"] = dur(wav); sc["_d"] = round(LEAD + sc["_vo"] + TAIL, 3)
        print(f"  narrated {sc['id']}  vo {sc['_vo']:.2f}s  scene {sc['_d']:.2f}s")

    # 3 . encode: animated frames, then hold the final frame
    sys.path.insert(0, PIPE)
    for sc in scenes:
        from importlib import import_module
        rm = import_module("render")
        rm.encode_scene(os.path.join(work, sc["id"] + ".frames"), sc["_frames"],
                        sc["_d"], os.path.join(work, sc["id"] + ".mp4"), FPS)

    # 4 . crossfade the scenes, place narration on one bed at exact offsets
    n = len(scenes)
    starts, acc = [], 0.0
    for i, sc in enumerate(scenes):
        starts.append(acc)
        acc += sc["_d"] - (XFADE if i < n - 1 else 0)
    total = round(acc, 3)

    inputs, fc, last = [], [], "0:v"
    for sc in scenes:
        inputs += ["-i", os.path.join(work, sc["id"] + ".mp4")]
    for i in range(1, n):
        fc.append(f"[{last}][{i}:v]xfade=transition=fade:duration={XFADE}:"
                  f"offset={round(starts[i],3)}[vx{i}]")
        last = f"vx{i}"
    fc.append(f"anullsrc=channel_layout=stereo:sample_rate=48000:d={total}[bed]")
    amix = ["[bed]"]
    for i, sc in enumerate(scenes):
        inputs += ["-i", os.path.join(work, sc["id"] + ".wav")]
        delay = int(round((starts[i] + LEAD) * 1000))
        fc.append(f"[{n+i}:a]adelay={delay}|{delay}[a{i}]")
        amix.append(f"[a{i}]")
    fc.append(f"{''.join(amix)}amix=inputs={len(amix)}:normalize=0:dropout_transition=0[aout]")

    out = os.path.join(pdir, f"{product}.mp4")
    run(["ffmpeg", "-y", *inputs, "-filter_complex", ";".join(fc),
         "-map", f"[{last}]", "-map", "[aout]",
         "-c:v", "libx264", "-preset", "medium", "-crf", "19", "-pix_fmt", "yuv420p",
         "-threads", "0", "-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart",
         "-t", str(total), out])

    lines = []
    for i, sc in enumerate(scenes):
        a = starts[i] + LEAD
        lines.append(f"{i+1}\n{srt_time(a)} --> {srt_time(a + sc['_vo'])}\n{sc['caption']}\n")
    open(os.path.join(pdir, f"{product}.srt"), "w", encoding="utf-8").write("\n".join(lines))

    md = [f"# {spec['product']} video narration", "",
          f"Runtime {total:.1f}s  ·  {n} scenes  ·  suite: {spec.get('suite','')}", ""]
    for i, sc in enumerate(scenes):
        md.append(f"**{i+1}. {sc['id']}**  ({starts[i]+LEAD:.1f}s, {sc['_vo']:.1f}s)\n\n{sc['vo']}\n")
    open(os.path.join(pdir, "narration.md"), "w", encoding="utf-8").write("\n".join(md))

    print(f"\n  {out}\n  runtime {total:.1f}s  size {os.path.getsize(out)/1e6:.1f} MB")
    return out


if __name__ == "__main__":
    build(sys.argv[1] if len(sys.argv) > 1 else "Aelix-IQ")
