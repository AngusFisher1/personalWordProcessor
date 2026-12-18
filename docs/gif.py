"""
Turn the frames docs/gifs.mjs recorded into GIFs.

    python docs/gif.py [scene ...]

One palette per GIF, built from a sample of its own frames, and no
dithering: the interface is flat colour, and dither noise on flat colour is
both uglier and far larger, because it changes pixels between frames that
did not change on screen. Pillow writes only the rectangle that differs
from the previous frame, so an animation of one word going bold costs one
word's worth of bytes per frame.

Needs Pillow (pip install pillow). Not a project dependency: the GIFs are
committed, and only someone re-recording them needs this.
"""
import json
import sys
from pathlib import Path

from PIL import Image

HERE = Path(__file__).resolve().parent
FRAMES = HERE / '.frames'
OUT = HERE / 'gifs'


def palette_for(images):
    """
    A 255-colour palette from a strip of sampled frames.

    The most frequent colours go in exactly, and median cut fills the rest.
    Median cut alone averages each box, so the page's #FFFFFF comes back as
    a faint pink and the chrome's flat greys drift. The page is paper; it
    should stay white.
    """
    step = max(1, len(images) // 12)
    sample = images[::step]
    w, h = sample[0].size
    strip = Image.new('RGB', (w, h * len(sample)))
    for i, im in enumerate(sample):
        strip.paste(im, (0, i * h))

    counts = strip.getcolors(maxcolors=w * h * len(sample)) or []
    counts.sort(reverse=True)
    exact = [c for _, c in counts[:96]]

    cut = strip.quantize(colors=255, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE)
    flat = cut.getpalette()[: 255 * 3]
    near = lambda a, b: sum((x - y) ** 2 for x, y in zip(a, b)) < 48
    colours = list(exact)
    for i in range(0, len(flat), 3):
        c = tuple(flat[i : i + 3])
        if len(colours) >= 255:
            break
        if not any(near(c, e) for e in exact):
            colours.append(c)

    return colours


def to_palette(im, colours, cache):
    """
    Map a frame onto the palette, exactly.

    Not Image.quantize(palette=...): that matches through a reduced-precision
    colour cache, so #FFFFFF and a near-white antialiasing tint fall in the
    same cell and the whole page comes out the tint. Here a colour that is in
    the palette maps to itself, and anything else to its true nearest entry.
    """
    def nearest(c):
        best, at = None, 0
        for i, p in enumerate(colours):
            d = (c[0] - p[0]) ** 2 + (c[1] - p[1]) ** 2 + (c[2] - p[2]) ** 2
            if best is None or d < best:
                best, at = d, i
                if d == 0:
                    break
        return at

    for _, c in im.getcolors(maxcolors=im.width * im.height):
        if c not in cache:
            cache[c] = nearest(c)
    pixels = im.get_flattened_data() if hasattr(im, 'get_flattened_data') else im.getdata()
    out = Image.frombytes('P', im.size, bytes(cache[c] for c in pixels))
    out.putpalette([v for c in colours for v in c] + [0, 0, 0] * (256 - len(colours)))
    return out


def build(name):
    reel = json.loads((FRAMES / name / 'reel.json').read_text(encoding='utf8'))
    images = [Image.open(FRAMES / name / f['file']).convert('RGB') for f in reel['frames']]
    durations = [max(20, f['ms']) for f in reel['frames']]

    # Collapse runs of identical frames into one longer frame.
    kept, times = [images[0]], [durations[0]]
    for im, ms in zip(images[1:], durations[1:]):
        if im.tobytes() == kept[-1].tobytes():
            times[-1] += ms
        else:
            kept.append(im)
            times.append(ms)

    colours = palette_for(kept)
    cache = {}
    frames = [to_palette(im, colours, cache) for im in kept]
    OUT.mkdir(exist_ok=True)
    path = OUT / f'{name}.gif'
    frames[0].save(
        path,
        save_all=True,
        append_images=frames[1:],
        duration=times,
        loop=0,
        optimize=False,
        disposal=1,
    )
    kb = path.stat().st_size / 1024
    print(f'  {name}.gif  {len(frames)} frames  {sum(times) / 1000:.1f}s  {kb:,.0f} KB')


def main():
    names = sys.argv[1:] or sorted(p.name for p in FRAMES.iterdir() if (p / 'reel.json').exists())
    for n in names:
        build(n)


if __name__ == '__main__':
    main()
