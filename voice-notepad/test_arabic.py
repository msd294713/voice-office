import json, re, shutil, subprocess, urllib.request
REPO = "mah92/sherpa-onnx-nemo-ctc-ar-fastconformer-hybrid-large-pcd-v1.0-non-streaming-int8-2024-12-25"

REV = "d45a4313c470a728e194d9e269e6265291eb8897"

def get(path):
    return urllib.request.urlopen(f"https://huggingface.co/{path}", timeout=300).read()

def words(text):
    text = re.sub(r"[\u064B-\u0652]", "", text)
    text = re.sub("[أإآ]", "ا", text)
    return re.findall(r"[\u0621-\u064A]+", text)

info = json.loads(get(f"api/models/{REPO}/revision/{REV}"))
names = [f["rfilename"] for f in info["siblings"]]
print("test files:", [n for n in names if n.startswith("test_wavs/")])
texts = [n for n in names if n.startswith("test_wavs/") and not n.endswith(".wav")]
assert texts, "no reference text"
expected = set()
for n in texts:
    expected.update(words(get(f"{REPO}/resolve/{REV}/{n}").decode("utf-8")))
wavs = [n for n in names if n.startswith("test_wavs/") and n.endswith(".wav")]
assert wavs, "no test recordings"
for name in wavs:
    open("seg.wav", "wb").write(get(f"{REPO}/resolve/{REV}/{name}"))
    run = subprocess.run(["out/engine.exe", "out/model.int8.onnx", "out/tokens.txt"],
                         input=b"go\n", capture_output=True, timeout=300)
    assert b"ok" in run.stdout, run.stderr.decode("utf-8", "replace")
    text = open("seg.txt", encoding="utf-8").read()
    got = words(text)
    score = sum(w in expected for w in got) / max(1, len(got))
    print(name, f"{score:.0%}", text)
    assert got and score > 0.6, "Arabic output is wrong"
