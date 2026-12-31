# Speaks known Arabic sentences with a synthetic voice and checks what the engine writes.
import re, subprocess, wave
import miniaudio
from gtts import gTTS

SENTENCES = [
    "ذهب الطلاب إلى المدرسة في الصباح الباكر.",
    "يعمل المهندس على إعداد التقرير الشهري للمشروع.",
    "نرجو منكم مراجعة الكميات قبل نهاية الأسبوع.",
    "الماء ضروري للحياة على سطح الأرض.",
    "تم الانتهاء من أعمال الخرسانة في الطابق الأول.",
]

def words(text):
    text = re.sub(r"[\u064B-\u0652]", "", text)
    text = re.sub("[أإآ]", "ا", text)
    return re.findall(r"[\u0621-\u064A]+", text)

total = wrong = 0
for sentence in SENTENCES:
    gTTS(sentence, lang="ar").save("say.mp3")
    sound = miniaudio.decode_file("say.mp3", nchannels=1, sample_rate=16000)
    with wave.open("seg.wav", "wb") as f:
        f.setnchannels(1)
        f.setsampwidth(2)
        f.setframerate(16000)
        f.writeframes(sound.samples.tobytes())
    run = subprocess.run(["out/engine.exe", "out/model.int8.onnx", "out/tokens.txt"],
                         input=b"go\n", capture_output=True, timeout=300)
    assert b"ok" in run.stdout, run.stderr.decode("utf-8", "replace")
    text = open("seg.txt", encoding="utf-8").read()
    want, got = words(sentence), words(text)
    row = list(range(len(got) + 1))  # word edit distance
    for i, w in enumerate(want, 1):
        previous, row[0] = row[0], i
        for j, g in enumerate(got, 1):
            previous, row[j] = row[j], min(row[j] + 1, row[j - 1] + 1, previous + (w != g))
    total += len(want)
    wrong += row[-1]
    print("RESULT said:", sentence)
    print("RESULT got: ", text)
print(f"RESULT word errors: {wrong} of {total}")
assert wrong / total < 0.3, "Arabic output is wrong"
