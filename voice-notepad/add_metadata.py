# Writes the settings that sherpa-onnx expects inside the model file.
import onnx

path = "out/model.int8.onnx"
tokens = sum(1 for line in open("out/tokens.txt", encoding="utf-8") if line.strip())
model = onnx.load(path)
meta = {p.key: p.value for p in model.metadata_props}
print("RESULT metadata before:", meta, "tokens:", tokens)
meta.update(vocab_size=str(tokens), normalize_type="per_feature", subsampling_factor="8",
            model_type="EncDecCTCModelBPE", version="1", model_author="NeMo")
del model.metadata_props[:]
for key, value in meta.items():
    entry = model.metadata_props.add()
    entry.key, entry.value = key, value
onnx.save(model, path)
