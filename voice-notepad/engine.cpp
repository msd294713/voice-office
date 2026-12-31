// Keeps the Arabic model loaded. For every input line: reads seg.wav, writes seg.txt.
#include <cstdio>
#include <cstring>
#include <iostream>
#include <string>
#include <algorithm>
#include <thread>
#include "sherpa-onnx/c-api/c-api.h"

int main(int argc, char **argv) {
  if (argc < 3) return 2;
  SherpaOnnxOfflineRecognizerConfig config;
  std::memset(&config, 0, sizeof(config));
  config.feat_config.sample_rate = 16000;
  config.feat_config.feature_dim = 80;
  config.model_config.nemo_ctc.model = argv[1];
  config.model_config.tokens = argv[2];
  int cores = static_cast<int>(std::thread::hardware_concurrency());
  config.model_config.num_threads = std::max(1, std::min(4, cores - 1));
  config.model_config.provider = "cpu";
  config.decoding_method = "greedy_search";
  const SherpaOnnxOfflineRecognizer *recognizer = SherpaOnnxCreateOfflineRecognizer(&config);
  if (!recognizer) return 3;
  std::cout << "ready" << std::endl;

  std::string line;
  while (std::getline(std::cin, line)) {
    const SherpaOnnxWave *wave = SherpaOnnxReadWave("seg.wav");
    if (!wave) { std::cout << "err" << std::endl; continue; }
    const SherpaOnnxOfflineStream *stream = SherpaOnnxCreateOfflineStream(recognizer);
    SherpaOnnxAcceptWaveformOffline(stream, wave->sample_rate, wave->samples, wave->num_samples);
    SherpaOnnxDecodeOfflineStream(recognizer, stream);
    const SherpaOnnxOfflineRecognizerResult *result = SherpaOnnxGetOfflineStreamResult(stream);
    FILE *out = std::fopen("seg.txt", "wb");
    if (out) {
      std::fputs(result->text, out);
      std::fclose(out);
    }
    std::cout << (out ? "ok" : "err") << std::endl;
    SherpaOnnxDestroyOfflineRecognizerResult(result);
    SherpaOnnxDestroyOfflineStream(stream);
    SherpaOnnxFreeWave(wave);
  }
  SherpaOnnxDestroyOfflineRecognizer(recognizer);
  return 0;
}
