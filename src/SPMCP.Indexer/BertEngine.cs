using Microsoft.ML;
using Microsoft.ML.Data;
using Microsoft.ML.Tokenizers;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SPMCP.Indexer
{
    public class BertEngine
    {
        private readonly MLContext _mlContext;
        private readonly ITransformer _model;
        private readonly BertTokenizer _tokenizer;
        private readonly PredictionEngine<BertInput, BertOutput> _predictionEngine;
        private readonly object _lock = new object();
        private const int EmbeddingsSize = 768;

        public BertEngine(string modelPath, string vocabPath)
        {
            _mlContext = new MLContext();
            _tokenizer = BertTokenizer.Create(vocabPath);
            var pipeline = _mlContext.Transforms.ApplyOnnxModel(modelFile: modelPath, outputColumnNames: new[] { "last_hidden_state" }, inputColumnNames: new[] { "input_ids", "attention_mask" });
            var emptyData = _mlContext.Data.LoadFromEnumerable(new List<BertInput>());
            _model = pipeline.Fit(emptyData);
            _predictionEngine = _mlContext.Model.CreatePredictionEngine<BertInput, BertOutput>(_model);
        }

        public float[] GenerateEmbedding(string text)
        {
            var tokens = _tokenizer.EncodeToIds(text);
            var count = Math.Min(tokens.Count, 510);
            var inputIds = tokens.Take(count).Select(t => (long)t).ToArray();
            var attentionMask = Enumerable.Repeat(1L, count).ToArray();
         //   var tokenTypeIds = new long[count];
            var input = new BertInput { InputIds = inputIds, AttentionMask = attentionMask };
            BertOutput output;
            lock (_lock) { output = _predictionEngine.Predict(input); }
            return PerformMeanPooling(output.LastHiddenState, count);
        }

        private float[] PerformMeanPooling(float[] lastHiddenState, int tokenCount)
        {
            float[] averagedVector = new float[EmbeddingsSize];
            for (int i = 0; i < tokenCount; i++)
            {
                int offset = i * EmbeddingsSize;
                for (int j = 0; j < EmbeddingsSize; j++) averagedVector[j] += lastHiddenState[offset + j];
            }
            for (int j = 0; j < EmbeddingsSize; j++) averagedVector[j] /= tokenCount;
            return averagedVector;
        }
    }

    public class BertInput { [ColumnName("input_ids")] public long[] InputIds { get; set; } [ColumnName("attention_mask")] public long[] AttentionMask { get; set; }  }
    public class BertOutput { [ColumnName("last_hidden_state")] public float[] LastHiddenState { get; set; } }
}
