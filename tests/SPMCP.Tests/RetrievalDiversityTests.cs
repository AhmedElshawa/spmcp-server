namespace SPMCP.Tests;

using Passage = RetrievalService.Passage;

public class RetrievalDiversityTests
{
    [Fact]
    public void SelectDiversePassages_CapsAtTwoPerFile_AndIncludesWeakerSingleChunkFile()
    {
        // File A: 9 strong chunks (high scores). File B: 1 weaker chunk.
        var passages = new List<Passage>();
        for (int i = 0; i < 9; i++)
        {
            passages.Add(new Passage("A.docx", "/A.docx", "/A.docx", $"a-chunk-{i}", Score: 900 - i));
        }
        passages.Add(new Passage("B.docx", "/B.docx", "/B.docx", "b-chunk-0", Score: 50));

        var result = RetrievalService.SelectDiversePassages(passages, topPassages: 10);

        var fromA = result.Count(p => p.ServerRelativeUrl == "/A.docx");
        var fromB = result.Count(p => p.ServerRelativeUrl == "/B.docx");

        Assert.True(fromA <= 2, $"Expected at most 2 passages from file A, got {fromA}");
        Assert.Equal(1, fromB);
    }

    [Fact]
    public void SelectDiversePassages_SpansAllDistinctFiles_WhenEnoughFilesHaveHits()
    {
        // 7 distinct files, each with 2 chunks (14 candidates total), topPassages = 10.
        var passages = new List<Passage>();
        for (int file = 0; file < 7; file++)
        {
            var url = $"/file{file}.docx";
            passages.Add(new Passage($"file{file}.docx", url, url, "chunk-0", Score: 100 - file));
            passages.Add(new Passage($"file{file}.docx", url, url, "chunk-1", Score: 50 - file));
        }

        var result = RetrievalService.SelectDiversePassages(passages, topPassages: 10);

        var distinctFiles = result.Select(p => p.ServerRelativeUrl).Distinct().Count();
        Assert.Equal(7, distinctFiles);
    }
}
