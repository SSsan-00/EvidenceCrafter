namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class ExcelTestProfileTests
{
  [TestMethod]
  public void ReadCheck_UsesOnlyRequiredAssertionsUnlessBenchmarkRequested()
  {
    var reads = 0;
    ExcelSessionCatalogIntegrationTests.CheckPlacementRead("test", () => reads++, collectTimings: false);
    Assert.AreEqual(1, reads);
    reads = 0;
    ExcelSessionCatalogIntegrationTests.CheckPlacementRead("fingerprint", () => reads++,
      minimumChecks: 2, collectTimings: false);
    Assert.AreEqual(2, reads);
    reads = 0;
    ExcelSessionCatalogIntegrationTests.CheckPlacementRead("test", () => reads++,
      samples: 3, collectTimings: true);
    Assert.AreEqual(4, reads, "Benchmark must still run a warm-up plus all samples.");
  }
}
