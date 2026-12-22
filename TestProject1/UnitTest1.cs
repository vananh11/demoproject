using WinFormsApp2;

namespace TestProject1
{
  public class UnitTest1
  {
    [Fact]
    public void Add_ReturnSum()
    {
      var calculator = new Calculator();

      var result = calculator.Add(2, 3);

      Assert.Equal(5, result);
    }
  }
}