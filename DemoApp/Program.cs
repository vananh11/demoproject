// See https://aka.ms/new-console-template for more information
using WinFormsApp2;
var calculator = new Calculator();
Console.WriteLine($"2 + 3 + {calculator.Add(2, 3)}");
Console.WriteLine("Nhan phim bat ki de thoat");
Console.ReadKey();