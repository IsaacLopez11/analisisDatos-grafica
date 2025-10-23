using System;
using Avalonia.Controls;
using Avalonia.Platform.Storage;
using System.Linq;
using ClosedXML.Excel;
using System.IO;
using LiveChartsCore;                        
using LiveChartsCore.SkiaSharpView;          
using LiveChartsCore.SkiaSharpView.Avalonia;  
namespace AnalisisDatos;

public partial class MainWindow : Window
{
    public ISeries[]? Series { get; set; }
    public Axis[]? XAxes { get; set; }
    public MainWindow()
    {
        InitializeComponent();
    //     Series = new ISeries[]
    //    {
    //         new ScatterSeries<double>
    //         {
    //             Values = new double[] { 3, 7, 4, 9, 2 }
    //         }
    //    };
        
    //     XAxes = new Axis[]
    //     {
    //         new Axis { Labels = new[] { "A", "B", "C", "D", "E" } }
    //     };

    //     DataContext = this;
    }

    // private void OnIngresarClick(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    // {

    //     string? usuario = TxtUsuario.Text;
    //     string? pass = TxtContraseña.Text;
    //     Console.WriteLine("El usuario es: " + usuario);
    //     Console.WriteLine("La contraseña es: " + pass);
    //     msg.Text = "Inició sesión correctamente";
    // }

    private async void SubirArchivo(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        Console.WriteLine("Subir archivo ejecutada ");
        var files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Selecciona un archivo Excel",
            AllowMultiple = false,
            FileTypeFilter = new[]
                {
                    new FilePickerFileType("Archivos Excel") { Patterns = new[] { "*.xlsx*","*.xls*"  } }
                }
        });

        if (files != null && files.Count > 0)
        {
            var file = files[0];
            string path = file.Path.LocalPath;
            Console.WriteLine($"Archivo seleccionado: {path}");
            Console.WriteLine($"Nombre del archivo: {file.Name}");


            using var Stream = await file.OpenReadAsync();
            using var Excel = new XLWorkbook(Stream);

            var hoja = Excel.Worksheet(1);
            var cabecera = hoja.Row(1).Cells();
            var etiquetas = cabecera.Select(c => c.GetValue<string>()).ToArray();

            var valores = hoja.Row(2).Cells()
                .Select(c => c.GetValue<double>())
                .ToArray();

            Series = new ISeries[]
            {
                new RowSeries<double> { Values = valores }
            };

            XAxes = new Axis[]
            {
                new Axis { Labels = etiquetas }
            };
            DataContext = null;
            DataContext = this;
            grafico.IsVisible = true;
        }



    }
    

   
}