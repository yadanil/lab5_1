using ExcelDataReader;
using Lab5_1;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace Lab5_1
{
    public class DatabaseHelper
    {
        public List<Animal> Animals { get; private set; }
        public List<Customer> Customers { get; private set; }
        public List<Sale> Sales { get; private set; }

        private string _excelFilePath;

        public DatabaseHelper()
        {
            Animals = new List<Animal>();
            Customers = new List<Customer>();
            Sales = new List<Sale>();

            // Регистрация кодировки для работы с ExcelDataReader
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }

        // 1. Чтение из XLS файла
        public void LoadFromExcel(string filePath)
        {
            _excelFilePath = filePath;

            try
            {
                if (!File.Exists(filePath))
                {
                    throw new FileNotFoundException("Файл Excel не найден.", filePath);
                }

                // Очистка старых данных
                Animals.Clear();
                Customers.Clear();
                Sales.Clear();

                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet(new ExcelDataSetConfiguration()
                        {
                            ConfigureDataTable = (_) => new ExcelDataTableConfiguration()
                            {
                                UseHeaderRow = true // Первая строка - заголовки
                            }
                        });

                        // Получаем таблицы по русским названиям листов
                        var dtAnimals = result.Tables["Животные"];
                        var dtCustomers = result.Tables["Покупатели"];
                        var dtSales = result.Tables["Продажи"];

                        if (dtAnimals == null)
                            throw new Exception("Лист 'Животные' не найден в Excel файле.");
                        if (dtCustomers == null)
                            throw new Exception("Лист 'Покупатели' не найден в Excel файле.");
                        if (dtSales == null)
                            throw new Exception("Лист 'Продажи' не найден в Excel файле.");

                        // Чтение животных
                        foreach (System.Data.DataRow row in dtAnimals.Rows)
                        {
                            // Проверка на пустую строку
                            if (row["ID животного"] == DBNull.Value || string.IsNullOrWhiteSpace(row["ID животного"]?.ToString()))
                                continue;

                            Animals.Add(new Animal
                            {
                                AnimalId = Convert.ToInt32(row["ID животного"]),
                                Species = row["Вид"]?.ToString() ?? "",
                                Breed = row["Порода"]?.ToString() ?? ""
                            });
                        }

                        // Чтение покупателей
                        foreach (System.Data.DataRow row in dtCustomers.Rows)
                        {
                            if (row["ID покупателя"] == DBNull.Value || string.IsNullOrWhiteSpace(row["ID покупателя"]?.ToString()))
                                continue;

                            Customers.Add(new Customer
                            {
                                CustomerId = Convert.ToInt32(row["ID покупателя"]),
                                Name = row["Имя"]?.ToString() ?? "",
                                Age = Convert.ToInt32(row["Возраст"] ?? 0),
                                Address = row["Адрес"]?.ToString() ?? ""
                            });
                        }

                        // Чтение продаж
                        foreach (System.Data.DataRow row in dtSales.Rows)
                        {
                            if (row["ID продажи"] == DBNull.Value || string.IsNullOrWhiteSpace(row["ID продажи"]?.ToString()))
                                continue;

                            Sales.Add(new Sale
                            {
                                SaleId = Convert.ToInt32(row["ID продажи"]),
                                AnimalId = Convert.ToInt32(row["ID животного"]),
                                CustomerId = Convert.ToInt32(row["ID покупателя"]),
                                SaleDate = Convert.ToDateTime(row["Дата"]),
                                Price = Convert.ToDecimal(row["Цена"] ?? 0)
                            });
                        }
                    }
                }

                Console.WriteLine($"\nДанные загружены");
            }
            catch (Exception ex)
            {
                throw new Exception($"Ошибка при загрузке из Excel: {ex.Message}");
            }
        }

        // 2. Просмотр данных
        public void ViewAllData()
        {
            Console.WriteLine("Животные");
            Console.WriteLine("\n--------------------------------------------------------");
            if (Animals.Count == 0)
                Console.WriteLine("Нет данных.");
            else
                foreach (var a in Animals)
                    Console.WriteLine($"  {a}");

            Console.WriteLine("Покупатели");
            Console.WriteLine("\n--------------------------------------------------------");
            if (Customers.Count == 0)
                Console.WriteLine("Нет данных.");
            else
                foreach (var c in Customers)
                    Console.WriteLine($"{c}");

            Console.WriteLine("Продажи");
            Console.WriteLine("\n--------------------------------------------------------");
            if (Sales.Count == 0)
                Console.WriteLine("Нет данных.");
            else
                foreach (var s in Sales)
                    Console.WriteLine($"  {s}");

            Console.WriteLine("\n--------------------------------------------------------");
        }

        // 3. Удаление элементов
        public bool DeleteAnimal(int animalId)
        {
            var item = Animals.FirstOrDefault(a => a.AnimalId == animalId);
            if (item != null)
            {
                var relatedSales = Sales.Where(s => s.AnimalId == animalId).ToList();
                if (relatedSales.Any())
                {
                    Console.WriteLine($"\nНельзя удалить животное ID {animalId}, так как с ним связаны продажи:");
                    foreach (var sale in relatedSales.Take(3))
                        Console.WriteLine($"Продажа ID {sale.SaleId} от {sale.SaleDate:d}");
                    return false;
                }
                return Animals.Remove(item);
            }
            return false;
        }

        public bool DeleteCustomer(int customerId)
        {
            var item = Customers.FirstOrDefault(c => c.CustomerId == customerId);
            if (item != null)
            {
                var relatedSales = Sales.Where(s => s.CustomerId == customerId).ToList();
                if (relatedSales.Any())
                {
                    Console.WriteLine($"\nНельзя удалить покупателя ID {customerId}, так как с ним связаны продажи:");
                    foreach (var sale in relatedSales.Take(3))
                        Console.WriteLine($"Продажа ID {sale.SaleId} от {sale.SaleDate:d}");
                    return false;
                }
                return Customers.Remove(item);
            }
            return false;
        }

        public bool DeleteSale(int saleId)
        {
            var item = Sales.FirstOrDefault(s => s.SaleId == saleId);
            return item != null && Sales.Remove(item);
        }

        // 4. Добавление элементов
        public void AddAnimal(Animal animal)
        {
            if (Animals.Any(a => a.AnimalId == animal.AnimalId))
                throw new Exception($"Животное с ID {animal.AnimalId} уже существует.");

            if (animal.AnimalId == 0)
            {
                animal.AnimalId = Animals.Any() ? Animals.Max(a => a.AnimalId) + 1 : 1;
            }

            Animals.Add(animal);
            Console.WriteLine($"Животное добавлено с ID: {animal.AnimalId}");
        }

        public void AddCustomer(Customer customer)
        {
            if (Customers.Any(c => c.CustomerId == customer.CustomerId))
                throw new Exception($"Покупатель с ID {customer.CustomerId} уже существует.");

            if (customer.CustomerId == 0)
            {
                customer.CustomerId = Customers.Any() ? Customers.Max(c => c.CustomerId) + 1 : 1;
            }

            Customers.Add(customer);
            Console.WriteLine($"Покупатель добавлен с ID: {customer.CustomerId}");
        }

        public void AddSale(Sale sale)
        {
            if (!Animals.Any(a => a.AnimalId == sale.AnimalId))
                throw new Exception($"Животное с ID {sale.AnimalId} не найдено.");
            if (!Customers.Any(c => c.CustomerId == sale.CustomerId))
                throw new Exception($"Покупатель с ID {sale.CustomerId} не найден.");
            if (Sales.Any(s => s.SaleId == sale.SaleId && sale.SaleId != 0))
                throw new Exception($"Продажа с ID {sale.SaleId} уже существует.");

            if (sale.SaleId == 0)
            {
                sale.SaleId = Sales.Any() ? Sales.Max(s => s.SaleId) + 1 : 1;
            }

            Sales.Add(sale);
            Console.WriteLine($"Продажа добавлена с ID: {sale.SaleId}");
        }

        // 5. Запросы

        // Вывести список всех кошек
        public List<Animal> Query1_AllCats()
        {
            return Animals
                .Where(a => a.Species.Equals("Кошка", StringComparison.OrdinalIgnoreCase))
                .ToList();
        }

        // Сколько всего потратил покупатель с именем 'John'?
        public decimal? Query2_TotalSpent()
        {
            var query = from sale in Sales
                        join customer in Customers on sale.CustomerId equals customer.CustomerId
                        where customer.Name.Contains("John")
                        select sale.Price;

            return query.Any() ? query.Sum() : (decimal?)null;
        }

        // Какие животные были куплены покупателями младше 20 лет?
        public List<string> Query3_AnimalsBoughtByYoung()
        {
            var query = from sale in Sales
                        join animal in Animals on sale.AnimalId equals animal.AnimalId
                        join customer in Customers on sale.CustomerId equals customer.CustomerId
                        where customer.Age < 20
                        select $"{animal.Species} - {animal.Breed} (купил(а) {customer.Name}, {customer.Age} лет)";

            return query.Distinct().ToList();
        }

        // Средняя цена продаж кошек породы 'Мейн-кун' в 2023 году
        public decimal? Query4_AvgPriceMaineCoon2023()
        {
            var query = from sale in Sales
                        join animal in Animals on sale.AnimalId equals animal.AnimalId
                        where animal.Species.Equals("Кошка", StringComparison.OrdinalIgnoreCase)
                              && animal.Breed.Equals("Мейн-кун", StringComparison.OrdinalIgnoreCase)
                              && sale.SaleDate.Year == 2023
                        select sale.Price;

            return query.Any() ? query.Average() : (decimal?)null;
        }

        // Метод для проверки целостности данных
        public void CheckDataIntegrity()
        {
            Console.WriteLine("\nПроверка данных");

            var invalidAnimalSales = Sales.Where(s => !Animals.Any(a => a.AnimalId == s.AnimalId)).ToList();
            if (invalidAnimalSales.Any())
            {
                Console.WriteLine($"Найдено {invalidAnimalSales.Count} продаж с несуществующими животными:");
                foreach (var sale in invalidAnimalSales.Take(5))
                    Console.WriteLine($"Продажа {sale.SaleId}: животное ID {sale.AnimalId} не существует");
            }

            var invalidCustomerSales = Sales.Where(s => !Customers.Any(c => c.CustomerId == s.CustomerId)).ToList();
            if (invalidCustomerSales.Any())
            {
                Console.WriteLine($"Найдено {invalidCustomerSales.Count} продаж с несуществующими покупателями:");
                foreach (var sale in invalidCustomerSales.Take(5))
                    Console.WriteLine($"Продажа {sale.SaleId}: покупатель ID {sale.CustomerId} не существует");
            }

            if (!invalidAnimalSales.Any() && !invalidCustomerSales.Any())
                Console.WriteLine("Все хорошо");
        }
    }
}