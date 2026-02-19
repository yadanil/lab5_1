using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Lab5_1;

class Program
{
    static void Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;

        DatabaseHelper db = new DatabaseHelper();
        bool isLoaded = false;
        int choice;

        do
        {
            Console.WriteLine("\nМеню");
            Console.WriteLine("1. Загрузить базу данных");
            Console.WriteLine("2. Просмотреть все данные");
            Console.WriteLine("3. Удалить элемент");
            Console.WriteLine("4. Добавить элемент");
            Console.WriteLine("5. Выполнить запросы");
            Console.WriteLine("0. Выход");
            Console.Write("\nВаш выбор: ");

            if (!int.TryParse(Console.ReadLine(), out choice))
            {
                Console.WriteLine("Ошибка: введите число.");
                continue;
            }

            try
            {
                switch (choice)
                {
                    case 1:
                        Console.Write("Введите путь к Excel файлу: ");
                        string path = Console.ReadLine();
                        if (string.IsNullOrWhiteSpace(path))
                        {
                            Console.WriteLine("Путь не может быть пустым.");
                            break;
                        }
                        db.LoadFromExcel(path);
                        isLoaded = true;
                        db.CheckDataIntegrity();
                        break;

                    case 2:
                        if (!isLoaded) { Console.WriteLine("Сначала загрузите данные (пункт 1)."); break; }
                        db.ViewAllData();
                        break;

                    case 3:
                        if (!isLoaded) { Console.WriteLine("Сначала загрузите данные (пункт 1)."); break; }
                        DeleteMenu(db);
                        break;

                    case 4:
                        if (!isLoaded) { Console.WriteLine("Сначала загрузите данные (пункт 1)."); break; }
                        AddMenu(db);
                        break;

                    case 5:
                        if (!isLoaded) { Console.WriteLine("Сначала загрузите данные (пункт 1)."); break; }
                        QueryMenu(db);
                        break;

                    case 0:
                        break;

                    default:
                        Console.WriteLine("\nТакого пункта нет.");
                        break;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"\nОшибка: {ex.Message}");
            }

        } while (choice != 0);
    }

    static void DeleteMenu(DatabaseHelper db)
    {
        Console.WriteLine("\nУдаление элемента");
        Console.WriteLine("---------------------------------------");
        Console.WriteLine("1. Животное");
        Console.WriteLine("2. Покупателя");
        Console.WriteLine("3. Продажу");
        Console.Write("Выбор: ");

        if (int.TryParse(Console.ReadLine(), out int delChoice))
        {
            Console.Write("Введите ID для удаления: ");
            if (int.TryParse(Console.ReadLine(), out int id))
            {
                bool result = false;
                string itemType = "";

                switch (delChoice)
                {
                    case 1:
                        result = db.DeleteAnimal(id);
                        itemType = "Животное";
                        break;
                    case 2:
                        result = db.DeleteCustomer(id);
                        itemType = "Покупатель";
                        break;
                    case 3:
                        result = db.DeleteSale(id);
                        itemType = "Продажа";
                        break;
                    default:
                        Console.WriteLine("\nНеверный выбор.");
                        return;
                }

                if (result)
                    Console.WriteLine($"{itemType} с ID {id} успешно удалено.");
            }
            else
                Console.WriteLine("\nНеверный ID.");
        }
    }

    static void AddMenu(DatabaseHelper db)
    {
        Console.WriteLine("\nДобавление элемента");
        Console.WriteLine("---------------------------------------");
        Console.WriteLine("1. Животное");
        Console.WriteLine("2. Покупателя");
        Console.WriteLine("3. Продажу");
        Console.Write("Выбор: ");

        if (int.TryParse(Console.ReadLine(), out int addChoice))
        {
            try
            {
                switch (addChoice)
                {
                    case 1:
                        AddAnimal(db);
                        break;

                    case 2:
                        AddCustomer(db);
                        break;

                    case 3:
                        AddSale(db);
                        break;

                    default:
                        Console.WriteLine("\nНеверный выбор.");
                        break;
                }
            }
            catch (FormatException)
            {
                Console.WriteLine("\nОшибка: неверный формат данных.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"\nОшибка добавления: {ex.Message}");
            }
        }
    }

    static void AddAnimal(DatabaseHelper db)
    {
        Console.WriteLine("\nДобавление животного");
        Animal a = new Animal();

        Console.Write("ID животного: ");
        a.AnimalId = int.Parse(Console.ReadLine());

        Console.Write("Вид: ");
        a.Species = Console.ReadLine();

        Console.Write("Порода: ");
        a.Breed = Console.ReadLine();

        db.AddAnimal(a);
    }

    static void AddCustomer(DatabaseHelper db)
    {
        Console.WriteLine("\nДобавление покупателя");
        Customer c = new Customer();

        Console.Write("ID покупателя: ");
        c.CustomerId = int.Parse(Console.ReadLine());

        Console.Write("Имя: ");
        c.Name = Console.ReadLine();

        Console.Write("Возраст: ");
        c.Age = int.Parse(Console.ReadLine());

        Console.Write("Адрес: ");
        c.Address = Console.ReadLine();

        db.AddCustomer(c);
    }

    static void AddSale(DatabaseHelper db)
    {
        Console.WriteLine("\nДобавление продажи");
        Sale s = new Sale();

        Console.Write("ID продажи: ");
        s.SaleId = int.Parse(Console.ReadLine());

        Console.Write("ID животного: ");
        s.AnimalId = int.Parse(Console.ReadLine());

        Console.Write("ID покупателя: ");
        s.CustomerId = int.Parse(Console.ReadLine());

        Console.Write("Дата: ");
        s.SaleDate = DateTime.Parse(Console.ReadLine());

        Console.Write("Цена: ");
        s.Price = decimal.Parse(Console.ReadLine());

        db.AddSale(s);
    }

    static void QueryMenu(DatabaseHelper db)
    {
        Console.WriteLine("\nЗапросы");
        Console.WriteLine("---------------------------------------");

        bool continueQueries = true;
        while (continueQueries)
        {
            Console.WriteLine("\nВыберите запрос для выполнения:");
            Console.WriteLine("1. Все кошки (одна таблица, перечень)");
            Console.WriteLine("2. Сумма покупок покупателей с именем 'John' (две таблицы, одно значение)");
            Console.WriteLine("3. Животные, купленные покупателями младше 20 лет (три таблицы, перечень)");
            Console.WriteLine("4. Средняя цена кошек породы 'Мейн-кун' в 2023 (три таблицы, одно значение)");
            Console.WriteLine("0. Вернуться в меню");
            Console.Write("Ваш выбор: ");

            if (!int.TryParse(Console.ReadLine(), out int queryChoice))
            {
                Console.WriteLine("\nОшибка: введите число.");
                continue;
            }

            switch (queryChoice)
            {
                case 1:
                    ExecuteQuery1(db);
                    break;
                case 2:
                    ExecuteQuery2(db);
                    break;
                case 3:
                    ExecuteQuery3(db);
                    break;
                case 4:
                    ExecuteQuery4(db);
                    break;
                case 0:
                    continueQueries = false;
                    break;
                default:
                    Console.WriteLine("\nНеверный выбор.");
                    break;
            }
        }
    }

    // Запросы

    // Все кошки
    static void ExecuteQuery1(DatabaseHelper db)
    {
        Console.WriteLine("\n1. Все кошки");
        Console.WriteLine("---------------------------------------");

        var result = db.Query1_AllCats();
        if (result.Any())
        {
            Console.WriteLine($"Найдено записей: {result.Count}");
            foreach (var item in result)
            {
                Console.WriteLine($"  {item}");
            }
        }
        else
        {
            Console.WriteLine("\nНет данных.");
        }
    }

    // Сумма покупок покупателей с именем 'John'
    static void ExecuteQuery2(DatabaseHelper db)
    {
        Console.WriteLine("\n2. Сумма покупок покупателей с именем 'John'");
        Console.WriteLine("---------------------------------------");

        var result = db.Query2_TotalSpent();
        if (result.HasValue)
        {
            Console.WriteLine($"Общая сумма: {result.Value:C}");
        }
        else
        {
            Console.WriteLine("\nНет данных.");
        }
    }

    // Животные, купленные покупателями младше 20 лет
    static void ExecuteQuery3(DatabaseHelper db)
    {
        Console.WriteLine("\n3. Животные, купленные покупателями младше 20 лет");
        Console.WriteLine("---------------------------------------");

        var result = db.Query3_AnimalsBoughtByYoung();
        if (result.Any())
        {
            Console.WriteLine($"Найдено записей: {result.Count}");
            foreach (var item in result)
            {
                Console.WriteLine($"  {item}");
            }
        }
        else
        {
            Console.WriteLine("\nНет данных.");
        }
    }

    // Средняя цена кошек породы 'Мейн-кун' в 2023
    static void ExecuteQuery4(DatabaseHelper db)
    {
        Console.WriteLine("\n4. Средняя цена кошек породы 'Мейн-кун' в 2023 году");
        Console.WriteLine("---------------------------------------");

        var result = db.Query4_AvgPriceMaineCoon2023();
        if (result.HasValue)
        {
            Console.WriteLine($"Средняя цена: {result.Value:C}");
        }
        else
        {
            Console.WriteLine("\nНет данных.");
        }
    }
}