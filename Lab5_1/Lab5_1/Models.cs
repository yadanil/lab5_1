using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Lab5_1
{
    public class Animal
    {
        public int AnimalId { get; set; }           // ID животного
        public string Species { get; set; }         // Вид
        public string Breed { get; set; }           // Порода

        public Animal() { }

        public Animal(int animalId, string species, string breed)
        {
            AnimalId = animalId;
            Species = species;
            Breed = breed;
        }

        public override string ToString()
        {
            return $"ID: {AnimalId}, Вид: {Species}, Порода: {Breed}";
        }
    }

    public class Customer
    {
        public int CustomerId { get; set; }           // ID покупателя
        public string Name { get; set; }              // Имя
        public int Age { get; set; }                  // Возраст
        public string Address { get; set; }           // Адрес

        public Customer() { }

        public Customer(int customerId, string name, int age, string address)
        {
            CustomerId = customerId;
            Name = name;
            Age = age;
            Address = address;
        }

        public override string ToString()
        {
            return $"ID: {CustomerId}, Имя: {Name}, Возраст: {Age}, Адрес: {Address}";
        }
    }

    public class Sale
    {
        public int SaleId { get; set; }                 // ID продажи
        public int AnimalId { get; set; }               // ID животного
        public int CustomerId { get; set; }             // ID покупателя
        public DateTime SaleDate { get; set; }          // Дата
        public decimal Price { get; set; }              // Цена

        public Sale() { }

        public Sale(int saleId, int animalId, int customerId, DateTime saleDate, decimal price)
        {
            SaleId = saleId;
            AnimalId = animalId;
            CustomerId = customerId;
            SaleDate = saleDate;
            Price = price;
        }

        public override string ToString()
        {
            return $"ID продажи: {SaleId}, ID животного: {AnimalId}, ID покупателя: {CustomerId}, Дата: {SaleDate.ToShortDateString()}, Цена: {Price:C}";
        }
    }
}
