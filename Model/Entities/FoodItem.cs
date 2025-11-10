using System.ComponentModel.DataAnnotations;

namespace FileUploadsTuto.Model.Entities
{
    public class FoodItem
    {
        [Key]
        public int FoodId { get; set; }
        public string Fruit { get; set; }
        public string Vegs { get; set; }
        public string Meat { get; set; }

    }
}
