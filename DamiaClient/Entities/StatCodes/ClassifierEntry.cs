using Newtonsoft.Json;

namespace DamiaClient.Entities.StatCodes
{
    /// <summary>
    /// Общий объект для классификаторов (ОКАТО, ОКТМО, ОКВЭД, ОКОПФ, ОКФС, ОКОГУ).
    /// </summary>
    public class ClassifierEntry
    {
        /// <summary>Внутренний идентификатор записи (может отсутствовать).</summary>
        [JsonProperty("id")]
        public int? Id { get; set; }

        /// <summary>Код в соответствии с классификатором.</summary>
        [JsonProperty("code")]
        public string Code { get; set; }

        /// <summary>Название.</summary>
        [JsonProperty("name")]
        public string Name { get; set; }
    }
}
