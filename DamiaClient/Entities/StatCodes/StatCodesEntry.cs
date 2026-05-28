using System.Collections.Generic;
using Newtonsoft.Json;

namespace DamiaClient.Entities.StatCodes
{
    /// <summary>
    /// Запись с кодами статистики Росстата для одной компании или ИП.
    /// </summary>
    public class StatCodesEntry
    {
        /// <summary>Полное название компании / обособленного подразделения.</summary>
        [JsonProperty("name")]
        public string Name { get; set; }

        /// <summary>Краткое название компании / обособленного подразделения.</summary>
        [JsonProperty("short_name")]
        public string ShortName { get; set; }

        /// <summary>ОКПО (Общероссийский классификатор предприятий и организаций).</summary>
        [JsonProperty("okpo")]
        public string Okpo { get; set; }

        /// <summary>Дата регистрации.</summary>
        [JsonProperty("date_reg")]
        public string DateReg { get; set; }

        /// <summary>Идентификационный номер ТОСП.</summary>
        [JsonProperty("tosp_id")]
        public string TospId { get; set; }

        /// <summary>ИНН (Идентификационный номер налогоплательщика).</summary>
        [JsonProperty("inn")]
        public string Inn { get; set; }

        /// <summary>ОГРН (Основной государственный регистрационный номер).</summary>
        [JsonProperty("ogrn")]
        public string Ogrn { get; set; }

        /// <summary>Фактический адрес компании или ИП.</summary>
        [JsonProperty("address_fact")]
        public string AddressFact { get; set; }

        /// <summary>ОКАТО регистрации.</summary>
        [JsonProperty("okato_reg")]
        public ClassifierEntry OkatoReg { get; set; }

        /// <summary>ОКТМО регистрации.</summary>
        [JsonProperty("oktmo_reg")]
        public ClassifierEntry OktmoReg { get; set; }

        /// <summary>ОКАТО фактический.</summary>
        [JsonProperty("okato_fact")]
        public ClassifierEntry OkatoFact { get; set; }

        /// <summary>ОКТМО фактический.</summary>
        [JsonProperty("oktmo_fact")]
        public ClassifierEntry OktmoFact { get; set; }

        /// <summary>ОКВЭД основной (Общероссийский классификатор видов экономической деятельности).</summary>
        [JsonProperty("okved2_fact")]
        public ClassifierEntry Okved2Fact { get; set; }

        /// <summary>ОКОПФ (Общероссийский классификатор организационно-правовых форм).</summary>
        [JsonProperty("okopf")]
        public ClassifierEntry Okopf { get; set; }

        /// <summary>ОКФС (Общероссийский классификатор форм собственности).</summary>
        [JsonProperty("okfs")]
        public ClassifierEntry Okfs { get; set; }

        /// <summary>ОКОГУ (Общероссийский классификатор органов государственной власти и управления).</summary>
        [JsonProperty("okogu")]
        public ClassifierEntry Okogu { get; set; }

        /// <summary>Формы юридического лица, предоставляемые в органы государственной статистики.</summary>
        [JsonProperty("forms")]
        public List<StatForm> Forms { get; set; }
    }
}
