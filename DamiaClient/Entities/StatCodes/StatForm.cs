 using Newtonsoft.Json;

namespace DamiaClient.Entities.StatCodes
{
    /// <summary>
    /// Форма юридического лица, предоставляемая в органы государственной статистики.
    /// </summary>
    public class StatForm
    {
        /// <summary>Идентификатор формы в АС ГС ОФСН.</summary>
        [JsonProperty("id")]
        public string Id { get; set; }

        /// <summary>Наименование формы.</summary>
        [JsonProperty("name")]
        public string Name { get; set; }

        /// <summary>ОКУД формы.</summary>
        [JsonProperty("okud")]
        public string Okud { get; set; }

        /// <summary>Периодичность формы (текстовое описание).</summary>
        [JsonProperty("form_period")]
        public string FormPeriod { get; set; }

        /// <summary>Текущий период формы.</summary>
        [JsonProperty("formatted_period")]
        public string FormattedPeriod { get; set; }

        /// <summary>Отчетный период.</summary>
        [JsonProperty("reported_period")]
        public string ReportedPeriod { get; set; }

        /// <summary>Период формы.</summary>
        [JsonProperty("period")]
        public string Period { get; set; }

        /// <summary>Комментарий к периоду формы.</summary>
        [JsonProperty("period_comment")]
        public string PeriodComment { get; set; }

        /// <summary>Индекс формы.</summary>
        [JsonProperty("index")]
        public string Index { get; set; }

        /// <summary>Описание формы.</summary>
        [JsonProperty("description")]
        public string Description { get; set; }

        /// <summary>Номер акта.</summary>
        [JsonProperty("act_num")]
        public string ActNum { get; set; }

        /// <summary>Дата акта.</summary>
        [JsonProperty("act_date")]
        public string ActDate { get; set; }

        /// <summary>Срок сдачи формы.</summary>
        [JsonProperty("end_time")]
        public string EndTime { get; set; }

        /// <summary>Комментарий.</summary>
        [JsonProperty("comment")]
        public string Comment { get; set; }

        /// <summary>Флаг валидности формы.</summary>
        [JsonProperty("isValid")]
        public bool IsValid { get; set; }

        /// <summary>Периодичность формы (числовое значение).</summary>
        [JsonProperty("periodicity")]
        public int Periodicity { get; set; }

        /// <summary>Номер текущего периода формы.</summary>
        [JsonProperty("periodNum")]
        public int PeriodNum { get; set; }

        /// <summary>Год формы.</summary>
        [JsonProperty("periodYear")]
        public int PeriodYear { get; set; }
    }
}
