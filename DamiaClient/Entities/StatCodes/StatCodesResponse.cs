using System.Collections.Generic;

namespace DamiaClient.Entities.StatCodes
{
    /// <summary>
    /// Ответ сервиса статкодов Росстата.
    /// Ключ словаря — ИНН или ОГРН, переданный в запросе.
    /// Значение — список записей (обычно одна запись, но может быть несколько для обособленных подразделений).
    /// </summary>
    public class StatCodesResponse : Dictionary<string, List<StatCodesEntry>>
    {
    }
}
