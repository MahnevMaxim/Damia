using System;
using System.Net.Http;
using System.Threading.Tasks;
using DamiaClient.Entities.StatCodes;
using Newtonsoft.Json;

namespace DamiaClient.Client
{
    /// <summary>
    /// Клиент для сервиса кодов статистики Росстата (statcodes).
    /// Документация: https://api.damia.ru/rs/statcodes
    /// </summary>
    public class StatCodesClient : IDisposable
    {
        private const string BaseUrl = "https://api.damia.ru/rs/statcodes";

        private readonly HttpClient _httpClient;
        private readonly string _apiKey;
        private readonly bool _ownsHttpClient;

        /// <summary>
        /// Создаёт новый экземпляр <see cref="StatCodesClient"/> с внутренним <see cref="HttpClient"/>.
        /// Автоматически использует системный прокси с учётными данными текущего пользователя Windows,
        /// что позволяет работать в корпоративных сетях с прокси-аутентификацией (HTTP 407).
        /// </summary>
        /// <param name="apiKey">Ключ доступа к API Damia.</param>
        public StatCodesClient(string apiKey)
            : this(apiKey, CreateDefaultHttpClient(), ownsHttpClient: true)
        {
        }

        /// <summary>
        /// Создаёт <see cref="HttpClient"/>, который использует системный прокси (включая PAC-файл)
        /// через WinInet без явных учётных данных.
        /// </summary>
        private static HttpClient CreateDefaultHttpClient()
        {
            var handler = new HttpClientHandler
            {
                // Не задаём Proxy явно — HttpClientHandler сам читает системный прокси
                // через WinInet/WPAD, в том числе PAC-файл (default.pac).
                UseProxy = true,
                // Передавать токен текущего пользователя Windows (NTLM/Kerberos),
                // если прокси всё же требует аутентификацию.
                UseDefaultCredentials = true,
            };
            return new HttpClient(handler);
        }

        /// <summary>
        /// Создаёт новый экземпляр <see cref="StatCodesClient"/> с внешним <see cref="HttpClient"/>.
        /// Жизненным циклом переданного <paramref name="httpClient"/> управляет вызывающий код.
        /// </summary>
        /// <param name="apiKey">Ключ доступа к API Damia.</param>
        /// <param name="httpClient">Внешний экземпляр <see cref="HttpClient"/>.</param>
        public StatCodesClient(string apiKey, HttpClient httpClient)
            : this(apiKey, httpClient, ownsHttpClient: false)
        {
        }

        private StatCodesClient(string apiKey, HttpClient httpClient, bool ownsHttpClient)
        {
            if (string.IsNullOrWhiteSpace(apiKey))
                throw new ArgumentException("API key must not be null or empty.", nameof(apiKey));
            if (httpClient == null)
                throw new ArgumentNullException(nameof(httpClient));

            _apiKey = apiKey;
            _httpClient = httpClient;
            _ownsHttpClient = ownsHttpClient;
        }

        /// <summary>
        /// Возвращает коды статистики Росстата для указанного ИНН или ОГРН.
        /// </summary>
        /// <param name="req">ИНН или ОГРН компании / ИП.</param>
        /// <param name="includeForms">
        /// Если <c>true</c>, в ответ включается перечень форм юридического лица,
        /// предоставляемых в органы государственной статистики (forms=1).
        /// По умолчанию <c>false</c>.
        /// </param>
        /// <returns>
        /// Словарь, где ключ — переданный ИНН/ОГРН, значение — список записей
        /// (<see cref="StatCodesEntry"/>).
        /// </returns>
        /// <exception cref="ArgumentException">Если <paramref name="req"/> пустой.</exception>
        /// <exception cref="HttpRequestException">При сетевой ошибке.</exception>
        /// <exception cref="JsonException">При ошибке десериализации ответа.</exception>
        public async Task<StatCodesResponse> GetAsync(string req, bool includeForms = false)
        {
            if (string.IsNullOrWhiteSpace(req))
                throw new ArgumentException("INN or OGRN must not be null or empty.", nameof(req));

            var url = BuildUrl(req, includeForms);

            var responseText = await _httpClient.GetStringAsync(url).ConfigureAwait(false);

            return JsonConvert.DeserializeObject<StatCodesResponse>(responseText);
        }

        private string BuildUrl(string req, bool includeForms)
        {
            return string.Format(
                "{0}?req={1}&forms={2}&key={3}",
                BaseUrl,
                Uri.EscapeDataString(req),
                includeForms ? "1" : "0",
                Uri.EscapeDataString(_apiKey));
        }

        /// <inheritdoc/>
        public void Dispose()
        {
            if (_ownsHttpClient)
                _httpClient?.Dispose();
        }
    }
}
