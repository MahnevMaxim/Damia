using System;
using System.Threading.Tasks;
using DamiaClient.Entities.StatCodes;
using Newtonsoft.Json;
using PuppeteerSharp;

namespace DamiaClient.Client
{
    /// <summary>
    /// Клиент для сервиса кодов статистики Росстата (statcodes).
    /// Документация: https://api.damia.ru/rs/statcodes
    /// Использует PuppeteerSharp (headless Chromium) для выполнения HTTP-запросов,
    /// что позволяет обходить корпоративные прокси и антибот-фильтры.
    /// </summary>
    public class StatCodesClient : IDisposable
    {
        private const string BaseUrl = "https://api.damia.ru/rs/statcodes";

        private readonly string _apiKey;
        private IBrowser _browser;

        /// <summary>
        /// Создаёт новый экземпляр <see cref="StatCodesClient"/>.
        /// Перед первым вызовом <see cref="GetAsync"/> необходимо вызвать <see cref="InitializeAsync"/>.
        /// </summary>
        /// <param name="apiKey">Ключ доступа к API Damia.</param>
        public StatCodesClient(string apiKey)
        {
            if (string.IsNullOrWhiteSpace(apiKey))
                throw new ArgumentException("API key must not be null or empty.", nameof(apiKey));

            _apiKey = apiKey;
        }

        /// <summary>
        /// Загружает Chromium (если ещё не загружен) и запускает браузер в безголовом режиме.
        /// Вызывать один раз перед использованием клиента.
        /// </summary>
        public async Task InitializeAsync()
        {
            _browser = await Puppeteer.LaunchAsync(new LaunchOptions
            {
                ExecutablePath = "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
                Headless = true,
                HeadlessMode = HeadlessMode.True,
                Args = new[]
                {
                    "--no-sandbox",
                    "--disable-setuid-sandbox",
                    "--disable-dev-shm-usage",
                    "--remote-debugging-port=0"
                }
            }).ConfigureAwait(false);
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
        /// Объект <see cref="StatCodesResponse"/> с результатами запроса.
        /// </returns>
        /// <exception cref="ArgumentException">Если <paramref name="req"/> пустой.</exception>
        /// <exception cref="InvalidOperationException">Если браузер не инициализирован.</exception>
        /// <exception cref="JsonException">При ошибке десериализации ответа.</exception>
        public async Task<StatCodesResponse> GetAsync(string req, bool includeForms = false)
        {
            if (string.IsNullOrWhiteSpace(req))
                throw new ArgumentException("INN or OGRN must not be null or empty.", nameof(req));

            if (_browser == null)
                throw new InvalidOperationException(
                    "Browser is not initialized. Call InitializeAsync() before using GetAsync().");

            var url = BuildUrl(req, includeForms);

            using (var page = await _browser.NewPageAsync().ConfigureAwait(false))
            {
                var json = await page.EvaluateFunctionAsync<string>(
                    @"async (url) => {
                        const r = await fetch(url);
                        if (!r.ok) throw new Error('HTTP ' + r.status + ' ' + r.statusText);
                        return await r.text();
                    }",
                    url).ConfigureAwait(false);

                return JsonConvert.DeserializeObject<StatCodesResponse>(json);
            }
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
            _browser?.CloseAsync().GetAwaiter().GetResult();
            _browser?.Dispose();
            _browser = null;
        }
    }
}
