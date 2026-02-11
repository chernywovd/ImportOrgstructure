using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Text.Json;
using System.Threading.Tasks;
using ImportOrgstructure.JsonPrototypes;


namespace ImportOrgstructure.HttpRequestOperation;


public class SettingConnection
{
    public async Task<TokenResponse> GetTokenAsync()
    {
        try
        {
            var httpClient = Config.HttpClient;
            var request = new HttpRequestMessage(HttpMethod.Post, Config.UrlForConn); // Создание http запроса (не отправка)
        
            // Кодируем параметры в формат application/x-www-form-urlencoded
            var collection = new List<KeyValuePair<string, string>>
            {
                new("client_id", Config.ClientId),
                new("client_secret", Config.ClientSecret),
                new("grant_type", "client_credentials"),
                new("scope", "expertico")
            };
        
            var content = new FormUrlEncodedContent(collection);
            request.Content = content;
        
            var response = await httpClient.SendAsync(request);
            response.EnsureSuccessStatusCode();
        
            // Читаем JSON как строку
            string jsonString = await response.Content.ReadAsStringAsync();
            
            // Десериализуем JSON в объект TokenResponse
            var options = new JsonSerializerOptions{PropertyNameCaseInsensitive = true}; // если имена свойств в разном регистре
            
            TokenResponse tokenResponse = JsonSerializer.Deserialize<TokenResponse>(jsonString, options);
            
            if (tokenResponse == null || string.IsNullOrEmpty(tokenResponse.AccessToken))
            {
                throw new Exception("Не удалось получить токен из ответа сервера");
            }
            
            return tokenResponse;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Ошибка HTTP в методе GetTokenAsync");
            throw;
        }
    }
}