using OutlookZectrixAddin;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Threading;
using System.Threading.Tasks;
using System.Web;

public class Todo
{
    [JsonPropertyName("id")]
    public JsonElement ID { get; set; }

    [JsonPropertyName("title")]
    public string Title { get; set; } = "";

    [JsonPropertyName("description")]
    public string Description { get; set; } = "";

    [JsonPropertyName("dueDate")]
    public string DueDate { get; set; } = "";

    [JsonPropertyName("dueTime")]
    public string DueTime { get; set; } = "";

    [JsonPropertyName("status")]
    public int Status { get; set; }

    public string Uid { get; set; }

    public string IdString()
    {
        if (ID.ValueKind == JsonValueKind.String)
            return ID.GetString()?.Trim('"') ?? "";
        return ID.ToString().Trim('"');
    }
}

public class ApiResponse
{
    [JsonPropertyName("code")]
    public int Code { get; set; }

    [JsonPropertyName("msg")]
    public string Msg { get; set; } = "";

    [JsonPropertyName("data")]
    public JsonElement Data { get; set; }
}

public class ZetrixAPI
{
    private const string CalendarPrefix = "[Outlook]";

    private readonly HttpClient _zectrixClient;

    private bool loaded = false;
    public Dictionary<string, Todo> UidMap = new Dictionary<string, Todo>();

    public ZetrixAPI()
    {
      

        ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

        var handler = new HttpClientHandler();
        _zectrixClient = new HttpClient(handler)
        {
            Timeout = TimeSpan.FromSeconds(5)
        };
    }



    private async Task<ApiResponse> ZectrixRequest(string method, string path, object body)
    {
        HttpContent content = null;
        if (body != null)
        {
            var json = JsonSerializer.Serialize(body);
            content = new StringContent(json, Encoding.UTF8, "application/json");
        }

        var url = "https://cloud.zectrix.com/open/v1" + path;
        var req = new HttpRequestMessage(new HttpMethod(method), url)
        {
            Content = content
        };
        req.Headers.Add("X-API-Key", Settings.APIKey);

        var resp = await _zectrixClient.SendAsync(req);
        if (!resp.IsSuccessStatusCode)
        {
            var preview = await resp.Content.ReadAsStringAsync();
            throw new Exception($"HTTP {resp.StatusCode}: {preview.Trim()}");
        }

        var raw = await resp.Content.ReadAsStringAsync();
        var result = JsonSerializer.Deserialize<ApiResponse>(raw) ?? new ApiResponse();
        if (result.Code != 0)
        {
            throw new Exception($"API code {result.Code}: {result.Msg}");
        }
        return result;
    }

    public async Task GetExistingTodos(bool forceLoad)
    {
        if (loaded&&!forceLoad) 
            return;
        string path = $"/todos?deviceId={Settings.DeviceID}";
        var res = await ZectrixRequest(HttpMethod.Get.Method, path, null);
        List<Todo> todos = new List<Todo>();
        if (res.Data.ValueKind != JsonValueKind.Undefined && res.Data.ValueKind != JsonValueKind.Null)
        {
            todos = JsonSerializer.Deserialize<List<Todo>>(res.Data.ToString());
            if (todos == null) todos = new List<Todo>();
        }


        UidMap.Clear();
        foreach (var todo in todos)
        {
            if (!todo.Title.StartsWith(CalendarPrefix)) continue;

            var uid = ExtractUID(todo.Description);
            todo.Uid = uid;
            if (!string.IsNullOrEmpty(uid))
                UidMap[uid] = todo;
            
        }
        loaded = true;
    }

    public async Task CreateTodo(CalendarEventInfo ev)
    {
        var payload = TodoPayload(ev);
        await ZectrixRequest(HttpMethod.Post.Method, "/todos", payload);

    }

    public async Task CompleteTodo(Todo todo)
    {
        var id = Uri.EscapeDataString(todo.IdString());
        await ZectrixRequest(HttpMethod.Put.Method, $"/todos/{id}/complete", null);
    }
    public async Task DeleteTodo(Todo todo)
    {
        var id = Uri.EscapeDataString(todo.IdString());
        await ZectrixRequest(HttpMethod.Delete.Method, $"/todos/{id}", null);
    }

    public async Task UpdateTodo(Todo todo, CalendarEventInfo ev)
    {
        var id = Uri.EscapeDataString(todo.IdString());
        var p = TodoPayload(ev);
        await ZectrixRequest(HttpMethod.Put.Method, $"/todos/{id}", p);
    }


    private static string BuildDescription(string uid)
    {
        var desc = "从邮箱日历同步";
        if (!string.IsNullOrEmpty(uid))
            desc += "\nUID: " + uid;
        return desc;
    }

    private static string ExtractUID(string description)
    {
        foreach (var line in description.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries))
        {
            var trimmed = line.Trim();
            if (trimmed.StartsWith("UID:"))
                return trimmed.Substring(4).Trim();
        }
        return "";
    }

    private Dictionary<string, object> TodoPayload(CalendarEventInfo ev)
    {
        var payload = new Dictionary<string, object>
        {
            ["title"] = CalendarPrefix + " " + ev.Subject.Trim(),
            ["description"] = BuildDescription(ev.EntryID),
            ["dueDate"] = ev.NextReminderDate.ToString("yyyy-MM-dd"),
            ["dueTime"] = ev.NextReminderDate.ToString("HH:mm:ss"),
            ["repeatType"] = "none",
            ["priority"] = 1,
            ["deviceId"] = Settings.DeviceID
        };

        if(ev.NextReminderDate.ToString("yyyy-MM-dd")!= ev.Start.ToString("yyyy-MM-dd"))
        {
            payload["title"] += CalendarPrefix + " " + "["+ ev.Start.ToString("yyyy-MM-dd") + "]" + ev.Subject.Trim();
        }

        return payload;
    }

}
