// Copyright 2023 Maintainers of NUKE.
// Distributed under the MIT License.
// https://github.com/nuke-build/nuke/blob/master/LICENSE

using System;
using System.Linq;
using System.Net.Http;
using System.Threading.Tasks;
using JetBrains.Annotations;
using Nuke.Common.Tooling;
using Nuke.Common.Utilities.Net;

namespace Nuke.Common.Tools.Teams;

[PublicAPI]
public static class TeamsTasks
{

    [Obsolete(
    "This task uses the deprecated Office 365 Connector Card format which is incompatible with new Teams webhooks and will be retired on December 31, 2025. Please migrate to SendTeamsAdaptiveCard.")]
    public static void SendTeamsMessage(Configure<TeamsMessage> configurator, string webhook)
    {
        SendTeamsMessageAsync(configurator, webhook).Wait();
    }

    [Obsolete(
    "This task uses the deprecated Office 365 Connector Card format which is incompatible with new Teams webhooks and will be retired on December 31, 2025. Please migrate to SendTeamsAdaptiveCardAsync.")]
    public static async Task SendTeamsMessageAsync(Configure<TeamsMessage> configurator, string webhook)
    {
        var message = configurator(new TeamsMessage());

        using var client = new HttpClient();

        var response = await client.CreateRequest(HttpMethod.Post, webhook)
            .WithJsonContent(message)
            .GetResponseAsync();

        var responseText = await response.GetBodyAsync();
        Assert.True(responseText == "1", $"'{responseText}' == '1'");
    }
}
