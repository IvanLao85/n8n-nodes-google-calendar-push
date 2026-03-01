import {
  IAuthenticateGeneric,
  ICredentialTestRequest,
  ICredentialType,
  INodeProperties,
} from "n8n-workflow";

export class GoogleCalendarPushOAuth2Api implements ICredentialType {
  name = "googleCalendarPushOAuth2Api";
  extends = ["googleCalendarOAuth2Api"];
  displayName = "Google Calendar Push OAuth2";
  documentationUrl = "https://laoivan.com/gcal-push-setup";
  icon = "file:google-calendar-push.svg" as const;

  properties: INodeProperties[] = [
    {
      displayName:
        "⚠️ Your n8n webhook domain must be verified in Google Search Console before using this node. " +
        '<a href="https://laoivan.com/gcal-push-setup" target="_blank">Setup guide → laoivan.com/gcal-push-setup</a>',
      name: "notice",
      type: "notice",
      default: "",
    },
  ];

  authenticate: IAuthenticateGeneric = {
    type: "generic",
    properties: {
      headers: {
        Authorization: "=Bearer {{$credentials.oauthTokenData.access_token}}",
      },
    },
  };

  test: ICredentialTestRequest = {
    request: {
      baseURL: "https://www.googleapis.com",
      url: "/calendar/v3/users/me/calendarList",
    },
  };
}
