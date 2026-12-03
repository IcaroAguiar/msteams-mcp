

export interface RawChatsvcMessage {
  [key: string]: unknown;
  id?: string;
  messagetype?: string;
  content?: string;
  contenttype?: string;
  from?: string;
  imdisplayname?: string;
  displayName?: string;
  originalarrivaltime?: string;
  composetime?: string;
  clientmessageid?: string;
  conversationid?: string;
  conversationId?: string;
  rootMessageId?: string;
  properties?: {
    deletetime?: string;
    [key: string]: unknown;
  };
  clumpId?: string;
  secondaryReferenceId?: string;
  threadtopic?: string;
  topic?: string;
  parentMessageId?: string;
}

export interface RawConversationResponse {
  threadProperties?: {
    topicThreadTopic?: string;
    topic?: string;
    spaceThreadTopic?: string;
    threadtopic?: string;
    productThreadType?: string;
    groupId?: string;
    [key: string]: unknown;
  };
  members?: Array<{
    mri?: string;
    id?: string;
    friendlyName?: string;
    displayName?: string;
    name?: string;
    [key: string]: unknown;
  }>;
  [key: string]: unknown;
}

export interface RawCreateThreadResponse {
  threadResource?: {
    id?: string;
    [key: string]: unknown;
  };
  id?: string;
  threadId?: string;
}


export interface RawConsumptionHorizonsResponse {
  id?: string;
  version?: string;
  consumptionhorizons?: Array<{
    id: string;
    consumptionhorizon: string;
  }>;
}



interface RawFileItem {
  ItemType?: string;
  FileData?: {
    FileUrl?: string;
    WebUrl?: string;
    PreviewUrl?: string;
    FileName?: string;
    FileExtension?: string;
    SizeInBytes?: number;
    [key: string]: unknown;
  };
  WeblinkData?: {
    WebUrl?: string;
    Title?: string;
    Description?: string;
    [key: string]: unknown;
  };
  DateTimeLastModified?: string;
  SharedByDisplayName?: string;
  SharedBySmtp?: string;
  SharedDateTime?: string;
  SharedTime?: string;
  From?: {
    EmailAddress?: {
      Name?: string;
      Address?: string;
    };
  };
  [key: string]: unknown;
}

export interface RawAllFilesResponse {
  Items?: RawFileItem[];
  SkipToken?: string;
  [key: string]: unknown;
}
