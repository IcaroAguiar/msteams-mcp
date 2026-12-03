

export const MIN_CONTENT_LENGTH = 5;


export const DEFAULT_PAGE_SIZE = 25;

export const MAX_PAGE_SIZE = 100;

export const DEFAULT_THREAD_LIMIT = 50;

export const MAX_THREAD_LIMIT = 200;

export const DEFAULT_PEOPLE_LIMIT = 10;

export const MAX_PEOPLE_LIMIT = 50;

export const DEFAULT_CONTACTS_LIMIT = 50;

export const MAX_CONTACTS_LIMIT = 500;

export const DEFAULT_CHANNEL_LIMIT = 10;

export const MAX_CHANNEL_LIMIT = 50;


export const DOWNLOAD_INACTIVITY_TIMEOUT_MS = 30000;

export const MAX_ATTACHMENT_BYTES = 100 * 1024 * 1024;

export const MAX_OUTGOING_ATTACHMENTS = 10;

export const OVERLAY_STEP_PAUSE_MS = 1500;

export const OVERLAY_COMPLETE_PAUSE_MS = 2000;


export const SESSION_EXPIRY_HOURS = 12;



export const VIRTUAL_CONVERSATION_PREFIX = '48:';

export const SELF_CHAT_ID = '48:notes';

export const NOTIFICATIONS_ID = '48:notifications';

export const SAVED_MESSAGES_ID = '48:saved';

export const FOLLOWED_THREADS_ID = '48:threads';


export const DEFAULT_ACTIVITY_LIMIT = 50;


export const DEFAULT_WAIT_SECONDS = 60;

/**
 * Maximum seconds teams_wait_for_reply will block. Kept under common MCP client
 * request timeouts (~2 minutes) so the tool returns a resumable timeout rather
 * than having the whole call killed by the client.
 */
export const MAX_WAIT_SECONDS = 110;

export const DEFAULT_WAIT_INTERVAL_SECONDS = 5;


export const DEFAULT_MEETING_DAYS_AHEAD = 7;

export const DEFAULT_MEETING_LIMIT = 50;

export const MAX_MEETING_LIMIT = 200;


export const DEFAULT_FILES_PAGE_SIZE = 25;

export const MAX_FILES_PAGE_SIZE = 100;

export const NOTES_SCAN_PAGE_SIZE = 200;

export const NOTES_SCAN_MAX_PAGES = 10;

export const MAX_NOTES_TEXT_CHARS = 100_000;

export const MAX_LOOP_HTML_BYTES = 5 * 1024 * 1024;


export const TOKEN_REFRESH_THRESHOLD_MS = 10 * 60 * 1000;

export const ASSIGNMENTS_UNAVAILABLE_TTL_MS = 30 * 60 * 1000;


export const MRI_TYPE_PREFIX = '8:';

export const ORGID_PREFIX = 'orgid:';

export const MRI_ORGID_PREFIX = `${MRI_TYPE_PREFIX}${ORGID_PREFIX}`;


export interface StandardEmoji {
  key: string;
  description: string;
  category: 'reaction' | 'expression' | 'affection' | 'action' | 'animal' | 'object' | 'other';
}

export const STANDARD_EMOJIS: readonly StandardEmoji[] = [
  { key: 'like', description: 'Thumbs up 👍', category: 'reaction' },
  { key: 'heart', description: 'Heart ❤️', category: 'reaction' },
  { key: 'laugh', description: 'Laughing 😂', category: 'reaction' },
  { key: 'surprised', description: 'Surprised 😮', category: 'reaction' },
  { key: 'sad', description: 'Sad 😢', category: 'reaction' },
  { key: 'angry', description: 'Angry 😠', category: 'reaction' },
  { key: 'smile', description: 'Smiley 😊', category: 'expression' },
  { key: 'wink', description: 'Winking 😉', category: 'expression' },
  { key: 'cry', description: 'Crying 😭', category: 'expression' },
  { key: 'cwl', description: 'Crying with laughter 😂', category: 'expression' },
  { key: 'rofl', description: 'Rolling on floor laughing 🤣', category: 'expression' },
  { key: 'blush', description: 'Blushing 😊', category: 'expression' },
  { key: 'speechless', description: 'Speechless 😶', category: 'expression' },
  { key: 'wonder', description: 'Wondering 🤔', category: 'expression' },
  { key: 'sleepy', description: 'Sleepy 😴', category: 'expression' },
  { key: 'yawn', description: 'Yawning 🥱', category: 'expression' },
  { key: 'eyeroll', description: 'Eye roll 🙄', category: 'expression' },
  { key: 'worry', description: 'Worried 😟', category: 'expression' },
  { key: 'puke', description: 'Puking 🤮', category: 'expression' },
  { key: 'giggle', description: 'Giggling 🤭', category: 'expression' },
  { key: 'tongueout', description: 'Tongue out 😛', category: 'expression' },
  { key: 'kiss', description: 'Kiss 😘', category: 'affection' },
  { key: 'inlove', description: 'In love 😍', category: 'affection' },
  { key: 'hug', description: 'Hug 🤗', category: 'affection' },
  { key: 'lips', description: 'Kissing lips 💋', category: 'affection' },
  { key: 'facepalm', description: 'Facepalm 🤦', category: 'action' },
  { key: 'sweat', description: 'Sweating 😓', category: 'action' },
  { key: 'dance', description: 'Dancing 💃', category: 'action' },
  { key: 'bow', description: 'Bowing 🙇', category: 'action' },
  { key: 'headbang', description: 'Banging head on wall', category: 'action' },
  { key: 'wasntme', description: "It wasn't me 🤷", category: 'action' },
  { key: 'hungover', description: 'Hungover', category: 'action' },
  { key: 'shivering', description: 'Shivering 🥶', category: 'action' },
  { key: 'penguin', description: 'Penguin 🐧', category: 'animal' },
  { key: 'cat', description: 'Cat 🐱', category: 'animal' },
  { key: 'monkey', description: 'Monkey 🐵', category: 'animal' },
  { key: 'polarbear', description: 'Polar bear 🐻‍❄️', category: 'animal' },
  { key: 'elephant', description: 'Elephant 🐘', category: 'animal' },
  { key: 'flower', description: 'Flower 🌸', category: 'object' },
  { key: 'sun', description: 'Sun ☀️', category: 'object' },
  { key: 'star', description: 'Star ⭐', category: 'object' },
  { key: 'xmastree', description: 'Christmas tree 🎄', category: 'object' },
  { key: 'cake', description: 'Cake 🎂', category: 'object' },
  { key: 'gift', description: 'Gift 🎁', category: 'object' },
  { key: 'cash', description: 'Cash 💵', category: 'object' },
  { key: 'champagne', description: 'Champagne 🍾', category: 'object' },
  { key: 'yes', description: 'Yes/Thumbs up ✅', category: 'other' },
  { key: 'cool', description: 'Cool 😎', category: 'other' },
  { key: 'party', description: 'Party 🎉', category: 'other' },
  { key: 'hi', description: 'Wave/Hello 👋', category: 'other' },
  { key: 'angel', description: 'Angel 😇', category: 'other' },
  { key: 'devil', description: 'Devil 😈', category: 'other' },
  { key: 'holidayspirit', description: 'Holiday spirit 🎅', category: 'other' },
  { key: 'lipssealed', description: 'Lips sealed 🤐', category: 'other' },
  { key: 'makeup', description: 'Make-up 💄', category: 'other' },
  { key: 'snowangel', description: 'Snow angel', category: 'other' },
];

export const ASSIGNMENTS_APP_ID = '8f348934-64be-4bb2-bc16-c54c96789f43';

export const GRAPH_AUDIENCES: readonly string[] = ['https://graph.microsoft.com', '00000003-0000-0000-c000-000000000000'];

export const TEAMS_HOSTS: readonly string[] = [
  'teams.cloud.microsoft',
  'teams.chat.microsoft.com',
  'teams.microsoft.com',
  'teams.microsoft.us',
  'dod.teams.microsoft.us',
];
