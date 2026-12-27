# Which tool to use

The server has 255 tools. These are the ones most jobs need. "Two-step" means a `prepare_*` tool and a matching `confirm_*` tool.

## Mail

| Job | Tool |
|---|---|
| Folders and unread counts | `list_folders`, `get_unread_count` |
| Newest in a folder | `list_emails` |
| Quick search | `search_emails` |
| Search by sender, date, or attachment | `search_emails_advanced` |
| Read one, or many | `get_email`, `get_emails` |
| Whole thread | `list_conversation` |
| Attachments | `list_attachments`, `download_attachment` |
| Out-of-office or full mailbox, before sending | `get_mail_tips` |
| Drafts | `create_draft`, `update_draft`, `list_drafts`, `add_draft_attachment` |
| Reply or forward as a draft | `reply_as_draft`, `forward_as_draft` |
| Send (two-step) | `prepare_send_email`, `prepare_send_draft`, `prepare_reply_email`, `prepare_forward_email` |
| Sort | `set_email_flag`, `set_email_categories`, `mark_email_read` |
| Move or remove (two-step) | `prepare_move_email`, `prepare_archive_email`, `prepare_delete_email` |

`send_email` is listed, but it only returns an error telling you to use `prepare_send_email`.

`set_email_categories` replaces the categories already on the message. Read them first if you're adding one.

## Calendar

| Job | Tool |
|---|---|
| What's coming up | `list_events`, `search_events`, `get_event` |
| One meeting in a series | `list_event_instances` |
| Who is free | `check_availability`, `find_meeting_times` |
| Rooms | `list_room_lists`, `list_rooms` |
| Create or change | `create_event`, `update_event` |
| Answer an invite | `respond_to_event` |
| Delete (two-step) | `prepare_delete_event` |

## People and contacts

| Job | Tool |
|---|---|
| Name to email address | `search_people` |
| Someone's job or status | `get_user_profile`, `get_user_presence` |
| The user's own contacts | `search_contacts`, `get_contact` |

If two people match a name, ask which one.

## Teams

| Job | Tool |
|---|---|
| Teams and channels | `list_teams`, `list_channels` |
| Read a channel | `list_channel_messages`, `get_channel_message` |
| Chats | `list_chats`, `list_chat_messages`, `list_chat_members` |
| Post (two-step) | `prepare_send_channel_message`, `prepare_reply_channel_message`, `prepare_send_chat_message` |

## Tasks

| Job | Tool |
|---|---|
| To Do | `list_task_lists`, `list_tasks`, `create_task`, `complete_task` |
| Planner, assigned to the user | `list_my_planner_tasks` |
| Planner boards | `list_plans`, `list_buckets`, `list_planner_tasks` |
| Planner changes | `create_planner_task`, `update_planner_task`, `update_planner_task_details` |

"Add a task" could mean either one. Use To Do for a personal reminder and Planner for team work. Ask if you can't tell.

## Files and notes

| Job | Tool |
|---|---|
| OneDrive | `search_drive_items`, `list_recent_files`, `download_file` |
| SharePoint | `search_sites`, `list_document_libraries`, `list_library_items` |
| Excel | `list_worksheets`, `get_used_range`, `get_worksheet_range` |
| OneNote | `search_note_pages`, `get_note_page`, `create_note_page` |
| Meeting transcripts | `list_online_meetings`, `list_meeting_transcripts`, `get_meeting_transcript_content` |

## Shared mailboxes

`list_shared_mailbox_emails`, `search_shared_mailbox_emails`, and `list_shared_calendar_events` read someone else's mailbox or calendar if the user already has access. They only read. Their IDs don't work with the regular mail and calendar tools.
