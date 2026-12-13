/**
 * The risk rating of every tool, in one place so the whole set can be reviewed together.
 *
 * A rating answers: how much harm could one call do if the assistant made it by mistake, or
 * because something it read (an email, a document, an alert written by an attacker) talked it
 * into it? It is judged on the worst plausible outcome, not the usual one: adding someone to a
 * distribution list is harmless, but the same tool can add them to a group that holds an
 * administrator role. The levels are defined in RISK_DESCRIPTIONS (src/types.ts).
 *
 * Every high and critical rating says why, because that is where the reason matters most and is
 * least obvious from the tool's name. The access class is a separate thing: it is what a person
 * ticks at sign-in, while the rating tells them and the assistant how careful to be.
 *
 * The rating changes nothing about what may be called: permissions.json and the features ticked
 * at sign-in decide that. It is shown to the person at sign-in, to the assistant with every tool,
 * in docs/TOOLS.md and in the audit log.
 */
import type { Risk, Tool, ToolSpec } from '../types.ts';

type Rating = Risk | readonly [Risk, string];

const SENDS = (what: string): readonly [Risk, string] => ['high', `Sends as you, at once, ${what}. It cannot be taken back.`];

export const RISK: Readonly<Record<string, Rating>> = {
  // --- Microsoft 365: mail ---------------------------------------------------
  mail_search: 'medium',
  mail_get_message: 'medium',
  mail_list_thread: 'medium',
  mail_get_attachment: 'medium',
  mail_list_folders: 'low',
  mail_list_categories: 'low',
  mail_list_rules: 'low',
  mail_get_automatic_replies: 'low',
  mail_create_draft: 'low',
  mail_create_reply_draft: 'low',
  mail_update_draft: 'low',
  mail_update_messages: 'medium',
  mail_restore_messages: 'medium',
  mail_create_folder: 'low',
  mail_create_category: 'low',
  mail_update_category: 'low',
  mail_create_rule: ['high', 'Keeps acting on every new message with nobody watching: it can quietly file away or mark as read mail you would want to see.'],
  mail_set_automatic_replies: [
    'high',
    'Replies on its own to everyone who writes to you, including people outside the organization when externalAudience allows, until it is turned off.',
  ],
  mail_send: SENDS('to any address inside or outside the organization'),
  mail_send_draft: SENDS('to whoever the draft is addressed to, inside or outside the organization'),
  mail_reply: SENDS('to the sender, or to everyone on the message'),
  mail_forward: SENDS('with the original attachments, to any address inside or outside the organization'),
  mail_trash_messages: 'medium',
  mail_trash_thread: 'medium',
  mail_delete_category: 'low',
  mail_delete_rule: 'medium',

  // --- Microsoft 365: calendar -----------------------------------------------
  calendar_list_events: 'medium',
  calendar_get_event: 'medium',
  calendar_list_calendars: 'low',
  calendar_find_meeting_times: 'low',
  calendar_get_schedule: 'low',
  calendar_create_event: ['high', 'Sends an invitation, as you and at once, to every attendee, inside or outside the organization.'],
  calendar_update_event: ['high', 'Sends an update, as you and at once, to every attendee of a meeting you organize, and can invite new people.'],
  calendar_respond_to_event: SENDS('to the organizer, with any comment, and the organizer may be outside the organization'),
  calendar_delete_event: ['high', 'Sends a cancellation to every attendee of a meeting you organize, which cannot be taken back.'],

  // --- Microsoft 365: files --------------------------------------------------
  files_search: 'medium',
  files_search_sites: 'low',
  files_list_drives: 'low',
  files_list_children: 'low',
  files_get_item: 'low',
  files_read: 'medium',
  files_upload: 'medium',
  files_create_upload_session: 'medium',
  files_compose: 'medium',
  files_update_content: 'medium',
  files_create_folder: 'low',
  files_move: 'medium',
  files_copy: 'medium',
  files_list_versions: 'low',
  files_read_version: 'medium',
  files_restore_version: 'medium',
  files_delete: ['high', 'Can remove a whole folder tree from a shared library, for everyone who works in it, until someone restores it from the recycle bin.'],

  // --- Microsoft 365: SharePoint sites -----------------------------------------
  sites_get_navigation: 'low',
  sites_add_navigation_link: 'medium',
  sites_update_navigation_link: 'medium',
  sites_move_navigation_link: 'medium',
  sites_remove_navigation_link: [
    'high',
    "Takes the link, and with includeChildren its sub links, off the site's menu for everyone who uses the site. Menu links have no recycle bin: they have to be added back by hand.",
  ],
  sites_list_lists: 'low',
  sites_get_list: 'low',
  sites_list_items: 'medium',
  sites_get_item: 'medium',
  sites_create_item: 'medium',
  sites_update_item: 'medium',
  sites_delete_item: ['high', 'Removes a row of shared data for everyone who works with the list; getting it back depends on the site\'s recycle bin.'],
  sites_create_list: 'medium',
  sites_add_column: 'medium',
  sites_list_pages: 'low',
  sites_get_page: 'medium',
  sites_create_page: 'medium',
  sites_update_page: 'medium',
  sites_publish_page: 'medium',
  sites_delete_page: [
    'high',
    "Takes a page away from everyone who uses the site, and breaks every link and menu entry that points to it, until someone restores it from the site's recycle bin.",
  ],
  sites_get_home_page: 'low',
  sites_set_home_page: 'medium',
  sites_list_recycle_bin: 'medium',
  sites_restore_from_recycle_bin: 'medium',

  // --- Microsoft 365: Teams --------------------------------------------------
  teams_list_teams: 'low',
  teams_list_channels: 'low',
  teams_list_channel_messages: 'medium',
  teams_list_chats: 'medium',
  teams_list_chat_messages: 'medium',
  teams_search_messages: 'medium',
  teams_create_chat: 'low',
  teams_send_chat_message: SENDS('to everyone in the chat'),
  teams_send_channel_message: SENDS('to everyone who can see the channel'),
  teams_reply_to_channel_message: SENDS('to everyone who can see the channel'),

  // --- Microsoft 365: people -------------------------------------------------
  profile_get_me: 'low',
  people_search: 'low',
  people_search_directory: 'low',
  people_get_user: 'low',

  // --- Admin: users ----------------------------------------------------------
  users_list: 'medium',
  users_get: 'medium',
  users_list_memberships: 'low',
  users_list_licenses: 'low',
  users_list_auth_methods: 'medium',
  users_list_devices: 'low',
  users_list_deleted: 'medium',
  users_create: ['high', 'Creates an account that can sign in, and hands its temporary password to the assistant.'],
  users_update: [
    'high',
    "Changes another person's profile and manager, and fields such as department can move them into or out of dynamic groups and the access those groups carry.",
  ],
  users_assign_licenses: ['high', 'Removing a licence cuts a person off from the services it covers, such as their mailbox or Teams.'],
  users_restore: ['high', 'Gives a deleted account back its sign-in, mailbox, files and group memberships, including whatever access they carried.'],
  users_delete: ['high', 'Cuts a person off from everything at once. An administrator can restore the account within 30 days; after that it is gone.'],
  users_revoke_sessions: 'medium',
  users_set_account_enabled: [
    'high',
    'Blocking stops a person signing in anywhere until an administrator lets them back; unblocking lets in an account that may have been blocked for a reason.',
  ],
  users_reset_password: ['critical', "Hands the assistant a working password for someone else's account, an administrator's included."],

  // --- Admin: groups ---------------------------------------------------------
  groups_list: 'low',
  groups_get: 'low',
  groups_list_members: 'low',
  groups_list_owners: 'low',
  groups_create: 'medium',
  groups_update: ['high', "Making a Microsoft 365 group public opens its conversations and files to the whole organization."],
  groups_add_members: [
    'critical',
    'Gives whatever the group grants: app access, licences, shared files, exclusion from conditional access policies or, for role-assignable groups, administrator roles.',
  ],
  groups_remove_members: [
    'high',
    'Takes away whatever the group grants, and taking someone out of a group a policy applies to takes them out of that policy too.',
  ],
  groups_delete: [
    'critical',
    'A security group is gone at once and for good, with every access and policy that referred to it; a Microsoft 365 group takes its team, mailbox and site with it.',
  ],

  // --- Admin: roles ----------------------------------------------------------
  roles_list_definitions: 'low',
  roles_list_assignments: 'medium',
  roles_list_eligible: 'medium',
  roles_assign: ['critical', 'Grants standing administrator power, active at once.'],
  roles_remove_assignment: ['high', 'Takes administrator power away at once, possibly from the people who need it to respond to an incident.'],

  // --- Admin: tenant ---------------------------------------------------------
  tenant_get_organization: 'low',
  tenant_list_domains: 'low',
  tenant_list_licenses: 'low',

  // --- Admin: directory devices ----------------------------------------------
  devices_list: 'low',
  devices_get: 'low',
  devices_list_users: 'low',
  devices_set_enabled: [
    'high',
    'A disabled device can no longer be used to sign in or to meet device-based conditional access, which can lock its user out.',
  ],
  devices_delete: ['critical', 'Cannot be undone, and the BitLocker recovery keys stored with the device are lost with it.'],

  // --- Admin: Intune ---------------------------------------------------------
  intune_list_devices: 'low',
  intune_get_device: 'low',
  intune_list_compliance_policies: 'low',
  intune_list_configuration_profiles: 'low',
  intune_get_compliance_summary: 'low',
  intune_list_apps: 'low',
  intune_list_detected_apps: 'low',
  intune_sync_device: 'low',
  intune_reboot_device: 'medium',
  intune_lock_device: 'medium',
  intune_retire_device: ['high', 'Removes company data, apps and management from the device, and cannot be undone.'],
  intune_wipe_device: ['critical', 'Erases everything on the device, company and personal data alike, beyond recovery.'],

  // --- Admin: applications ---------------------------------------------------
  apps_list_applications: 'low',
  apps_get_application: 'low',
  apps_list_service_principals: 'low',
  apps_get_service_principal: 'low',
  apps_list_permission_grants: 'medium',
  apps_list_app_role_assignments: 'low',

  // --- Admin: identity policies ----------------------------------------------
  policies_list_conditional_access: 'medium',
  policies_get_conditional_access: 'medium',
  policies_list_named_locations: 'medium',
  policies_get_authorization_policy: 'low',
  policies_get_auth_methods_policy: 'low',
  policies_get_security_defaults: 'low',

  // --- Admin: logs -----------------------------------------------------------
  audit_list_sign_ins: 'medium',
  audit_list_directory_audits: 'medium',

  // --- Admin: security -------------------------------------------------------
  security_list_alerts: 'medium',
  security_get_alert: 'medium',
  security_list_incidents: 'medium',
  security_get_incident: 'medium',
  security_list_risky_users: 'medium',
  security_list_risk_detections: 'medium',
  security_get_secure_score: 'low',
  security_run_hunting_query: 'medium',
  security_update_alert: [
    'high',
    'Closing an alert or calling it a false positive can hide a real attack from whoever watches the alerts, and alert evidence can be written by an attacker to ask for exactly that.',
  ],
  security_update_incident: [
    'high',
    'Closing an incident or calling it a false positive can hide a real attack from whoever watches the incidents, and its evidence can be written by an attacker to ask for exactly that.',
  ],
  security_confirm_users_compromised: ['high', 'Sets the users\' risk to high, so risk-based policies block them or force a password change.'],
  security_dismiss_user_risk: [
    'critical',
    'Switches off risk-based protection for these accounts; if the risk was real, that lets back in whoever compromised them.',
  ],

  // --- Admin: service health and reports -------------------------------------
  service_list_health: 'low',
  service_list_issues: 'low',
  service_list_messages: 'low',
  reports_get_usage: 'medium',
  reports_list_mfa_registration: 'medium',

  // --- Admin: generic read ---------------------------------------------------
  graph_get: 'medium',
};

/** Attaches a tool's rating. A tool without one is a mistake in this file, and stops the server and the deploy. */
export function rate(spec: ToolSpec): Tool {
  const rating = RISK[spec.name];
  if (!rating) throw new Error(`tool "${spec.name}" has no risk rating in src/catalog/risk.ts`);
  const [risk, riskNote] = typeof rating === 'string' ? [rating, undefined] : rating;
  return { ...spec, risk, ...(riskNote ? { riskNote } : {}) };
}
