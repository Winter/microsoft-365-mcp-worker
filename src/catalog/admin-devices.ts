/** Devices as the signed-in administrator: the Entra ID device directory and Intune. */
import type { Graph } from '../graph.ts';
import { ArgumentError } from '../schema.ts';
import type { ToolSpec } from '../types.ts';
import { done, flag, getTool, id, listTool, p, text } from './helpers.ts';

type Definition = Omit<ToolSpec, 'profile' | 'category'>;
const admin = (category: string, tools: Definition[]): ToolSpec[] => tools.map((tool) => ({ ...tool, profile: 'admin', category }));

const device = id('Directory (object) id of the device, from devices_list. Not its deviceId.');
const managedDevice = id('Intune id of the managed device, from intune_list_devices.');

const DEVICE = [
  'id', 'deviceId', 'displayName', 'operatingSystem', 'operatingSystemVersion', 'accountEnabled', 'trustType', 'isCompliant', 'isManaged',
  'approximateLastSignInDateTime', 'registrationDateTime',
];
const MANAGED = [
  'id', 'deviceName', 'userPrincipalName', 'operatingSystem', 'osVersion', 'complianceState', 'managementAgent', 'managedDeviceOwnerType', 'lastSyncDateTime',
  'enrolledDateTime', 'manufacturer', 'model', 'serialNumber', 'isEncrypted', 'azureADDeviceId',
];

export const deviceAdminTools: ToolSpec[] = [
  listTool({
    name: 'devices_list',
    category: 'devices',
    title: 'List or search directory devices',
    description: 'Devices registered or joined in Entra ID. For Intune inventory and compliance detail use intune_list_devices.',
    path: '/devices',
    scopes: ['Device.Read.All'],
    select: DEVICE,
    searchIn: ['displayName'],
    advanced: true,
    filterHelp: "E.g. operatingSystem eq 'Windows', accountEnabled eq false, isCompliant eq false, trustType eq 'AzureAd', approximateLastSignInDateTime le 2026-01-01T00:00:00Z.",
    keywords: ['computers', 'laptops', 'entra joined', 'hybrid joined', 'registered', 'stale devices', 'azure ad'],
  }),
  getTool({
    name: 'devices_get',
    category: 'devices',
    title: 'Show a directory device',
    description: 'One Entra ID device in detail.',
    idName: 'device',
    idDescription: 'Directory (object) id of the device.',
    path: (value) => p`/devices/${value}`,
    scopes: ['Device.Read.All'],
    select: [...DEVICE, 'manufacturer', 'model', 'profileType', 'deviceOwnership', 'enrollmentType', 'managementType', 'onPremisesSyncEnabled', 'physicalIds'],
  }),
  ...admin('devices', [
    {
      name: 'devices_list_users',
      access: 'read',
      title: 'List who uses a device',
      description: 'The registered owners and users of an Entra ID device.',
      input: { device },
      required: ['device'],
      scopes: ['Device.Read.All', 'User.Read.All'],
      keywords: ['owner', 'registered user', 'whose device'],
      async run(graph, a) {
        const select = { $select: 'id,displayName,userPrincipalName,mail' };
        const [owners, users] = await Promise.all([
          graph.list({ path: p`/devices/${a.device}/registeredOwners`, query: select }),
          graph.list({ path: p`/devices/${a.device}/registeredUsers`, query: select }),
        ]);
        return { json: { owners: owners.value, users: users.value } };
      },
    },
    {
      name: 'devices_set_enabled',
      access: 'execute',
      title: 'Enable or disable a directory device',
      description: 'Disabling a device stops it from being used to sign in or to satisfy device-based conditional access, until it is enabled again.',
      input: { device, enabled: flag('false disables the device, true enables it.') },
      required: ['device', 'enabled'],
      scopes: ['Directory.AccessAsUser.All'],
      keywords: ['block device', 'disable', 'lost', 'stolen'],
      async run(graph, a) {
        await graph.json({ method: 'PATCH', path: p`/devices/${a.device}`, body: { accountEnabled: a.enabled } });
        return done(a.enabled ? 'Device enabled.' : 'Device disabled.');
      },
    },
    {
      name: 'devices_delete',
      access: 'delete',
      title: 'Delete a directory device',
      description: 'Removes a device from Entra ID. It must be registered or joined again before it can be used; BitLocker keys stored with it are lost. Meant for stale devices.',
      input: { device, confirmDisplayName: text('The device\'s display name, exactly, as a check that this is the right one.', 256) },
      required: ['device', 'confirmDisplayName'],
      scopes: ['Directory.AccessAsUser.All'],
      keywords: ['remove device', 'stale', 'cleanup'],
      async run(graph, a) {
        const found = await graph.json({ path: p`/devices/${a.device}`, query: { $select: 'id,displayName' } });
        if (found.displayName !== a.confirmDisplayName) throw new ArgumentError(`"confirmDisplayName" does not match: that device is called "${found.displayName}". Nothing was deleted.`);
        await graph.json({ method: 'DELETE', path: p`/devices/${a.device}` });
        return done('Device deleted.');
      },
    },
  ]),
];

// --- Intune -----------------------------------------------------------------

const ACT = ['DeviceManagementManagedDevices.PrivilegedOperations.All'];

/** Refuses a destructive device action unless the caller names the device it means. */
async function confirmed(graph: Graph, a: { managedDevice: string; confirmDeviceName: string }): Promise<void> {
  const found = await graph.json({ path: p`/deviceManagement/managedDevices/${a.managedDevice}`, query: { $select: 'id,deviceName' } });
  if (found.deviceName !== a.confirmDeviceName) throw new ArgumentError(`"confirmDeviceName" does not match: that device is called "${found.deviceName}". Nothing was done.`);
}

const confirmDeviceName = text('The device\'s name, exactly, as a check that this is the right one.', 256);

export const intuneAdminTools: ToolSpec[] = [
  listTool({
    name: 'intune_list_devices',
    category: 'intune',
    title: 'List Intune devices',
    description: 'Devices managed by Intune, with owner, operating system, compliance and last check-in.',
    path: '/deviceManagement/managedDevices',
    scopes: ['DeviceManagementManagedDevices.Read.All'],
    select: MANAGED,
    filterHelp:
      "E.g. complianceState eq 'noncompliant', operatingSystem eq 'iOS', userPrincipalName eq 'a@contoso.com', contains(deviceName,'LAPTOP'), lastSyncDateTime le 2026-01-01T00:00:00Z, isEncrypted eq false.",
    keywords: ['mdm', 'endpoint manager', 'managed devices', 'compliance', 'noncompliant', 'inventory', 'phones', 'laptops', 'serial number'],
  }),
  getTool({
    name: 'intune_get_device',
    category: 'intune',
    title: 'Show an Intune device',
    description: 'One managed device in detail: hardware, storage, encryption, compliance, enrolment and the last action sent to it.',
    idName: 'managedDevice',
    idDescription: 'Intune id of the managed device.',
    path: (value) => p`/deviceManagement/managedDevices/${value}`,
    scopes: ['DeviceManagementManagedDevices.Read.All'],
    select: [
      ...MANAGED, 'userDisplayName', 'emailAddress', 'deviceEnrollmentType', 'deviceRegistrationState', 'managementState', 'jailBroken', 'totalStorageSpaceInBytes',
      'freeStorageSpaceInBytes', 'imei', 'wiFiMacAddress', 'complianceGracePeriodExpirationDateTime', 'deviceActionResults', 'deviceCategoryDisplayName', 'isSupervised',
    ],
  }),
  listTool({
    name: 'intune_list_compliance_policies',
    category: 'intune',
    title: 'List compliance policies',
    description: 'The Intune device compliance policies, with what each requires.',
    path: '/deviceManagement/deviceCompliancePolicies',
    scopes: ['DeviceManagementConfiguration.Read.All'],
    keywords: ['mdm', 'compliance rules', 'requirements'],
  }),
  listTool({
    name: 'intune_list_configuration_profiles',
    category: 'intune',
    title: 'List configuration profiles',
    description: 'The Intune device configuration profiles (the classic kind; settings-catalog policies are at /deviceManagement/configurationPolicies in the beta API, reachable with graph_get).',
    path: '/deviceManagement/deviceConfigurations',
    scopes: ['DeviceManagementConfiguration.Read.All'],
    select: ['id', 'displayName', 'description', 'createdDateTime', 'lastModifiedDateTime', 'version'],
    keywords: ['mdm', 'device configuration', 'policies', 'settings'],
  }),
  ...admin('intune', [
    {
      name: 'intune_get_compliance_summary',
      access: 'read',
      title: 'Show the compliance summary',
      description: 'How many Intune devices are compliant, non-compliant, in grace period, in error or unknown.',
      input: {},
      scopes: ['DeviceManagementConfiguration.Read.All'],
      keywords: ['mdm', 'compliance overview', 'counts', 'dashboard'],
      async run(graph) {
        return { json: await graph.json({ path: '/deviceManagement/deviceCompliancePolicyDeviceStateSummary' }) };
      },
    },
  ]),
  listTool({
    name: 'intune_list_apps',
    category: 'intune',
    title: 'List Intune apps',
    description: 'The apps Intune deploys or makes available.',
    path: '/deviceAppManagement/mobileApps',
    scopes: ['DeviceManagementApps.Read.All'],
    select: ['id', 'displayName', 'publisher', 'publishingState', 'createdDateTime', 'lastModifiedDateTime', 'isFeatured'],
    filterHelp: "E.g. contains(displayName,'Office'), isof('microsoft.graph.win32LobApp').",
    keywords: ['mdm', 'software deployment', 'managed apps', 'company portal'],
  }),
  listTool({
    name: 'intune_list_detected_apps',
    category: 'intune',
    title: 'List software found on devices',
    description: 'Software Intune has discovered on managed devices, with how many devices have each.',
    path: '/deviceManagement/detectedApps',
    scopes: ['DeviceManagementManagedDevices.Read.All'],
    select: ['id', 'displayName', 'version', 'deviceCount', 'platform', 'publisher'],
    filterHelp: "E.g. contains(displayName,'Chrome').",
    keywords: ['software inventory', 'installed applications', 'discovered apps'],
  }),
  ...admin('intune', [
    {
      name: 'intune_sync_device',
      access: 'execute',
      title: 'Ask a device to check in',
      description: 'Tells a managed device to sync with Intune now, picking up policies and reporting its state. Harmless.',
      input: { managedDevice },
      required: ['managedDevice'],
      scopes: ACT,
      keywords: ['mdm', 'check in', 'refresh policy'],
      async run(graph, a) {
        await graph.json({ method: 'POST', path: p`/deviceManagement/managedDevices/${a.managedDevice}/syncDevice` });
        return done('Sync requested. The device checks in when it is next online.');
      },
    },
    {
      name: 'intune_reboot_device',
      access: 'execute',
      title: 'Restart a device',
      description: 'Restarts a managed device. The person using it gets little or no warning and may lose unsaved work.',
      input: { managedDevice },
      required: ['managedDevice'],
      scopes: ACT,
      keywords: ['mdm', 'restart', 'reboot'],
      async run(graph, a) {
        await graph.json({ method: 'POST', path: p`/deviceManagement/managedDevices/${a.managedDevice}/rebootNow` });
        return done('Restart requested.');
      },
    },
    {
      name: 'intune_lock_device',
      access: 'execute',
      title: 'Lock a device',
      description: 'Locks a managed device remotely, so its passcode is needed to use it. For a lost or stolen phone, tablet or Mac; Windows PCs do not support it.',
      input: { managedDevice },
      required: ['managedDevice'],
      scopes: ACT,
      keywords: ['mdm', 'remote lock', 'lost', 'stolen'],
      async run(graph, a) {
        await graph.json({ method: 'POST', path: p`/deviceManagement/managedDevices/${a.managedDevice}/remoteLock` });
        return done('Lock requested.');
      },
    },
    {
      name: 'intune_retire_device',
      access: 'execute',
      title: 'Retire a device',
      description: 'Removes company data, apps and management from a device and leaves personal data alone. The device must be enrolled again to be managed. Cannot be undone.',
      input: { managedDevice, confirmDeviceName },
      required: ['managedDevice', 'confirmDeviceName'],
      scopes: ACT,
      keywords: ['mdm', 'unenroll', 'remove company data', 'offboard', 'byod'],
      async run(graph, a) {
        await confirmed(graph, a);
        await graph.json({ method: 'POST', path: p`/deviceManagement/managedDevices/${a.managedDevice}/retire` });
        return done('Retire requested. It happens when the device is next online.');
      },
    },
    {
      name: 'intune_wipe_device',
      access: 'execute',
      title: 'Wipe a device',
      description: 'Resets a managed device to factory settings, erasing everything on it: company and personal data alike. Cannot be undone or cancelled once the device receives it.',
      input: { managedDevice, confirmDeviceName, keepEnrollmentData: flag('Windows: keep the enrolment state and the user account (default false).') },
      required: ['managedDevice', 'confirmDeviceName'],
      scopes: ACT,
      keywords: ['mdm', 'factory reset', 'erase', 'lost', 'stolen'],
      async run(graph, a) {
        await confirmed(graph, a);
        await graph.json({
          method: 'POST',
          path: p`/deviceManagement/managedDevices/${a.managedDevice}/wipe`,
          body: { keepEnrollmentData: a.keepEnrollmentData ?? false, keepUserData: false },
        });
        return done('Wipe requested. It happens when the device is next online.');
      },
    },
  ]),
];
