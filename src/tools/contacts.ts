import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { coerceStringArray } from '../coerce.js';
import { requireConfirmation } from '../confirm.js';
import { type ToolContext, type ToolResult, clampLimit, formatQueryResult, jsonResult, textResult } from './context.js';

export function getContactToolDefinitions(): any[] {
  return [
    {
      name: 'list_contacts',
      description: 'List contacts from the address book. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          limit: {
            type: 'number',
            description: 'Maximum number of contacts to return (default: 50)',
            default: 50,
          },
        },
      },
    },
    {
      name: 'get_contact',
      description: 'Get a specific contact by ID',
      inputSchema: {
        type: 'object',
        properties: {
          contactId: {
            type: 'string',
            description: 'ID of the contact to retrieve',
          },
        },
        required: ['contactId'],
      },
    },
    {
      name: 'search_contacts',
      description: 'Search contacts by name or email. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: 'Search query string',
          },
          limit: {
            type: 'number',
            description: 'Maximum number of results (default: 20)',
            default: 20,
          },
        },
        required: ['query'],
      },
    },
    {
      name: 'create_contact',
      description: 'Create a new contact in the address book. Requires a name or at least one email address. Requires an API token with read-write contacts scope.',
      inputSchema: {
        type: 'object',
        properties: {
          name: {
            type: 'object',
            description: 'Structured name; provide full and/or given/surname',
            properties: {
              given: { type: 'string' },
              surname: { type: 'string' },
              full: { type: 'string', description: 'Full display name' },
            },
          },
          emails: {
            type: 'array',
            description: 'Email addresses (replaces ALL existing emails on update; [] clears)',
            items: {
              type: 'object',
              properties: {
                address: { type: 'string' },
                label: { type: 'string', description: 'Optional label, e.g. work / home' },
              },
              required: ['address'],
            },
          },
          phones: {
            type: 'array',
            description: 'Phone numbers (replaces ALL existing phones on update)',
            items: {
              type: 'object',
              properties: {
                number: { type: 'string' },
                label: { type: 'string' },
              },
              required: ['number'],
            },
          },
          addresses: {
            type: 'array',
            description: 'Postal addresses, as free-form text or separate parts (replaces ALL existing on update)',
            items: {
              type: 'object',
              properties: {
                full: { type: 'string', description: 'Full address as one string; or use the separate parts below' },
                street: { type: 'string' },
                locality: { type: 'string', description: 'City' },
                region: { type: 'string', description: 'State or province' },
                postcode: { type: 'string' },
                country: { type: 'string' },
                countryCode: { type: 'string', description: 'ISO 3166-1, e.g. US' },
                label: { type: 'string' },
              },
            },
          },
          notes: { type: 'string', description: 'Free-form note (replaces the existing note on update)' },
          company: { type: 'string', description: 'Company or organization name' },
          birthday: { type: 'string', description: 'Birthday, YYYY-MM-DD' },
          addressBookId: { type: 'string', description: 'Target address book id (default book when omitted)' },
        },
      },
    },
    {
      name: 'update_contact',
      description: 'Update an existing contact. Each provided field WHOLLY REPLACES the stored value (e.g. emails: [] removes all emails) — unspecified fields are left untouched. Requires read-write contacts scope.',
      inputSchema: {
        type: 'object',
        properties: {
          contactId: { type: 'string', description: 'ID of the contact to update' },
          name: {
            type: 'object',
            description: 'Structured name; provide full and/or given/surname',
            properties: {
              given: { type: 'string' },
              surname: { type: 'string' },
              full: { type: 'string', description: 'Full display name' },
            },
          },
          emails: {
            type: 'array',
            description: 'Email addresses (replaces ALL existing emails on update; [] clears)',
            items: {
              type: 'object',
              properties: {
                address: { type: 'string' },
                label: { type: 'string', description: 'Optional label, e.g. work / home' },
              },
              required: ['address'],
            },
          },
          phones: {
            type: 'array',
            description: 'Phone numbers (replaces ALL existing phones on update; [] clears)',
            items: {
              type: 'object',
              properties: {
                number: { type: 'string' },
                label: { type: 'string' },
              },
              required: ['number'],
            },
          },
          addresses: {
            type: 'array',
            description: 'Postal addresses, as free-form text or separate parts (replaces ALL existing on update; [] clears)',
            items: {
              type: 'object',
              properties: {
                full: { type: 'string', description: 'Full address as one string; or use the separate parts below' },
                street: { type: 'string' },
                locality: { type: 'string', description: 'City' },
                region: { type: 'string', description: 'State or province' },
                postcode: { type: 'string' },
                country: { type: 'string' },
                countryCode: { type: 'string', description: 'ISO 3166-1, e.g. US' },
                label: { type: 'string' },
              },
            },
          },
          notes: { type: 'string', description: 'Free-form note (replaces the existing note on update; empty string clears)' },
          company: { type: 'string', description: 'Company or organization name (replaces ALL existing organizations; empty string clears)' },
          birthday: { type: 'string', description: 'Birthday, YYYY-MM-DD (replaces ALL stored anniversaries; empty string clears)' },
          expectState: { type: 'string', description: 'Optional JMAP state precondition (ifInState); update fails with stateMismatch if contacts changed since this state' },
        },
        required: ['contactId'],
      },
    },
    {
      name: 'delete_contact',
      description: 'Permanently delete a contact from the address book. This cannot be undone. Requires read-write contacts scope.',
      inputSchema: {
        type: 'object',
        properties: {
          contactId: { type: 'string', description: 'ID of the contact to delete' },
          expectState: { type: 'string', description: 'Optional JMAP state precondition (ifInState)' },
        },
        required: ['contactId'],
      },
    },
    {
      name: 'list_address_books',
      description: 'List all address books',
      inputSchema: { type: 'object', properties: {} },
    },
    {
      name: 'list_contact_groups',
      description: 'List contact groups with their members (contact uids)',
      inputSchema: {
        type: 'object',
        properties: { limit: { type: 'number', description: 'Maximum number of groups to return (default: 50)', default: 50 } },
      },
    },
    {
      name: 'create_contact_group',
      description: 'Create a contact group. Requires read-write contacts scope.',
      inputSchema: {
        type: 'object',
        properties: {
          name: { type: 'string', description: 'Name of the group' },
          memberUids: { type: 'array', items: { type: 'string' }, description: 'Initial members: the uid field of each contact, not its id' },
          addressBookId: { type: 'string', description: 'Target address book id (default book when omitted)' },
        },
        required: ['name'],
      },
    },
    ...(['add', 'remove'] as const).map((action) => ({
      name: action === 'add' ? 'add_contact_to_group' : 'remove_contact_from_group',
      description: action === 'add'
        ? 'Add contacts to a contact group. Requires read-write contacts scope.'
        : 'Remove contacts from a contact group; the contacts themselves are kept. Requires read-write contacts scope.',
      inputSchema: {
        type: 'object',
        properties: {
          groupId: { type: 'string', description: 'ID of the contact group' },
          contactUids: { type: 'array', items: { type: 'string' }, description: 'The uid field of each contact, not its id' },
        },
        required: ['groupId', 'contactUids'],
      },
    })),
  ];
}

export async function handleContactTool(name: string, args: any, ctx: ToolContext): Promise<ToolResult | null> {
  switch (name) {
    case 'list_contacts': {
      const { limit } = args as any;
      const contactsClient = ctx.getContactsClient();
      const result = await contactsClient.getContacts(clampLimit(limit, 50, 200));
      return textResult(formatQueryResult(result));
    }

    case 'get_contact': {
      const { contactId } = args as any;
      if (!contactId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'contactId is required');
      }
      const contactsClient = ctx.getContactsClient();
      const contact = await contactsClient.getContactById(contactId);
      return jsonResult(contact);
    }

    case 'search_contacts': {
      const { query, limit } = args as any;
      if (!query) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'query is required');
      }
      const contactsClient = ctx.getContactsClient();
      const result = await contactsClient.searchContacts(query, clampLimit(limit, 20, 100));
      return textResult(formatQueryResult(result));
    }

    case 'create_contact': {
      const { name: contactName, emails, phones, addresses, notes, company, birthday, addressBookId } = args as any;
      const contactsClient = ctx.getContactsClient();
      const contactId = await contactsClient.createContact({ name: contactName, emails, phones, addresses, notes, company, birthday, addressBookId });
      return textResult(`Contact created successfully. Contact ID: ${contactId}`);
    }

    case 'update_contact': {
      const { contactId, name: contactName, emails, phones, addresses, notes, company, birthday, expectState } = args as any;
      if (!contactId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'contactId is required');
      }
      const contactsClient = ctx.getContactsClient();
      await contactsClient.updateContact(contactId, { name: contactName, emails, phones, addresses, notes, company, birthday, expectState });
      return textResult(`Contact updated successfully. Contact ID: ${contactId}`);
    }

    case 'delete_contact': {
      const { contactId, expectState } = args as any;
      requireConfirmation(args?.confirm, 'delete this contact');
      if (!contactId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'contactId is required');
      }
      const contactsClient = ctx.getContactsClient();
      await contactsClient.deleteContact(contactId, expectState);
      return textResult(`Contact deleted. Contact ID: ${contactId}`);
    }

    case 'list_address_books':
      return jsonResult(await ctx.getContactsClient().getAddressBooks());

    case 'list_contact_groups':
      return textResult(formatQueryResult(await ctx.getContactsClient().getContactGroups(clampLimit(args?.limit, 50, 200))));

    case 'create_contact_group': {
      const { name: groupName, memberUids, addressBookId } = args ?? {};
      if (!groupName) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'name is required');
      }
      const groupId = await ctx.getContactsClient().createContactGroup({ name: groupName, memberUids: coerceStringArray(memberUids), addressBookId });
      return textResult(`Contact group created. Group ID: ${groupId}`);
    }

    case 'add_contact_to_group':
    case 'remove_contact_from_group': {
      const { groupId } = args ?? {};
      const uids = coerceStringArray(args?.contactUids);
      if (!groupId || !uids?.length) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'groupId and a non-empty contactUids are required');
      }
      const add = name === 'add_contact_to_group';
      await ctx.getContactsClient().setGroupMembership(groupId, uids, add);
      return textResult(`${add ? 'Added' : 'Removed'} ${uids.length} contact(s) ${add ? 'to' : 'from'} group ${groupId}`);
    }

    default:
      return null;
  }
}
