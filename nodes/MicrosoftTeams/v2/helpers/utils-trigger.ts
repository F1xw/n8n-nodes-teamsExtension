import type { IHookFunctions, ILoadOptionsFunctions, IWebhookFunctions } from 'n8n-workflow';
import { NodeApiError } from 'n8n-workflow';

import type { CreateSubscriptionBody, SubscriptionResponse, WebhookNotification } from './types';
import { microsoftApiRequest, microsoftApiRequestAllItems } from '../transport';

/**
 * Target subscription lifetime, in minutes.
 *
 * NOTE: This is ~16.8 hours, NOT 7 days (7 days would be 10080 minutes). This value is
 * intentionally well under the Graph maximum for Teams meeting resources (e.g.
 * `getAllTranscripts`), which reject longer expirations. Because Graph requires the
 * subscription to be renewed *before* it expires, the renewal cadence must be shorter than
 * this lifetime — see `renewSubscription` / `handleLifecycleNotification`.
 */
const SUBSCRIPTION_LIFETIME_MINUTES = 1008;

/** Subscriptions expiring within this window are treated as "not valid" and get recreated. */
const EXPIRATION_THRESHOLD_MS = 5 * 60 * 1000;

/** Returns the ISO expiration timestamp to request for a new/renewed subscription. */
function getExpirationDateTime(): string {
	return new Date(Date.now() + SUBSCRIPTION_LIFETIME_MINUTES * 60 * 1000).toISOString();
}

/**
 * Creates a Graph API subscription for the webhook.
 */
export async function createSubscription(
	this: IHookFunctions | IWebhookFunctions,
	notificationUrl: string,
	resource: string,
): Promise<SubscriptionResponse> {
	const expirationDateTime = getExpirationDateTime();

	const body: CreateSubscriptionBody = {
		changeType: 'created',
		notificationUrl,
		resource,
		expirationDateTime,
		clientState: 'n8n-webhook-secret',
	};

	// For Teams resources, the lifecycle notification URL is required when the expiration is
	// more than 1 hour out. It is how Graph proactively tells us to reauthorize/renew before
	// the subscription expires, so we always set it (our lifetime is always > 1 hour).
	body.lifecycleNotificationUrl = notificationUrl;

	try {
		const subscription = await microsoftApiRequest.call(this, 'POST', '/subscriptions', body);
		return subscription as SubscriptionResponse;
	} catch (error: any) {
		throw new NodeApiError(this.getNode(), {
			message: 'Failed to create subscription',
			description: error.message || 'Could not create Graph API subscription',
		});
	}
}

/**
 * Idempotently ensures a valid subscription exists for each required resource path.
 *
 * Existing subscriptions for this webhook URL that are still comfortably valid are reused;
 * missing or near-expiry ones are (re)created. Returns the list of subscription IDs that now
 * back this webhook. Safe to call repeatedly (activation, recreate-on-removal, self-heal).
 */
export async function ensureSubscriptions(
	this: IHookFunctions | IWebhookFunctions,
	notificationUrl: string,
	resourcePaths: string[],
): Promise<string[]> {
	const existing = (await microsoftApiRequestAllItems.call(
		this as unknown as ILoadOptionsFunctions,
		'value',
		'GET',
		'/subscriptions',
		undefined,
		{},
		false,
	)) as SubscriptionResponse[];

	const now = Date.now();
	const ids: string[] = [];

	for (const resource of resourcePaths) {
		const match = existing.find(
			(sub) =>
				sub.notificationUrl === notificationUrl &&
				sub.resource === resource &&
				new Date(sub.expirationDateTime).getTime() - now > EXPIRATION_THRESHOLD_MS,
		);

		if (match) {
			ids.push(match.id);
		} else {
			const subscription = await createSubscription.call(this, notificationUrl, resource);
			ids.push(subscription.id);
		}
	}

	return ids;
}

/**
 * Gets the resource path(s) for the Graph API subscription based on the event type.
 */
export async function getResourcePath(
	this: IHookFunctions | IWebhookFunctions,
	event: string,
): Promise<string | string[]> {
	const watchAll = this.getNodeParameter('watchAllMeetings', false) as boolean;

	switch (event) {
		case 'newTranscript':
			if (watchAll) {
				// Watch all transcripts across the tenant
				return 'communications/onlineMeetings/getAllTranscripts';
			} else {
				// Watch transcripts for a specific meeting
				const meetingId = this.getNodeParameter('meetingId', '') as string;

				if (!meetingId) {
					throw new NodeApiError(this.getNode(), {
						message: 'Meeting ID is required',
						description: 'Please provide a meeting ID or enable "Watch All Meetings"',
					});
				}
				return `communications/onlineMeetings/${meetingId}/transcripts`;
			}

		case 'newUserTranscript':
			// Watch transcripts for meetings organized by a specific user
			const userId = this.getNodeParameter('userId.value', '') as string;
			if (!userId) {
				throw new NodeApiError(this.getNode(), {
					message: 'User ID is required',
					description: 'Please provide a user ID',
				});
			}
			return `users/${userId}/onlineMeetings/getAllTranscripts`;

		default:
			throw new NodeApiError(this.getNode(), {
				message: 'Invalid event type',
				description: `Event type "${event}" is not supported`,
			});
	}
}

/**
 * Checks if a notification is a lifecycle notification (subscription management)
 * rather than a change notification (actual data change).
 */
export function isLifecycleNotification(notification: WebhookNotification): boolean {
	// Lifecycle notifications have one of these characteristics:
	// 1. Has a lifecycleEvent property
	// 2. Resource starts with "Subscriptions/"
	// 3. ResourceData has @odata.type of "#microsoft.graph.subscription"

	if (notification.lifecycleEvent) {
		return true;
	}

	if (notification.resource?.startsWith('Subscriptions/')) {
		return true;
	}

	if (notification.resourceData?.['@odata.type'] === '#microsoft.graph.subscription') {
		return true;
	}

	return false;
}

/**
 * Renews a subscription by extending its expiration time.
 *
 * Throws on failure so the caller can decide how to recover (e.g. recreate). Do NOT swallow
 * the error here — a silently-failed renewal means the subscription expires and the webhook
 * stops receiving events permanently.
 */
export async function renewSubscription(
	this: IWebhookFunctions,
	subscriptionId: string,
): Promise<SubscriptionResponse> {
	const body = {
		expirationDateTime: getExpirationDateTime(),
	};

	const subscription = await microsoftApiRequest.call(
		this,
		'PATCH',
		`/subscriptions/${subscriptionId}`,
		body,
	);

	console.log(
		`Successfully renewed subscription ${subscriptionId} until ${body.expirationDateTime}`,
	);

	return subscription as SubscriptionResponse;
}

/**
 * Reauthorizes a subscription in response to a `reauthorizationRequired` lifecycle event.
 * Returns 204 No Content on success. Throws on failure.
 */
export async function reauthorizeSubscription(
	this: IWebhookFunctions,
	subscriptionId: string,
): Promise<void> {
	await microsoftApiRequest.call(this, 'POST', `/subscriptions/${subscriptionId}/reauthorize`);

	console.log(`Successfully reauthorized subscription ${subscriptionId}`);
}

/**
 * Recreates all subscriptions backing this webhook and updates the stored IDs in static data.
 * Used to self-heal when a subscription is removed or can no longer be renewed.
 */
export async function recreateSubscriptions(
	this: IWebhookFunctions,
	notificationUrl: string,
): Promise<string[]> {
	const event = this.getNodeParameter('event', 0) as string;
	const resourcePaths = await getResourcePath.call(this, event);
	const paths = Array.isArray(resourcePaths) ? resourcePaths : [resourcePaths];

	const ids = await ensureSubscriptions.call(this, notificationUrl, paths);

	const webhookData = this.getWorkflowStaticData('node');
	webhookData.subscriptionIds = ids;

	return ids;
}

/**
 * Handles a single lifecycle notification, taking the correct action for each event type.
 *
 * Microsoft Graph defines three lifecycle events (see change-notifications-lifecycle-events):
 *  - `reauthorizationRequired`: the subscription must be reauthorized before it expires. We
 *    reauthorize and then extend the expiration; if either fails we recreate the subscription.
 *  - `subscriptionRemoved`: the subscription is already gone — PATCH cannot revive it, so we
 *    must create a new one.
 *  - `missed`: some change notifications were dropped. We log it; the subscription itself is
 *    still healthy. (Re-querying the resource for the missed changes is out of scope here.)
 */
export async function handleLifecycleNotification(
	this: IWebhookFunctions,
	notification: WebhookNotification,
	notificationUrl: string,
): Promise<void> {
	const { subscriptionId, lifecycleEvent } = notification;

	switch (lifecycleEvent) {
		case 'reauthorizationRequired':
			try {
				await reauthorizeSubscription.call(this, subscriptionId);
				await renewSubscription.call(this, subscriptionId);
			} catch (error: any) {
				console.error(
					`Reauthorize/renew failed for subscription ${subscriptionId}, recreating:`,
					error.message,
				);
				await recreateSubscriptions.call(this, notificationUrl);
			}
			break;

		case 'subscriptionRemoved':
			console.log(`Subscription ${subscriptionId} was removed, recreating`);
			await recreateSubscriptions.call(this, notificationUrl);
			break;

		case 'missed':
			// The subscription is still valid; some notifications were dropped upstream.
			console.warn(`Missed change notifications for subscription ${subscriptionId}`);
			break;

		default:
			// Unknown/legacy lifecycle event — attempt a renewal, fall back to recreate.
			try {
				await renewSubscription.call(this, subscriptionId);
			} catch (error: any) {
				console.error(
					`Renewal failed for subscription ${subscriptionId}, recreating:`,
					error.message,
				);
				await recreateSubscriptions.call(this, notificationUrl);
			}
			break;
	}
}
