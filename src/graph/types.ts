/**
 * Microsoft Graph Planner Types
 */

export interface PlannerPlan {
  id: string;
  title: string;
  createdDateTime: string;
  owner: string;
  createdBy: IdentitySet;
  container: PlannerPlanContainer;
  "@odata.etag"?: string;
}

export interface PlannerPlanContainer {
  containerId: string;
  type: "group" | "roster" | "project" | "driveItem" | "user";
  url: string;
}

export interface PlannerPlanDetails {
  id: string;
  sharedWith: Record<string, boolean>;
  categoryDescriptions: PlannerCategoryDescriptions;
  "@odata.etag"?: string;
}

export interface PlannerCategoryDescriptions {
  category1?: string;
  category2?: string;
  category3?: string;
  category4?: string;
  category5?: string;
  category6?: string;
  category7?: string;
  category8?: string;
  category9?: string;
  category10?: string;
  category11?: string;
  category12?: string;
  category13?: string;
  category14?: string;
  category15?: string;
  category16?: string;
  category17?: string;
  category18?: string;
  category19?: string;
  category20?: string;
  category21?: string;
  category22?: string;
  category23?: string;
  category24?: string;
  category25?: string;
}

export interface PlannerTask {
  id: string;
  planId: string;
  bucketId: string;
  title: string;
  orderHint: string;
  assigneePriority: string;
  percentComplete: number;
  priority: number;
  startDateTime?: string;
  dueDateTime?: string;
  createdDateTime: string;
  completedDateTime?: string;
  completedBy?: IdentitySet;
  createdBy: IdentitySet;
  assignments: Record<string, PlannerAssignment>;
  appliedCategories: Record<string, boolean>;
  hasDescription: boolean;
  previewType: string;
  referenceCount: number;
  checklistItemCount: number;
  activeChecklistItemCount: number;
  conversationThreadId?: string;
  "@odata.etag"?: string;
}

export interface PlannerAssignment {
  assignedBy: IdentitySet;
  assignedDateTime: string;
  orderHint: string;
}

export interface PlannerTaskDetails {
  id: string;
  description: string;
  previewType: string;
  references: Record<string, PlannerExternalReference>;
  checklist: Record<string, PlannerChecklistItem>;
  "@odata.etag"?: string;
}

export interface PlannerExternalReference {
  alias: string;
  type: string;
  previewPriority: string;
  lastModifiedBy: IdentitySet;
  lastModifiedDateTime: string;
}

export interface PlannerChecklistItem {
  isChecked: boolean;
  title: string;
  orderHint: string;
  lastModifiedBy: IdentitySet;
  lastModifiedDateTime: string;
}

export interface PlannerBucket {
  id: string;
  planId: string;
  name: string;
  orderHint: string;
  "@odata.etag"?: string;
}

export interface IdentitySet {
  user?: Identity;
  application?: Identity;
  device?: Identity;
}

export interface Identity {
  id: string;
  displayName?: string;
}

export interface User {
  id: string;
  displayName: string;
  mail?: string;
  userPrincipalName: string;
}

export interface Group {
  id: string;
  displayName: string;
  description?: string;
  mail?: string;
  mailEnabled: boolean;
  securityEnabled: boolean;
}

export interface GraphCollection<T> {
  value: T[];
  "@odata.nextLink"?: string;
  "@odata.count"?: number;
}

// Input types for creating/updating

export interface CreatePlanInput {
  title: string;
  container: {
    url: string;
  };
}

export interface UpdatePlanInput {
  title?: string;
}

export interface CreateTaskInput {
  planId: string;
  title: string;
  bucketId?: string;
  assignments?: Record<string, { "@odata.type": string; orderHint: string }>;
  priority?: number;
  startDateTime?: string;
  dueDateTime?: string;
  appliedCategories?: Record<string, boolean>;
}

export interface UpdateTaskInput {
  title?: string;
  bucketId?: string;
  percentComplete?: number;
  priority?: number;
  startDateTime?: string | null;
  dueDateTime?: string | null;
  assignments?: Record<string, { "@odata.type": string; orderHint: string } | null>;
  appliedCategories?: Record<string, boolean>;
}

export interface UpdateTaskDetailsInput {
  description?: string;
  checklist?: Record<string, PlannerChecklistItem | null>;
  references?: Record<string, PlannerExternalReference | null>;
}

export interface CreateBucketInput {
  planId: string;
  name: string;
  orderHint?: string;
}

export interface UpdateBucketInput {
  name?: string;
  orderHint?: string;
}
