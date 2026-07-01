import { IOrgNode } from '../components/IOrgNode';

/**
 * Mock data service for local testing
 * Uses sample chart data instead of SharePoint API
 *
 * IMPORTANT: This file is ONLY for development/testing!
 * Remove or disable this when deploying to SharePoint.
 * See GUIDE.md for local testing details.
 */

/**
 * Builds an IOrgNode with sensible defaults for optional fields.
 */
const make = (
  id: number,
  nodeKey: string,
  parentNodeKey: string,
  name: string,
  description: string,
  sortOrder: number
): IOrgNode => {
  const handle = name.toLowerCase().replace(/[^a-z]+/g, '.');
  const slug = name.toLowerCase().replace(/[^a-z]+/g, '-');
  return {
    id,
    title: '',
    nodeKey,
    parentNodeKey,
    name,
    description,
    smallText: `${handle}@example.com`,
    url: `https://example.com/item/${slug}`,
    sortOrder,
    isVisible: true
  };
};

/**
 * Sample chart data — a simple 3-level structure:
 *
 *   - Level 0: root node
 *   - Level 1: three branches
 *   - Level 2: leaf nodes in compact 2-column boxes
 *
 * Uses the same flat NodeKey / ParentNodeKey shape as the SharePoint list.
 */
export const MOCK_ORG_DATA: IOrgNode[] = [
  make(1, 'TOP', '', 'Alex Morgan', 'Chief Executive Officer', 10),

  make(2, 'ENG', 'TOP', 'Priya Sharma', 'VP, Engineering', 10),
  make(3, 'PROD', 'TOP', 'Daniel Lee', 'VP, Product', 20),
  make(4, 'OPS', 'TOP', 'Maria Garcia', 'VP, Operations', 30),

  make(5, 'ENG1', 'ENG', 'Tom Baker', 'Engineering Lead', 10),
  make(6, 'ENG2', 'ENG', 'Sara Khan', 'Senior Engineer', 20),
  make(7, 'ENG3', 'ENG', 'Hannah Wright', 'Software Engineer', 30),

  make(8, 'PROD1', 'PROD', 'Emma Stone', 'Product Designer', 10),
  make(9, 'PROD2', 'PROD', 'Jack Taylor', 'Product Manager', 20),

  make(10, 'OPS1', 'OPS', 'Sophie Martin', 'HR Lead', 10),
  make(11, 'OPS2', 'OPS', 'Carlos Diaz', 'Finance Lead', 20)
];

export const simulateApiDelay = (ms: number = 500): Promise<void> => {
  return new Promise((resolve) => setTimeout(resolve, ms));
};

export const getMockOrgData = async (delay: number = 500): Promise<IOrgNode[]> => {
  await simulateApiDelay(delay);
  return [...MOCK_ORG_DATA];
};
