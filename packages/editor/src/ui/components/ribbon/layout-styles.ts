import { css } from "@microsoft/fast-element";

export const ribbonLayoutStyles = css`
  .rb-col {
    display: flex;
    flex-direction: column;
    gap: 2px;
  }
  .rb-row {
    display: flex;
    flex-direction: row;
    align-items: center;
    gap: 2px;
    flex-wrap: wrap;
  }
  .rb-grid {
    display: grid;
    grid-template-rows: repeat(3, auto);
    grid-auto-flow: column;
    gap: 2px;
    align-content: start;
  }
  .rb-grid[data-columns] {
    grid-template-rows: none;
    grid-template-columns: repeat(var(--rb-grid-cols, 2), minmax(0, max-content));
    grid-auto-flow: row;
  }
  .rb-grid[data-columns] > * {
    justify-self: start;
  }
  .rb-vsep {
    width: 1px;
    align-self: stretch;
    background: var(--docen-color-divider, #e1e1e1);
    margin: 0 2px;
  }
`;
