import { QueryTypes } from 'sequelize';
import { Sequelize } from 'sequelize-typescript';
import { memoizeByKey } from './lookup.helper';

interface StyleRow {
  MatID?: string | null;
  Style?: string | null;
}

/**
 * Fills the Style of Cat1&4 rows from CMW_StyleAutoFill, by the first letter of the material code
 * ('N/A' when that letter has none). Each letter is looked up once per call, not once per row.
 */
export const applyStyleAutoFillToRows = async <T extends StyleRow>(
  rows: T[],
  dbEIP: Sequelize | undefined,
): Promise<(T & { Style: string })[]> => {
  const findStyle = memoizeByKey(async (prefix) => {
    if (!prefix) return null;

    const records =
      (await dbEIP?.query<{ Style: string | null }>(
        `SELECT TOP 1 Style
          FROM CMW_StyleAutoFill
          WHERE PrefixOfMatCode = ?`,
        {
          replacements: [prefix],
          type: QueryTypes.SELECT,
        },
      )) ?? [];
    return records[0]?.Style ?? null;
  });

  return Promise.all(
    rows.map(async (item) => {
      const prefix = String(item.MatID ?? '')
        .trim()
        .charAt(0)
        .toUpperCase();
      return {
        ...item,
        Style: item.Style || ((await findStyle(prefix)) ?? 'N/A'),
      };
    }),
  );
};
