import { describe, it, expect } from 'vitest';
import { englishToSql, cleanQuestion, type SqlSchemaTable } from '../textToSql';
import {
  BIRD_CONCEPTS,
  matchBirdSuperlative
} from '../birdKnowledge';
import { conceptsOfName, SYNONYMS } from '../analyst/frame';

describe('BIRD Training & Text-to-SQL System', () => {
  const movieSchema: SqlSchemaTable[] = [
    {
      name: 'movies',
      columns: [
        { name: 'movie_id', type: 'integer' },
        { name: 'movie_title', type: 'text' },
        { name: 'movie_release_year', type: 'integer' },
        { name: 'movie_popularity', type: 'DOUBLE' },
        { name: 'director_name', type: 'text' },
      ],
    },
    {
      name: 'ratings',
      columns: [
        { name: 'rating_id', type: 'integer' },
        { name: 'movie_id', type: 'integer' },
        { name: 'user_id', type: 'integer' },
        { name: 'rating_score', type: 'DOUBLE' },
        { name: 'user_subscriber', type: 'integer' },
      ],
    },
  ];

  it('correctly maps domain concepts learned from BIRD', () => {
    expect(BIRD_CONCEPTS.length).toBeGreaterThan(20);
    expect(BIRD_CONCEPTS.some(c => c.id === 'movie')).toBe(true);
    expect(BIRD_CONCEPTS.some(c => c.id === 'director')).toBe(true);
    expect(BIRD_CONCEPTS.some(c => c.id === 'popularity')).toBe(true);

    const movieConcepts = conceptsOfName('movie_title');
    expect(movieConcepts).toContain('movie');

    const directorConcepts = conceptsOfName('director_name');
    expect(directorConcepts).toContain('director');

    expect(SYNONYMS['movie']).toContain('film');
    expect(SYNONYMS['director']).toContain('filmmaker');
  });

  it('identifies superlative and temporal heuristics accurately', () => {
    const most = matchBirdSuperlative('most popular');
    expect(most?.dir).toBe('desc');
    expect(most?.agg).toBe('max');

    const lowest = matchBirdSuperlative('lowest rating');
    expect(lowest?.dir).toBe('asc');
    expect(lowest?.agg).toBe('min');

    const longest = matchBirdSuperlative('longest movie title');
    expect(longest?.agg).toBe('max_len');

    const latest = matchBirdSuperlative('latest movie released');
    expect(latest?.agg).toBe('max_date');
  });

  it('translates superlative English query to SQL with ORDER BY and LIMIT', () => {
    const q = 'State the most popular movie? When was it released and who is the director for the movie?';
    const result = englishToSql({ question: q, tables: movieSchema });
    expect(result).not.toBeNull();
    expect(result?.sql).toContain('SELECT');
    expect(result?.sql).toContain('FROM "movies"');
    expect(result?.sql).toContain('ORDER BY "movie_popularity" DESC');
    expect(result?.sql).toContain('LIMIT 1');
  });

  it('translates temporal filter query to SQL (e.g. released in year 1945)', () => {
    const q = 'Name movie titles released in year 1945. Sort the listing by descending order of movie popularity.';
    const result = englishToSql({ question: q, tables: movieSchema });
    expect(result).not.toBeNull();
    expect(result?.sql).toContain('WHERE movie_release_year = 1945');
    expect(result?.sql).toContain('ORDER BY "movie_popularity" DESC');
    expect(result?.sql).toContain('LIMIT 1');
  });

  it('translates string equality filter queries (e.g. titled When Will I Be Loved)', () => {
    const q = "What is the average rating for movie titled 'When Will I Be Loved'";
    const result = englishToSql({ question: q, tables: movieSchema });
    expect(result).not.toBeNull();
    expect(result?.sql).toContain("WHERE movie_title = 'When Will I Be Loved'");
    expect(result?.sql).toContain('AVG(');
  });

  it('translates ratio and percentage calculation queries', () => {
    const q = 'What is the percentage of the ratings were rated by user who was a subscriber';
    const result = englishToSql({ question: q, tables: movieSchema });
    expect(result).not.toBeNull();
    expect(result?.sql).toContain('CAST(SUM(CASE WHEN user_subscriber = 1 THEN 1 ELSE 0 END) AS REAL) * 100 / COUNT(*)');
  });

  it('translates multi-table queries by inferring joins on foreign keys', () => {
    const q = 'Average rating score for each director_name across movies and ratings';
    const result = englishToSql({ question: q, tables: movieSchema });
    expect(result).not.toBeNull();
    expect(result?.sql).toContain('INNER JOIN "ratings" AS T2 ON T1."movie_id" = T2."movie_id"');
    expect(result?.sql).toContain('GROUP BY "director_name"');
  });

  it('cleans conversational openers from queries', () => {
    expect(cleanQuestion('Can you please tell me the top 5 movies?')).toBe('the top 5 movies');
    expect(cleanQuestion('Give me sales by region')).toBe('sales by region');
    expect(cleanQuestion('Show me what is the total profit')).toBe('total profit');
  });
});
