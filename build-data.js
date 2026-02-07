const fs = require('fs');
const path = require('path');
const matter = require('gray-matter');

const VAULT_PATH = '/Users/customer/.openclaw/workspace/podcast-rag/obsidian-podcast-vault';
const EPISODES_PATH = path.join(VAULT_PATH, 'episodes');

const episodes = [];
const files = fs.readdirSync(EPISODES_PATH).filter(f => f.endsWith('.md'));

for (const file of files) {
  try {
    const content = fs.readFileSync(path.join(EPISODES_PATH, file), 'utf-8');
    const { data: frontmatter, content: body } = matter(content);
    
    // Extract summary (first paragraph after ## Summary if exists)
    const summaryMatch = body.match(/## Summary\n\n([^\n#]+)/);
    const summary = summaryMatch ? summaryMatch[1] : body.slice(0, 300);
    
    episodes.push({
      episode: frontmatter.episode,
      title: frontmatter.title,
      date: frontmatter.date,
      tags: frontmatter.tags || [],
      people: frontmatter.people || [],
      companies: frontmatter.companies || [],
      summary: summary.trim(),
      // Full content for search (truncated for bundle size)
      content: body.slice(0, 5000)
    });
  } catch (err) {
    console.error(`Error loading ${file}:`, err.message);
  }
}

// Sort by episode number
episodes.sort((a, b) => (a.episode || 0) - (b.episode || 0));

// Build indexes
const tagIndex = {};
const personIndex = {};
const companyIndex = {};

for (const ep of episodes) {
  for (const tag of ep.tags) {
    if (!tagIndex[tag]) tagIndex[tag] = [];
    tagIndex[tag].push(ep.episode);
  }
  for (const person of ep.people) {
    if (!personIndex[person]) personIndex[person] = [];
    personIndex[person].push(ep.episode);
  }
  for (const company of ep.companies) {
    if (!companyIndex[company]) companyIndex[company] = [];
    companyIndex[company].push(ep.episode);
  }
}

const data = {
  episodes,
  indexes: {
    tags: tagIndex,
    people: personIndex,
    companies: companyIndex
  },
  stats: {
    totalEpisodes: episodes.length,
    totalTags: Object.keys(tagIndex).length,
    totalPeople: Object.keys(personIndex).length,
    totalCompanies: Object.keys(companyIndex).length
  }
};

fs.writeFileSync('podcast-data.json', JSON.stringify(data, null, 2));
console.log(`Exported ${episodes.length} episodes`);
console.log(`Tags: ${Object.keys(tagIndex).length}`);
console.log(`People: ${Object.keys(personIndex).length}`);
console.log(`Companies: ${Object.keys(companyIndex).length}`);
