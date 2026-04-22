
# 3/25/2026
import os
import networkx as nx
from sklearn.feature_extraction.text import TfidfVectorizer # turns job descriptions into keyword scores
from pyvis.network import Network # turns our network into an interactive HTML file

import numpy as np
import pandas as pd  # reads Excel files and handles the data table

# load and clean data
os.chdir(os.path.dirname(__file__))
df = pd.read_excel('Jobs_Titles_Master_Complete.xlsx')
df = df[['job_title', 'job_description']].dropna() # dropped any rows that had missing data in any column
df = df[df['job_title'].str.strip() != ''] # cleaned up extra spaces in text fields and removed empty entries

TOP_N_KEYWORDS = 5 # let's say we want to find the top 5 keywords for each job_title

# start with the built-in English stop words list (the, a, and, is, etc.)
# then add our own words that are too generic to be useful as keywords
custom_stop_words = list(TfidfVectorizer(stop_words='english').get_stop_words()) + [
    'work', 'working', 'workers', 'worker',
    'including', 'related', 'using', 'used',
    'ensure', 'provides', 'perform', 'performing',
    'various', 'also', 'may', 'well',
    'involving', 'involves','includes', 'focused', 'focuses',
    'specific', 'specialized', 'general', 'designed',
    'types', 'tasks', 'program', 'training', 'transfer',
    'determine', 'develop', 'implement', 'manage', 'support',
    'seeking', 'skills', 'determine',
]

# set up the TF-IDF tool, ignoring our stop words, and only keeping the top 200 most useful words across all jobs
# Term Frequency - Inverse Document Frequency: a way to identify the most important keywords in a set of documents (in this case, job descriptions)
vectorizer = TfidfVectorizer(stop_words=custom_stop_words, max_features=200)
tfidf_matrix = vectorizer.fit_transform(df['job_description'])  # run every job description through the tool 
feature_names = vectorizer.get_feature_names_out() # grab the column names of that table, these are the 200 words the tool decided to keep

# for each job, find the top N words that best describe it，e.g. Electrician -> ['electrical', 'wiring', 'power']
def get_top_keywords(row_vector, top_n=TOP_N_KEYWORDS):
    scores = row_vector.toarray()[0]        # e.g. Electrician: [0.0, 0.82, 0.0, 0.76, 0.61...]
    ranked = np.argsort(scores)[::-1]       # sort by score: [1, 3, 4, 2, 0] (index 1 = 0.82, highest)
    top_indices = ranked[:top_n]            # keep only top N indices: [1, 3, 4]
    return [feature_names[i] for i in top_indices]  # turn indices into words: ['electrical', 'wiring', 'power']

df['keywords'] = [get_top_keywords(tfidf_matrix[i]) for i in range(len(df))]  # Electrician->['electrical','wiring','power'], Carpenter->['wood','framing','structural']

# build the network graph: each job and its keywords become nodes, connected by edges
G = nx.Graph()
for _, row in df.iterrows():              # loop through every job in the table
    job = row['job_title'].strip()        # e.g. 'Electrician'
    G.add_node(job, node_type='job')      # add Electrician as a blue node
    for kw in row['keywords']:            # loop through ['electrical', 'wiring', 'power']
        G.add_node(kw, node_type='keyword')   # add 'electrical' as an orange node
        G.add_edge(job, kw)               # draw a line: Electrician -- electrical

print(f"Total jobs and keywords in the network/ number of nodes: {G.number_of_nodes()}")
print(f"Total job-to-keyword connections/ number of edges: {G.number_of_edges()}")

# the position is saved as part of each node’s data
pos = nx.spring_layout(G, k=1.2, seed=42)

# find most connected node (find node near center)
dmax = 0
ncenter = None
for n, deg in G.degree():
    if deg > dmax:
        dmax = deg
        ncenter = n


# color by node type
# convert the networkx graph into a HTML file
net = Network(height='900px', width='100%', bgcolor='#ffffff', font_color='black')
net.from_nx(G)                        # feed our graph into pyvis

for node in net.nodes:
    if node['node_type'] == 'job':
        node['color'] = '#4A90D9'     # job nodes are blue
        node['size'] = 10             # smaller node size
    else:
        node['color'] = '#E87F2A'     # keyword nodes are orange
        node['size'] = 25             # bigger node size

net.show('career_network.html', notebook=False)  # saves and opens the HTML file

# find keyword connected to the most and the fewest jobs
# e.g. 'structural' connected to 14 jobs, 'power' connected to 1 job
job_nodes = [n for n in G.nodes if G.nodes[n]['node_type'] == 'job']
kw_nodes  = [n for n in G.nodes if G.nodes[n]['node_type'] == 'keyword']

# find keyword connected to the most jobs
top_kw = kw_nodes[0]
for kw in kw_nodes:
    if G.degree(kw) > G.degree(top_kw):
        top_kw = kw

# find keyword connected to the fewest jobs
bot_kw = kw_nodes[0]
for kw in kw_nodes:
    if G.degree(kw) < G.degree(bot_kw):
        bot_kw = kw

print(f"Keyword connected to the most job_titles:   {top_kw} ({G.degree(top_kw)} job_titles)")
# e.g. prints: Keyword connected to the most job_titles: structural (14 job_titles)

print(f"Keyword connected to the fewest job_titles: {bot_kw} ({G.degree(bot_kw)} job_titles)")
# e.g. prints: Keyword connected to the fewest job_titles: power (1 job_titles)


# search jobs by user keywords, find most transferable jobs, and show shared keywords between two jobs
# feature 1: search job_titles by keyword
def normalize(w):
    for suffix in ['ing', 'ers', 'er', 'ed', 's']:
        if w.endswith(suffix):
            return w[:-len(suffix)]
    return w

search_input = input("\nEnter up to 5 keywords separated by commas: ").strip().lower()
search_words = [normalize(s.strip()) for s in search_input.split(',')]

matches = {}
for job in job_nodes:
    matched = []
    for graph_keyword in G.neighbors(job):        # e.g. Electrician's keywords: ['electrical', 'wiring', 'power']
        for search_word in search_words:
            if search_word in graph_keyword:       # e.g. user typed 'electr', found in 'electrical'
                matched.append(graph_keyword)
                break
    if matched:
        matches[job] = matched                     # e.g. {'Electrician': ['electrical'], 'Welder': ['power']}

def count_matches(item):
    return len(item[1])                            # e.g. ('Electrician', ['electrical', 'wiring']) → returns 2

matches_list = list(matches.items())
matches_list.sort(key=count_matches, reverse=True) # job with most matched keywords goes first

if not matches_list:
    print("No matching job_titles found.")
else:
    print("\nMatching job_titles (sorted by most matches):")
    i = 1
    for job, matched_keywords in matches_list:
        print(f"  {i}. {job}: matched on {matched_keywords}")
        # e.g. 1. Electrician: matched on ['electrical']
        #      2. Welder: matched on ['power']
        i += 1
        

    # feature 2: user selects a job, find most transferable jobs
    selection = input("\nEnter the number of the job_title you want to explore: ").strip()
    selected_job = matches_list[int(selection)-1][0]  # e.g. user picks 1 -> 'Electrician'

    transferable = []
    for job in job_nodes:
        if job == selected_job:
            continue                                   # skip the job itself
        shared_count = len(list(nx.common_neighbors(G, selected_job, job)))  # e.g. Electrician & Crane Mechanic share 2 keywords
        if shared_count > 0:
            transferable.append((job, shared_count))   # e.g. [('Crane Mechanic', 2), ('Welder', 1)]

    def count_shared(item):
        return item[1]                                 # e.g. ('Crane Mechanic', 2) → returns 2

    transferable.sort(key=count_shared, reverse=True)  # most shared keywords first
    top_transferable = transferable[:5]                # keep only top 5

    print(f"\nMost transferable job_titles from '{selected_job}':")
    i = 1
    for job, count in top_transferable:
        print(f"  {i}. {job}: {count} shared keywords")
        # e.g. 1. Crane Mechanic: 2 shared keywords
        #      2. Welder: 1 shared keywords
        i += 1

    # feature 3: user selects a transferable job to see shared keywords
    selection2 = input("\nEnter the number to see shared keywords: ").strip()
    selected_transfer = top_transferable[int(selection2)-1][0]  # e.g. user picks 1 -> 'Crane Mechanic'

    shared_keywords = list(nx.common_neighbors(G, selected_job, selected_transfer))  # e.g. ['power', 'wiring']

    print(f"\nShared keywords between '{selected_job}' and '{selected_transfer}':")
    for shared_keyword in shared_keywords:
        print(f"  {shared_keyword}")
        # e.g. power
        #      wiring