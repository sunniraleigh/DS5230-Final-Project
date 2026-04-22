import os
import pandas as pd
import networkx as nx
from pyvis.network import Network

# load and clean data
os.chdir(os.path.dirname(__file__))
df = pd.read_excel('Jobs_Titles_Master_Complete.xlsx')
df = df[['onet_code', 'job_title']].dropna()
df = df[df['onet_code'].astype(str).str.strip() != '']

# parse onet_code into 3 levels: e.g. 47-2031.00 -> major='47', minor='47-20', job='Electrician'
df['major'] = df['onet_code'].astype(str).str[:2]
df['minor'] = df['onet_code'].astype(str).str[:5]

# build the network: major -> minor -> job
G = nx.Graph()
for _, row in df.iterrows():
    major = row['major']
    minor = row['minor']
    job   = row['job_title'].strip()
    code  = str(row['onet_code']).strip()
    G.add_node(major, node_type='major', label=major)
    G.add_node(minor, node_type='minor', label=minor)
    G.add_node(job,   node_type='job',   label=job, onet=code)
    G.add_edge(major, minor)
    G.add_edge(minor, job)

# connect all major nodes to each other so cross-industry paths are possible
all_majors = [n for n in G.nodes if G.nodes[n]['node_type'] == 'major']
for i in range(len(all_majors)):
    for j in range(i+1, len(all_majors)):
        G.add_edge(all_majors[i], all_majors[j])

print(f"Nodes: {G.number_of_nodes()}")
print(f"Edges: {G.number_of_edges()}")

# print all available jobs and let user pick a starting job
print("\nAvailable job_titles:")
jobs = [n for n in G.nodes if G.nodes[n]['node_type'] == 'job']
i = 1
for job_name in jobs:
    print(f"  {i}. {job_name}")
    i += 1

a = input("\nEnter number of starting job: ").strip()
job_a = jobs[int(a)-1]

# feature 1: find all jobs reachable in 2 steps or fewer (easiest to transfer to)
print(f"\nEasiest jobs to transfer from '{job_a}' (2 steps or fewer):")
easy = []
for job in jobs:
    if job == job_a:
        continue
    try:
        length = nx.shortest_path_length(G, job_a, job)  # e.g. Electrician -> Plumber = 2 steps
        if length <= 2:
            easy.append((job, length))
    except nx.NetworkXNoPath:
        continue

def get_steps(item):
    return item[1]  # e.g. ('Plumber', 2) -> returns 2

easy.sort(key=get_steps)

if easy:
    for job, steps in easy:
        print(f"  {job}: {steps} steps")
else:
    print("  No jobs found within 2 steps.")

# let user pick a target job to see the full transfer path
b = input("\nEnter number of target job to see full path: ").strip()
job_b = jobs[int(b)-1]

try:
    path = nx.shortest_path(G, job_a, job_b)  # e.g. ['Electrician', '47-21', '47', '17', '17-20', 'Civil Engineers']
    print(f"\nShortest transfer path from '{job_a}' to '{job_b}':")
    for step in path:
        node_type = G.nodes[step]['node_type']
        print(f"  [{node_type}] {step}")
        if node_type == 'minor':
            # show all other jobs in this skill area as potential stepping stones
            related_jobs = []
            for neighbor in G.neighbors(step):
                if G.nodes[neighbor]['node_type'] == 'job':
                    related_jobs.append(neighbor)
            print(f"    → jobs in this skill area: {related_jobs}")
    print(f"\nTotal steps: {len(path)-1}")
except nx.NetworkXNoPath:
    print("No path found between these two jobs.")
    path = []

# feature 2: show me the HTML and highlight the transfer path in red
net = Network(height='900px', width='100%', bgcolor='#ffffff', font_color='black')
net.from_nx(G)

path_nodes = set(path)  # e.g. {'Electrician', '47-21', '47', '17', '17-20', 'Civil Engineers'}

# build a set of edges that are part of the path
path_edges = set()
for i in range(len(path)-1):
    path_edges.add((path[i], path[i+1]))  # e.g. ('Electrician', '47-21')

for node in net.nodes:
    if node['id'] in path_nodes:
        node['color'] = '#FF4136'   # red: this node is part of the transfer path
        node['size']  = 35
    elif node['node_type'] == 'major':
        node['color'] = '#E87F2A'   # orange: industry group
        node['size']  = 40
    elif node['node_type'] == 'minor':
        node['color'] = '#4A90D9'   # blue: skill subgroup
        node['size']  = 20
    else:
        node['color'] = '#7BC67E'   # green: individual job
        node['size']  = 10

for edge in net.edges:
    u, v = edge['from'], edge['to']
    if (u, v) in path_edges or (v, u) in path_edges:
        edge['color'] = '#FF4136'   # red: this edge is part of the transfer path
        edge['width'] = 5
    elif G.nodes[u]['node_type'] == 'major' and G.nodes[v]['node_type'] == 'major':
        edge['color'] = '#FF0000'   # red dashed: cross-industry connection
        edge['width'] = 2
        edge['dashes'] = True
    else:
        edge['color'] = '#CCCCCC'   # grey: normal connection
        edge['width'] = 1

net.show('onet_network.html', notebook=False)
