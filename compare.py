"""Stratified mean price variance using the report's rounded finite population SDs."""
groups=[('Action',30389,14.8547,16437),('Adventure',15458,6.8784,9004),('RPG',1134,10.009,632)]
N=sum(g[1] for g in groups)
def allocate(weights,n=2143):
    raw=[w*n/sum(weights) for w in weights]
    counts=list(map(int,raw))
    for i in sorted(range(len(raw)),key=lambda i:raw[i]-counts[i],reverse=True)[:n-sum(counts)]:
        counts[i]+=1
    return counts
def variance(counts):
    return sum((size/N)**2 * sd**2 * (1/n-1/size) for (_,size,sd,_),n in zip(groups,counts))
p=allocate([g[1] for g in groups])
q=allocate([g[1]*g[2] for g in groups])
print(N,sum(g[3] for g in groups)/N)
print('Proportional',p,variance(p),'Neyman',q,variance(q))
print('Reduction (%)',100*(1-variance(q)/variance(p)))
