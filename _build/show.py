"""Print a theme file compactly for proofreading: python3 show.py content/x.py"""
import importlib.util,sys
for p in sys.argv[1:]:
    s=importlib.util.spec_from_file_location('m',p);m=importlib.util.module_from_spec(s);s.loader.exec_module(m)
    for t in m.TOPICS:
        print('##',t['sheet'])
        for n in t['nouns']: print(n[0],n[1],'|',n[2],'|',n[4],'|',n[6].split('\n')[0])
        for v in t['verbs']: print(v[0],v[1],'|',v[2],'|',v[4],'|',v[6].split('\n')[0])
        for w in t['words']: print(w[1],'|',w[2],'|',w[4],'|',w[6].split('\n')[0])
        for ph in t['phrases']: print('P',ph[0],'|',ph[2])
        for tp in t['tips']: print('T',tp if isinstance(tp,str) else tp[1])
