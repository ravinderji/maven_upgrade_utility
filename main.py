"""
Maven Upgrade Utility
Author: Ravinderjeet Singh Nagpal

This script requires Python dependencies listed in requirements.txt.
Install them with: pip install -r requirements.txt
"""
import os
import xml.etree.ElementTree as ET
import requests
from openpyxl import Workbook, load_workbook
import sys
import re
import json

############################################
# POM parsing and version resolution helpers
############################################

def parse_xml_with_namespace(pom_file):
    """Parse an XML file and return (tree, root, namespace map)."""
    tree = ET.parse(pom_file)
    root = tree.getroot()
    ns = {'m': 'http://maven.apache.org/POM/4.0.0'}
    return tree, root, ns

def get_text_or_none(element, tag, ns):
    node = element.find(f'm:{tag}', ns)
    if node is None:
        node = element.find(tag)
    return node.text if node is not None else None

def get_child(element, tag, ns):
    node = element.find(f'm:{tag}', ns)
    if node is None:
        node = element.find(tag)
    if node is not None:
        return node
    # Fallback by local-name
    for child in list(element):
        t = child.tag
        if '}' in t:
            t = t.split('}', 1)[1]
        if t == tag:
            return child
    return None

def read_pom_metadata(pom_file):
    """Extract properties, dependencyManagement versions, BOM imports, and parent path from a pom.xml."""
    try:
        _, root, ns = parse_xml_with_namespace(pom_file)
    except Exception:
        return {
            'properties': {},
            'property_locations': {},
            'dep_mgmt_versions': {},
            'boms': [],
            'parent_path': None,
        }

    # Properties and their location
    properties = {}
    property_locations = {}
    properties_node = get_child(root, 'properties', ns)
    if properties_node is not None:
        for prop in list(properties_node):
            tag = prop.tag
            if '}' in tag:
                tag = tag.split('}', 1)[1]
            properties[tag] = prop.text
            property_locations[tag] = pom_file

    # Parent detection (local file path if available)
    parent_path = None
    parent_node = get_child(root, 'parent', ns)
    if parent_node is not None:
        relative_path = get_text_or_none(parent_node, 'relativePath', ns)
        if not relative_path:
            relative_path = os.path.join('..', 'pom.xml')
        candidate = os.path.normpath(os.path.join(os.path.dirname(pom_file), relative_path))
        if os.path.isfile(candidate):
            parent_path = candidate

    # dependencyManagement entries and BOM imports
    dep_mgmt_versions = {}
    boms = []
    dm_node = get_child(root, 'dependencyManagement', ns)
    if dm_node is not None:
        dm_deps = dm_node.find('m:dependencies', ns)
        if dm_deps is None:
            dm_deps = dm_node.find('dependencies')
        if dm_deps is None:
            # Fallback by local-name
            for child in list(dm_node):
                t = child.tag
                if '}' in t:
                    t = t.split('}', 1)[1]
                if t == 'dependencies':
                    dm_deps = child
                    break
        if dm_deps is not None:
            deps_iter = dm_deps.findall('m:dependency', ns)
            if not deps_iter:
                deps_iter = dm_deps.findall('dependency')
            if not deps_iter:
                # Fallback by local-name
                deps_iter = [e for e in dm_deps.iter() if (('}' in e.tag and e.tag.split('}',1)[1] == 'dependency') or (e.tag == 'dependency'))]
            for dep in deps_iter:
                g = get_text_or_none(dep, 'groupId', ns)
                a = get_text_or_none(dep, 'artifactId', ns)
                v = get_text_or_none(dep, 'version', ns)
                t = get_text_or_none(dep, 'type', ns)
                s = get_text_or_none(dep, 'scope', ns)
                if g and a:
                    if (t == 'pom' and s == 'import'):
                        boms.append({
                            'groupId': g,
                            'artifactId': a,
                            'version': v,
                            'pom_file': pom_file,
                        })
                    else:
                        dep_mgmt_versions[(g, a)] = {
                            'version': v,
                            'pom_file': pom_file,
                        }

    return {
        'properties': properties,
        'property_locations': property_locations,
        'dep_mgmt_versions': dep_mgmt_versions,
        'boms': boms,
        'parent_path': parent_path,
    }

def build_pom_chain(start_pom):
    """Build a list of POM file paths from current up to root parent within the workspace."""
    chain = []
    visited = set()
    current = start_pom
    while current and current not in visited and os.path.isfile(current):
        visited.add(current)
        chain.append(current)
        meta = read_pom_metadata(current)
        current = meta.get('parent_path')
    return chain

def aggregate_chain_metadata(pom_chain):
    """Aggregate properties and dependencyManagement across the chain (child overrides parent)."""
    properties = {}
    property_locations = {}
    dep_mgmt_versions = {}
    boms = []
    for pom in reversed(pom_chain):
        meta = read_pom_metadata(pom)
        properties.update(meta['properties'] or {})
        property_locations.update(meta['property_locations'] or {})
        dep_mgmt_versions.update(meta['dep_mgmt_versions'] or {})
        boms.extend(meta['boms'] or [])
    return {
        'properties': properties,
        'property_locations': property_locations,
        'dep_mgmt_versions': dep_mgmt_versions,
        'boms': boms,
    }

def resolve_property_value(raw_value, chain_agg_meta):
    """If raw_value looks like ${prop}, resolve using properties across the chain."""
    if not raw_value:
        return None, None
    match = re.match(r"\$\{([^}]+)\}", raw_value.strip())
    if not match:
        return raw_value, None
    prop_name = match.group(1)
    properties = chain_agg_meta.get('properties', {})
    if prop_name in properties and properties[prop_name]:
        return properties[prop_name], prop_name
    return None, prop_name

def resolve_dependency_version_from_chain(group_id, artifact_id, chain_agg_meta):
    """Find version from dependencyManagement across chain; resolve properties if needed."""
    key = (group_id, artifact_id)
    dm = chain_agg_meta.get('dep_mgmt_versions', {})
    if key not in dm:
        return None, None, None
    version_text = dm[key]['version']
    if version_text is None:
        return None, None, dm[key]['pom_file']
    resolved, prop_name = resolve_property_value(version_text, chain_agg_meta)
    if resolved:
        return resolved, dm[key]['pom_file'], prop_name
    return None, dm[key]['pom_file'], prop_name

############################################
# Organization Maven repository integration
############################################

# Global preference for Maven Central fallback when org repo has no versions
FALLBACK_TO_MAVEN_CENTRAL_PREFERENCE = None  # None = ask, True = always, False = never
ORG_REPO_CONFIG = None  # {'base_url': str, 'headers': dict, 'auth': (user, pass) | None}

def _read_text(node, tag):
    if node is None:
        return None
    child = node.find(tag)
    return child.text.strip() if child is not None and child.text else None

def _load_repo_from_settings(settings_path):
    try:
        tree = ET.parse(settings_path)
        root = tree.getroot()
        # 1) Prefer mirrors of central/*
        mirrors = root.find('mirrors')
        mirror_id = None
        mirror_url = None
        if mirrors is not None:
            for mirror in mirrors.findall('mirror'):
                mirror_of = _read_text(mirror, 'mirrorOf') or ''
                url = _read_text(mirror, 'url')
                mid = _read_text(mirror, 'id')
                if url and (mirror_of == 'central' or mirror_of == '*'):
                    mirror_url = url.rstrip('/')
                    mirror_id = mid
                    break
        # 2) Else look at active profiles' repositories
        repo_id = mirror_id
        repo_url = mirror_url
        if not repo_url:
            active_ids = []
            active_profiles = root.find('activeProfiles')
            if active_profiles is not None:
                for ap in active_profiles.findall('activeProfile'):
                    if ap.text:
                        active_ids.append(ap.text.strip())
            profiles = root.find('profiles')
            if profiles is not None:
                for profile in profiles.findall('profile'):
                    pid = _read_text(profile, 'id')
                    if active_ids and pid not in active_ids:
                        continue
                    repos = profile.find('repositories')
                    if repos is not None:
                        for repo in repos.findall('repository'):
                            url = _read_text(repo, 'url')
                            rid = _read_text(repo, 'id')
                            if url:
                                repo_url = url.rstrip('/')
                                repo_id = rid
                                break
                    if repo_url:
                        break
        if not repo_url:
            return None
        # Servers for credentials
        username = None
        password = None
        servers = root.find('servers')
        if servers is not None and repo_id:
            for server in servers.findall('server'):
                sid = _read_text(server, 'id')
                if sid == repo_id:
                    username = _read_text(server, 'username')
                    password = _read_text(server, 'password')
                    break
        headers = {}
        auth = None
        if username and password:
            auth = (username, password)
        elif password and not username:
            # Treat as bearer/token header if it looks like one; else raw Authorization value
            token = password
            headers['Authorization'] = token
        return {
            'base_url': repo_url,
            'headers': headers,
            'auth': auth,
            'source': f'settings.xml ({settings_path})',
        }
    except Exception:
        return None

def _load_repo_from_pom(project_dir):
    try:
        pom_path = os.path.join(project_dir, 'pom.xml')
        if not os.path.isfile(pom_path):
            return None
        tree = ET.parse(pom_path)
        root = tree.getroot()
        ns = {'m': 'http://maven.apache.org/POM/4.0.0'}
        repos = root.find('m:repositories', ns) or root.find('repositories')
        if repos is None:
            # fallback by local-name
            for child in list(root):
                tag = child.tag.split('}', 1)[1] if '}' in child.tag else child.tag
                if tag == 'repositories':
                    repos = child
                    break
        if repos is None:
            return None
        for repo in repos.findall('m:repository', ns) or repos.findall('repository'):
            url_node = repo.find('m:url', ns) or repo.find('url')
            id_node = repo.find('m:id', ns) or repo.find('id')
            url = url_node.text.strip() if url_node is not None and url_node.text else None
            rid = id_node.text.strip() if id_node is not None and id_node.text else None
            if url:
                return {
                    'base_url': url.rstrip('/'),
                    'headers': {},
                    'auth': None,
                    'repo_id': rid,
                    'source': f'pom.xml ({pom_path})',
                }
        return None
    except Exception:
        return None

def _load_repo_from_env():
    base_url = os.environ.get('ORG_MAVEN_REPO_URL', '').rstrip('/')
    header_name = os.environ.get('ORG_MAVEN_AUTH_HEADER_NAME')
    header_value = os.environ.get('ORG_MAVEN_AUTH_HEADER_VALUE')
    headers = {}
    if header_name and header_value:
        headers[header_name] = header_value
    if not base_url:
        return None
    return {
        'base_url': base_url,
        'headers': headers,
        'auth': None,
        'source': 'environment variables',
    }

def load_org_repo_config(project_dir):
    """Load org repo config from settings.xml, then pom.xml, then env vars. Set global ORG_REPO_CONFIG.
    If not found, print message and leave ORG_REPO_CONFIG as None.
    """
    global ORG_REPO_CONFIG
    # 1) settings.xml
    settings_path = os.environ.get('MAVEN_SETTINGS_XML') or os.path.expanduser('~/.m2/settings.xml')
    cfg = _load_repo_from_settings(settings_path) if os.path.isfile(settings_path) else None
    if cfg:
        ORG_REPO_CONFIG = cfg
        return
    # 2) pom.xml in project
    cfg = _load_repo_from_pom(project_dir)
    if cfg:
        ORG_REPO_CONFIG = cfg
        return
    # 3) environment variables
    cfg = _load_repo_from_env()
    if cfg:
        ORG_REPO_CONFIG = cfg
        return
    print("No local repo settings detail found, switching to Maven Central.")
    ORG_REPO_CONFIG = None

def fetch_versions_from_maven_metadata(base_url, group_id, artifact_id, headers=None, auth=None):
    """Fetch available versions by reading maven-metadata.xml from a Maven repo root."""
    if not base_url:
        return []
    url = f"{base_url}/{group_id.replace('.', '/')}/{artifact_id}/maven-metadata.xml"
    try:
        resp = requests.get(url, headers=headers or {}, auth=auth, timeout=15)
        if resp.status_code != 200:
            return []
        root_xml = ET.fromstring(resp.content)
        version_elements = root_xml.findall('.//version')
        versions = [v.text for v in version_elements if v is not None and v.text]
        # Sort using the same heuristic as Maven Central fetch
        def version_key(v):
            v_clean = re.sub(r'[^\d.]', '', v)
            parts = [int(x) if x.isdigit() else 0 for x in v_clean.split('.')]
            return parts
        return sorted(list(set(versions)), key=version_key, reverse=True)
    except Exception:
        return []
def find_pom_files(root_dir):
    """Find all pom.xml files in the given directory and subdirectories."""
    pom_files = []
    for dirpath, _, filenames in os.walk(root_dir):
        if 'pom.xml' in filenames:
            pom_files.append(os.path.join(dirpath, 'pom.xml'))
    return pom_files

def parse_dependencies(pom_file):
    """Parse dependencies, resolving versions via properties, dependencyManagement, and BOMs/parents."""
    try:
        _, root, ns = parse_xml_with_namespace(pom_file)
        dependencies = []

        # Build inheritance chain and aggregate metadata
        pom_chain = build_pom_chain(pom_file)
        chain_meta = aggregate_chain_metadata(pom_chain)

        # Collect declared dependencies in this POM
        deps = root.findall('.//m:dependency', ns)
        if not deps:
            deps = root.findall('.//dependency')
        if not deps:
            # Fallback by local-name
            deps = [e for e in root.iter() if (('}' in e.tag and e.tag.split('}',1)[1] == 'dependency') or (e.tag == 'dependency'))]
        for dep in deps:
            g_node = dep.find('m:groupId', ns) or dep.find('groupId')
            a_node = dep.find('m:artifactId', ns) or dep.find('artifactId')
            v_node = dep.find('m:version', ns) or dep.find('version')
            if g_node is None:
                g_node = get_child(dep, 'groupId', ns)
            if a_node is None:
                a_node = get_child(dep, 'artifactId', ns)
            if v_node is None:
                v_node = get_child(dep, 'version', ns)
            if g_node is None or a_node is None:
                continue
            group_id = g_node.text
            artifact_id = a_node.text
            version_text = v_node.text if v_node is not None else None

            version_source = 'explicit'
            property_name = None
            property_pom = None
            dm_pom = None

            resolved_version = None
            if version_text:
                resolved_version, property_name = resolve_property_value(version_text, chain_meta)
                if property_name is None:
                    # explicit version
                    resolved_version = version_text
                    version_source = 'explicit'
                else:
                    # property-backed version
                    version_source = 'property'
                    if property_name in chain_meta.get('property_locations', {}):
                        property_pom = chain_meta['property_locations'][property_name]
            else:
                # No version in dependency: try dependencyManagement
                resolved_version, dm_pom, property_name = resolve_dependency_version_from_chain(group_id, artifact_id, chain_meta)
                if resolved_version:
                    version_source = 'dependencyManagement'
                    if property_name:
                        version_source = 'property'  # managed via property in DM
                        if property_name in chain_meta.get('property_locations', {}):
                            property_pom = chain_meta['property_locations'][property_name]
                else:
                    # Likely managed by a BOM import; mark source as bom if any BOMs exist
                    version_source = 'bom' if chain_meta.get('boms') else 'unknown'

            dependencies.append({
                'groupId': group_id,
                'artifactId': artifact_id,
                'version': resolved_version if resolved_version else (version_text or ''),
                'pom_file': pom_file,
                'version_source': version_source,
                'property_name': property_name,
                'property_pom': property_pom,
                'dm_pom': dm_pom,
                'is_bom': False
            })

        print(f"  Found {len(dependencies)} dependencies in {pom_file}")
        return dependencies
    except Exception as e:
        print(f"Error parsing {pom_file}: {e}")
        return []

def fetch_versions(group_id, artifact_id):
    """Fetch available versions, preferring an org Maven repo; optionally fallback to Maven Central."""
    global FALLBACK_TO_MAVEN_CENTRAL_PREFERENCE
    # 1) Try org repo if configured
    if ORG_REPO_CONFIG and ORG_REPO_CONFIG.get('base_url'):
        versions_org = fetch_versions_from_maven_metadata(
            ORG_REPO_CONFIG['base_url'], group_id, artifact_id,
            headers=ORG_REPO_CONFIG.get('headers'), auth=ORG_REPO_CONFIG.get('auth')
        )
        if versions_org:
            return versions_org
        # Ask once whether to fallback, if not set yet
        if FALLBACK_TO_MAVEN_CENTRAL_PREFERENCE is None:
            print("\n" + "="*60)
            print("ORGANIZATION REPOSITORY")
            print("="*60)
            print(f"No versions found for {group_id}:{artifact_id} in your org repo: {ORG_REPO_CONFIG['base_url']}")
            print("Do you want to fallback to Maven Central for missing artifacts during this run?")
            print("  1. Yes, fallback to Maven Central")
            print("  2. No, do not use Maven Central")
            while True:
                choice = input("Enter your choice (1 or 2): ").strip()
                if choice == '1':
                    FALLBACK_TO_MAVEN_CENTRAL_PREFERENCE = True
                    break
                if choice == '2':
                    FALLBACK_TO_MAVEN_CENTRAL_PREFERENCE = False
                    break
                print("Invalid choice. Please enter 1 or 2.")
        if FALLBACK_TO_MAVEN_CENTRAL_PREFERENCE is False:
            return []

    # 2) Maven Central
    try:
        url = f"https://search.maven.org/solrsearch/select?q=g:%22{group_id}%22+AND+a:%22{artifact_id}%22&rows=200&wt=json&core=gav"
        resp = requests.get(url, timeout=15)
        resp.raise_for_status()
        data = resp.json()

        versions = set()
        docs = data.get('response', {}).get('docs', [])

        for doc in docs:
            if 'v' in doc:
                versions.add(doc['v'])
            if 'latestVersion' in doc:
                versions.add(doc['latestVersion'])

        if not versions:
            alt_url = f"https://repo1.maven.org/maven2/{group_id.replace('.', '/')}/{artifact_id}/maven-metadata.xml"
            resp = requests.get(alt_url, timeout=10)
            if resp.status_code == 200:
                root = ET.fromstring(resp.content)
                version_elements = root.findall('.//version')
                for version_elem in version_elements:
                    if version_elem.text:
                        versions.add(version_elem.text)

        def version_key(v):
            v_clean = re.sub(r'[^\d.]', '', v)
            parts = [int(x) if x.isdigit() else 0 for x in v_clean.split('.')]
            return parts

        return sorted(list(versions), key=version_key, reverse=True)
    except Exception as e:
        print(f"Error fetching versions for {group_id}:{artifact_id}: {e}")
        return []

def scan_project(project_dir):
    """Scan the Maven project and return all dependencies with available versions."""
    print(f"Scanning Maven project: {project_dir}")
    # Initialize organization repo configuration (settings.xml -> pom.xml -> env vars)
    load_org_repo_config(project_dir)
    pom_files = find_pom_files(project_dir)
    
    if not pom_files:
        print("No pom.xml files found!")
        return []
    
    print(f"Found {len(pom_files)} pom.xml file(s)")
    
    all_dependencies = []
    for pom in pom_files:
        deps = parse_dependencies(pom)
        all_dependencies.extend(deps)
        # Also include BOM imports as selectable items
        try:
            chain = build_pom_chain(pom)
            chain_meta = aggregate_chain_metadata(chain)
            boms = chain_meta.get('boms', [])
            if boms:
                for bom in boms:
                    bom_version = bom.get('version')
                    resolved, prop_name = resolve_property_value(bom_version, chain_meta)
                    property_pom = None
                    if prop_name and prop_name in chain_meta.get('property_locations', {}):
                        property_pom = chain_meta['property_locations'][prop_name]
                    all_dependencies.append({
                        'groupId': bom['groupId'],
                        'artifactId': bom['artifactId'],
                        'version': resolved if resolved else (bom_version or ''),
                        'pom_file': bom['pom_file'],
                        'version_source': 'bom',
                        'is_bom': True,
                        'property_name': prop_name,
                        'property_pom': property_pom,
                        'dm_pom': bom['pom_file']
                    })
        except Exception:
            pass
    
    # Remove only exact duplicates per POM entry, keep duplicates across files for proper updating
    unique_deps = {}
    for dep in all_dependencies:
        key = (dep['groupId'], dep['artifactId'], dep['version'], dep['pom_file'])
        if key not in unique_deps:
            unique_deps[key] = dep
    all_dependencies = list(unique_deps.values())
    print(f"Found {len(all_dependencies)} unique dependencies")
    
    # Fetch available versions
    print("\nFetching available versions...")
    for dep in all_dependencies:
        print(f"  Fetching versions for {dep['groupId']}:{dep['artifactId']}...")
        dep['available_versions'] = fetch_versions(dep['groupId'], dep['artifactId'])
        if dep['available_versions']:
            print(f"    Found {len(dep['available_versions'])} versions")
        else:
            print(f"    No versions found")
    
    return all_dependencies

def prompt_user_for_versions(dependencies):
    """Prompt user to select versions for each dependency, auto-select for duplicates, and allow custom version entry if not listed."""
    selections = []
    print("\n" + "="*60)
    print("DEPENDENCY VERSION SELECTION")
    print("="*60)
    
    # Track selected versions for each unique (groupId, artifactId)
    selected_versions = {}
    auto_selected = []
    
    for dep in dependencies:
        group_id = dep['groupId']
        artifact_id = dep['artifactId']
        current_version = dep['version']
        available_versions = dep['available_versions']
        dep_key = (group_id, artifact_id)
        is_bom = dep.get('is_bom', False)
        
        # If already selected, auto-select
        if dep_key in selected_versions:
            selected_version = selected_versions[dep_key]
            selections.append({
                'groupId': group_id,
                'artifactId': artifact_id,
                'currentVersion': current_version,
                'selectedVersion': selected_version,
                'pom_file': dep['pom_file'],
                'version_source': dep.get('version_source'),
                'property_name': dep.get('property_name'),
                'property_pom': dep.get('property_pom'),
                'dm_pom': dep.get('dm_pom'),
                'is_bom': is_bom
            })
            auto_selected.append((group_id, artifact_id, current_version, selected_version, dep['pom_file']))
            continue
        
        kind = "BOM import" if is_bom else "Dependency"
        print(f"\n{kind}: {group_id}:{artifact_id}")
        print(f"Current Version: {current_version}")
        
        if not available_versions:
            print("  No available versions found. Keeping current version.")
            selected_version = current_version
        else:
            # Show available versions (limit to 20 most recent)
            recent_versions = available_versions[:20]
            print(f"Available versions ({len(available_versions)} total, showing {len(recent_versions)} most recent):")
            for i, version in enumerate(recent_versions, 1):
                marker = " ← CURRENT" if version == current_version else ""
                print(f"  {i:2d}. {version}{marker}")
            print("  C. Enter a custom version")
            while True:
                choice = input(f"Select version [1-{len(recent_versions)}] or 'C' for custom (Enter for current: {current_version}): ").strip()
                if choice == "":
                    selected_version = current_version
                    break
                elif choice.lower() == 'c':
                    custom_version = input("Enter the custom version: ").strip()
                    if not custom_version:
                        print("Custom version cannot be empty. Please try again.")
                        continue
                    if custom_version not in available_versions:
                        confirm = input(f"Version '{custom_version}' is not in the fetched list. Are you sure you want to use it? (y/N): ").strip().lower()
                        if confirm not in ['y', 'yes']:
                            print("Please select a listed version or enter a different custom version.")
                            continue
                    selected_version = custom_version
                    break
                elif choice.isdigit() and 1 <= int(choice) <= len(recent_versions):
                    selected_version = recent_versions[int(choice) - 1]
                    break
                else:
                    print("Invalid input. Please try again.")
        # Save the user's selection for this dependency key
        selected_versions[dep_key] = selected_version
        selections.append({
            'groupId': group_id,
            'artifactId': artifact_id,
            'currentVersion': current_version,
            'selectedVersion': selected_version,
            'pom_file': dep['pom_file'],
            'version_source': dep.get('version_source'),
            'property_name': dep.get('property_name'),
            'property_pom': dep.get('property_pom'),
            'dm_pom': dep.get('dm_pom'),
            'is_bom': is_bom
        })
    
    # Show auto-selected dependencies
    if auto_selected:
        print("\nThe following duplicate dependencies were automatically set to the version you previously selected:")
        for group_id, artifact_id, current_version, selected_version, pom_file in auto_selected:
            print(f"  {group_id}:{artifact_id} in {pom_file} (current: {current_version} → selected: {selected_version})")
    
    return selections

def fetch_compatibility_rules():
    """Fetch compatibility rules from external JSON file or use default rules."""
    # Default rules as fallback
    default_rules = {
        "java_version_requirements": {
            "org.springframework.boot:spring-boot-starter-web": {
                "3.x": "Java 17+",
                "2.x": "Java 8+",
                "1.x": "Java 8+"
            },
            "org.springframework:spring-context": {
                "6.x": "Java 17+",
                "5.x": "Java 8+",
                "4.x": "Java 6+"
            },
            "org.hibernate:hibernate-core": {
                "6.x": "Java 8+",
                "5.x": "Java 8+",
                "4.x": "Java 6+"
            },
            "com.google.guava:guava": {
                "32.x": "Java 11+",
                "31.x": "Java 8+"
            }
        },
        "inter_dependency_rules": {
            "spring_boot_spring_framework": {
                "description": "Spring Boot version compatibility with Spring Framework",
                "rules": [
                    {"spring_boot": "3.x", "spring_framework": "6.x", "compatibility": "required"},
                    {"spring_boot": "2.x", "spring_framework": "5.x", "compatibility": "required"},
                    {"spring_boot": "1.x", "spring_framework": "4.x", "compatibility": "required"}
                ]
            },
            "spring_boot_hibernate": {
                "description": "Spring Boot version compatibility with Hibernate",
                "rules": [
                    {"spring_boot": "3.x", "hibernate": "6.x", "compatibility": "required"},
                    {"spring_boot": "2.x", "hibernate": "5.x", "compatibility": "required"},
                    {"spring_boot": "1.x", "hibernate": "4.x", "compatibility": "required"}
                ]
            },
            "spring_jackson": {
                "description": "Spring Framework version compatibility with Jackson",
                "rules": [
                    {"spring": "6.x", "jackson": "2.x", "compatibility": "required"},
                    {"spring": "5.x", "jackson": "2.x", "compatibility": "required"}
                ]
            }
        },
        "version_patterns": {
            "major_version_mismatch": {
                "description": "Warn about major version differences within the same group",
                "threshold": 1
            },
            "deprecated_versions": {
                "description": "Warn about deprecated or end-of-life versions"
            }
        }
    }
    
    try:
        # Try to load rules from external JSON file
        with open('compatibility_rules.json', 'r') as f:
            rules = json.load(f)
            print("  Loaded compatibility rules from compatibility_rules.json")
            return rules
    except FileNotFoundError:
        print("  compatibility_rules.json not found, using default rules")
        return default_rules
    except json.JSONDecodeError as e:
        print(f"  Error parsing compatibility_rules.json: {e}")
        print("  Using default rules")
        return default_rules

def get_major_version(version_string):
    """Extract major version from version string."""
    try:
        if version_string and version_string[0].isdigit():
            # Split by dot and take the first part, then convert to int
            parts = version_string.split('.')
            if parts and parts[0].isdigit():
                return int(parts[0])
    except (ValueError, IndexError):
        pass
    return None

def pattern_matches_version(version_pattern, version_value):
    """Match simple patterns like '3.x' against a version string. Falls back to exact match."""
    if not version_pattern or not version_value:
        return False
    pattern = version_pattern.strip()
    if pattern.endswith('x') and pattern[:-1].isdigit():
        try:
            expected_major = int(pattern[:-1])
            return get_major_version(version_value) == expected_major
        except Exception:
            return False
    return pattern == version_value

def get_app_server_context():
    """Get application server name and version from env or prompt the user."""
    name = os.environ.get('APP_SERVER_NAME')
    version = os.environ.get('APP_SERVER_VERSION')
    if name and version:
        return { 'name': name.strip(), 'version': version.strip() }
    # Ask user once
    print("\n" + "="*60)
    print("APPLICATION SERVER (optional)")
    print("="*60)
    choice = input("Deploying to an application server (e.g., Tomcat, Jetty, WebLogic, WildFly, WebSphere, Payara)? [y/N]: ").strip().lower()
    if choice not in ['y', 'yes']:
        return None
    name = input("Enter application server name (e.g., tomcat, weblogic): ").strip()
    version = input("Enter application server version (e.g., 9.0, 12.2.1.4): ").strip()
    if not name or not version:
        return None
    return { 'name': name, 'version': version }

def check_app_server_compatibility(selections, app_server, rules):
    """Check selections against app server compatibility rules defined in rules['app_server_rules']."""
    issues = []
    warnings = []
    if not app_server:
        return issues, warnings
    as_rules = rules.get('app_server_rules', {})
    incompat = as_rules.get('incompatibilities', []) or []
    reqs = as_rules.get('requirements', []) or []
    server_name = (app_server.get('name') or '').lower()
    server_version = app_server.get('version') or ''

    # Helper to get selected version for a given dependency coordinate
    coord_to_version = {
        f"{sel['groupId']}:{sel['artifactId']}": sel['selectedVersion'] for sel in selections if not sel.get('is_bom')
    }

    # Incompatibilities
    for rule in incompat:
        rule_server = (rule.get('server') or '').lower()
        if server_name and rule_server and server_name != rule_server:
            continue
        server_ver_pat = rule.get('server_version')
        if server_ver_pat and not pattern_matches_version(server_ver_pat, server_version):
            continue
        dep = rule.get('dependency')
        ver_pat = rule.get('version')
        if not dep or dep not in coord_to_version:
            continue
        dep_ver = coord_to_version[dep]
        if ver_pat and not pattern_matches_version(ver_pat, dep_ver):
            continue
        msg = rule.get('message') or f"{dep} {dep_ver} is incompatible with {server_name} {server_version}"
        issues.append(msg)

    # Requirements
    for rule in reqs:
        rule_server = (rule.get('server') or '').lower()
        if server_name and rule_server and server_name != rule_server:
            continue
        server_ver_pat = rule.get('server_version')
        if server_ver_pat and not pattern_matches_version(server_ver_pat, server_version):
            continue
        dep = rule.get('dependency')
        ver_pat = rule.get('version')
        if not dep or dep not in coord_to_version:
            continue
        dep_ver = coord_to_version[dep]
        if ver_pat and not pattern_matches_version(ver_pat, dep_ver):
            continue
        compat = (rule.get('compatibility') or 'required').lower()
        msg = rule.get('message') or f"{dep} {dep_ver} requires compatibility with {server_name} {server_version}"
        if compat == 'required':
            warnings.append(msg)
        elif compat == 'warn':
            warnings.append(msg)
        elif compat == 'incompatible':
            issues.append(msg)
    return issues, warnings

def check_version_compatibility(version1, version2, rule):
    """Check if two versions are compatible based on a rule."""
    major1 = get_major_version(version1)
    major2 = get_major_version(version2)
    
    if major1 is None or major2 is None:
        return True, None  # Can't determine, assume compatible
    
    # Check if versions match the rule pattern
    for pattern in rule.get("rules", []):
        if "spring_boot" in pattern:
            # Handle Spring Boot compatibility
            sb_version = pattern["spring_boot"]
            other_version = pattern.get("spring_framework") or pattern.get("hibernate")
            
            if sb_version.endswith("x"):
                try:
                    sb_major = int(sb_version[:-1])
                    if major1 == sb_major:
                        if other_version and other_version.endswith("x"):
                            try:
                                other_major = int(other_version[:-1])
                                if major2 != other_major:
                                    return False, f"Spring Boot {version1} requires {other_version}, but you selected {version2}"
                            except (ValueError, IndexError):
                                continue
                except (ValueError, IndexError):
                    continue
    
    return True, None

def check_dependency_compatibility_dynamic(dep1, dep2, rules):
    """Check compatibility between two dependencies using dynamic rules."""
    group1, artifact1, version1 = dep1['groupId'], dep1['artifactId'], dep1['selectedVersion']
    group2, artifact2, version2 = dep2['groupId'], dep2['artifactId'], dep2['selectedVersion']
    
    issues = []
    warnings = []
    
    # Check inter-dependency rules
    for rule_name, rule_config in rules.get("inter_dependency_rules", {}).items():
        if rule_name == "spring_boot_spring_framework":
            if (group1 == 'org.springframework.boot' and artifact1 == 'spring-boot-starter-web' and
                group2 == 'org.springframework' and artifact2 == 'spring-context'):
                compatible, message = check_version_compatibility(version1, version2, rule_config)
                if not compatible:
                    issues.append(message)
        
        elif rule_name == "spring_boot_hibernate":
            if (group1 == 'org.springframework.boot' and artifact1 == 'spring-boot-starter-web' and
                group2 == 'org.hibernate' and artifact2 in ['hibernate-core', 'hibernate-entitymanager']):
                compatible, message = check_version_compatibility(version1, version2, rule_config)
                if not compatible:
                    issues.append(message)
        
        elif rule_name == "spring_jackson":
            if (group1 == 'org.springframework' and artifact1 == 'spring-context' and
                group2 == 'com.fasterxml.jackson.core' and artifact2 == 'jackson-databind'):
                compatible, message = check_version_compatibility(version1, version2, rule_config)
                if not compatible:
                    issues.append(message)
    
    # Check major version mismatches within same group
    if group1 == group2 and artifact1 != artifact2:
        major1 = get_major_version(version1)
        major2 = get_major_version(version2)
        if major1 and major2 and abs(major1 - major2) > rules.get("version_patterns", {}).get("major_version_mismatch", {}).get("threshold", 1):
            warnings.append(f"Major version difference in {group1}: {artifact1} ({version1}) vs {artifact2} ({version2})")
    
    # Check Java version requirements
    java_requirements = []
    for dep in [dep1, dep2]:
        key = f"{dep['groupId']}:{dep['artifactId']}"
        java_rules = rules.get("java_version_requirements", {}).get(key, {})
        major = get_major_version(dep['selectedVersion'])
        if major:
            for version_pattern, java_req in java_rules.items():
                if version_pattern.endswith("x"):
                    try:
                        # Remove the 'x' and convert to int
                        pattern_major = int(version_pattern[:-1])
                        if major == pattern_major:
                            java_requirements.append(java_req)
                    except (ValueError, IndexError):
                        # Skip invalid patterns
                        continue
    
    if java_requirements:
        unique_requirements = list(set(java_requirements))
        if len(unique_requirements) > 1:
            warnings.append(f"Multiple Java version requirements: {', '.join(unique_requirements)}")
        else:
            warnings.append(f"Requires {unique_requirements[0]}")
    
    return issues, warnings

def fetch_compatibility_info(group_id, artifact_id, version):
    """Fetch compatibility information from Maven Central or other sources."""
    try:
        # Try to fetch compatibility information from Maven Central
        url = f"https://search.maven.org/solrsearch/select?q=g:%22{group_id}%22+AND+a:%22{artifact_id}%22&rows=1&wt=json"
        resp = requests.get(url, timeout=10)
        if resp.status_code == 200:
            data = resp.json()
            docs = data.get('response', {}).get('docs', [])
            if docs:
                doc = docs[0]
                # Extract compatibility information if available
                return {
                    'latest_version': doc.get('latestVersion'),
                    'version_count': doc.get('versionCount', 0),
                    'last_updated': doc.get('timestamp')
                }
    except Exception:
        pass
    return None

def check_compatibility(selections):
    """Dynamic compatibility check for selected dependencies."""
    print("\n" + "="*60)
    print("COMPATIBILITY CHECK")
    print("="*60)
    issues = []
    warnings = []

    # 1. Fetch dynamic compatibility rules
    print("  Loading compatibility rules...")
    rules = fetch_compatibility_rules()
    
    # 1a. Application server context (optional)
    app_server = get_app_server_context()

    # 2. Detect duplicate groupId:artifactId with different selected versions
    dep_versions = {}
    for sel in selections:
        key = (sel['groupId'], sel['artifactId'])
        if key not in dep_versions:
            dep_versions[key] = set()
        dep_versions[key].add(sel['selectedVersion'])
    for key, versions in dep_versions.items():
        if len(versions) > 1:
            issues.append(f"Version conflict: {key[0]}:{key[1]} has multiple selected versions: {', '.join(versions)}")

    # 3. Detect large version mismatches within the same group
    group_major_versions = {}
    for sel in selections:
        group = sel['groupId']
        version = sel['selectedVersion']
        major = get_major_version(version)
        if group not in group_major_versions:
            group_major_versions[group] = set()
        if major:
            group_major_versions[group].add(major)
    
    for group, majors in group_major_versions.items():
        if len(majors) > 1:
            warnings.append(f"Major version mismatch in group {group}: found major versions {', '.join(map(str, majors))}")

    # 4. Dynamic inter-dependency compatibility checks (skip BOMs)
    print("  Checking inter-dependency compatibility...")
    for i, dep1 in enumerate(selections):
        for j, dep2 in enumerate(selections):
            if i < j:  # Avoid duplicate checks
                if dep1.get('is_bom') or dep2.get('is_bom'):
                    continue
                dep_issues, dep_warnings = check_dependency_compatibility_dynamic(dep1, dep2, rules)
                issues.extend(dep_issues)
                warnings.extend(dep_warnings)

    # 5. Application server compatibility checks (if provided)
    as_issues, as_warnings = check_app_server_compatibility(selections, app_server, rules)
    issues.extend(as_issues)
    warnings.extend(as_warnings)

    # 6. Fetch additional compatibility information from external sources (skip BOMs)
    print("  Fetching additional compatibility information...")
    for sel in selections:
        if sel.get('is_bom'):
            continue
        compat_info = fetch_compatibility_info(sel['groupId'], sel['artifactId'], sel['selectedVersion'])
        if compat_info and compat_info.get('latest_version'):
            latest = compat_info['latest_version']
            if latest != sel['selectedVersion']:
                warnings.append(f"Newer version available for {sel['groupId']}:{sel['artifactId']}: {latest} (you selected {sel['selectedVersion']})")

    # 7. Show detailed version information and let user decide
    print("\n" + "="*60)
    print("DETAILED VERSION ANALYSIS")
    print("="*60)
    
    # Group dependencies by their groupId for better analysis (skip BOMs)
    grouped_deps = {}
    for sel in selections:
        if sel.get('is_bom'):
            continue
        group = sel['groupId']
        if group not in grouped_deps:
            grouped_deps[group] = []
        grouped_deps[group].append(sel)
    
    for group, deps in grouped_deps.items():
        if len(deps) > 1:  # Only show groups with multiple dependencies
            print(f"\n{group}:")
            for dep in deps:
                print(f"  {dep['artifactId']}: {dep['currentVersion']} → {dep['selectedVersion']}")
    
    # Show all selected versions (label BOMs)
    print(f"\nAll selected versions:")
    for sel in selections:
        label = "(BOM) " if sel.get('is_bom') else ""
        print(f"  {label}{sel['groupId']}:{sel['artifactId']}: {sel['currentVersion']} → {sel['selectedVersion']}")
    
    # Show issues and warnings
    if issues:
        print(f"\n" + "="*60)
        print("❌ COMPATIBILITY ISSUES DETECTED")
        print("="*60)
        for issue in issues:
            print(f"  {issue}")
    
    if warnings:
        print(f"\n" + "="*60)
        print("⚠️  COMPATIBILITY WARNINGS")
        print("="*60)
        for warning in warnings:
            print(f"  {warning}")
    
    # Ask user to confirm regardless of issues or warnings
    print(f"\n" + "="*60)
    print("CONFIRMATION REQUIRED")
    print("="*60)
    
    if issues:
        print("❌ Critical compatibility issues have been detected.")
        print("These issues may cause your application to fail or behave unexpectedly.")
    elif warnings:
        print("⚠️  Compatibility warnings have been detected.")
        print("While these are not blocking issues, they may cause problems in your application.")
    else:
        print("✅ No obvious compatibility issues detected.")
    
    print("\nDo you want to:")
    print("  1. Continue with the upgrade (proceed despite issues/warnings)")
    print("  2. Abort the upgrade (go back and select different versions)")
    
    while True:
        choice = input("\nEnter your choice (1 or 2): ").strip()
        if choice == "1":
            if issues:
                print("⚠️  Proceeding with upgrade despite critical compatibility issues...")
            elif warnings:
                print("✅ Proceeding with upgrade despite warnings...")
            else:
                print("✅ Proceeding with upgrade...")
            return True
        elif choice == "2":
            print("❌ Upgrade aborted by user.")
            return False
        else:
            print("Invalid choice. Please enter 1 or 2.")

def upgrade_pom_files(selections):
    """Upgrade the pom.xml files with selected versions, including properties, dependencyManagement, and BOM imports."""
    print("\n" + "="*60)
    print("UPGRADING POM FILES")
    print("="*60)
    # Group selections by action target
    explicit_updates_by_pom = {}
    property_updates_by_pom = {}
    dm_updates_by_pom = {}
    bom_updates_by_pom = {}

    for sel in selections:
        if sel['currentVersion'] == sel['selectedVersion']:
            continue
        version_source = sel.get('version_source')
        is_bom = sel.get('is_bom', False)
        if is_bom:
            pom_file = sel.get('dm_pom') or sel['pom_file']
            bom_updates_by_pom.setdefault(pom_file, []).append(sel)
        elif version_source == 'explicit' or version_source == 'unknown':
            pom_file = sel['pom_file']
            explicit_updates_by_pom.setdefault(pom_file, []).append(sel)
        elif version_source == 'property' and sel.get('property_name') and sel.get('property_pom'):
            pom_file = sel['property_pom']
            property_updates_by_pom.setdefault(pom_file, []).append(sel)
        elif version_source == 'dependencyManagement' and sel.get('dm_pom'):
            pom_file = sel['dm_pom']
            dm_updates_by_pom.setdefault(pom_file, []).append(sel)

    if not (explicit_updates_by_pom or property_updates_by_pom or dm_updates_by_pom or bom_updates_by_pom):
        print("No updates needed - all dependencies are at selected versions.")
        return

    def write_tree(tree, pom_path):
        tree.write(pom_path, encoding='utf-8', xml_declaration=True)

    # 1) Explicit dependency version updates
    for pom_file, updates in explicit_updates_by_pom.items():
        print(f"\nUpdating explicit versions in {pom_file}:")
        try:
            tree, root, ns = parse_xml_with_namespace(pom_file)
            updated_count = 0
            deps = root.findall('.//m:dependency', ns) or root.findall('.//dependency')
            if not deps:
                deps = [e for e in root.iter() if (('}' in e.tag and e.tag.split('}',1)[1] == 'dependency') or (e.tag == 'dependency'))]
            for update in updates:
                print(f"  Looking for {update['groupId']}:{update['artifactId']} to update from {update['currentVersion']} to {update['selectedVersion']}")
                dependency_found = False
                for dep in deps:
                    g = dep.find('m:groupId', ns) or dep.find('groupId')
                    a = dep.find('m:artifactId', ns) or dep.find('artifactId')
                    v = dep.find('m:version', ns) or dep.find('version')
                    if g is None:
                        g = get_child(dep, 'groupId', ns)
                    if a is None:
                        a = get_child(dep, 'artifactId', ns)
                    if v is None:
                        v = get_child(dep, 'version', ns)
                    if g is not None and a is not None and g.text == update['groupId'] and a.text == update['artifactId']:
                        dependency_found = True
                        if v is not None and v.text != update['selectedVersion']:
                            old_version = v.text
                            v.text = update['selectedVersion']
                            print(f"    ✅ Updated {update['groupId']}:{update['artifactId']} {old_version} → {update['selectedVersion']}")
                            updated_count += 1
                        elif v is None:
                            print(f"    ⚠️  Found {update['groupId']}:{update['artifactId']} but no version element")
                        else:
                            print(f"    ℹ️  {update['groupId']}:{update['artifactId']} already at version {update['selectedVersion']}")
                        break
                if not dependency_found:
                    print(f"    ❌ Could not find {update['groupId']}:{update['artifactId']} in {pom_file}")
            write_tree(tree, pom_file)
            print(f"  ✅ Updated {updated_count} dependencies in {pom_file}")
        except Exception as e:
            print(f"  ❌ Error updating {pom_file}: {e}")
            import traceback
            traceback.print_exc()

    # 2) Property-backed version updates
    for pom_file, updates in property_updates_by_pom.items():
        print(f"\nUpdating properties in {pom_file}:")
        try:
            tree, root, ns = parse_xml_with_namespace(pom_file)
            props_node = get_child(root, 'properties', ns)
            if props_node is None:
                print("  ❌ No <properties> section found; cannot update properties.")
                continue
            updated = 0
            for update in updates:
                prop_name = update.get('property_name')
                if not prop_name:
                    continue
                prop_node = props_node.find(prop_name)
                if prop_node is None:
                    prop_node = props_node.find(f'm:{prop_name}', ns)
                if prop_node is not None:
                    old = prop_node.text
                    prop_node.text = update['selectedVersion']
                    print(f"  ✅ Updated property {prop_name}: {old} → {update['selectedVersion']}")
                    updated += 1
                else:
                    print(f"  ❌ Property {prop_name} not found in {pom_file}")
            write_tree(tree, pom_file)
            print(f"  ✅ Updated {updated} properties in {pom_file}")
        except Exception as e:
            print(f"  ❌ Error updating properties in {pom_file}: {e}")
            import traceback
            traceback.print_exc()

    # 3) dependencyManagement version updates
    for pom_file, updates in dm_updates_by_pom.items():
        print(f"\nUpdating dependencyManagement in {pom_file}:")
        try:
            tree, root, ns = parse_xml_with_namespace(pom_file)
            dm_node = get_child(root, 'dependencyManagement', ns)
            if dm_node is None:
                print("  ❌ No <dependencyManagement> section found.")
                continue
            deps_node = dm_node.find('m:dependencies', ns) or dm_node.find('dependencies')
            if deps_node is None:
                # Fallback by local-name
                for child in list(dm_node):
                    t = child.tag
                    if '}' in t:
                        t = t.split('}', 1)[1]
                    if t == 'dependencies':
                        deps_node = child
                        break
            if deps_node is None:
                print("  ❌ No <dependencies> under <dependencyManagement>.")
                continue
            updated = 0
            dm_deps = deps_node.findall('m:dependency', ns) or deps_node.findall('dependency')
            if not dm_deps:
                dm_deps = [e for e in deps_node.iter() if (('}' in e.tag and e.tag.split('}',1)[1] == 'dependency') or (e.tag == 'dependency'))]
            for update in updates:
                for dep in dm_deps:
                    g = get_text_or_none(dep, 'groupId', ns)
                    a = get_text_or_none(dep, 'artifactId', ns)
                    if g == update['groupId'] and a == update['artifactId']:
                        v_node = get_child(dep, 'version', ns)
                        if v_node is not None and v_node.text != update['selectedVersion']:
                            old = v_node.text
                            v_node.text = update['selectedVersion']
                            print(f"  ✅ Updated DM {g}:{a} {old} → {update['selectedVersion']}")
                            updated += 1
                        break
            write_tree(tree, pom_file)
            print(f"  ✅ Updated {updated} dependencyManagement entries in {pom_file}")
        except Exception as e:
            print(f"  ❌ Error updating dependencyManagement in {pom_file}: {e}")
            import traceback
            traceback.print_exc()

    # 4) BOM import updates
    for pom_file, updates in bom_updates_by_pom.items():
        print(f"\nUpdating BOM imports in {pom_file}:")
        try:
            tree, root, ns = parse_xml_with_namespace(pom_file)
            dm_node = get_child(root, 'dependencyManagement', ns)
            if dm_node is None:
                print("  ❌ No <dependencyManagement> for BOM updates.")
                continue
            deps_node = dm_node.find('m:dependencies', ns) or dm_node.find('dependencies')
            if deps_node is None:
                for child in list(dm_node):
                    t = child.tag
                    if '}' in t:
                        t = t.split('}', 1)[1]
                    if t == 'dependencies':
                        deps_node = child
                        break
            if deps_node is None:
                print("  ❌ No <dependencies> under <dependencyManagement> for BOM updates.")
                continue
            dm_deps = deps_node.findall('m:dependency', ns) or deps_node.findall('dependency')
            if not dm_deps:
                dm_deps = [e for e in deps_node.iter() if (('}' in e.tag and e.tag.split('}',1)[1] == 'dependency') or (e.tag == 'dependency'))]
            updated = 0
            for update in updates:
                for dep in dm_deps:
                    g = get_text_or_none(dep, 'groupId', ns)
                    a = get_text_or_none(dep, 'artifactId', ns)
                    t = get_text_or_none(dep, 'type', ns)
                    s = get_text_or_none(dep, 'scope', ns)
                    if g == update['groupId'] and a == update['artifactId'] and t == 'pom' and s == 'import':
                        v_node = get_child(dep, 'version', ns)
                        if v_node is not None and v_node.text != update['selectedVersion']:
                            old = v_node.text
                            v_node.text = update['selectedVersion']
                            print(f"  ✅ Updated BOM {g}:{a} {old} → {update['selectedVersion']}")
                            updated += 1
                        break
            write_tree(tree, pom_file)
            print(f"  ✅ Updated {updated} BOM imports in {pom_file}")
        except Exception as e:
            print(f"  ❌ Error updating BOM imports in {pom_file}: {e}")
            import traceback
            traceback.print_exc()

def save_selections_to_excel(selections, filename="selected_versions.xlsx"):
    """Save user selections to Excel file."""
    wb = Workbook()
    ws = wb.active
    ws.append(["groupId", "artifactId", "currentVersion", "selectedVersion", "pomFile"])
    
    for sel in selections:
        ws.append([
            sel['groupId'],
            sel['artifactId'],
            sel['currentVersion'],
            sel['selectedVersion'],
            sel['pom_file']
        ])
    
    wb.save(filename)
    print(f"\nSelections saved to {filename}")

def main():
    """Main function that runs the complete workflow."""
    if len(sys.argv) < 2:
        print("Usage: python main.py <path-to-maven-project>")
        print("Example: python main.py ./sample-multi-module")
        return
    
    project_dir = sys.argv[1]
    
    if not os.path.exists(project_dir):
        print(f"Error: Project directory '{project_dir}' does not exist.")
        return
    
    print("🚀 Maven Upgrade Utility")
    print("="*60)
    
    # Step 1: Scan project and fetch versions
    dependencies = scan_project(project_dir)
    
    if not dependencies:
        print("No dependencies found. Exiting.")
        return
    
    # Step 2: Prompt user for version selection
    selections = prompt_user_for_versions(dependencies)
    
    # Step 3: Check compatibility
    is_compatible = check_compatibility(selections)
    
    # Block upgrade if not compatible
    if not is_compatible:
        print("\n❌ Upgrade aborted due to compatibility issues. Please resolve the above issues and try again.")
        save_selections_to_excel(selections)
        return
    
    # Step 4: Confirm before upgrading
    if any(sel['currentVersion'] != sel['selectedVersion'] for sel in selections):
        print(f"\n" + "="*60)
        print("UPGRADE SUMMARY")
        print("="*60)
        
        changes = [sel for sel in selections if sel['currentVersion'] != sel['selectedVersion']]
        print(f"Ready to upgrade {len(changes)} dependencies:")
        for change in changes:
            print(f"  {change['groupId']}:{change['artifactId']} "
                  f"{change['currentVersion']} → {change['selectedVersion']}")
        
        confirm = input("\nProceed with upgrade? (y/N): ").strip().lower()
        if confirm in ['y', 'yes']:
            # Step 5: Upgrade pom files
            upgrade_pom_files(selections)
            print("\n✅ Upgrade completed successfully!")
        else:
            print("\n❌ Upgrade cancelled by user.")
    else:
        print("\n✅ All dependencies are already at the selected versions.")
    
    # Save selections to Excel
    save_selections_to_excel(selections)

if __name__ == "__main__":
    main()
