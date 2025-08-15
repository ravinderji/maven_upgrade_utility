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

def find_pom_files(root_dir):
    """Find all pom.xml files in the given directory and subdirectories."""
    pom_files = []
    for dirpath, _, filenames in os.walk(root_dir):
        if 'pom.xml' in filenames:
            pom_files.append(os.path.join(dirpath, 'pom.xml'))
    return pom_files

def parse_dependencies(pom_file):
    """Parse dependencies from a pom.xml file."""
    try:
        tree = ET.parse(pom_file)
        root = tree.getroot()
        ns = {'m': 'http://maven.apache.org/POM/4.0.0'}
        dependencies = []
        # Try with namespace first
        deps = root.findall('.//m:dependency', ns)
        if not deps:
            # Try without namespace
            deps = root.findall('.//dependency')
        for dep in deps:
            # Try namespaced first
            groupId = dep.find('m:groupId', ns)
            artifactId = dep.find('m:artifactId', ns)
            version = dep.find('m:version', ns)
            # Fallback to non-namespaced
            if groupId is None:
                groupId = dep.find('groupId')
            if artifactId is None:
                artifactId = dep.find('artifactId')
            if version is None:
                version = dep.find('version')
            if groupId is not None and artifactId is not None and version is not None:
                dependencies.append({
                    'groupId': groupId.text,
                    'artifactId': artifactId.text,
                    'version': version.text,
                    'pom_file': pom_file
                })
        print(f"  Found {len(dependencies)} dependencies in {pom_file}")
        return dependencies
    except Exception as e:
        print(f"Error parsing {pom_file}: {e}")
        return []

def fetch_versions(group_id, artifact_id):
    """Fetch available versions from Maven Central."""
    try:
        # Use the newer Maven Central API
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
        
        # If no versions found, try alternative API
        if not versions:
            alt_url = f"https://repo1.maven.org/maven2/{group_id.replace('.', '/')}/{artifact_id}/maven-metadata.xml"
            resp = requests.get(alt_url, timeout=10)
            if resp.status_code == 200:
                # Parse maven-metadata.xml
                root = ET.fromstring(resp.content)
                version_elements = root.findall('.//version')
                for version_elem in version_elements:
                    if version_elem.text:
                        versions.add(version_elem.text)
        
        # Sort versions (handle semantic versioning)
        def version_key(v):
            # Remove common suffixes and convert to comparable format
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
    pom_files = find_pom_files(project_dir)
    
    if not pom_files:
        print("No pom.xml files found!")
        return []
    
    print(f"Found {len(pom_files)} pom.xml file(s)")
    
    all_dependencies = []
    for pom in pom_files:
        deps = parse_dependencies(pom)
        all_dependencies.extend(deps)
    
    # Remove duplicates
    unique_deps = {}
    for dep in all_dependencies:
        key = (dep['groupId'], dep['artifactId'], dep['version'])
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
    """Prompt user to select versions for each dependency."""
    selections = []
    print("\n" + "="*60)
    print("DEPENDENCY VERSION SELECTION")
    print("="*60)
    
    for dep in dependencies:
        group_id = dep['groupId']
        artifact_id = dep['artifactId']
        current_version = dep['version']
        available_versions = dep['available_versions']
        
        print(f"\nDependency: {group_id}:{artifact_id}")
        print(f"Current Version: {current_version}")
        
        if not available_versions:
            print("  No available versions found. Keeping current version.")
            selections.append({
                'groupId': group_id,
                'artifactId': artifact_id,
                'currentVersion': current_version,
                'selectedVersion': current_version,
                'pom_file': dep['pom_file']
            })
            continue
        
        # Show available versions (limit to 20 most recent)
        recent_versions = available_versions[:20]
        print(f"Available versions ({len(available_versions)} total, showing {len(recent_versions)} most recent):")
        
        for i, version in enumerate(recent_versions, 1):
            marker = " ← CURRENT" if version == current_version else ""
            print(f"  {i:2d}. {version}{marker}")
        
        while True:
            choice = input(f"Select version [1-{len(recent_versions)}] (Enter for current: {current_version}): ").strip()
            
            if choice == "":
                selected_version = current_version
                break
            elif choice.isdigit() and 1 <= int(choice) <= len(recent_versions):
                selected_version = recent_versions[int(choice) - 1]
                break
            else:
                print("Invalid input. Please try again.")
        
        selections.append({
            'groupId': group_id,
            'artifactId': artifact_id,
            'currentVersion': current_version,
            'selectedVersion': selected_version,
            'pom_file': dep['pom_file']
        })
    
    return selections

def check_compatibility(selections):
    """Enhanced compatibility check for selected dependencies."""
    print("\n" + "="*60)
    print("COMPATIBILITY CHECK")
    print("="*60)
    issues = []
    warnings = []

    # 1. Detect duplicate groupId:artifactId with different selected versions
    dep_versions = {}
    for sel in selections:
        key = (sel['groupId'], sel['artifactId'])
        if key not in dep_versions:
            dep_versions[key] = set()
        dep_versions[key].add(sel['selectedVersion'])
    for key, versions in dep_versions.items():
        if len(versions) > 1:
            issues.append(f"Version conflict: {key[0]}:{key[1]} has multiple selected versions: {', '.join(versions)}")

    # 2. Detect large version mismatches within the same group (e.g., all Spring dependencies should be on the same major version)
    group_major_versions = {}
    for sel in selections:
        group = sel['groupId']
        version = sel['selectedVersion']
        major = version.split('.')[0] if version and version[0].isdigit() else None
        if group not in group_major_versions:
            group_major_versions[group] = set()
        if major:
            group_major_versions[group].add(major)
    # Only warn for common frameworks
    for group, majors in group_major_versions.items():
        if group.startswith('org.springframework') or group.startswith('org.hibernate') or group.startswith('com.fasterxml.jackson.core'):
            if len(majors) > 1:
                warnings.append(f"Major version mismatch in group {group}: found major versions {', '.join(majors)}")

    # 3. Hardcoded rules for known incompatibilities
    # Example: Spring Boot 3.x is not compatible with Hibernate 5.x
    spring_boot_version = None
    hibernate_version = None
    for sel in selections:
        if sel['groupId'] == 'org.springframework.boot' and sel['artifactId'] == 'spring-boot-starter-web':
            spring_boot_version = sel['selectedVersion']
        if sel['groupId'] == 'org.hibernate' and sel['artifactId'] in ['hibernate-core', 'hibernate-entitymanager']:
            hibernate_version = sel['selectedVersion']
    if spring_boot_version and hibernate_version:
        try:
            sb_major = int(spring_boot_version.split('.')[0])
            h_major = int(hibernate_version.split('.')[0])
            if sb_major >= 3 and h_major < 6:
                issues.append("Spring Boot 3.x+ requires Hibernate 6.x+. You selected Spring Boot {} and Hibernate {}.".format(spring_boot_version, hibernate_version))
        except Exception:
            pass
    # Example: Spring 6.x requires Java 17+
    for sel in selections:
        if sel['groupId'] == 'org.springframework' and sel['artifactId'] == 'spring-context':
            try:
                spring_major = int(sel['selectedVersion'].split('.')[0])
                if spring_major >= 6:
                    warnings.append("Spring 6.x+ requires Java 17 or higher.")
            except Exception:
                pass

    # 4. Print issues and warnings
    if issues:
        print("❌ Compatibility issues detected:")
        for issue in issues:
            print(f"  - {issue}")
        print("\nPlease resolve these issues before proceeding.")
        return False
    if warnings:
        print("⚠️  Compatibility warnings:")
        for warning in warnings:
            print(f"  - {warning}")
        print("\nRecommendation: Review warnings and test thoroughly after upgrade.")
    else:
        print("✅ No obvious compatibility issues detected.")
    return True

def upgrade_pom_files(selections):
    """Upgrade the pom.xml files with selected versions."""
    print("\n" + "="*60)
    print("UPGRADING POM FILES")
    print("="*60)
    
    # Group selections by pom file
    pom_updates = {}
    for sel in selections:
        if sel['currentVersion'] != sel['selectedVersion']:
            pom_file = sel['pom_file']
            if pom_file not in pom_updates:
                pom_updates[pom_file] = []
            pom_updates[pom_file].append(sel)
    
    if not pom_updates:
        print("No updates needed - all dependencies are at selected versions.")
        return
    
    for pom_file, updates in pom_updates.items():
        print(f"\nUpdating {pom_file}:")
        try:
            # Read the pom.xml
            tree = ET.parse(pom_file)
            root = tree.getroot()
            ns = {'m': 'http://maven.apache.org/POM/4.0.0'}
            updated_count = 0
            for update in updates:
                # Find the dependency (try both namespaced and non-namespaced)
                deps = root.findall('.//m:dependency', ns)
                if not deps:
                    deps = root.findall('.//dependency')
                for dep in deps:
                    # Try namespaced first
                    groupId = dep.find('m:groupId', ns)
                    artifactId = dep.find('m:artifactId', ns)
                    version = dep.find('m:version', ns)
                    # Fallback to non-namespaced
                    if groupId is None:
                        groupId = dep.find('groupId')
                    if artifactId is None:
                        artifactId = dep.find('artifactId')
                    if version is None:
                        version = dep.find('version')
                    if (groupId is not None and artifactId is not None and version is not None and
                        groupId.text == update['groupId'] and artifactId.text == update['artifactId']):
                        if version.text != update['selectedVersion']:
                            old_version = version.text
                            version.text = update['selectedVersion']
                            print(f"  Updated {update['groupId']}:{update['artifactId']} "
                                  f"{old_version} → {update['selectedVersion']}")
                            updated_count += 1
                        break
            # Write back the file
            tree.write(pom_file, encoding='utf-8', xml_declaration=True)
            print(f"  ✅ Updated {updated_count} dependencies in {pom_file}")
        except Exception as e:
            print(f"  ❌ Error updating {pom_file}: {e}")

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
