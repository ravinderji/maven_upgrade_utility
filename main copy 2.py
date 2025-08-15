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
    """Prompt user to select versions for each dependency, auto-select for duplicates."""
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
        
        # If already selected, auto-select
        if dep_key in selected_versions:
            selected_version = selected_versions[dep_key]
            selections.append({
                'groupId': group_id,
                'artifactId': artifact_id,
                'currentVersion': current_version,
                'selectedVersion': selected_version,
                'pom_file': dep['pom_file']
            })
            auto_selected.append((group_id, artifact_id, current_version, selected_version, dep['pom_file']))
            continue
        
        print(f"\nDependency: {group_id}:{artifact_id}")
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
        # Save the user's selection for this dependency key
        selected_versions[dep_key] = selected_version
        selections.append({
            'groupId': group_id,
            'artifactId': artifact_id,
            'currentVersion': current_version,
            'selectedVersion': selected_version,
            'pom_file': dep['pom_file']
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

    # 4. Dynamic inter-dependency compatibility checks
    print("  Checking inter-dependency compatibility...")
    for i, dep1 in enumerate(selections):
        for j, dep2 in enumerate(selections):
            if i < j:  # Avoid duplicate checks
                dep_issues, dep_warnings = check_dependency_compatibility_dynamic(dep1, dep2, rules)
                issues.extend(dep_issues)
                warnings.extend(dep_warnings)

    # 5. Fetch additional compatibility information from external sources
    print("  Fetching additional compatibility information...")
    for sel in selections:
        compat_info = fetch_compatibility_info(sel['groupId'], sel['artifactId'], sel['selectedVersion'])
        if compat_info and compat_info.get('latest_version'):
            latest = compat_info['latest_version']
            if latest != sel['selectedVersion']:
                warnings.append(f"Newer version available for {sel['groupId']}:{sel['artifactId']}: {latest} (you selected {sel['selectedVersion']})")

    # 6. Show detailed version information and let user decide
    print("\n" + "="*60)
    print("DETAILED VERSION ANALYSIS")
    print("="*60)
    
    # Group dependencies by their groupId for better analysis
    grouped_deps = {}
    for sel in selections:
        group = sel['groupId']
        if group not in grouped_deps:
            grouped_deps[group] = []
        grouped_deps[group].append(sel)
    
    for group, deps in grouped_deps.items():
        if len(deps) > 1:  # Only show groups with multiple dependencies
            print(f"\n{group}:")
            for dep in deps:
                print(f"  {dep['artifactId']}: {dep['currentVersion']} → {dep['selectedVersion']}")
    
    # Show all selected versions
    print(f"\nAll selected versions:")
    for sel in selections:
        print(f"  {sel['groupId']}:{sel['artifactId']}: {sel['currentVersion']} → {sel['selectedVersion']}")
    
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
                print(f"  Looking for {update['groupId']}:{update['artifactId']} to update from {update['currentVersion']} to {update['selectedVersion']}")
                
                # Find the dependency (try both namespaced and non-namespaced)
                deps = root.findall('.//m:dependency', ns)
                if not deps:
                    deps = root.findall('.//dependency')
                
                dependency_found = False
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
                    
                    if (groupId is not None and artifactId is not None and 
                        groupId.text == update['groupId'] and artifactId.text == update['artifactId']):
                        
                        dependency_found = True
                        if version is not None and version.text != update['selectedVersion']:
                            old_version = version.text
                            version.text = update['selectedVersion']
                            print(f"    ✅ Updated {update['groupId']}:{update['artifactId']} "
                                  f"{old_version} → {update['selectedVersion']}")
                            updated_count += 1
                        elif version is None:
                            print(f"    ⚠️  Found {update['groupId']}:{update['artifactId']} but no version element")
                        else:
                            print(f"    ℹ️  {update['groupId']}:{update['artifactId']} already at version {update['selectedVersion']}")
                        break
                
                if not dependency_found:
                    print(f"    ❌ Could not find {update['groupId']}:{update['artifactId']} in {pom_file}")
            
            # Write back the file
            tree.write(pom_file, encoding='utf-8', xml_declaration=True)
            print(f"  ✅ Updated {updated_count} dependencies in {pom_file}")
            
        except Exception as e:
            print(f"  ❌ Error updating {pom_file}: {e}")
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
