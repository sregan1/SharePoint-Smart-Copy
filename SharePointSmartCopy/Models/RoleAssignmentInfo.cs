namespace SharePointSmartCopy.Models;

public record RoleAssignmentInfo(
    int PrincipalId,
    int PrincipalType,
    string LoginName,
    string Title,
    List<string> RoleNames,
    // Role name -> RoleTypeKind (2 Reader, 3 Contributor, 5 Administrator, 6 Editor ...; 0 for a custom role). Lets a built-in role be
    // matched on a target whose role names are in another language.
    Dictionary<string, int>? RoleKinds = null,
    // The ID and RoleTypeKind of each role, on the site this was read from.
    List<(int Id, int Kind)>? Roles = null);
