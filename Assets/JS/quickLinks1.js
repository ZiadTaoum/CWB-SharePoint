var userEmail;

async function UpdateItem(Id, data) {
    const webUrl = this.context.pageContext.site.absoluteUrl;
    const siteUrl = `${webUrl}/English`;
    const listItemUrl = `${siteUrl}/_api/web/lists/getbytitle('Quick%20Links')/items(${Id})`;

    const digestResponse = await fetch(`${siteUrl}/_api/contextinfo`, {
        method: "POST",
        headers: {
            "Accept": "application/json;odata=verbose"
        }
    });
    const digestData = await digestResponse.json();
    const formDigest = digestData.d.GetContextWebInformation.FormDigestValue;

    const listMetadataResponse = await fetch(`${siteUrl}/_api/web/lists/getbytitle('Quick Links')?$select=ListItemEntityTypeFullName`, {
        method: "GET",
        headers: {
            "Accept": "application/json;odata=verbose"
        }
    });
    const listMetadata = await listMetadataResponse.json();
    const itemType = listMetadata.d.ListItemEntityTypeFullName;

    const updateResponse = await fetch(listItemUrl, {
        method: "POST",
        headers: {
            "Accept": "application/json;odata=verbose",
            "Content-Type": "application/json;odata=verbose",
            "X-RequestDigest": formDigest,
            "IF-MATCH": "*",
            "X-HTTP-Method": "MERGE"
        },
        body: JSON.stringify({
            "__metadata": { "type": itemType },
            "UsersLiked": data
        })
    });

    if (updateResponse.ok) {
        console.log("✅ Item updated!");
    } else {
        const errorText = await updateResponse.text();
        console.error("❌ Failed to update:", errorText);
    }
}

function likeAndDislike(ID) {
    const webUrl = this.context.pageContext.site.absoluteUrl;

    fetch(`${webUrl}/_api/web/currentuser`, {
        method: "GET",
        headers: {
            "Accept": "application/json;odata=verbose"
        }
    })
    .then(response => response.json())
    .then(data => {
        const userEmail = data.d.Email.toLowerCase();
        const usersItem = document.getElementById('usersLiked' + ID);
        const card = usersItem.closest('.quick-link, .all-quick-link');
        const favSpan = card?.querySelector('.quick-link-fav');
        const path = favSpan?.querySelector('svg path');

        let usersArray = usersItem.textContent.trim().toLowerCase().split(';').filter(Boolean);
        const userIndex = usersArray.indexOf(userEmail);

        if (userIndex !== -1) {
            usersArray.splice(userIndex, 1); // Dislike
            if (path) path.setAttribute('fill', '#fff');
        } else {
            usersArray.push(userEmail); // Like
            if (path) path.setAttribute('fill', '#32AFFC');
        }

        const updatedUsers = usersArray.join(';');
        usersItem.textContent = updatedUsers;
        UpdateItem(ID, updatedUsers);
    })
    .catch(error => console.error("Error fetching user:", error));
}

function highlightLikedLinks() {
    const links = document.querySelectorAll('.usersLiked');
    links.forEach(usersItem => {
        const likedUsers = usersItem.textContent.trim().toLowerCase().split(';').filter(Boolean);
        if (!likedUsers.includes(userEmail)) return;

        const card = usersItem.closest('.quick-link, .all-quick-link');
        if (!card) return;

        const favSpan = card.querySelector('.quick-link-fav');
        const path = favSpan?.querySelector('svg path');

        if (path) {
            path.setAttribute('fill', '#32AFFC');
        }
    });
}

$(document).ready(function () {
    const webUrl = this.context.pageContext.site.absoluteUrl;

    fetch(`${webUrl}/_api/web/currentuser`, {
        method: "GET",
        headers: {
            "Accept": "application/json;odata=verbose"
        }
    })
    .then(response => response.json())
    .then(data => {
        userEmail = data.d.Email.toLowerCase();

        // Initial run (for already present content)
        highlightLikedLinks();

        // Auto-detect when links are dynamically added
        const observerTarget = document.querySelector('.all-quick-links-grid') || document.body;
        const observer = new MutationObserver(() => {
            highlightLikedLinks();
        });
        observer.observe(observerTarget, {
            childList: true,
            subtree: true
        });
    })
    .catch(error => console.error("Error fetching user:", error));
});
