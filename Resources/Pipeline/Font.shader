////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
/// [DEFINITIONS]
////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////

cbuffer cbScene    : register(b0)
{
	float4x4 u_Camera;
}

cbuffer cbMaterial : register(b2)
{
	float2   u_Dimension;
}

struct VsParameters
{
	float3 Position : ATTRIBUTE0;
	float4 Color    : ATTRIBUTE1;
	float2 Texture  : ATTRIBUTE2;
};

struct FsParameters
{
	float4 Position : SV_POSITION;
	float4 Color    : COLOR;
	float2 Texture  : TEXCOORD0;
};

////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
/// [RESOURCES]
////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////

Texture2D    iChannel0          : register(s0);
SamplerState iChannel0Sampler;

////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
/// [VERTEX]
////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////

FsParameters vertex(VsParameters Input)
{
    FsParameters Output;

    Output.Position = mul(u_Camera, float4(Input.Position,  1));
    Output.Color    = Input.Color;
    Output.Texture  = Input.Texture;

    return Output;
}

////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
/// [FRAGMENT]
////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////

float Median(float3 Color)
{
    return max(min(Color.r, Color.g), min(max(Color.r, Color.g), Color.b));
}

float2 SafeNormalize(float2 Vector)
{
    float vLength = length(Vector);

    vLength = (vLength > 0.0) ? 1.0 / vLength : 0.0;

    return Vector * vLength;
}

// TODO: Configurable
#define OUTLINE_THICKNESS 0.4
#define OUTLINE_COLOR     float4(0, 0, 0, 1)

float GetOpacityFromDistance(float signedDistance, float2 Jdx, float2 Jdy)
{   
	const float fDistanceRange = 6.0f;
	
	// A signed distance field is a texture that stores distance values rather than colors. A negative distance means we're inside the shape, zero
    // means we're on the border, and positive values indicate that we're outside the shape. The main job of this shader is to approximate pixel coverage based
    // on our distance from the edge. If a shape's edge hits a pixel's center exactly, then we would have a distance of 0, with 50% coverage.
    // The inverse of the pixel coverage can be used as an opacity value that can be multiplied against our color.

    // The distance from the center of a pixel to one of its corners is the square root of 2 divided by 2 (the length of a diagonal is the length of a
    // side (which is 1) multiplied by the square root of 2, dividing by 2 gives us the length from the center), or 0.7071. This is our maximum distance from pixel center.
    const float distanceLimit = sqrt(2.0f) / 2.0f;  // If we use this value to define the min and max range in a smoothstep function, along with the signed distance value as
    const float thickness = 1.0f / fDistanceRange;   // the value to be interpolated, this will return the appropriate amount of pixel coverage.
    // This only works, however, if the size of the geometry we're rendering is the same size as the distance field's
    // rectangle in the source texture. This is not the case with our signed distance fonts.

    // Multiplying our distance limit by the partial derivative of non-normalized texture pixel coordinates (pixelCoord) will provide us with uniform scaling.
    // In order to account for non-uniform scaling and perspective, however, we need to scale our distance limit based on how a vector normal to the outline curve
    // is transformed (like with ellipses). We do this by using a normalized gradient vector (normalized to avoid approximation errors when near the edge of the shape)
    // which we multiply by a Jacobian matrix containing our coordinate's first-order partial derivatives.
    float2 gradientDistance = SafeNormalize(float2(ddx(signedDistance), ddy(signedDistance)));
    float2 gradient = float2(gradientDistance.x * Jdx.x + gradientDistance.y * Jdy.x, gradientDistance.x * Jdx.y + gradientDistance.y * Jdy.y);
    float scaledDistanceLimit = min(thickness * distanceLimit * length(gradient), 0.5f);

    return smoothstep(-scaledDistanceLimit, scaledDistanceLimit, signedDistance);
}

float4 fragment(FsParameters Input) : SV_Target
{
    float2 pixelCoord = Input.Texture * u_Dimension;
    float2 Jdx = ddx(pixelCoord);
    float2 Jdy = ddy(pixelCoord);
    float3 sample = iChannel0.Sample(iChannel0Sampler, Input.Texture).rgb;
    float medianSample = Median(sample);
    float signedDistance = medianSample - 0.5f;

    float strokeDistance = -(abs(medianSample - 0.25f - OUTLINE_THICKNESS) - OUTLINE_THICKNESS);

    float opacity = GetOpacityFromDistance(signedDistance, Jdx, Jdy);
    float strokeOpacity = GetOpacityFromDistance(strokeDistance, Jdx, Jdy);

    return lerp(OUTLINE_COLOR, Input.Color, opacity) * max(opacity, strokeOpacity);
}